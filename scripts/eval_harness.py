#!/usr/bin/env python3
"""ClickShift local closed-loop evaluation & corpus harness.

Modes
-----
  --scan : Read-only scan of D:\\, Downloads, and Windows Pictures (zero-hydration
           OneDrive guard, SHA-256 dedup, MinHash + dHash + stem anti-leakage
           clustering, rare-format fixture isolation, StratifiedGroupKFold).
  --run  : Execute ALL candidate backends per (file, target) pair on scratch-copied
           real files, run strict OutputQualityGate + MS-SSIM + NED + Arabic/RTL
           + Markdown AST scoring, stream-score-and-delete temp outputs, save
           side-by-side visual diff contact sheets for flagged cases, and emit
           results.jsonl + scorecard.json.
"""
from __future__ import annotations

import argparse
import contextlib
import gc
import hashlib
import json
import os
import re
import shutil
import sys
import tempfile
import time
import traceback
import zipfile
from collections import Counter, defaultdict
from difflib import SequenceMatcher
from pathlib import Path
from typing import Any, Optional

ROOT = Path(__file__).resolve().parents[1]
SRC_DIR = ROOT / "src"
if str(SRC_DIR) not in sys.path:
    sys.path.insert(0, str(SRC_DIR))

import numpy as np
from PIL import Image, ImageDraw

from clickshift import engine, learning, quality_gate
from clickshift.formats import IMAGE_EXTS, is_pages_to_images

# Windows OneDrive Files On-Demand placeholder attributes
FILE_ATTRIBUTE_RECALL_ON_OPEN = 0x00040000
FILE_ATTRIBUTE_RECALL_ON_DATA_ACCESS = 0x00400000

SUPPORTED_SCAN_EXTS = {
    ".pdf", ".docx", ".doc", ".xlsx", ".xls", ".pptx", ".ppt", ".odt", ".ods", ".odp",
    ".rtf", ".epub", ".xps", ".txt", ".md", ".markdown", ".html", ".htm", ".csv", ".tsv",
    ".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tif", ".tiff", ".gif", ".ico", ".heic", ".avif",
}
TRACKED_UNSUPPORTED_EXTS = {".svg"}
MAX_FILE_BYTES = 150 * 1024 * 1024  # 150 MiB limit
SKIP_DIR_NAMES = {
    ".git", "node_modules", "__pycache__", ".venv", "venv", ".pytest_cache",
    "build", "dist", "$recycle.bin", "system volume information", "clickshifteval",
    "windowsapps", "appdata", ".mypy_cache", ".ruff_cache",
}

# Primary evaluation target pairs per source extension (covering both documents & images!)
EVAL_TARGETS_BY_EXT: dict[str, list[str]] = {
    "pdf": ["md", "docx", "pptx", "txt", "png"],
    "docx": ["pdf", "md", "pptx", "txt"],
    "doc": ["docx", "pdf"],
    "pptx": ["pdf", "docx", "png"],
    "ppt": ["pptx", "pdf"],
    "xlsx": ["pdf", "csv"],
    "csv": ["pdf", "docx", "html"],
    "md": ["docx", "html", "pdf"],
    "html": ["docx", "md", "pdf"],
    "htm": ["docx", "md"],
    "txt": ["docx", "html", "md"],
    "png": ["jpg", "webp", "pdf", "ico"],
    "jpg": ["webp", "png", "pdf"],
    "jpeg": ["webp", "png", "pdf"],
    "webp": ["png", "jpg"],
    "gif": ["png", "webp"],
    "bmp": ["png", "jpg"],
    "ico": ["png"],
    "tif": ["png", "jpg"],
    "tiff": ["png", "jpg"],
}

import threading

_ARABIC_RE = re.compile(r"[\u0600-\u06FF\uFB50-\uFEFF]")
_WORD_RE = re.compile(r"[A-Za-z0-9\u0600-\u06FF]{2,}")
_FITZ_SCAN_LOCK = threading.Lock()


def _resolve_default_roots() -> list[Path]:
    roots: list[Path] = []
    for cand in (
        Path(r"D:\\"),
        Path.home() / "Downloads",
        Path.home() / "OneDrive" / "Pictures",
        Path.home() / "Pictures",
    ):
        try:
            if cand.exists() and cand.is_dir():
                r = cand.resolve()
                if r not in roots:
                    roots.append(r)
        except OSError:
            pass
    return roots


def _is_cloud_placeholder(st: os.stat_result) -> bool:
    attrs = int(getattr(st, "st_file_attributes", 0) or 0)
    return bool(attrs & (FILE_ATTRIBUTE_RECALL_ON_DATA_ACCESS | FILE_ATTRIBUTE_RECALL_ON_OPEN))


def _sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        while True:
            chunk = fh.read(1024 * 1024)
            if not chunk:
                break
            h.update(chunk)
    return h.hexdigest()


def _minhash_signature(text: str, num_hashes: int = 32) -> Optional[list[int]]:
    words = _WORD_RE.findall(text.lower())[:1200]
    if len(words) < 12:
        return None
    shingles = {" ".join(words[i : i + 3]) for i in range(len(words) - 2)}
    if not shingles:
        return None
    sig: list[int] = []
    for seed in range(num_hashes):
        salt = f"s{seed}:".encode("ascii")
        min_v = (1 << 64) - 1
        for sh in shingles:
            v = int.from_bytes(hashlib.blake2b(salt + sh.encode("utf-8"), digest_size=8).digest(), "little")
            if v < min_v:
                min_v = v
        sig.append(min_v)
    return sig


def _minhash_jaccard(sig_a: list[int], sig_b: list[int]) -> float:
    return sum(1 for a, b in zip(sig_a, sig_b) if a == b) / float(max(1, len(sig_a)))


def _dhash64(img: Image.Image) -> int:
    gray = img.convert("L").resize((9, 8), Image.BILINEAR)
    arr = np.asarray(gray, dtype=np.uint8)
    bits = arr[:, 1:] > arr[:, :-1]
    val = 0
    for b in bits.flat:
        val = (val << 1) | int(bool(b))
    return val


def _hamming64(a: int, b: int) -> int:
    return (a ^ b).bit_count()


def _probe_file_metadata(path: Path, ext: str, size: int) -> dict[str, Any]:
    """Fast read-only metadata profiler (PDF 3-way triage, Arabic/RTL, alpha, VBA macro guard)."""
    meta: dict[str, Any] = {
        "pdf_class": "",
        "pages": 0,
        "has_arabic": False,
        "has_alpha": False,
        "has_vba": False,
        "megapixels": 0.0,
        "minhash": None,
        "dhash": None,
    }
    e = ext.lstrip(".").lower()
    try:
        if e == "pdf":
            import pymupdf as fitz

            with _FITZ_SCAN_LOCK:
                doc = fitz.open(str(path))
                try:
                    if doc.needs_pass:
                        meta["pdf_class"] = "ENCRYPTED"
                        return meta
                    meta["pages"] = len(doc)
                    if len(doc) == 0:
                        meta["pdf_class"] = "EMPTY"
                        return meta
                    sample_idxs = quality_gate._sample_indices(len(doc), max_samples=3)
                    txt_parts: list[str] = []
                    total_words = 0
                    max_img_cov = 0.0
                    glyph_paths = 0
                    for idx in sample_idxs:
                        pg = doc[idx]
                        wds = pg.get_text("words") or []
                        total_words += len(wds)
                        if wds:
                            txt_parts.append(" ".join(str(w[4]) for w in wds[:300]))
                        pg_area = max(1.0, float(pg.rect.width * pg.rect.height))
                        for info in (pg.get_image_info(xrefs=False) or []):
                            bb = info.get("bbox")
                            if bb:
                                cov = max(0.0, (bb[2] - bb[0]) * (bb[3] - bb[1])) / pg_area
                                if cov > max_img_cov:
                                    max_img_cov = cov
                        if total_words < 15:
                            try:
                                drawings = pg.get_cdrawings() if hasattr(pg, "get_cdrawings") else pg.get_drawings()
                                for d in drawings[:1200]:
                                    r = d.get("rect")
                                    if r is not None and 2.0 <= float(r.height) <= 32.0 and float(r.width) <= 40.0:
                                        glyph_paths += 1
                            except Exception:
                                pass
                    joined = "\n".join(txt_parts)
                    meta["has_arabic"] = len(_ARABIC_RE.findall(joined)) >= 8
                    avg_words = total_words / float(max(1, len(sample_idxs)))
                    if avg_words >= 15:
                        meta["pdf_class"] = "DIGITAL_TEXT"
                        meta["minhash"] = _minhash_signature(joined)
                    elif max_img_cov >= 0.55:
                        meta["pdf_class"] = "SCANNED_RASTER_OCR"
                    elif glyph_paths >= 80:
                        meta["pdf_class"] = "VECTOR_OUTLINED_OCR"
                    else:
                        meta["pdf_class"] = "SPARSE_OR_VISUAL"
                finally:
                    doc.close()
        elif e in ("docx", "pptx", "xlsx"):
            try:
                with zipfile.ZipFile(path, "r") as zf:
                    names = zf.namelist()
                    meta["has_vba"] = any("vbaproject.bin" in n.lower() for n in names)
            except Exception:
                pass
            txt, info = quality_gate._extract_quick_text(path, e, max_pages=15, max_chars=40_000)
            meta["pages"] = int(info.get("pages") or 0)
            meta["has_arabic"] = len(_ARABIC_RE.findall(txt)) >= 8
            meta["minhash"] = _minhash_signature(txt)
        elif e in ("md", "markdown", "txt", "html", "htm", "csv", "tsv", "rtf"):
            txt, _ = quality_gate._extract_quick_text(path, e, max_chars=40_000)
            meta["has_arabic"] = len(_ARABIC_RE.findall(txt)) >= 8
            meta["minhash"] = _minhash_signature(txt)
        elif e in IMAGE_EXTS:
            with Image.open(path) as im:
                meta["megapixels"] = round((im.width * im.height) / 1_000_000.0, 3)
                meta["has_alpha"] = (
                    im.mode in ("RGBA", "LA", "PA")
                    or (im.mode == "P" and "transparency" in getattr(im, "info", {}))
                )
                meta["dhash"] = _dhash64(im)
    except Exception:
        pass
    return meta


def _fast_file_id(path: Path, size: int) -> str:
    """Fast O(1)-I/O content fingerprint (size + first 64 KiB + last 64 KiB) for dedup without reading 4 GB."""
    h = hashlib.sha256()
    h.update(str(size).encode("ascii"))
    with open(path, "rb") as fh:
        h.update(fh.read(65_536))
        if size > 65_536:
            fh.seek(max(65_536, size - 65_536))
            h.update(fh.read(65_536))
    return h.hexdigest()


def cmd_scan(out_dir: Path, roots: list[Path]) -> Path:
    from concurrent.futures import ThreadPoolExecutor

    t0 = time.perf_counter()
    out_dir.mkdir(parents=True, exist_ok=True)
    manifest_path = out_dir / "corpus_manifest.json"

    repo_tests_low = str((ROOT / "tests").resolve()).lower()
    cand_files: list[tuple[Path, str, str, int]] = []
    skipped_cloud = 0
    skipped_svg = 0

    for root in roots:
        root_str = str(root)
        for dirpath, dirnames, filenames in os.walk(root_str, topdown=True):
            dirnames[:] = [
                d for d in dirnames
                if d.lower() not in SKIP_DIR_NAMES
                and not os.path.join(dirpath, d).lower().startswith(repo_tests_low)
            ]
            for fn in filenames:
                if fn.startswith("~$"):
                    continue
                ext = Path(fn).suffix.lower()
                if ext in TRACKED_UNSUPPORTED_EXTS:
                    skipped_svg += 1
                    continue
                if ext not in SUPPORTED_SCAN_EXTS:
                    continue
                fp = Path(dirpath) / fn
                try:
                    st = os.stat(fp)
                except OSError:
                    continue
                if _is_cloud_placeholder(st):
                    skipped_cloud += 1
                    continue
                if st.st_size <= 0 or st.st_size > MAX_FILE_BYTES:
                    continue
                cand_files.append((fp, root_str, ext.lstrip("."), int(st.st_size)))

    print(f"[scan] Walked {len(cand_files)} candidate files in {time.perf_counter() - t0:.1f}s (skipped {skipped_cloud} cloud placeholders, {skipped_svg} .svg)", flush=True)

    # Deduplicate exact duplicates in parallel (fast head+tail fingerprint, full SHA-256 only on collisions)
    def _hash_cand(item: tuple[Path, str, str, int]) -> Optional[tuple[Path, str, str, int, str]]:
        fp, r_str, ext, sz = item
        try:
            return (fp, r_str, ext, sz, _fast_file_id(fp, sz))
        except OSError:
            return None

    with ThreadPoolExecutor(max_workers=8) as pool:
        hashed = [x for x in pool.map(_hash_cand, cand_files) if x is not None]

    # Exact SHA-256 verification only when fast fingerprints collide
    fp_groups: dict[str, list[tuple[Path, str, str, int, str]]] = defaultdict(list)
    for item in hashed:
        fp_groups[item[4]].append(item)

    raw_records: list[dict[str, Any]] = []
    skipped_dups = 0
    for fkey, grp in fp_groups.items():
        if len(grp) == 1:
            fp, r_str, ext, sz, _ = grp[0]
            raw_records.append({
                "path": str(fp),
                "root": r_str,
                "ext": ext,
                "size": sz,
                "sha256": fkey,
                "stem_key": f"{str(fp.parent).lower()}::{fp.stem.lower()}",
            })
        else:
            seen_exact: set[str] = set()
            for fp, r_str, ext, sz, _ in grp:
                try:
                    full_sha = _sha256_file(fp)
                except OSError:
                    continue
                if full_sha in seen_exact:
                    skipped_dups += 1
                    continue
                seen_exact.add(full_sha)
                raw_records.append({
                    "path": str(fp),
                    "root": r_str,
                    "ext": ext,
                    "size": sz,
                    "sha256": full_sha,
                    "stem_key": f"{str(fp.parent).lower()}::{fp.stem.lower()}",
                })

    print(
        f"[scan] Kept {len(raw_records)} unique supported files (dropped {skipped_dups} exact dups) "
        f"in {time.perf_counter() - t0:.1f}s — profiling metadata in parallel...",
        flush=True,
    )

    t_prof = time.perf_counter()

    def _prof_one(rec: dict[str, Any]) -> dict[str, Any]:
        return _probe_file_metadata(Path(rec["path"]), rec["ext"], rec["size"])

    with ThreadPoolExecutor(max_workers=8) as pool:
        metas = list(pool.map(_prof_one, raw_records))

    # Build union-find anti-leakage clusters
    parent = list(range(len(raw_records)))

    def find(i: int) -> int:
        while parent[i] != i:
            parent[i] = parent[parent[i]]
            i = parent[i]
        return i

    def union(a: int, b: int) -> None:
        ra, rb = find(a), find(b)
        if ra != rb:
            parent[rb] = ra

    stem_first: dict[str, int] = {}
    minhash_buckets: dict[tuple[int, int], list[int]] = defaultdict(list)
    dhash_buckets: dict[int, list[int]] = defaultdict(list)
    minhash_sigs: dict[int, list[int]] = {}
    dhash_vals: dict[int, int] = {}

    for idx, (rec, meta) in enumerate(zip(raw_records, metas)):
        # 1. Cross-format sibling stem clustering (same dir + same stem)
        sk = rec["stem_key"]
        if sk in stem_first:
            union(idx, stem_first[sk])
        else:
            stem_first[sk] = idx

        mh = meta.pop("minhash", None)
        dh = meta.pop("dhash", None)
        rec.update(meta)

        # 2. MinHash LSH band clustering (8 bands x 4 hashes -> Jaccard >= 0.75)
        if mh is not None:
            minhash_sigs[idx] = mh
            cands: set[int] = set()
            for band in range(8):
                bkey = (band, hash(tuple(mh[band * 4 : (band + 1) * 4])))
                prev_list = minhash_buckets[bkey]
                for p_idx in prev_list[-20:]:
                    cands.add(p_idx)
                prev_list.append(idx)
            for p_idx in cands:
                if _minhash_jaccard(mh, minhash_sigs[p_idx]) >= 0.75:
                    union(idx, p_idx)

        # 3. Perceptual dHash clustering for images (Hamming <= 6 via 16-bit prefix buckets)
        if dh is not None:
            dhash_vals[idx] = dh
            bkey_img = dh >> 48
            for p_idx in dhash_buckets[bkey_img][-40:]:
                if _hamming64(dh, dhash_vals[p_idx]) <= 6:
                    union(idx, p_idx)
            dhash_buckets[bkey_img].append(idx)

    print(f"[scan] profiled + clustered {len(raw_records)} files in {time.perf_counter() - t_prof:.1f}s", flush=True)

    # Assign atomic cluster_ids & split rare formats (<50) into 'fixture' and >=50 into StratifiedGroupKFold
    ext_counts = Counter(r["ext"] for r in raw_records)
    rare_exts = {e for e, c in ext_counts.items() if c < 50}
    for idx, rec in enumerate(raw_records):
        rec["cluster_id"] = f"c{find(idx)}"
        rec["split"] = "fixture" if rec["ext"] in rare_exts else "train"

    ml_idxs = [i for i, r in enumerate(raw_records) if r["ext"] not in rare_exts]
    if ml_idxs:
        from sklearn.model_selection import StratifiedGroupKFold

        y_strat = [
            f"{raw_records[i]['ext']}:{raw_records[i].get('pdf_class') or ('ar' if raw_records[i]['has_arabic'] else 'std')}"
            for i in ml_idxs
        ]
        # Collapse tiny strata (<7 items) back to ext-only so StratifiedGroupKFold stays balanced
        y_cnt = Counter(y_strat)
        y_clean = [y if y_cnt[y] >= 7 else raw_records[i]["ext"] for i, y in zip(ml_idxs, y_strat)]
        groups = [raw_records[i]["cluster_id"] for i in ml_idxs]
        # 7-fold StratifiedGroupKFold: fold 0 -> test (~14.3%), fold 1 -> val (~14.3%), folds 2..6 -> train (~71.4%)
        sgkf = StratifiedGroupKFold(n_splits=7, shuffle=True, random_state=42)
        fold_of: dict[int, int] = {}
        for fold_idx, (_tr, va) in enumerate(sgkf.split(ml_idxs, y_clean, groups)):
            for pos in va:
                fold_of[ml_idxs[pos]] = fold_idx
        for i in ml_idxs:
            f = fold_of.get(i, 2)
            raw_records[i]["split"] = "test" if f == 0 else ("val" if f == 1 else "train")

    # Assert ZERO cluster leakage across train / val / test!
    split_clusters: dict[str, set[str]] = defaultdict(set)
    for r in raw_records:
        if r["split"] in ("train", "val", "test"):
            split_clusters[r["split"]].add(r["cluster_id"])
    assert not (split_clusters["train"] & split_clusters["val"]), "Cluster leakage train/val!"
    assert not (split_clusters["train"] & split_clusters["test"]), "Cluster leakage train/test!"
    assert not (split_clusters["val"] & split_clusters["test"]), "Cluster leakage val/test!"

    summary = {
        "created_at": time.strftime("%Y-%m-%d %H:%M:%S"),
        "roots": [str(r) for r in roots],
        "unique_supported_files": len(raw_records),
        "skipped_exact_dups": skipped_dups,
        "skipped_cloud_placeholders": skipped_cloud,
        "skipped_svg_unsupported": skipped_svg,
        "rare_fixture_exts": sorted(rare_exts),
        "ext_counts": dict(ext_counts.most_common()),
        "split_counts": dict(Counter(r["split"] for r in raw_records)),
        "pdf_class_counts": dict(Counter(r["pdf_class"] for r in raw_records if r["ext"] == "pdf")),
        "arabic_doc_count": sum(1 for r in raw_records if r["has_arabic"]),
        "alpha_image_count": sum(1 for r in raw_records if r["has_alpha"]),
        "vba_macro_files": sum(1 for r in raw_records if r["has_vba"]),
        "unique_clusters": len({r["cluster_id"] for r in raw_records}),
    }
    manifest_path.write_text(
        json.dumps({"summary": summary, "files": raw_records}, indent=2),
        encoding="utf-8",
    )
    print(f"[scan] Manifest written to {manifest_path}")
    print(json.dumps(summary, indent=2))
    return manifest_path


def _save_diff_contact_sheet(src_pil: Image.Image, dst_pil: Image.Image, out_png: Path, label: str) -> None:
    """Save a compact side-by-side (Source | Converted | Abs-Diff) PNG for visual defect review."""
    w, h = 420, 540
    s_rs = src_pil.convert("RGB").copy()
    s_rs.thumbnail((w, h), Image.BILINEAR)
    d_rs = dst_pil.convert("RGB").resize(s_rs.size, Image.BILINEAR)
    arr_s = np.asarray(s_rs, dtype=np.int16)
    arr_d = np.asarray(d_rs, dtype=np.int16)
    diff_mag = np.clip(np.abs(arr_s - arr_d).mean(axis=2) * 3.0, 0, 255).astype(np.uint8)
    diff_rgb = np.stack([diff_mag, np.zeros_like(diff_mag), 255 - diff_mag], axis=2)
    diff_im = Image.fromarray(diff_rgb, mode="RGB")

    pw, ph = s_rs.size
    header_h = 30
    sheet = Image.new("RGB", (pw * 3 + 16, ph + header_h + 8), (24, 24, 28))
    draw = ImageDraw.Draw(sheet)
    draw.text((8, 7), label[:140], fill=(240, 240, 245))
    sheet.paste(s_rs, (4, header_h))
    sheet.paste(d_rs, (pw + 8, header_h))
    sheet.paste(diff_im, (pw * 2 + 12, header_h))
    out_png.parent.mkdir(parents=True, exist_ok=True)
    sheet.save(out_png, format="PNG", optimize=True)


def _select_stratified_sample(files: list[dict[str, Any]], limit_per_ext: int, max_pdf_mb: float) -> list[dict[str, Any]]:
    """Select all rare fixtures + a diverse size/type-stratified sample across every format."""
    by_ext: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for f in files:
        if Path(f["path"]).name.startswith("~$"):
            continue
        if f.get("has_vba"):
            continue  # Never automate macro-bearing files during unattended sweep
        if f["ext"] == "pdf":
            if (
                f["size"] > max_pdf_mb * 1024 * 1024
                or f.get("pdf_class") == "ENCRYPTED"
                or (limit_per_ext > 0 and int(f.get("pages") or 0) > 120)
            ):
                continue
            # Skip non-PDF / ransomware-corrupted blobs masquerading as .pdf on disk
            try:
                with open(f["path"], "rb") as _pfh:
                    if b"%PDF-" not in _pfh.read(1024):
                        continue
            except OSError:
                continue
        by_ext[f["ext"]].append(f)

    selected: list[dict[str, Any]] = []
    for ext, items in sorted(by_ext.items()):
        if limit_per_ext <= 0 or len(items) <= limit_per_ext or items[0].get("split") == "fixture":
            selected.extend(items)
            continue
        # Stratify by sub-category (pdf_class / arabic / alpha) + size quantiles
        buckets: dict[str, list[dict[str, Any]]] = defaultdict(list)
        for it in items:
            tag = it.get("pdf_class") or ("ar" if it.get("has_arabic") else ("alpha" if it.get("has_alpha") else "std"))
            buckets[tag].append(it)
        picked: list[dict[str, Any]] = []
        b_keys = sorted(buckets.keys())
        per_b = max(2, limit_per_ext // max(1, len(b_keys)))
        for bk in b_keys:
            grp = sorted(buckets[bk], key=lambda x: x["size"])
            if len(grp) <= per_b:
                picked.extend(grp)
            else:
                idxs = quality_gate._sample_indices(len(grp), max_samples=per_b)
                picked.extend(grp[i] for i in idxs)
        # Top up to limit_per_ext if buckets were uneven
        seen_sha = {p["sha256"] for p in picked}
        if len(picked) < limit_per_ext:
            for it in sorted(items, key=lambda x: x["size"]):
                if it["sha256"] not in seen_sha:
                    picked.append(it)
                    seen_sha.add(it["sha256"])
                    if len(picked) >= limit_per_ext:
                        break
        selected.extend(picked[:limit_per_ext])
    return selected


def _extra_text_ned(src_path: Path, dst_path: Path, src_ext: str, dst_ext: str) -> Optional[float]:
    if dst_ext not in ("md", "txt", "html", "docx", "pptx", "pdf"):
        return None
    s_txt, _ = quality_gate._extract_quick_text(src_path, src_ext, max_pages=12, max_chars=20_000)
    d_txt, _ = quality_gate._extract_quick_text(dst_path, dst_ext, max_pages=12, max_chars=20_000)
    s_norm = " ".join(_WORD_RE.findall(s_txt.lower()))[:6000]
    d_norm = " ".join(_WORD_RE.findall(d_txt.lower()))[:6000]
    if len(s_norm) < 30:
        return None
    if not d_norm:
        return 0.0
    return round(float(SequenceMatcher(None, s_norm, d_norm).ratio()), 4)


def cmd_run(
    out_dir: Path,
    manifest_path: Path,
    run_id: str,
    limit_per_ext: int,
    max_pdf_mb: float,
    max_diffs: int,
    include_exts: Optional[set[str]] = None,
    resume: bool = False,
    multi_backend_only: bool = False,
) -> Path:
    data = json.loads(manifest_path.read_text(encoding="utf-8"))
    all_files = data["files"]
    if include_exts:
        all_files = [f for f in all_files if f["ext"] in include_exts]
    sample = _select_stratified_sample(all_files, limit_per_ext=limit_per_ext, max_pdf_mb=max_pdf_mb)

    run_dir = out_dir / "runs" / run_id
    diffs_dir = run_dir / "diffs"
    scratch_root = out_dir / "scratch" / run_id
    run_dir.mkdir(parents=True, exist_ok=True)
    if scratch_root.exists():
        shutil.rmtree(scratch_root, ignore_errors=True)
    scratch_root.mkdir(parents=True, exist_ok=True)
    results_path = run_dir / "results.jsonl"
    scorecard_path = run_dir / "scorecard.json"

    print(f"[run:{run_id}] Selected {len(sample)} real files across {len({f['ext'] for f in sample})} formats", flush=True)
    print(f"[run:{run_id}] Backends detected: {engine.BACKENDS.summary()}", flush=True)

    t_start = time.perf_counter()
    diff_saved = 0
    total_attempts = 0
    pair_stats: dict[str, dict[str, Any]] = defaultdict(lambda: {
        "attempts": 0, "ok_exec": 0, "approved": 0, "rejected": 0, "crashed": 0,
        "scores": [], "elapsed_ms": [], "defect_counts": Counter(),
    })
    worst_cases: list[dict[str, Any]] = []
    done_keys: set[tuple[str, str, str]] = set()

    if resume and results_path.exists():
        valid_lines: list[str] = []
        for raw_line in results_path.read_text(encoding="utf-8", errors="replace").splitlines():
            raw_line = raw_line.strip()
            if not raw_line:
                continue
            try:
                row = json.loads(raw_line)
            except Exception:
                continue
            key = (str(row.get("file", "")), str(row.get("dst_ext", "")), str(row.get("backend", "")))
            if key in done_keys:
                continue
            done_keys.add(key)
            valid_lines.append(raw_line)
            total_attempts += 1
            pair_arm = f"{row['src_ext']}>{row['dst_ext']}|{row['backend']}"
            b = pair_stats[pair_arm]
            b["attempts"] += 1
            b["elapsed_ms"].append(float(row.get("elapsed_ms", 0.0)))
            b["scores"].append(float(row.get("score", 0.0)))
            if row.get("exec_ok"):
                b["ok_exec"] += 1
                if row.get("approved"):
                    b["approved"] += 1
                else:
                    b["rejected"] += 1
                    for d in row.get("defects") or []:
                        b["defect_counts"][f"{d.get('code', 'DEFECT')}[{d.get('severity', 'major')}]"] += 1
            else:
                b["crashed"] += 1
                b["defect_counts"]["EXCEPTION[critical]"] += 1
            if row.get("diff_sheet"):
                diff_saved += 1
            if not row.get("approved"):
                worst_cases.append(row)
        results_path.write_text("\n".join(valid_lines) + ("\n" if valid_lines else ""), encoding="utf-8")
        print(
            f"[run:{run_id}] Resuming from {len(done_keys)} completed attempts "
            f"(flagged={len(worst_cases)}, diffs={diff_saved})",
            flush=True,
        )

    open_mode = "a" if (resume and results_path.exists()) else "w"
    try:
        with open(results_path, open_mode, encoding="utf-8") as rfh:
            for f_idx, rec in enumerate(sample, start=1):
                src_orig = Path(rec["path"])
                src_ext = rec["ext"]
                targets = EVAL_TARGETS_BY_EXT.get(src_ext, [])
                if not targets or not src_orig.exists():
                    continue
                # Fast-skip files whose target/backend pairs were already completed in a resumed run
                if done_keys:
                    has_pending = False
                    for dst_ext in targets:
                        routes_chk = engine._routes_for(src_ext, dst_ext)
                        if multi_backend_only and len(routes_chk) < 2:
                            continue
                        for r in routes_chk:
                            if (
                                limit_per_ext > 0
                                and src_ext == "pdf"
                                and rec.get("pdf_class") in ("VECTOR_OUTLINED_OCR", "SCANNED_RASTER_OCR")
                                and int(rec.get("pages") or 0) > 25
                                and dst_ext in ("md", "txt")
                            ):
                                continue
                            if (rec["path"], dst_ext, r.name) not in done_keys:
                                has_pending = True
                                break
                        if has_pending:
                            break
                    if not has_pending:
                        continue
                # Copy input once to scratch dir so originals are strictly read-only
                src_copy = scratch_root / f"in_{f_idx}_{rec['sha256'][:8]}.{src_ext}"
                try:
                    shutil.copy2(src_orig, src_copy)
                except OSError:
                    continue

                try:
                    for dst_ext in targets:
                        routes = engine._routes_for(src_ext, dst_ext)
                        if not routes or (multi_backend_only and len(routes) < 2):
                            continue
                        try:
                            x_feat = [round(float(v), 5) for v in learning._features(src_copy, dst_ext, src_size=rec["size"])]
                        except Exception:
                            x_feat = []
                        pages_mode = is_pages_to_images(src_copy, dst_ext)
                        for r in routes:
                            # Skip ultra-slow OCR on >35-page outlined PDFs during fast Loop 0 baseline
                            if (
                                limit_per_ext > 0
                                and src_ext == "pdf"
                                and rec.get("pdf_class") in ("VECTOR_OUTLINED_OCR", "SCANNED_RASTER_OCR")
                                and int(rec.get("pages") or 0) > 25
                                and dst_ext in ("md", "txt")
                            ):
                                continue
                            if (rec["path"], dst_ext, r.name) in done_keys:
                                continue
                            total_attempts += 1
                            pair_arm = f"{src_ext}>{dst_ext}|{r.name}"
                            st_bucket = pair_stats[pair_arm]
                            st_bucket["attempts"] += 1

                            out_target = scratch_root / f"out_{f_idx}_{dst_ext}_{r.name.replace('/', '_')}"
                            if not pages_mode:
                                out_target = out_target.with_suffix("." + dst_ext)

                            ta = time.perf_counter()
                            exec_ok = False
                            err_str = ""
                            rev_dict: Optional[dict[str, Any]] = None
                            ned_val: Optional[float] = None
                            diff_rel = ""

                            try:
                                if pages_mode:
                                    out_target.mkdir(parents=True, exist_ok=True)
                                r.fn(src_copy, out_target)
                                exec_ok = True
                                rev = quality_gate.review_conversion(
                                    src_copy, out_target, src_ext, dst_ext,
                                    backend=r.name, pages_mode=pages_mode,
                                )
                                rev_dict = rev.as_dict()
                                if not pages_mode:
                                    ned_val = _extra_text_ned(src_copy, out_target, src_ext, dst_ext)
                                    if ned_val is not None:
                                        rev_dict["metrics"]["text_ned"] = ned_val

                                st_bucket["ok_exec"] += 1
                                st_bucket["scores"].append(rev.score)
                                if rev.approved:
                                    st_bucket["approved"] += 1
                                else:
                                    st_bucket["rejected"] += 1
                                    for d in rev.defects:
                                        st_bucket["defect_counts"][f"{d.code}[{d.severity}]"] += 1
                                    # Save side-by-side contact sheet for flagged image OR PDF/document visual cases
                                    if diff_saved < max_diffs and out_target.exists():
                                        try:
                                            s_rgb = d_rgb = None
                                            if src_ext in IMAGE_EXTS and dst_ext in IMAGE_EXTS:
                                                with Image.open(src_copy) as sim, Image.open(out_target) as dim:
                                                    s_rgb, _ = quality_gate._pil_white_matte_rgb(quality_gate._pil_orient(sim))
                                                    d_rgb, _ = quality_gate._pil_white_matte_rgb(quality_gate._pil_orient(dim))
                                            elif src_ext == "pdf" and dst_ext == "pdf" and engine.BACKENDS.pymupdf:
                                                _fitz = engine._import_fitz()
                                                with _fitz.open(str(src_copy)) as sd, _fitz.open(str(out_target)) as dd:
                                                    if len(sd) > 0 and len(dd) > 0:
                                                        sp = sd[0].get_pixmap(dpi=100, alpha=False)
                                                        dpix = dd[0].get_pixmap(dpi=100, alpha=False)
                                                        s_rgb = Image.frombytes("RGB", (sp.width, sp.height), sp.samples)
                                                        d_rgb = Image.frombytes("RGB", (dpix.width, dpix.height), dpix.samples)
                                            elif src_ext == "pdf" and pages_mode and out_target.is_dir() and engine.BACKENDS.pymupdf:
                                                imgs = sorted(out_target.iterdir())
                                                if imgs:
                                                    _fitz = engine._import_fitz()
                                                    with _fitz.open(str(src_copy)) as sd, Image.open(imgs[0]) as dim:
                                                        if len(sd) > 0:
                                                            sp = sd[0].get_pixmap(dpi=100, alpha=False)
                                                            s_rgb = Image.frombytes("RGB", (sp.width, sp.height), sp.samples)
                                                            d_rgb, _ = quality_gate._pil_white_matte_rgb(quality_gate._pil_orient(dim))
                                            elif dst_ext == "pdf" and engine.BACKENDS.pymupdf:
                                                # Save page-0 render of flagged PDF output alongside blank white ref for inspection
                                                _fitz = engine._import_fitz()
                                                with _fitz.open(str(out_target)) as dd:
                                                    if len(dd) > 0:
                                                        dpix = dd[0].get_pixmap(dpi=100, alpha=False)
                                                        d_rgb = Image.frombytes("RGB", (dpix.width, dpix.height), dpix.samples)
                                                        s_rgb = d_rgb
                                            if s_rgb is not None and d_rgb is not None:
                                                dp = diffs_dir / f"diff_{diff_saved:03d}_{src_ext}_to_{dst_ext}_{r.name}_{rec['sha256'][:8]}.png"
                                                _save_diff_contact_sheet(
                                                    s_rgb, d_rgb, dp,
                                                    f"{src_orig.name} -> .{dst_ext} [{r.name}] {rev.summary()}",
                                                )
                                                diff_rel = str(dp)
                                                diff_saved += 1
                                        except Exception:
                                            pass
                            except Exception as exc:
                                err_str = f"{type(exc).__name__}: {exc}"
                                st_bucket["crashed"] += 1
                                st_bucket["scores"].append(0.0)
                                st_bucket["defect_counts"]["EXCEPTION[critical]"] += 1
                            finally:
                                # Stream-score-and-delete: remove converted scratch output immediately!
                                if out_target.is_dir():
                                    shutil.rmtree(out_target, ignore_errors=True)
                                elif out_target.exists():
                                    with contextlib.suppress(OSError):
                                        out_target.unlink(missing_ok=True)

                            elapsed_ms = round((time.perf_counter() - ta) * 1000.0, 1)
                            st_bucket["elapsed_ms"].append(elapsed_ms)

                            row = {
                                "file": rec["path"],
                                "sha256": rec["sha256"][:12],
                                "cluster_id": rec.get("cluster_id", ""),
                                "split": rec["split"],
                                "src_ext": src_ext,
                                "dst_ext": dst_ext,
                                "backend": r.name,
                                "pdf_class": rec.get("pdf_class", ""),
                                "pages": int(rec.get("pages") or 0),
                                "has_arabic": rec.get("has_arabic", False),
                                "has_alpha": rec.get("has_alpha", False),
                                "size": rec["size"],
                                "x_features": x_feat,
                                "exec_ok": exec_ok,
                                "approved": bool(rev_dict["approved"]) if rev_dict else False,
                                "score": float(rev_dict["score"]) if rev_dict else 0.0,
                                "elapsed_ms": elapsed_ms,
                                "error": err_str[:300],
                                "defects": rev_dict["defects"] if rev_dict else [],
                                "metrics": rev_dict["metrics"] if rev_dict else {},
                                "diff_sheet": diff_rel,
                            }
                            rfh.write(json.dumps(row, ensure_ascii=False) + "\n")
                            if total_attempts % 10 == 0:
                                rfh.flush()
                            if not row["approved"]:
                                worst_cases.append(row)
                finally:
                    with contextlib.suppress(OSError):
                        src_copy.unlink(missing_ok=True)

                if f_idx % 20 == 0 or f_idx == len(sample):
                    print(
                        f"[run:{run_id}] progress {f_idx}/{len(sample)} files | "
                        f"attempts={total_attempts} | flagged={len(worst_cases)} | "
                        f"elapsed={time.perf_counter() - t_start:.1f}s",
                        flush=True,
                    )
                    gc.collect()
    finally:
        with contextlib.suppress(Exception):
            engine._OFFICE_POOL.shutdown()
        shutil.rmtree(scratch_root, ignore_errors=True)
        zombies = {
            e: sorted(engine._snapshot_process_pids(e))
            for e in ("winword.exe", "excel.exe", "powerpnt.exe", "pdfreflow.exe")
        }
        print(f"[run:{run_id}] Post-shutdown Office PIDs: {zombies}", flush=True)

    # Compile scorecard summary
    scorecard_arms: dict[str, Any] = {}
    global_defects: Counter[str] = Counter()
    for arm, b in sorted(pair_stats.items()):
        scores = b["scores"]
        ms_list = b["elapsed_ms"]
        for dk, dv in b["defect_counts"].items():
            global_defects[dk] += dv
        scorecard_arms[arm] = {
            "attempts": b["attempts"],
            "exec_ok": b["ok_exec"],
            "approved": b["approved"],
            "rejected": b["rejected"],
            "crashed": b["crashed"],
            "approval_rate": round(b["approved"] / float(max(1, b["attempts"])), 4),
            "mean_score": round(float(np.mean(scores)) if scores else 0.0, 4),
            "p05_score": round(float(np.percentile(scores, 5)) if scores else 0.0, 4),
            "median_ms": round(float(np.median(ms_list)) if ms_list else 0.0, 1),
            "p95_ms": round(float(np.percentile(ms_list, 95)) if ms_list else 0.0, 1),
            "top_defects": dict(b["defect_counts"].most_common(6)),
        }

    worst_cases.sort(key=lambda x: (x["score"], -len(x["defects"])))
    scorecard = {
        "run_id": run_id,
        "elapsed_s": round(time.perf_counter() - t_start, 1),
        "files_tested": len(sample),
        "total_attempts": total_attempts,
        "total_approved": sum(b["approved"] for b in pair_stats.values()),
        "total_rejected": sum(b["rejected"] for b in pair_stats.values()),
        "total_crashed": sum(b["crashed"] for b in pair_stats.values()),
        "overall_approval_rate": round(
            sum(b["approved"] for b in pair_stats.values()) / float(max(1, total_attempts)), 4
        ),
        "global_defect_counts": dict(global_defects.most_common(25)),
        "by_pair_backend": scorecard_arms,
        "worst_50_cases": worst_cases[:50],
    }
    scorecard_path.write_text(json.dumps(scorecard, indent=2, ensure_ascii=False), encoding="utf-8")
    print(f"[run:{run_id}] COMPLETE -> {scorecard_path}")
    print(
        f"  attempts={total_attempts} | approved={scorecard['total_approved']} "
        f"({scorecard['overall_approval_rate']:.1%}) | rejected={scorecard['total_rejected']} | "
        f"crashed={scorecard['total_crashed']}"
    )
    print("  top defects:", dict(global_defects.most_common(10)))
    return scorecard_path


def main() -> int:
    ap = argparse.ArgumentParser(description="ClickShift local closed-loop evaluation harness")
    ap.add_argument("--out", default=r"D:\ClickShiftEval", help="Isolated evaluation workspace directory")
    ap.add_argument("--scan", action="store_true", help="Scan D:, Downloads, and Pictures into corpus_manifest.json")
    ap.add_argument("--run", action="store_true", help="Run all-backends benchmark & strict quality review")
    ap.add_argument("--run-id", default="", help="Run ID folder name (default: loop0_<timestamp>)")
    ap.add_argument("--limit-per-ext", type=int, default=12, help="Stratified cap per format (0 = all files)")
    ap.add_argument("--max-pdf-mb", type=float, default=25.0, help="Skip PDFs larger than this during fast loops")
    ap.add_argument("--max-diffs", type=int, default=120, help="Max visual diff contact sheets saved per run")
    ap.add_argument("--exts", default="", help="Optional comma-separated filter of source extensions")
    ap.add_argument("--resume", action="store_true", help="Resume an interrupted run from existing results.jsonl")
    ap.add_argument("--multi-backend-only", action="store_true", help="Evaluate only targets with >=2 candidate backends")
    args = ap.parse_args()

    out_dir = Path(args.out)
    manifest_path = out_dir / "corpus_manifest.json"
    if args.scan or not manifest_path.exists():
        cmd_scan(out_dir, _resolve_default_roots())
    if args.run:
        run_id = args.run_id or f"loop0_{time.strftime('%Y%m%d_%H%M%S')}"
        inc = {x.strip().lower().lstrip(".") for x in args.exts.split(",") if x.strip()} if args.exts else None
        cmd_run(
            out_dir=out_dir,
            manifest_path=manifest_path,
            run_id=run_id,
            limit_per_ext=args.limit_per_ext,
            max_pdf_mb=args.max_pdf_mb,
            max_diffs=args.max_diffs,
            include_exts=inc,
            resume=args.resume,
            multi_backend_only=args.multi_backend_only,
        )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
