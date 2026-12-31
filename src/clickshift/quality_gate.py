"""ClickShift strict built-in output review & self-healing quality gate.

Every conversion writes to a hidden staging file first and MUST pass
``OutputQualityGate.review_conversion(...)`` before being published to the user.

If any critical defect (or compounding major defects) is detected, the gate:
  1. Rejects the staged output with machine-readable ``Defect`` records
     (code, severity, detail, exact measured metrics, and ``repair_hint``).
  2. Guides ``ConversionEngine`` to perform targeted self-healing reconversion
     (either switching to a better-suited backend or applying a defect-targeted
     repair recipe such as white-matte alpha compositing, forced EXIF transpose,
     high-DPI OCR re-extraction, or Markdown structure repair) and re-reviews
     the repaired output.
  3. Supplies an honest ``quality_score`` in ``[0.0, 1.0]`` plus defect codes to
     the ML selector so ClickShift permanently learns from mistakes and avoids
     repeating them on future files.

Zero extra third-party dependencies beyond ClickShift's bundled runtime
(stdlib + NumPy + Pillow + PyMuPDF + python-docx + python-pptx).
"""
# pyright: reportMissingImports=false, reportMissingModuleSource=false
from __future__ import annotations

import contextlib
import importlib
import io
import math
import os
import posixpath
import re
import time
import unicodedata
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Optional, Sequence
from xml.etree import ElementTree as ET

from .formats import IMAGE_EXTS, PAGE_IMAGE_EXTS, TEXT_EXTS

# --------------------------------------------------------------------------- #
#  Structured defect & review report types
# --------------------------------------------------------------------------- #

FATAL_DEFECT_CODES: frozenset[str] = frozenset({
    "EMPTY_OUTPUT",
    "CORRUPT_CONTAINER",
    "CORRUPT_IMAGE",
    "WRONG_OUTPUT_FORMAT",
    "ZERO_DIMENSIONS",
    "NULL_BYTE_CORRUPTION",
    "EMPTY_TEXT",
    "ALL_BLACK_IMAGE",
    "ALL_WHITE_IMAGE",
    "ALL_BLACK_PAGE",
    "BLANK_PAGE",
})

_ALPHA_CAPABLE_IMAGE_EXTS: frozenset[str] = frozenset({"png", "webp", "tiff", "tif", "ico", "gif", "avif", "heic", "heif", "jxl"})
_OPAQUE_IMAGE_EXTS: frozenset[str] = frozenset({"jpg", "jpeg", "bmp", "ppm"})
_LOSSLESS_IMAGE_EXTS: frozenset[str] = frozenset({"png", "bmp", "tif", "tiff", "ppm"})
_QUANTIZED_OR_TINY_IMAGE_EXTS: frozenset[str] = frozenset({"gif", "ico"})

_PIL_FORMAT_ALIASES: dict[str, set[str]] = {
    "jpg": {"JPEG", "MPO"},
    "jpeg": {"JPEG", "MPO"},
    "png": {"PNG"},
    "webp": {"WEBP"},
    "bmp": {"BMP"},
    "tif": {"TIFF"},
    "tiff": {"TIFF"},
    "gif": {"GIF"},
    "ico": {"ICO"},
    "avif": {"AVIF"},
    "heic": {"HEIF", "HEIC"},
    "heif": {"HEIF", "HEIC"},
    "jxl": {"JXL"},
    "jp2": {"JPEG2000"},
    "ppm": {"PPM"},
    "pgm": {"PPM"},
    "pbm": {"PPM"},
}

_ARABIC_BASE_RE = re.compile(r"[\u0600-\u06FF]")
_ARABIC_PRES_B_RE = re.compile(r"[\uFE70-\uFEFF\uFB50-\uFDFF]")
_WORD_TOK_RE = re.compile(r"[A-Za-z0-9\u0600-\u06FF\u0400-\u04FF\u4E00-\u9FFF]{2,}")
_YEAR4_RE = re.compile(r"\b(19\d{2}|20\d{2})\b")
_MOJIBAKE_RE = re.compile(r"(?:Ã[©¨ª«¬­®¯°±²³´µ¶·¸¹º»¼½¾¿]|â€[™œ\x9d“”‘’–—]|Ø[§¨©ª«¬­®¯°±²³´µ¶·¸¹º»¼½¾¿]|Ù[€‚ƒ„…†‡ˆ‰Š‹ŒŽ])")
_ARABIC_NORMAL_COMMON = ("في", "من", "على", "إلى", "هذا", "هذه", "التي", "الذي", "مع", "عن")
_ARABIC_REVERSED_COMMON = ("يف", "نم", "ىلع", "ىلإ", "اذه", "هذه"[::-1], "يتلا", "يذلا", "عم", "نع")
_HTML_TAG_STRIP_RE = re.compile(r"(?is)<(?:script|style)\b[^>]*>.*?</(?:script|style)>|<[^>]+>")
_MD_LOWER_HEADING_RE = re.compile(r"^#{1,6}\s+[a-z]")
_MD_HEADING_RE = re.compile(r"^#{1,6}\s+\S")


@dataclass
class Defect:
    code: str
    severity: str          # "critical" | "major" | "minor"
    detail: str
    repair_hint: str = "switch_backend"
    metrics: dict[str, Any] = field(default_factory=dict)

    def as_dict(self) -> dict[str, Any]:
        return {
            "code": self.code,
            "severity": self.severity,
            "detail": self.detail,
            "repair_hint": self.repair_hint,
            "metrics": dict(self.metrics),
        }


@dataclass
class ReviewReport:
    approved: bool
    score: float
    defects: list[Defect] = field(default_factory=list)
    metrics: dict[str, Any] = field(default_factory=dict)
    elapsed_ms: float = 0.0
    backend: str = ""

    @property
    def critical_defects(self) -> list[Defect]:
        return [d for d in self.defects if d.severity == "critical"]

    @property
    def major_defects(self) -> list[Defect]:
        return [d for d in self.defects if d.severity == "major"]

    @property
    def has_fatal_defect(self) -> bool:
        return any(d.code in FATAL_DEFECT_CODES for d in self.defects)

    @property
    def defect_codes(self) -> list[str]:
        return [d.code for d in self.defects]

    @property
    def repair_hints(self) -> list[str]:
        seen: set[str] = set()
        out: list[str] = []
        for sev in ("critical", "major", "minor"):
            for d in self.defects:
                if d.severity == sev and d.repair_hint and d.repair_hint not in seen:
                    seen.add(d.repair_hint)
                    out.append(d.repair_hint)
        return out

    def summary(self) -> str:
        status = "APPROVED" if self.approved else "REJECTED"
        if not self.defects:
            return f"{status} (score={self.score:.3f}, 0 defects, {self.elapsed_ms:.0f}ms)"
        codes = ", ".join(f"{d.code}[{d.severity}]" for d in self.defects[:6])
        return f"{status} (score={self.score:.3f}, defects: {codes}, {self.elapsed_ms:.0f}ms)"

    def as_dict(self) -> dict[str, Any]:
        return {
            "approved": self.approved,
            "score": round(float(self.score), 4),
            "backend": self.backend,
            "elapsed_ms": round(float(self.elapsed_ms), 1),
            "defects": [d.as_dict() for d in self.defects],
            "metrics": dict(self.metrics),
        }


# --------------------------------------------------------------------------- #
#  Optional runtime helpers (lazy, zero-overhead)
# --------------------------------------------------------------------------- #

def _opt_import(name: str) -> Any:
    try:
        return importlib.import_module(name)
    except Exception:
        return None


def _import_fitz() -> Any:
    m = _opt_import("pymupdf")
    return m if m is not None else _opt_import("fitz")


def _safe_xml_fromstring(data: bytes) -> ET.Element:
    head_up = data[:16384].upper()
    if b"<!ENTITY" in head_up or b"<!DOCTYPE" in head_up:
        raise ValueError("Refusing XML with DTD/ENTITY declarations")
    return ET.fromstring(data)


# --------------------------------------------------------------------------- #
#  Pure-NumPy multi-scale SSIM & PSNR (explicit data_range=255.0)
# --------------------------------------------------------------------------- #

def _ssim_single_scale(a: Any, b: Any, np: Any) -> float:
    """Block-pooled SSIM on 2D float32 arrays in [0, 255] with explicit data_range=255.0."""
    c1 = (0.01 * 255.0) ** 2
    c2 = (0.03 * 255.0) ** 2
    h, w = a.shape
    blk = 8 if min(h, w) >= 32 else max(2, min(h, w) // 4)
    bh = (h // blk) * blk
    bw = (w // blk) * blk
    if bh < blk or bw < blk:
        mu_a = float(a.mean())
        mu_b = float(b.mean())
        va = float(a.var())
        vb = float(b.var())
        cov = float(((a - mu_a) * (b - mu_b)).mean())
        num = (2.0 * mu_a * mu_b + c1) * (2.0 * cov + c2)
        den = (mu_a * mu_a + mu_b * mu_b + c1) * (va + vb + c2)
        return max(0.0, min(1.0, float(num / max(den, 1e-9))))
    a_blk = a[:bh, :bw].reshape(bh // blk, blk, bw // blk, blk)
    b_blk = b[:bh, :bw].reshape(bh // blk, blk, bw // blk, blk)
    mu_a = a_blk.mean(axis=(1, 3))
    mu_b = b_blk.mean(axis=(1, 3))
    va = ((a_blk - mu_a[:, None, :, None]) ** 2).mean(axis=(1, 3))
    vb = ((b_blk - mu_b[:, None, :, None]) ** 2).mean(axis=(1, 3))
    cov = ((a_blk - mu_a[:, None, :, None]) * (b_blk - mu_b[:, None, :, None])).mean(axis=(1, 3))
    num = (2.0 * mu_a * mu_b + c1) * (2.0 * cov + c2)
    den = (mu_a * mu_a + mu_b * mu_b + c1) * (va + vb + c2)
    val = float(np.mean(num / np.maximum(den, 1e-9)))
    return max(0.0, min(1.0, val))


def compute_ms_ssim_and_psnr(img_a: Any, img_b: Any, max_side: int = 256) -> tuple[float, float]:
    """Compute shift-tolerant 3-scale MS-SSIM in [0, 1] and PSNR (dB) on RGB/L PIL images."""
    np = _opt_import("numpy")
    PIL_Image = _opt_import("PIL.Image")
    if np is None or PIL_Image is None:
        return 1.0, 99.0
    a_rgb = img_a.convert("RGB")
    b_rgb = img_b.convert("RGB")
    tw = max(16, min(max_side, a_rgb.width))
    th = max(16, min(max_side, int(round(a_rgb.height * (tw / max(1, a_rgb.width))))))
    if th > max_side:
        scale = max_side / float(th)
        th = max_side
        tw = max(16, int(round(tw * scale)))
    a_rs = a_rgb.resize((tw, th), PIL_Image.BILINEAR)
    b_rs = b_rgb.resize((tw, th), PIL_Image.BILINEAR)
    arr_a = np.asarray(a_rs, dtype=np.float32)
    arr_b = np.asarray(b_rs, dtype=np.float32)

    mse = float(np.mean((arr_a - arr_b) ** 2))
    psnr = 99.0 if mse < 1e-6 else float(10.0 * math.log10((255.0 * 255.0) / mse))

    # Luminance channel for 3-scale MS-SSIM
    la = 0.299 * arr_a[:, :, 0] + 0.587 * arr_a[:, :, 1] + 0.114 * arr_a[:, :, 2]
    lb = 0.299 * arr_b[:, :, 0] + 0.587 * arr_b[:, :, 1] + 0.114 * arr_b[:, :, 2]
    weights = (0.45, 0.35, 0.20)
    scales: list[float] = []
    cur_a, cur_b = la, lb
    for _ in range(3):
        scales.append(_ssim_single_scale(cur_a, cur_b, np))
        if min(cur_a.shape) < 24:
            break
        nh, nw = (cur_a.shape[0] // 2) * 2, (cur_a.shape[1] // 2) * 2
        cur_a = cur_a[:nh, :nw].reshape(nh // 2, 2, nw // 2, 2).mean(axis=(1, 3))
        cur_b = cur_b[:nh, :nw].reshape(nh // 2, 2, nw // 2, 2).mean(axis=(1, 3))
    w_used = weights[: len(scales)]
    w_sum = sum(w_used) or 1.0
    ms_ssim = sum(s * w for s, w in zip(scales, w_used)) / w_sum
    return max(0.0, min(1.0, float(ms_ssim))), psnr


def _pil_white_matte_rgb(im: Any) -> tuple[Any, Optional[Any]]:
    """Return ``(rgb_white_matted_image, alpha_mask_L_or_None)`` handling RGBA/LA/PA/P+transparency."""
    PIL_Image = _opt_import("PIL.Image")
    if PIL_Image is None:
        return im, None
    has_alpha = (
        im.mode in ("RGBA", "LA", "PA")
        or (im.mode == "P" and "transparency" in getattr(im, "info", {}))
    )
    if not has_alpha:
        return im.convert("RGB"), None
    rgba = im.convert("RGBA")
    alpha = rgba.getchannel("A")
    white = PIL_Image.new("RGBA", rgba.size, (255, 255, 255, 255))
    composited = PIL_Image.alpha_composite(white, rgba).convert("RGB")
    return composited, alpha


def _pil_orient(im: Any) -> Any:
    ImageOps = _opt_import("PIL.ImageOps")
    if ImageOps is None:
        return im
    try:
        out = ImageOps.exif_transpose(im)
        return out if out is not None else im
    except Exception:
        return im


def _sample_indices(total: int, max_samples: int = 3) -> list[int]:
    if total <= 0:
        return []
    if total <= max_samples:
        return list(range(total))
    if max_samples == 3:
        return [0, total // 2, total - 1]
    step = (total - 1) / float(max(1, max_samples - 1))
    return sorted({min(total - 1, int(round(i * step))) for i in range(max_samples)})


# --------------------------------------------------------------------------- #
#  Text, encoding, Arabic/RTL, and Markdown structure audits
# --------------------------------------------------------------------------- #

def _extract_quick_text(path: Path, ext: str, max_pages: int = 250, max_chars: int = 250_000) -> tuple[str, dict[str, Any]]:
    """Fast bounded text + structural stats extractor for quality comparison."""
    ext = ext.lower().lstrip(".")
    info: dict[str, Any] = {"pages": 0, "images": 0, "empty_slides": 0, "has_visual_content": False}
    try:
        if ext == "pdf":
            fitz = _import_fitz()
            if fitz is None:
                return "", info
            doc = fitz.open(str(path))
            try:
                info["pages"] = len(doc)
                parts: list[str] = []
                total_len = 0
                img_xrefs: set[int] = set()
                for idx in range(min(len(doc), max_pages)):
                    pg = doc[idx]
                    txt = pg.get_text("text") or ""
                    if txt:
                        parts.append(txt)
                        total_len += len(txt)
                    imgs = pg.get_images()
                    for im_t in imgs:
                        img_xrefs.add(int(im_t[0]))
                    if not info["has_visual_content"]:
                        if imgs:
                            info["has_visual_content"] = True
                        else:
                            try:
                                if len(pg.get_drawings()) > 0:
                                    info["has_visual_content"] = True
                            except Exception:
                                pass
                    if total_len >= max_chars:
                        break
                info["images"] = len(img_xrefs)
                return "\n".join(parts)[:max_chars], info
            finally:
                doc.close()

        if ext == "docx":
            with zipfile.ZipFile(path, "r") as zf:
                names = set(zf.namelist())
                media_imgs = [n for n in names if n.startswith("word/media/") and not n.endswith("/")]
                info["images"] = len(media_imgs)
                if "word/document.xml" not in names:
                    return "", info
                xml_bytes = zf.read("word/document.xml")
                root = _safe_xml_fromstring(xml_bytes)
                parts = []
                total_len = 0
                page_breaks = 0
                sect_breaks = 0
                for elem in root.iter():
                    tag = elem.tag.rsplit("}", 1)[-1]
                    if tag == "t" and elem.text:
                        parts.append(elem.text)
                        total_len += len(elem.text)
                        if total_len >= max_chars:
                            break
                    elif tag == "p":
                        parts.append("\n")
                    elif tag == "br" and any(v == "page" for k, v in elem.attrib.items() if k.endswith("type")):
                        page_breaks += 1
                    elif tag == "lastRenderedPageBreak":
                        page_breaks += 1
                    elif tag == "sectPr":
                        sect_breaks += 1
                # Non-Word generators (pdf2docx / python-docx) omit lastRenderedPageBreak; only treat page count as exact when breaks exist
                info["pages_exact"] = (page_breaks > 0) or (sect_breaks > 1)
                info["pages"] = max(1, max(page_breaks, max(0, sect_breaks - 1)) + 1) if (parts or media_imgs) else 0
                return "".join(parts)[:max_chars], info

        if ext == "pptx":
            with zipfile.ZipFile(path, "r") as zf:
                names = set(zf.namelist())
                slide_names = sorted(
                    (n for n in names if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)),
                    key=lambda s: int(re.search(r"(\d+)", s).group(1)),  # type: ignore[union-attr]
                )
                info["pages"] = len(slide_names)
                media_imgs = [n for n in names if n.startswith("ppt/media/") and not n.endswith("/")]
                info["images"] = len(media_imgs)
                parts = []
                total_len = 0
                empty_slides = 0
                hidden_slides = 0
                for sname in slide_names[:max_pages]:
                    s_bytes = zf.read(sname)
                    root = _safe_xml_fromstring(s_bytes)
                    if (root.get("show") or "").strip().lower() in ("0", "false"):
                        hidden_slides += 1
                    s_txt: list[str] = []
                    has_visual = False
                    for elem in root.iter():
                        tag = elem.tag.rsplit("}", 1)[-1]
                        if tag == "t" and elem.text:
                            s_txt.append(elem.text)
                        elif tag in ("blip", "pic", "tbl", "graphicFrame", "chart"):
                            has_visual = True
                    joined = " ".join(s_txt).strip()
                    if not joined and not has_visual:
                        empty_slides += 1
                    if joined:
                        parts.append(joined)
                        total_len += len(joined)
                    if total_len >= max_chars:
                        break
                info["empty_slides"] = empty_slides
                info["visible_pages"] = max(0, len(slide_names) - hidden_slides)
                return "\n".join(parts)[:max_chars], info

        if ext in ("html", "htm"):
            import html as _html_unesc
            raw = path.read_bytes()[: max_chars * 4]
            txt = raw.decode("utf-8", errors="replace")
            info["has_svg_or_img"] = ("<svg" in txt.lower()) or ("<img" in txt.lower())
            stripped = _html_unesc.unescape(_HTML_TAG_STRIP_RE.sub(" ", txt))
            return stripped[:max_chars], info

        if ext in TEXT_EXTS or ext in ("rtf", "md", "markdown"):
            raw = path.read_bytes()[: max_chars * 2]
            if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
                txt = raw.decode("utf-16", errors="replace")
            else:
                txt = raw.decode("utf-8", errors="replace")
            return txt[:max_chars], info
    except Exception:
        pass
    return "", info


def _audit_ooxml_package(dst: Path, ext: str, defects: list[Defect]) -> None:
    """Strictly verify OOXML ZIP structure, XML parseability, and media rId integrity."""
    PIL_Image = _opt_import("PIL.Image")
    try:
        with zipfile.ZipFile(dst, "r") as zf:
            bad_member = zf.testzip()
            if bad_member is not None:
                defects.append(Defect(
                    "CORRUPT_CONTAINER", "critical",
                    f"OOXML ZIP CRC failure in member {bad_member!r}",
                    repair_hint="switch_backend",
                    metrics={"bad_member": bad_member},
                ))
                return
            names = set(zf.namelist())
            if ext == "docx":
                required = ("word/document.xml", "[Content_Types].xml")
                xml_parts = ["word/document.xml"]
            elif ext == "pptx":
                required = ("ppt/presentation.xml", "[Content_Types].xml")
                xml_parts = sorted(n for n in names if re.fullmatch(r"ppt/slides/slide\d+\.xml", n))
                if not xml_parts:
                    defects.append(Defect(
                        "CORRUPT_CONTAINER", "critical",
                        "PPTX archive contains 0 slides",
                        repair_hint="switch_backend",
                    ))
                    return
                xml_parts = ["ppt/presentation.xml"] + xml_parts[:80]
            elif ext == "xlsx":
                required = ("xl/workbook.xml", "[Content_Types].xml")
                xml_parts = ["xl/workbook.xml"] + sorted(
                    n for n in names if re.fullmatch(r"xl/worksheets/sheet\d+\.xml", n)
                )[:20]
            else:
                required = ()
                xml_parts = []

            for req in required:
                if req not in names:
                    defects.append(Defect(
                        "CORRUPT_CONTAINER", "critical",
                        f"Missing required OOXML part {req!r}",
                        repair_hint="switch_backend",
                    ))
                    return

            broken_rids: list[str] = []
            corrupt_media: list[str] = []
            checked_media: set[str] = set()

            for part in xml_parts:
                try:
                    root = _safe_xml_fromstring(zf.read(part))
                except Exception as exc:
                    defects.append(Defect(
                        "CORRUPT_CONTAINER", "critical",
                        f"Invalid XML in {part}: {exc}",
                        repair_hint="switch_backend",
                    ))
                    return

                # Verify media relationship targets for <a:blip r:embed> / <v:imagedata r:id>
                part_dir = posixpath.dirname(part)
                part_base = posixpath.basename(part)
                rels_path = posixpath.join(part_dir, "_rels", part_base + ".rels") if part_dir else f"_rels/{part_base}.rels"
                rid_map: dict[str, tuple[str, bool]] = {}
                if rels_path in names:
                    try:
                        rroot = _safe_xml_fromstring(zf.read(rels_path))
                        for rel in rroot:
                            if rel.tag.rsplit("}", 1)[-1] != "Relationship":
                                continue
                            rid = rel.get("Id") or ""
                            tgt = rel.get("Target") or ""
                            is_ext = (rel.get("TargetMode") or "").lower() == "external"
                            if rid:
                                rid_map[rid] = (tgt, is_ext)
                    except Exception:
                        pass

                for elem in root.iter():
                    tag = elem.tag.rsplit("}", 1)[-1]
                    if tag not in ("blip", "imagedata"):
                        continue
                    rid_val = ""
                    for ak, av in elem.attrib.items():
                        if ak.endswith("}embed") or ak.endswith("}id") or ak in ("embed", "id"):
                            rid_val = av
                            break
                    if not rid_val:
                        continue
                    rel_info = rid_map.get(rid_val)
                    if rel_info is None:
                        broken_rids.append(f"{part}:{rid_val}")
                        continue
                    tgt, is_ext = rel_info
                    if is_ext:
                        continue
                    resolved = posixpath.normpath(posixpath.join(part_dir, tgt)).lstrip("/")
                    if resolved not in names:
                        broken_rids.append(f"{part}:{rid_val}->{resolved}")
                        continue
                    if resolved not in checked_media and len(checked_media) < 24:
                        checked_media.add(resolved)
                        blob = zf.read(resolved)
                        if not blob:
                            corrupt_media.append(resolved)
                        elif PIL_Image is not None and Path(resolved).suffix.lower() in (".png", ".jpg", ".jpeg", ".bmp", ".gif", ".webp", ".tif", ".tiff"):
                            try:
                                with PIL_Image.open(io.BytesIO(blob)) as im:
                                    im.verify()
                            except Exception:
                                corrupt_media.append(resolved)

            if broken_rids:
                defects.append(Defect(
                    "BROKEN_MEDIA_REL", "critical",
                    f"{len(broken_rids)} broken OOXML image relationship(s): {broken_rids[:3]}",
                    repair_hint="switch_backend",
                    metrics={"broken_rids": len(broken_rids)},
                ))
            if corrupt_media:
                defects.append(Defect(
                    "CORRUPT_EMBEDDED_MEDIA", "critical",
                    f"{len(corrupt_media)} unreadable embedded image(s): {corrupt_media[:3]}",
                    repair_hint="switch_backend",
                    metrics={"corrupt_media": len(corrupt_media)},
                ))
    except zipfile.BadZipFile as exc:
        defects.append(Defect(
            "CORRUPT_CONTAINER", "critical",
            f"Invalid ZIP container for .{ext}: {exc}",
            repair_hint="switch_backend",
        ))
    except Exception as exc:
        defects.append(Defect(
            "CORRUPT_CONTAINER", "critical",
            f"Failed to inspect .{ext} container: {exc}",
            repair_hint="switch_backend",
        ))


def _audit_encoding_and_arabic(
    src_txt: str,
    dst_txt: str,
    defects: list[Defect],
    metrics: dict[str, Any],
    dst_ext: str = "",
) -> None:
    if "\x00" in dst_txt:
        defects.append(Defect(
            "NULL_BYTE_CORRUPTION", "critical",
            "Output text contains embedded NUL bytes",
            repair_hint="switch_backend",
        ))

    dst_len = max(1, len(dst_txt))
    src_len = max(1, len(src_txt))
    dst_repl = dst_txt.count("\ufffd")
    src_repl = src_txt.count("\ufffd")
    dst_repl_rate = dst_repl / dst_len
    src_repl_rate = src_repl / src_len
    if dst_repl >= 5 and dst_repl_rate > src_repl_rate + 0.004:
        defects.append(Defect(
            "MOJIBAKE_CORRUPTION", "critical",
            f"Output contains {dst_repl} Unicode replacement characters (rate={dst_repl_rate:.3f})",
            repair_hint="switch_backend",
            metrics={"replacement_chars": dst_repl, "rate": round(dst_repl_rate, 4)},
        ))

    dst_moji = len(_MOJIBAKE_RE.findall(dst_txt))
    src_moji = len(_MOJIBAKE_RE.findall(src_txt))
    if dst_moji >= 4 and dst_moji > src_moji * 2 + 2:
        defects.append(Defect(
            "MOJIBAKE_CORRUPTION", "critical",
            f"Detected {dst_moji} UTF-8/cp1252 mojibake sequences not in source",
            repair_hint="switch_backend",
            metrics={"mojibake_hits": dst_moji},
        ))

    # Strict Arabic / RTL integrity audit
    src_ar = len(_ARABIC_BASE_RE.findall(src_txt)) + len(_ARABIC_PRES_B_RE.findall(src_txt))
    dst_ar_base = len(_ARABIC_BASE_RE.findall(dst_txt))
    dst_ar_pres = len(_ARABIC_PRES_B_RE.findall(dst_txt))
    dst_ar_tot = dst_ar_base + dst_ar_pres
    if src_ar >= 10 or dst_ar_tot >= 10:
        src_pres_rate = len(_ARABIC_PRES_B_RE.findall(src_txt)) / max(1, src_ar)
        dst_pres_rate = dst_ar_pres / max(1, dst_ar_tot)
        metrics["arabic_chars"] = dst_ar_tot
        metrics["arabic_pres_form_rate"] = round(dst_pres_rate, 4)
        # In editable text/Office formats, Arabic Presentation Forms indicate broken extraction;
        # in rendered PDFs, HarfBuzz-shaped TrueType fonts legitimately store shaped glyphs whose NFKC matches source.
        if dst_ext != "pdf" and dst_ar_pres >= 10 and dst_pres_rate > max(0.04, src_pres_rate + 0.03):
            defects.append(Defect(
                "ARABIC_RTL_CORRUPT", "critical",
                f"Arabic Presentation Forms corruption ({dst_ar_pres} glyphs, {dst_pres_rate:.1%})",
                repair_hint="exclude_pdf2docx_prefer_office_or_arabic_extractor",
                metrics={"pres_forms": dst_ar_pres, "pres_rate": round(dst_pres_rate, 4)},
            ))

        # Check reversed common Arabic words (e.g. 'يف' instead of 'في')
        dst_ar_check = unicodedata.normalize("NFKC", dst_txt) if dst_ext == "pdf" else dst_txt
        dst_tokens = re.findall(r"[\u0600-\u06FF]{2,}", dst_ar_check)
        src_tokens = re.findall(r"[\u0600-\u06FF]{2,}", unicodedata.normalize("NFKC", src_txt))
        if len(dst_tokens) >= 12:
            norm_hits = sum(1 for t in dst_tokens if t in _ARABIC_NORMAL_COMMON)
            rev_hits = sum(1 for t in dst_tokens if t in _ARABIC_REVERSED_COMMON)
            src_rev_hits = sum(1 for t in src_tokens if t in _ARABIC_REVERSED_COMMON)
            if rev_hits >= 4 and rev_hits > norm_hits and rev_hits > src_rev_hits * 2 + 2:
                defects.append(Defect(
                    "ARABIC_RTL_CORRUPT", "critical",
                    f"Arabic words appear visually reversed (reversed_hits={rev_hits} vs normal={norm_hits})",
                    repair_hint="exclude_pdf2docx_prefer_office_or_arabic_extractor",
                    metrics={"reversed_arabic_words": rev_hits, "normal_arabic_words": norm_hits},
                ))

        # Check reversed 4-digit years (e.g., 2024 -> 4202)
        if src_txt:
            src_years = set(_YEAR4_RE.findall(src_txt))
            if src_years:
                rev_years = [y for y in src_years if y[::-1] in dst_txt and y not in dst_txt]
                if len(rev_years) >= 2:
                    defects.append(Defect(
                        "ARABIC_RTL_CORRUPT", "critical",
                        f"4-digit years reversed in RTL output: {rev_years[:4]}",
                        repair_hint="exclude_pdf2docx_prefer_office_or_arabic_extractor",
                        metrics={"reversed_years": rev_years[:6]},
                    ))


def _audit_markdown_structure(md_text: str, defects: list[Defect], metrics: dict[str, Any]) -> None:
    lines = md_text.splitlines()
    non_empty = [ln.strip() for ln in lines if ln.strip()]
    if not non_empty:
        return
    fence_count = sum(1 for ln in non_empty if ln.startswith("```"))
    if fence_count % 2 != 0:
        defects.append(Defect(
            "UNCLOSED_CODE_FENCE", "major",
            f"Markdown contains an odd number of code fences ({fence_count})",
            repair_hint="repair_markdown",
            metrics={"fence_count": fence_count},
        ))

    # Check table pipe consistency
    in_code = False
    table_widths: list[int] = []
    bad_tables = 0
    for ln in lines:
        s = ln.strip()
        if s.startswith("```"):
            in_code = not in_code
            continue
        if in_code:
            continue
        if s.startswith("|") and s.endswith("|") and s.count("|") >= 2:
            cols = len([c for c in s.split("|")[1:-1]])
            table_widths.append(cols)
        else:
            if len(table_widths) >= 2 and len(set(table_widths)) > 1:
                bad_tables += 1
            table_widths = []
    if len(table_widths) >= 2 and len(set(table_widths)) > 1:
        bad_tables += 1
    if bad_tables > 0:
        defects.append(Defect(
            "BROKEN_MD_TABLE", "major",
            f"{bad_tables} Markdown table(s) have inconsistent column counts",
            repair_hint="repair_markdown",
            metrics={"bad_tables": bad_tables},
        ))

    # Detect runaway false headings (e.g. OCR descender fragments promoted to ####)
    heading_lines = [ln for ln in non_empty if _MD_HEADING_RE.match(ln)]
    lower_headings = [ln for ln in heading_lines if _MD_LOWER_HEADING_RE.match(ln)]
    metrics["md_lines"] = len(non_empty)
    metrics["md_headings"] = len(heading_lines)
    if len(lower_headings) >= 3 or (len(non_empty) >= 20 and len(heading_lines) / len(non_empty) > 0.45):
        defects.append(Defect(
            "FALSE_HEADINGS", "major",
            f"Runaway Markdown headings detected ({len(heading_lines)}/{len(non_empty)} lines, {len(lower_headings)} lowercase-start)",
            repair_hint="repair_markdown",
            metrics={"headings": len(heading_lines), "lower_headings": len(lower_headings)},
        ))


# --------------------------------------------------------------------------- #
#  Strict Image-to-Image Review
# --------------------------------------------------------------------------- #

def _review_image_to_image(src: Path, dst: Path, src_ext: str, dst_ext: str, backend: str) -> ReviewReport:
    t0 = time.perf_counter()
    defects: list[Defect] = []
    metrics: dict[str, Any] = {}
    PIL_Image = _opt_import("PIL.Image")
    np = _opt_import("numpy")

    if not dst.exists() or dst.stat().st_size == 0:
        defects.append(Defect("EMPTY_OUTPUT", "critical", "Output image file is missing or 0 bytes", repair_hint="switch_backend"))
        return ReviewReport(False, 0.0, defects, metrics, (time.perf_counter() - t0) * 1000.0, backend)

    if PIL_Image is None:
        return ReviewReport(True, 0.90, defects, metrics, (time.perf_counter() - t0) * 1000.0, backend)

    try:
        prev_max = getattr(PIL_Image, "MAX_IMAGE_PIXELS", None)
        if prev_max is not None and prev_max < 400_000_000:
            PIL_Image.MAX_IMAGE_PIXELS = 400_000_000
    except Exception:
        pass

    try:
        dst_im_raw = PIL_Image.open(dst)
        dst_im_raw.load()
    except Exception as exc:
        defects.append(Defect("CORRUPT_IMAGE", "critical", f"Output image failed to decode: {exc}", repair_hint="pillow_high_quality"))
        return ReviewReport(False, 0.0, defects, metrics, (time.perf_counter() - t0) * 1000.0, backend)

    try:
        dst_fmt = (dst_im_raw.format or "").upper()
        expected_fmts = _PIL_FORMAT_ALIASES.get(dst_ext)
        if expected_fmts and dst_fmt and dst_fmt not in expected_fmts:
            defects.append(Defect(
                "WRONG_OUTPUT_FORMAT", "critical",
                f"Expected {expected_fmts} for .{dst_ext}, got {dst_fmt!r}",
                repair_hint="pillow_high_quality",
                metrics={"expected": sorted(expected_fmts), "actual": dst_fmt},
            ))
        if dst_im_raw.width <= 0 or dst_im_raw.height <= 0:
            defects.append(Defect("ZERO_DIMENSIONS", "critical", "Output image has zero width/height", repair_hint="pillow_high_quality"))
            return ReviewReport(False, 0.0, defects, metrics, (time.perf_counter() - t0) * 1000.0, backend)

        dst_oriented = _pil_orient(dst_im_raw)
        dst_rgb, dst_alpha = _pil_white_matte_rgb(dst_oriented)
        metrics["dst_size"] = [dst_oriented.width, dst_oriented.height]
        metrics["dst_format"] = dst_fmt

        try:
            src_im_raw = PIL_Image.open(src)
            src_im_raw.load()
        except Exception:
            # Source couldn't be re-opened by Pillow (e.g. WMF/EMF); basic decode pass succeeded
            ok = len([d for d in defects if d.severity == "critical"]) == 0
            return ReviewReport(ok, 0.90 if ok else 0.0, defects, metrics, (time.perf_counter() - t0) * 1000.0, backend)

        try:
            src_oriented = _pil_orient(src_im_raw)
            src_rgb, src_alpha = _pil_white_matte_rgb(src_oriented)
            metrics["src_size"] = [src_oriented.width, src_oriented.height]

            # 1. Resolution & aspect ratio parity
            exp_w, exp_h = src_oriented.width, src_oriented.height
            if dst_ext == "ico" and max(exp_w, exp_h) > 256:
                sc = 256.0 / float(max(exp_w, exp_h))
                exp_w, exp_h = max(1, int(round(exp_w * sc))), max(1, int(round(exp_h * sc)))
            elif dst_ext == "webp" and max(exp_w, exp_h) > 16383:
                sc = 16383.0 / float(max(exp_w, exp_h))
                exp_w, exp_h = max(1, int(round(exp_w * sc))), max(1, int(round(exp_h * sc)))

            src_ar = src_oriented.width / float(max(1, src_oriented.height))
            dst_ar = dst_oriented.width / float(max(1, dst_oriented.height))
            ar_err = abs(dst_ar - src_ar) / max(src_ar, 1e-6)
            metrics["aspect_err"] = round(ar_err, 4)

            if (src_ar > 1.15 and dst_ar < 0.87) or (src_ar < 0.87 and dst_ar > 1.15):
                defects.append(Defect(
                    "ORIENTATION_MISMATCH", "critical",
                    f"Image orientation flipped ({src_oriented.width}x{src_oriented.height} -> {dst_oriented.width}x{dst_oriented.height})",
                    repair_hint="force_exif_transpose",
                    metrics={"src_ar": round(src_ar, 3), "dst_ar": round(dst_ar, 3)},
                ))
            elif ar_err > 0.03 and not (dst_ext == "ico" and min(dst_oriented.width, dst_oriented.height) <= 32):
                defects.append(Defect(
                    "ASPECT_DISTORTION", "critical",
                    f"Aspect ratio distorted by {ar_err:.1%} ({src_oriented.width}x{src_oriented.height} -> {dst_oriented.width}x{dst_oriented.height})",
                    repair_hint="pillow_high_quality",
                    metrics={"aspect_err": round(ar_err, 4)},
                ))
            elif abs(dst_oriented.width - exp_w) > 4 or abs(dst_oriented.height - exp_h) > 4:
                defects.append(Defect(
                    "UNEXPECTED_RESIZE", "major",
                    f"Unexpected resolution change ({exp_w}x{exp_h} expected vs {dst_oriented.width}x{dst_oriented.height})",
                    repair_hint="pillow_high_quality",
                    metrics={"expected": [exp_w, exp_h], "actual": [dst_oriented.width, dst_oriented.height]},
                ))

            # 2. Transparency / alpha-matte verification
            if src_alpha is not None and np is not None:
                a_small = np.asarray(src_alpha.resize((128, 128), PIL_Image.NEAREST), dtype=np.uint8)
                trans_mask = a_small < 16
                trans_frac = float(trans_mask.mean())
                metrics["src_transparent_frac"] = round(trans_frac, 4)
                if trans_frac >= 0.02:
                    if dst_ext in _OPAQUE_IMAGE_EXTS:
                        d_small = np.asarray(dst_rgb.resize((128, 128), PIL_Image.BILINEAR), dtype=np.float32)
                        bg_luma = float((0.299 * d_small[:, :, 0] + 0.587 * d_small[:, :, 1] + 0.114 * d_small[:, :, 2])[trans_mask].mean())
                        metrics["opaque_matte_luma"] = round(bg_luma, 1)
                        if bg_luma < 60.0:
                            defects.append(Defect(
                                "BLACK_ALPHA_BG", "critical",
                                f"Transparent pixels flattened to black background (luma={bg_luma:.1f}/255)",
                                repair_hint="white_matte_alpha_composite",
                                metrics={"opaque_matte_luma": round(bg_luma, 1), "trans_frac": round(trans_frac, 3)},
                            ))
                    elif dst_ext in _ALPHA_CAPABLE_IMAGE_EXTS and dst_alpha is None:
                        defects.append(Defect(
                            "LOST_ALPHA_CHANNEL", "major",
                            f"Source had {trans_frac:.1%} transparent pixels but .{dst_ext} output dropped alpha",
                            repair_hint="preserve_alpha",
                            metrics={"trans_frac": round(trans_frac, 3)},
                        ))

            # 3. Color washout, rotation check, and MS-SSIM / PSNR fidelity
            ms_ssim, psnr = compute_ms_ssim_and_psnr(src_rgb, dst_rgb, max_side=256)
            metrics["ms_ssim"] = round(ms_ssim, 4)
            metrics["psnr_db"] = round(psnr, 2)

            if np is not None:
                sa = np.asarray(src_rgb.resize((128, 128), PIL_Image.BILINEAR), dtype=np.float32)
                da = np.asarray(dst_rgb.resize((128, 128), PIL_Image.BILINEAR), dtype=np.float32)
                src_std = float(sa.std())
                dst_std = float(da.std())
                dst_mean = float(da.mean())
                if src_std > 10.0 and dst_mean < 6.0 and dst_std < 3.0:
                    defects.append(Defect("ALL_BLACK_IMAGE", "critical", "Output image collapsed to solid black", repair_hint="pillow_high_quality"))
                elif src_std > 10.0 and dst_mean > 249.0 and dst_std < 3.0:
                    defects.append(Defect("ALL_WHITE_IMAGE", "critical", "Output image collapsed to solid white", repair_hint="pillow_high_quality"))
                else:
                    ch_drift = float(np.max(np.abs(da.mean(axis=(0, 1)) - sa.mean(axis=(0, 1)))))
                    metrics["max_channel_drift"] = round(ch_drift, 2)
                    if ch_drift > 32.0:
                        defects.append(Defect(
                            "COLOR_CHANNEL_CORRUPT", "critical",
                            f"Severe RGB channel color shift ({ch_drift:.1f}/255 — possible CMYK/BGR corruption)",
                            repair_hint="safe_rgb_convert",
                            metrics={"max_channel_drift": round(ch_drift, 2)},
                        ))

                # Detect 90/180/270 degree rotation bug on square/near-square images too
                if src_std > 12.0 and ms_ssim < 0.85 and not any(d.code == "ORIENTATION_MISMATCH" for d in defects):
                    for angle in (90, 180, 270):
                        rot_ssim, _ = compute_ms_ssim_and_psnr(src_rgb, dst_rgb.rotate(angle, expand=True), max_side=96)
                        if rot_ssim > ms_ssim + 0.18 and rot_ssim >= 0.85:
                            defects.append(Defect(
                                "ORIENTATION_MISMATCH", "critical",
                                f"Output image appears rotated by {angle} deg (0-deg SSIM={ms_ssim:.3f} vs rot={rot_ssim:.3f})",
                                repair_hint="force_exif_transpose",
                                metrics={"best_rot_deg": angle, "ssim_0": round(ms_ssim, 3), "ssim_rot": round(rot_ssim, 3)},
                            ))
                            break

            # Perceptual fidelity floor by codec tier
            if not any(d.code in ("BLACK_ALPHA_BG", "ORIENTATION_MISMATCH", "ALL_BLACK_IMAGE", "ALL_WHITE_IMAGE", "COLOR_CHANNEL_CORRUPT") for d in defects):
                if dst_ext in _LOSSLESS_IMAGE_EXTS and src_ext not in _QUANTIZED_OR_TINY_IMAGE_EXTS:
                    if ms_ssim < 0.99 or psnr < 40.0:
                        defects.append(Defect(
                            "LOW_IMAGE_FIDELITY", "critical",
                            f"Lossless .{dst_ext} fidelity below floor (MS-SSIM={ms_ssim:.4f}, PSNR={psnr:.1f} dB)",
                            repair_hint="pillow_high_quality",
                            metrics={"ms_ssim": round(ms_ssim, 4), "psnr_db": round(psnr, 2)},
                        ))
                elif dst_ext in _QUANTIZED_OR_TINY_IMAGE_EXTS:
                    if ms_ssim < 0.72 or psnr < 18.0:
                        defects.append(Defect(
                            "LOW_IMAGE_FIDELITY", "major",
                            f"Quantized/icon .{dst_ext} fidelity low (MS-SSIM={ms_ssim:.4f}, PSNR={psnr:.1f} dB)",
                            repair_hint="pillow_high_quality",
                            metrics={"ms_ssim": round(ms_ssim, 4), "psnr_db": round(psnr, 2)},
                        ))
                else:
                    if ms_ssim < 0.88 or psnr < 25.0:
                        defects.append(Defect(
                            "LOW_IMAGE_FIDELITY", "critical",
                            f"Output .{dst_ext} perceptual fidelity below floor (MS-SSIM={ms_ssim:.4f}, PSNR={psnr:.1f} dB)",
                            repair_hint="pillow_high_quality",
                            metrics={"ms_ssim": round(ms_ssim, 4), "psnr_db": round(psnr, 2)},
                        ))

            score = _compute_score(base_score=ms_ssim, defects=defects)
            approved = _is_approved(score=score, defects=defects, min_score=0.82 if dst_ext not in _QUANTIZED_OR_TINY_IMAGE_EXTS else 0.72)
            return ReviewReport(approved, score, defects, metrics, (time.perf_counter() - t0) * 1000.0, backend)
        finally:
            with contextlib.suppress(Exception):
                src_im_raw.close()
    finally:
        with contextlib.suppress(Exception):
            dst_im_raw.close()


# --------------------------------------------------------------------------- #
#  Strict Document & Pages-to-Images Review
# --------------------------------------------------------------------------- #

def _page_ink_stats(pil_img: Any, np: Any) -> tuple[float, float, float]:
    """Return ``(non_white_ink_frac, true_black_collapsed_frac, luma_std)``."""
    arr = np.asarray(pil_img.convert("L"), dtype=np.float32)
    ink = float((arr < 245.0).mean())
    # Distinguish truly broken all-black pages from legitimate dark-theme slides (which have crisp bright text!)
    p99 = float(np.percentile(arr, 99))
    std = float(arr.std())
    mean = float(arr.mean())
    if p99 >= 60.0 and std >= 10.0:
        dark = 0.0  # Intentional dark-mode background with legible bright foreground content
    elif mean < 12.0 and p99 < 35.0 and std < 8.0:
        dark = 1.0  # Truly collapsed / solid-black corrupted render
    else:
        dark = float((arr < 30.0).mean()) if p99 < 45.0 else 0.0
    return ink, dark, std


def _review_pages_to_images(src: Path, dst_dir: Path, src_ext: str, dst_ext: str, backend: str) -> ReviewReport:
    t0 = time.perf_counter()
    defects: list[Defect] = []
    metrics: dict[str, Any] = {}
    PIL_Image = _opt_import("PIL.Image")
    np = _opt_import("numpy")

    if not dst_dir.is_dir():
        defects.append(Defect("EMPTY_OUTPUT", "critical", "Pages-to-images output directory was not created", repair_hint="switch_backend"))
        return ReviewReport(False, 0.0, defects, metrics, (time.perf_counter() - t0) * 1000.0, backend)

    imgs = sorted(p for p in dst_dir.iterdir() if p.is_file() and p.stat().st_size > 0)
    metrics["output_image_count"] = len(imgs)
    if not imgs:
        defects.append(Defect("EMPTY_OUTPUT", "critical", "Pages-to-images folder contains 0 image files", repair_hint="switch_backend"))
        return ReviewReport(False, 0.0, defects, metrics, (time.perf_counter() - t0) * 1000.0, backend)

    # Verify page count & sampled visual parity against PDF source
    fitz = _import_fitz() if src_ext == "pdf" else None
    src_doc = None
    if fitz is not None:
        try:
            src_doc = fitz.open(str(src))
            src_pages = len(src_doc)
            metrics["src_pages"] = src_pages
            if src_pages != len(imgs):
                defects.append(Defect(
                    "MISSING_PAGES", "critical",
                    f"Rendered {len(imgs)} page image(s), expected {src_pages}",
                    repair_hint="switch_backend",
                    metrics={"src_pages": src_pages, "dst_pages": len(imgs)},
                ))
        except Exception:
            src_doc = None

    sim_vals: list[float] = []
    try:
        if PIL_Image is not None:
            for idx in _sample_indices(len(imgs), max_samples=3):
                p = imgs[idx]
                try:
                    with PIL_Image.open(p) as im:
                        im.load()
                        if im.width <= 0 or im.height <= 0:
                            defects.append(Defect("ZERO_DIMENSIONS", "critical", f"{p.name} has zero dimensions", repair_hint="switch_backend"))
                            continue
                        if src_doc is not None and idx < len(src_doc):
                            pix = src_doc[idx].get_pixmap(dpi=72, alpha=False)
                            src_pil = PIL_Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
                            ssim, _ = compute_ms_ssim_and_psnr(src_pil, im, max_side=200)
                            sim_vals.append(ssim)
                            if np is not None:
                                s_ink, s_dark, _ = _page_ink_stats(src_pil, np)
                                d_ink, d_dark, _ = _page_ink_stats(im.resize(src_pil.size), np)
                                if s_ink > 0.015 and d_ink < 0.0015:
                                    defects.append(Defect("BLANK_PAGE", "critical", f"Page {idx + 1} rendered completely blank", repair_hint="switch_backend"))
                                elif d_dark > 0.85 and s_dark < 0.50:
                                    defects.append(Defect("ALL_BLACK_PAGE", "critical", f"Page {idx + 1} rendered all-black", repair_hint="switch_backend"))
                except Exception as exc:
                    defects.append(Defect("CORRUPT_IMAGE", "critical", f"{p.name} failed to decode: {exc}", repair_hint="switch_backend"))
    finally:
        if src_doc is not None:
            with contextlib.suppress(Exception):
                src_doc.close()

    base = sum(sim_vals) / len(sim_vals) if sim_vals else 0.96
    if sim_vals:
        metrics["mean_ms_ssim"] = round(base, 4)
        if base < 0.78:
            defects.append(Defect(
                "LOW_VISUAL_FIDELITY", "critical",
                f"Rendered page images diverged visually (MS-SSIM={base:.3f})",
                repair_hint="switch_backend",
                metrics={"mean_ms_ssim": round(base, 4)},
            ))
    score = _compute_score(base_score=base, defects=defects)
    approved = _is_approved(score=score, defects=defects, min_score=0.80)
    return ReviewReport(approved, score, defects, metrics, (time.perf_counter() - t0) * 1000.0, backend)


def _review_document(src: Path, dst: Path, src_ext: str, dst_ext: str, backend: str) -> ReviewReport:
    t0 = time.perf_counter()
    defects: list[Defect] = []
    metrics: dict[str, Any] = {}
    PIL_Image = _opt_import("PIL.Image")
    np = _opt_import("numpy")

    if not dst.exists() or dst.stat().st_size == 0:
        defects.append(Defect("EMPTY_OUTPUT", "critical", "Output document is missing or 0 bytes", repair_hint="switch_backend"))
        return ReviewReport(False, 0.0, defects, metrics, (time.perf_counter() - t0) * 1000.0, backend)

    metrics["bytes_out"] = dst.stat().st_size

    # 1. Container-level strict validation
    if dst_ext == "pdf":
        raw_head = dst.read_bytes()[:16]
        if not raw_head.startswith(b"%PDF-"):
            defects.append(Defect("CORRUPT_CONTAINER", "critical", "Output PDF missing %PDF- header", repair_hint="switch_backend"))
            return ReviewReport(False, 0.0, defects, metrics, (time.perf_counter() - t0) * 1000.0, backend)
        fitz = _import_fitz()
        if fitz is not None:
            try:
                doc = fitz.open(str(dst))
                try:
                    if len(doc) == 0:
                        defects.append(Defect("CORRUPT_CONTAINER", "critical", "Output PDF has 0 pages", repair_hint="switch_backend"))
                        return ReviewReport(False, 0.0, defects, metrics, (time.perf_counter() - t0) * 1000.0, backend)
                    for idx in _sample_indices(len(doc), max_samples=3):
                        r = doc[idx].rect
                        if (r.width <= 1 or r.height <= 1) and src_ext not in IMAGE_EXTS:
                            defects.append(Defect("CORRUPT_CONTAINER", "critical", f"PDF page {idx + 1} has degenerate size {r.width}x{r.height}", repair_hint="switch_backend"))
                            break
                        _ = doc[idx].get_pixmap(dpi=36, alpha=False)
                finally:
                    doc.close()
            except Exception as exc:
                defects.append(Defect("CORRUPT_CONTAINER", "critical", f"PyMuPDF failed to open/render output PDF: {exc}", repair_hint="switch_backend"))
                return ReviewReport(False, 0.0, defects, metrics, (time.perf_counter() - t0) * 1000.0, backend)
    elif dst_ext in ("docx", "pptx", "xlsx"):
        _audit_ooxml_package(dst, dst_ext, defects)
        if any(d.code == "CORRUPT_CONTAINER" for d in defects):
            return ReviewReport(False, 0.0, defects, metrics, (time.perf_counter() - t0) * 1000.0, backend)
    elif dst_ext in ("odt", "ods", "odp", "epub"):
        try:
            with zipfile.ZipFile(dst, "r") as zf:
                bad = zf.testzip()
                if bad is not None:
                    defects.append(Defect("CORRUPT_CONTAINER", "critical", f"Corrupt ZIP entry {bad!r} in .{dst_ext}", repair_hint="switch_backend"))
                    return ReviewReport(False, 0.0, defects, metrics, (time.perf_counter() - t0) * 1000.0, backend)
                if dst_ext in ("odt", "ods", "odp") and "content.xml" in zf.namelist():
                    _safe_xml_fromstring(zf.read("content.xml"))
        except Exception as exc:
            defects.append(Defect("CORRUPT_CONTAINER", "critical", f"Invalid .{dst_ext} package: {exc}", repair_hint="switch_backend"))
            return ReviewReport(False, 0.0, defects, metrics, (time.perf_counter() - t0) * 1000.0, backend)
    elif dst_ext == "rtf":
        if not dst.read_bytes()[:16].lstrip().startswith(b"{\\rtf"):
            defects.append(Defect("CORRUPT_CONTAINER", "critical", "Output RTF missing {\\rtf header", repair_hint="switch_backend"))
            return ReviewReport(False, 0.0, defects, metrics, (time.perf_counter() - t0) * 1000.0, backend)

    # 2. Extract bounded source & destination text + metadata
    src_txt, src_info = _extract_quick_text(src, src_ext)
    dst_txt, dst_info = _extract_quick_text(dst, dst_ext)
    metrics["src_pages"] = src_info.get("pages", 0)
    metrics["dst_pages"] = dst_info.get("pages", 0)

    # 3. Page / slide count parity
    sp = int(src_info.get("pages") or 0)
    dp = int(dst_info.get("pages") or 0)
    sp_visible = int(src_info.get("visible_pages") or sp)
    if sp > 0 and dp > 0:
        if (src_ext == "pptx" and dst_ext == "pdf") or (src_ext == "pdf" and dst_ext == "pptx"):
            if dp != sp and not (src_ext == "pptx" and dst_ext == "pdf" and dp == sp_visible):
                defects.append(Defect(
                    "MISSING_PAGES", "critical",
                    f"Fixed-layout page/slide count mismatch (src={sp}, dst={dp})",
                    repair_hint="switch_backend",
                    metrics={"src_pages": sp, "dst_pages": dp},
                ))
        elif src_ext in ("pdf", "docx") and dst_ext in ("pdf", "docx") and sp >= 3:
            # Skip page-drop check when DOCX destination was created without Word's layout page-break cache
            dst_pages_reliable = (dst_ext == "pdf") or bool(dst_info.get("pages_exact"))
            if dst_pages_reliable and dp < max(1, int(sp * 0.65)):
                # Only treat dense reflow page compression as 'major' if content/text was also lost
                _src_w_cnt = len(_WORD_TOK_RE.findall(src_txt.lower()))
                _dst_w_cnt = len(_WORD_TOK_RE.findall((unicodedata.normalize("NFKC", dst_txt) if dst_ext == "pdf" else dst_txt).lower()))
                _dense_intact = (_src_w_cnt >= 20 and _dst_w_cnt >= int(_src_w_cnt * 0.85))
                defects.append(Defect(
                    "MISSING_PAGES", "minor" if _dense_intact else "major",
                    f"Significant page drop during reflow (src={sp}, dst={dp})",
                    repair_hint="switch_backend",
                    metrics={"src_pages": sp, "dst_pages": dp},
                ))
            elif dst_pages_reliable and dp > max(sp + 5, int(sp * 1.8)):
                defects.append(Defect(
                    "PAGE_BLOAT", "major",
                    f"Severe page bloat during reflow (src={sp}, dst={dp})",
                    repair_hint="switch_backend",
                    metrics={"src_pages": sp, "dst_pages": dp},
                ))

    # Empty slide audit on PPTX outputs
    if dst_ext == "pptx" and int(dst_info.get("empty_slides") or 0) > 0:
        emp = int(dst_info["empty_slides"])
        if emp == dp or (sp > 0 and emp >= max(1, sp // 3)):
            defects.append(Defect(
                "EMPTY_SLIDE", "critical",
                f"{emp}/{dp} generated PPTX slide(s) are completely blank",
                repair_hint="switch_backend",
                metrics={"empty_slides": emp, "total_slides": dp},
            ))

    # 4. Text completeness, encoding, and Arabic/RTL audits
    text_carrying_dst = dst_ext in ("md", "markdown", "txt", "csv", "tsv", "html", "htm", "docx", "pptx", "pdf")
    src_cmp_txt = unicodedata.normalize("NFKC", src_txt) if src_ext == "pdf" else src_txt
    dst_cmp_txt = unicodedata.normalize("NFKC", dst_txt) if dst_ext == "pdf" else dst_txt
    src_words = _WORD_TOK_RE.findall(src_cmp_txt.lower())
    dst_words = _WORD_TOK_RE.findall(dst_cmp_txt.lower())
    text_recall = 1.0

    if text_carrying_dst:
        if dst_ext in ("html", "htm") and dst_info.get("has_svg_or_img"):
            # Pixel-fidelity inline SVG HTML may not carry plain HTML text nodes
            pass
        elif len(src_words) >= 15 and len(dst_words) == 0:
            # Allow image-embedded DOCX/PPTX only if source had NO text; here source HAD >=15 words!
            defects.append(Defect(
                "EMPTY_TEXT", "critical",
                f"Source had {len(src_words)} words but .{dst_ext} output contains 0 extractable words",
                repair_hint="force_ocr_or_switch_backend",
                metrics={"src_words": len(src_words), "dst_words": 0},
            ))
            text_recall = 0.0
        elif len(src_words) >= 20:
            src_set = set(src_words)
            dst_set = set(dst_words)
            text_recall = len(src_set & dst_set) / float(max(1, len(src_set)))
            len_ratio = len(dst_words) / float(max(1, len(src_words)))
            metrics["text_recall"] = round(text_recall, 4)
            metrics["text_len_ratio"] = round(len_ratio, 4)
            if text_recall < 0.50 and len_ratio < 0.45:
                defects.append(Defect(
                    "SEVERE_TEXT_LOSS", "critical",
                    f"Severe text drop (token_recall={text_recall:.2f}, len_ratio={len_ratio:.2f})",
                    repair_hint="switch_backend",
                    metrics={"text_recall": round(text_recall, 4), "len_ratio": round(len_ratio, 4)},
                ))
            elif text_recall < 0.75 and len_ratio < 0.65:
                defects.append(Defect(
                    "MODERATE_TEXT_LOSS", "major",
                    f"Noticeable text drop (token_recall={text_recall:.2f}, len_ratio={len_ratio:.2f})",
                    repair_hint="switch_backend",
                    metrics={"text_recall": round(text_recall, 4), "len_ratio": round(len_ratio, 4)},
                ))
        elif src_ext == "pdf" and dst_ext in ("md", "markdown", "txt") and src_info.get("has_visual_content"):
            # Scanned / vector-outlined PDF -> MD/TXT must have non-empty meaningful OCR text
            stripped = dst_txt.strip()
            if not stripped:
                defects.append(Defect(
                    "EMPTY_TEXT", "critical",
                    "Scanned/outlined PDF produced empty text/Markdown output",
                    repair_hint="force_ocr_high_dpi",
                ))
                text_recall = 0.0
            else:
                alnum = sum(1 for c in stripped if c.isalnum())
                alnum_ratio = alnum / float(max(1, len(stripped)))
                metrics["ocr_alnum_ratio"] = round(alnum_ratio, 3)
                if len(stripped) >= 20 and alnum_ratio < 0.30:
                    defects.append(Defect(
                        "OCR_GARBAGE", "critical",
                        f"OCR text appears corrupted (alnum_ratio={alnum_ratio:.2f})",
                        repair_hint="force_ocr_high_dpi",
                        metrics={"ocr_alnum_ratio": round(alnum_ratio, 3)},
                    ))

        _audit_encoding_and_arabic(src_txt, dst_txt, defects, metrics, dst_ext=dst_ext)

        # Calibrate text_recall when Arabic Word/Excel PDF ligature spacing splits tokens differently
        # while full Arabic char count & overall text length are intact with zero RTL corruption
        if (
            dst_ext == "pdf"
            and text_recall < 0.85
            and float(metrics.get("text_len_ratio", 0.0)) >= 0.85
            and not any(d.code in ("ARABIC_RTL_CORRUPT", "MOJIBAKE_CORRUPTION", "EMPTY_TEXT", "SEVERE_TEXT_LOSS") for d in defects)
        ):
            src_ar_c = len(_ARABIC_BASE_RE.findall(src_txt))
            dst_ar_c = int(metrics.get("arabic_chars", 0))
            if src_ar_c >= 15 and dst_ar_c >= int(src_ar_c * 0.85):
                text_recall = max(text_recall, min(0.95, 0.5 * text_recall + 0.5 * min(1.0, float(metrics["text_len_ratio"]))))
            elif src_ext in ("csv", "tsv") and text_recall >= 0.25 and float(metrics.get("text_len_ratio", 0.0)) >= 0.75:
                # Excel numeric formatting (e.g. 0.035581000 -> 0.035581) shifts raw token strings without losing data
                text_recall = max(text_recall, min(0.92, 0.35 * text_recall + 0.65 * min(1.0, float(metrics["text_len_ratio"]))))

    # 5. Markdown structure audit
    if dst_ext in ("md", "markdown"):
        _audit_markdown_structure(dst_txt, defects, metrics)

    # 6. Embedded image retention on visual doc -> visual doc
    if src_ext in ("pdf", "docx", "pptx") and dst_ext in ("docx", "pptx", "pdf"):
        src_imgs = int(src_info.get("images") or 0)
        dst_imgs = int(dst_info.get("images") or 0)
        if src_imgs >= 1 and dst_imgs == 0 and not (src_ext == "pdf" and dst_ext == "docx" and backend == "pypdf-docx"):
            # Only flag if source didn't solely have tiny decorative bullets (checked conservatively)
            if src_imgs >= 2 or (src_ext in ("docx", "pptx") and src_imgs >= 1):
                defects.append(Defect(
                    "MISSING_IMAGES", "major",
                    f"Source contained {src_imgs} embedded image(s) but .{dst_ext} output contains 0",
                    repair_hint="switch_backend",
                    metrics={"src_images": src_imgs, "dst_images": 0},
                ))

    # 7. Fast sampled visual sanity checks on PDF outputs (from Image or PDF/Office)
    visual_score = 1.0
    if dst_ext == "pdf" and PIL_Image is not None and np is not None:
        fitz = _import_fitz()
        if fitz is not None:
            try:
                dst_doc = fitz.open(str(dst))
                try:
                    if src_ext in IMAGE_EXTS:
                        # Direct image -> PDF visual fidelity check
                        with PIL_Image.open(src) as sim:
                            sim_o = _pil_orient(sim)
                            sim_rgb, _ = _pil_white_matte_rgb(sim_o)
                            pix = dst_doc[0].get_pixmap(dpi=96, alpha=False)
                            d_pil = PIL_Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
                            ssim, _ = compute_ms_ssim_and_psnr(sim_rgb, d_pil, max_side=220)
                            visual_score = ssim
                            metrics["visual_ms_ssim"] = round(ssim, 4)
                            src_ar = sim_rgb.width / float(max(1, sim_rgb.height))
                            dst_ar = d_pil.width / float(max(1, d_pil.height))
                            if abs(dst_ar - src_ar) / max(src_ar, 1e-6) > 0.20:
                                defects.append(Defect(
                                    "ASPECT_DISTORTION", "critical",
                                    f"Image->PDF page aspect distorted ({src_ar:.2f} -> {dst_ar:.2f})",
                                    repair_hint="pillow_high_quality",
                                ))
                            elif ssim < 0.78:
                                defects.append(Defect(
                                    "LOW_VISUAL_FIDELITY", "critical",
                                    f"Image->PDF visual similarity too low (MS-SSIM={ssim:.3f})",
                                    repair_hint="pillow_high_quality",
                                    metrics={"visual_ms_ssim": round(ssim, 4)},
                                ))
                    else:
                        # Check sampled PDF pages for blank / all-black / dark-box rendering failure
                        blank_hits = 0
                        black_hits = 0
                        sampled = _sample_indices(len(dst_doc), max_samples=3)
                        for idx in sampled:
                            pix = dst_doc[idx].get_pixmap(dpi=60, alpha=False)
                            d_pil = PIL_Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
                            d_ink, d_dark, _ = _page_ink_stats(d_pil, np)
                            if d_ink < 0.0012 and (len(src_words) >= 10 or int(src_info.get("images") or 0) > 0):
                                blank_hits += 1
                            if d_dark > 0.88:
                                black_hits += 1
                        if blank_hits == len(sampled) and len(sampled) > 0:
                            defects.append(Defect(
                                "BLANK_PAGE", "critical",
                                f"All {len(sampled)} sampled output PDF pages rendered blank",
                                repair_hint="switch_backend",
                            ))
                            visual_score = 0.0
                        elif black_hits >= max(1, len(sampled)):
                            defects.append(Defect(
                                "ALL_BLACK_PAGE", "critical",
                                f"{black_hits}/{len(sampled)} sampled output PDF pages rendered all-black",
                                repair_hint="switch_backend",
                            ))
                            visual_score = 0.1
                finally:
                    dst_doc.close()
            except Exception:
                pass

    base_score = min(text_recall if text_carrying_dst else 1.0, visual_score)
    score = _compute_score(base_score=base_score, defects=defects)
    approved = _is_approved(score=score, defects=defects, min_score=0.78)
    return ReviewReport(approved, score, defects, metrics, (time.perf_counter() - t0) * 1000.0, backend)


def _compute_score(base_score: float, defects: Sequence[Defect]) -> float:
    s = max(0.0, min(1.0, float(base_score)))
    for d in defects:
        if d.severity == "critical":
            s -= 0.45
        elif d.severity == "major":
            s -= 0.18
        else:
            s -= 0.05
    return max(0.0, min(1.0, s))


def _is_approved(score: float, defects: Sequence[Defect], min_score: float = 0.80) -> bool:
    n_crit = sum(1 for d in defects if d.severity == "critical")
    n_maj = sum(1 for d in defects if d.severity == "major")
    if n_crit > 0:
        return False
    if n_maj >= 2:
        return False
    if n_maj == 1 and score < max(min_score, 0.85):
        return False
    return score >= min_score


# --------------------------------------------------------------------------- #
#  Public Review Entrypoint & Targeted Self-Healing Repair Recipes
# --------------------------------------------------------------------------- #

def review_enabled() -> bool:
    return os.environ.get("CLICKSHIFT_DISABLE_REVIEW") != "1"


def review_conversion(
    src: Path,
    dst: Path,
    src_ext: str,
    dst_ext: str,
    backend: str = "",
    pages_mode: bool = False,
) -> ReviewReport:
    """Strictly review a staged conversion output against its source before user delivery."""
    s = src_ext.lower().lstrip(".")
    d = dst_ext.lower().lstrip(".")
    if pages_mode:
        return _review_pages_to_images(src, dst, s, d, backend)
    if s in IMAGE_EXTS and d in IMAGE_EXTS:
        return _review_image_to_image(src, dst, s, d, backend)
    return _review_document(src, dst, s, d, backend)


def heal_markdown_file(md_path: Path, defects: Sequence[Defect]) -> bool:
    """Apply deterministic self-healing repairs to Markdown defects (unclosed fences, tables, false headings)."""
    codes = {d.code for d in defects}
    if not (codes & {"UNCLOSED_CODE_FENCE", "BROKEN_MD_TABLE", "FALSE_HEADINGS"}):
        return False
    try:
        text = md_path.read_text(encoding="utf-8", errors="replace")
    except OSError:
        return False
    lines = text.splitlines()
    changed = False

    if "FALSE_HEADINGS" in codes:
        fixed_lines: list[str] = []
        for ln in lines:
            if _MD_LOWER_HEADING_RE.match(ln.strip()):
                fixed_lines.append(re.sub(r"^#{1,6}\s+", "", ln.strip()))
                changed = True
            else:
                fixed_lines.append(ln)
        lines = fixed_lines

    if "UNCLOSED_CODE_FENCE" in codes:
        fences = sum(1 for ln in lines if ln.strip().startswith("```"))
        if fences % 2 != 0:
            lines.append("```")
            changed = True

    if "BROKEN_MD_TABLE" in codes:
        # Normalize pipe column counts within contiguous Markdown table blocks
        out_lines: list[str] = []
        i = 0
        while i < len(lines):
            s = lines[i].strip()
            if s.startswith("|") and s.endswith("|") and s.count("|") >= 2:
                block: list[list[str]] = []
                while i < len(lines):
                    cur = lines[i].strip()
                    if cur.startswith("|") and cur.endswith("|") and cur.count("|") >= 2:
                        block.append([c.strip() for c in cur.split("|")[1:-1]])
                        i += 1
                    else:
                        break
                max_cols = max((len(r) for r in block), default=0)
                if max_cols >= 2 and any(len(r) != max_cols for r in block):
                    changed = True
                    for r_idx, row in enumerate(block):
                        if len(row) < max_cols:
                            pad_val = "---" if (r_idx == 1 and all(set(c) <= {"-", ":"} for c in row if c)) else ""
                            row = row + [pad_val] * (max_cols - len(row))
                        out_lines.append("| " + " | ".join(row[:max_cols]) + " |")
                else:
                    for row in block:
                        out_lines.append("| " + " | ".join(row) + " |")
            else:
                out_lines.append(lines[i])
                i += 1
        lines = out_lines

    if changed:
        md_path.write_text("\n".join(lines).rstrip() + "\n", encoding="utf-8")
    return changed


def heal_image_conversion(src: Path, dst: Path, dst_ext: str, defects: Sequence[Defect]) -> bool:
    """Self-healing Pillow re-conversion targeting EXIF, white-matte alpha, RGB, and max quality."""
    hints = {d.repair_hint for d in defects}
    if not (hints & {"white_matte_alpha_composite", "force_exif_transpose", "safe_rgb_convert", "preserve_alpha", "pillow_high_quality"}):
        return False
    PIL_Image = _opt_import("PIL.Image")
    if PIL_Image is None:
        return False
    ext = dst_ext.lower().lstrip(".")
    save_fmt = "JPEG" if ext in ("jpg", "jpeg") else ("TIFF" if ext in ("tif", "tiff") else ext.upper())
    try:
        prev_max = getattr(PIL_Image, "MAX_IMAGE_PIXELS", None)
        if prev_max is not None and prev_max < 400_000_000:
            PIL_Image.MAX_IMAGE_PIXELS = 400_000_000
        with PIL_Image.open(src) as im_raw:
            im = _pil_orient(im_raw)
            if ext == "ico" and max(im.width, im.height) > 256:
                im = im.copy()
                im.thumbnail((256, 256), PIL_Image.LANCZOS)
            elif ext == "webp" and max(im.width, im.height) > 16383:
                sc = 16383.0 / float(max(im.width, im.height))
                im = im.resize((max(1, int(round(im.width * sc))), max(1, int(round(im.height * sc)))), PIL_Image.LANCZOS)

            if ext in _OPAQUE_IMAGE_EXTS:
                im, _ = _pil_white_matte_rgb(im)
            elif ext in _ALPHA_CAPABLE_IMAGE_EXTS:
                has_alpha = im.mode in ("RGBA", "LA", "PA") or (im.mode == "P" and "transparency" in getattr(im, "info", {}))
                if has_alpha:
                    im = im.convert("RGBA")
                elif im.mode not in ("RGB", "RGBA", "L"):
                    im = im.convert("RGB")

            save_kw: dict[str, Any] = {}
            if save_fmt == "ICO":
                save_kw["sizes"] = [(im.width, im.height)]
            elif save_fmt == "JPEG":
                save_kw.update({"quality": 98, "subsampling": 0})
            elif save_fmt == "WEBP":
                save_kw.update({"quality": 98, "lossless": (ext == "webp" and "LOW_IMAGE_FIDELITY" in {d.code for d in defects})})
            elif save_fmt == "TIFF":
                save_kw["compression"] = "tiff_adobe_deflate"
            im.save(dst, format=save_fmt, **save_kw)
        return dst.exists() and dst.stat().st_size > 0
    except Exception:
        return False


def rank_remaining_routes_for_defects(routes: list[Any], defects: Sequence[Defect]) -> list[Any]:
    """Re-order remaining candidate routes so backends suited to fix ``defects`` run next."""
    if len(routes) <= 1 or not defects:
        return routes
    hints = {d.repair_hint for d in defects}
    codes = {d.code for d in defects}

    def _priority(r: Any) -> tuple[int, int]:
        name = getattr(r, "name", "")
        boost = 0
        if "exclude_pdf2docx_prefer_office_or_arabic_extractor" in hints or "ARABIC_RTL_CORRUPT" in codes:
            if name == "office-com":
                boost += 200
            elif name == "libreoffice":
                boost += 120
            elif name == "pdf2docx":
                boost -= 500
        if "DARK_SHADING_OVERLAY" in codes or "BROKEN_TABLE" in codes or "MISSING_PAGES" in codes or "MISSING_IMAGES" in codes:
            if name == "office-com":
                boost += 150
            elif name == "libreoffice":
                boost += 100
            elif "pymupdf" in name:
                boost += 60
        if "EMPTY_TEXT" in codes or "OCR_GARBAGE" in codes:
            if "pymupdf" in name:
                boost += 120
            elif name == "office-com":
                boost += 90
        return (-boost, -int(getattr(r, "weight", 0)))

    return sorted(routes, key=_priority)
