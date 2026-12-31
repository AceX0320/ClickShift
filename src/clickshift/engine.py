"""ClickShift conversion engine.

Design goals: SPEED + PERFECTION (lossless-fidelity conversions).

Strategy (fastest path first, newest format versions by default):

  * DOCX / XLSX / PPTX -> PDF : Microsoft Word/Excel/PowerPoint COM automation
        (the installed Office writes native OOXML; fastest & pixel-perfect on
        Windows machines that have Office).  Fallback: LibreOffice headless.
  * PDF -> DOCX              : pdf2docx (preserves layout, tables, images),
        then Microsoft Word PDF-reflow (Office COM), then LibreOffice writer
        filter ``MS Word 2007 XML`` (= .docx, OOXML 2007+ - NOT legacy .doc).
  * Legacy Office (.doc/.xls/.ppt) -> modern (.docx/.xlsx/.pptx) :
        Office COM with FileFormat codes 12 / 51 / 24, or LibreOffice filters
        ``MS Word 2007 XML`` / ``MS Excel 2007 XML`` / ``MS PowerPoint 2007 XML``.
  * Modern -> legacy is NEVER produced unless explicitly requested.
  * Images                     : Pillow (C-accelerated) re-encoded to the
        newest codec generation (JPEG XL > WebP > AVIF/HEIF > JPEG/PNG...).
  * Text/code/markup           : chardet auto-encoding -> UTF-8 (+ BOM for
        Windows-native UTF-16 consumers), HTML <-> DOCX via python-docx,
        Markdown -> DOCX/HTML/PDF.
  * EPUB                       : epub -> text/HTML via stdlib zipfile.

Everything runs in a persistent worker process pool, so consecutive
conversions are near-instant (no interpreter/COM spin-up per file).

The module is import-safe on Linux/macOS as well (Windows-only backends are
simply unavailable there) which makes development/testing possible anywhere.
"""
# pyright: reportMissingImports=false, reportMissingModuleSource=false
from __future__ import annotations

import atexit
import base64
import colorsys
import contextlib
import gc
import hashlib
import html as _html_mod
import importlib
import io
import json
import math
import os
import queue
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import traceback
import uuid
import zipfile
from collections import Counter
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass
from functools import lru_cache
from pathlib import Path
from typing import Any, Callable, Optional, Sequence
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape as _xml_escape

if __package__ in (None, ""):
    sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
    __package__ = "clickshift"

from .formats import (
    IMAGE_EXTS,
    NEWEST_GENERATION,
    OFFICE_DOC_IN,
    OFFICE_SHEET_IN,
    OFFICE_SLIDE_IN,
    PAGED_IN,
    PAGE_IMAGE_EXTS,
    PDF_CAPABLE_IN,
    SUPPORTED_INPUT_EXTS,
    TEXT_EXTS,
    ConversionResult,
    _norm_ext,
    all_targets_for,
    is_pages_to_images,
    newest_target_for,
)

IS_WINDOWS = sys.platform == "win32"


def _opt_import(name: str) -> Any:
    try:
        return importlib.import_module(name)
    except Exception:  # pragma: no cover
        return None


def _import_fitz() -> Any:
    """Import PyMuPDF via modern ``pymupdf`` first to avoid deprecation warnings."""
    try:
        return importlib.import_module("pymupdf")
    except Exception:
        return importlib.import_module("fitz")


winreg: Any = _opt_import("winreg") if IS_WINDOWS else None


def _ensure_stdio() -> None:
    """In PyInstaller --noconsole mode sys.stdout/stderr are None, breaking pdf2docx/logging."""
    try:
        if sys.stdout is None:
            sys.stdout = open(os.devnull, "w", encoding="utf-8", errors="replace")
        if sys.stderr is None:
            sys.stderr = open(os.devnull, "w", encoding="utf-8", errors="replace")
    except Exception:
        pass


_ensure_stdio()


_PROGRESS_TLS = threading.local()


@contextlib.contextmanager
def subprogress_scope(cb: Optional[Callable[[int, int, str], None]]):
    """Install a thread-local sub-progress callback ``cb(done, total, detail)``."""
    prev = getattr(_PROGRESS_TLS, "cb", None)
    _PROGRESS_TLS.cb = cb
    try:
        yield
    finally:
        _PROGRESS_TLS.cb = prev


def _report_subprogress(done: int, total: int, detail: str = "") -> None:
    """Emit fine-grained page/slide/image progress to the active thread-local listener."""
    cb = getattr(_PROGRESS_TLS, "cb", None)
    if cb is not None and total > 0:
        try:
            cb(int(done), int(total), detail)
        except Exception:
            pass


# --------------------------------------------------------------------------- #
#  Backend discovery (lazy per-attribute probing; zero cold import overhead)
# --------------------------------------------------------------------------- #

_BACKEND_ATTRS = (
    "libreoffice",
    "office_app",
    "pillow",
    "pdf2docx",
    "pymupdf",
    "pypdf",
    "python_docx",
    "python_pptx",
    "chardet",
)
_MOD_PROBES = {
    "pillow": ("PIL",),
    "pymupdf": ("pymupdf", "fitz"),
    "pypdf": ("pypdf",),
    "python_docx": ("docx",),
    "python_pptx": ("pptx",),
    "chardet": ("chardet",),
}
_PDF2DOCX_PATCH_LOCK = threading.Lock()
_PDF2DOCX_PATCHED = False


class Backends:
    def __init__(self) -> None:
        self._probe_lock = threading.Lock()

    def _probe_libreoffice(self) -> Optional[str]:
        if IS_WINDOWS:
            candidates = (
                r"C:\Program Files\LibreOffice\program\soffice.exe",
                r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
                os.path.expandvars(r"%LOCALAPPDATA%\Programs\LibreOffice\program\soffice.exe"),
            )
            for c in candidates:
                if Path(c).exists():
                    return c
            return shutil.which("soffice")
        return shutil.which("soffice") or shutil.which("libreoffice")

    def _probe_office_app(self) -> dict[str, str]:
        apps: dict[str, str] = {}
        if IS_WINDOWS and winreg is not None:
            try:
                for app, progid in (
                    ("word", "Word.Application"),
                    ("excel", "Excel.Application"),
                    ("powerpoint", "PowerPoint.Application"),
                ):
                    try:
                        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, progid):
                            apps[app] = progid
                    except OSError:
                        continue
            except Exception:
                pass
        return apps

    def _probe_attr(self, name: str) -> Any:
        if name == "libreoffice":
            return self._probe_libreoffice()
        if name == "office_app":
            return self._probe_office_app()
        if name in _MOD_PROBES:
            for mod_name in _MOD_PROBES[name]:
                try:
                    importlib.import_module(mod_name)
                    return True
                except Exception:
                    continue
            return False
        if name == "pdf2docx":
            try:
                _patch_pdf2docx_compat()
                importlib.import_module("pdf2docx")
                return True
            except Exception:
                return False
        raise AttributeError(name)

    def __getattr__(self, name: str) -> Any:
        if name not in _BACKEND_ATTRS:
            raise AttributeError(f"{type(self).__name__!s} has no attribute {name!r}")
        with self._probe_lock:
            if name in self.__dict__:
                return self.__dict__[name]
            val = self._probe_attr(name)
            self.__dict__[name] = val
            return val

    def detect(self) -> None:
        with self._probe_lock:
            for name in _BACKEND_ATTRS:
                self.__dict__[name] = self._probe_attr(name)

    def summary(self) -> dict:
        return {
            "libreoffice": self.libreoffice,
            "office_apps": dict(self.office_app),
            "pillow": self.pillow,
            "pdf2docx": self.pdf2docx,
            "pymupdf": self.pymupdf,
            "pypdf": self.pypdf,
            "python_docx": self.python_docx,
            "python_pptx": self.python_pptx,
            "chardet": self.chardet,
        }


def _patch_pdf2docx_compat() -> None:
    """Fix upstream PyMuPDF >= 1.24.3 and NumPy >= 2.0 breaking changes in pdf2docx 0.5.8."""
    global _PDF2DOCX_PATCHED
    if _PDF2DOCX_PATCHED:
        return
    with _PDF2DOCX_PATCH_LOCK:
        if _PDF2DOCX_PATCHED:
            return
        try:
            np: Any = importlib.import_module("numpy")
            for alias, target in (
                ("float_", np.float64),
                ("int_", np.int64),
                ("int0", np.intp),
                ("bool8", np.bool_),
                ("Inf", np.inf),
                ("NaN", np.nan),
            ):
                if not hasattr(np, alias):
                    setattr(np, alias, target)
        except Exception:
            pass
        try:
            fitz: Any = _import_fitz()
            # PyMuPDF 1.24.3+ removed Rect.get_area() / IRect.get_area() which pdf2docx calls
            for cls_name in ("Rect", "IRect"):
                cls = getattr(fitz, cls_name, None)
                if cls is not None and not hasattr(cls, "get_area"):
                    setattr(cls, "get_area", lambda self: abs(self))
        except Exception:
            pass
        # Guard pdf2docx's ImagesExtractor._recover_pixmap against alpha-only masks with colorspace=None
        try:
            im_mod: Any = importlib.import_module("pdf2docx.image.ImagesExtractor")
            ie_cls = getattr(im_mod, "ImagesExtractor", None)
            if ie_cls is not None and hasattr(ie_cls, "_recover_pixmap") and not getattr(ie_cls, "_clickshift_cs_patched", False):
                _orig_recover = ie_cls._recover_pixmap

                @staticmethod
                def _safe_recover_pixmap(doc: Any, item: Any) -> Any:
                    try:
                        return _orig_recover(doc, item)
                    except ValueError as exc:
                        if "colorspace must not be None" in str(exc):
                            _fitz = _import_fitz()
                            base = _fitz.Pixmap(doc, item[0])
                            gray = _fitz.Pixmap(_fitz.csGRAY, base.irect, False)
                            gray.clear_with(255)
                            return _fitz.Pixmap(_fitz.csRGB, gray)
                        raise

                ie_cls._recover_pixmap = _safe_recover_pixmap
                ie_cls._clickshift_cs_patched = True
        except Exception:
            pass
        _patch_pdf2docx_opacity()
        _PDF2DOCX_PATCHED = True


def _blend_on_white(color: Any, opacity: Any) -> Any:
    """Composite an RGB(0..1) colour with ``opacity`` over a white page."""
    if not color or opacity is None:
        return color
    try:
        op = float(opacity)
    except (TypeError, ValueError):
        return color
    if op >= 0.999:
        return color
    op = max(0.0, op)
    return tuple(1.0 - op * (1.0 - float(c)) for c in color)


def _flatten_path_opacity(raw_paths: Any) -> Any:
    """pdf2docx ignores fill/stroke opacity, so a 10%-opaque dark box (a common
    way to draw light-grey panels) becomes solid charcoal cell shading in
    Word. Pre-blend translucent colours over white and drop invisible paths."""
    out = []
    for p in raw_paths or []:
        if not isinstance(p, dict):
            out.append(p)
            continue
        has_fill = p.get("fill") is not None
        has_color = p.get("color") is not None
        fop = p.get("fill_opacity")
        sop = p.get("stroke_opacity")
        fill_visible = has_fill and (fop is None or fop > 0.01)
        stroke_visible = has_color and (sop is None or sop > 0.01)
        if (has_fill or has_color) and not (fill_visible or stroke_visible):
            continue  # fully transparent path: nothing to render
        needs_blend = (has_fill and fop is not None and fop < 0.999) or (has_color and sop is not None and sop < 0.999)
        if not needs_blend:
            out.append(p)
            continue
        p = dict(p)
        if has_fill:
            p["fill"] = _blend_on_white(p["fill"], fop) if fill_visible else None
            p["fill_opacity"] = 1.0
        if has_color:
            p["color"] = _blend_on_white(p["color"], sop) if stroke_visible else None
            p["stroke_opacity"] = 1.0
        out.append(p)
    return out


def _patch_pdf2docx_opacity() -> None:
    try:
        mod: Any = importlib.import_module("pdf2docx.page.RawPageFitz")
        paths_mod: Any = importlib.import_module("pdf2docx.shape.Paths")
    except Exception:
        return
    cls = getattr(mod, "RawPageFitz", None)
    if cls is None or getattr(cls, "_clickshift_opacity_patched", False):
        return

    def _init_paths(self: Any, **settings: Any) -> Any:
        raw_paths = _flatten_path_opacity(self.page_engine.get_cdrawings())
        return paths_mod.Paths(parent=self).restore(raw_paths)

    cls._init_paths = _init_paths
    cls._clickshift_opacity_patched = True


_W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_MAX_MERGE_GAP_TWIPS = 300  # spacer paragraphs up to 15pt are part of one box


def _merge_shaded_line_tables_with_check(xml: bytes) -> tuple[bytes, int, bool]:
    """Merge runs of per-line shaded tables and check document non-emptiness in one parse."""
    head_up = xml[:16384].upper()
    if b"<!ENTITY" in head_up or b"<!DOCTYPE" in head_up:
        raise ValueError("Refusing XML with DTD/ENTITY declarations")
    etree: Any = importlib.import_module("lxml.etree")
    w = "{%s}" % _W_NS
    parser = etree.XMLParser(
        resolve_entities=False,
        no_network=True,
        huge_tree=len(xml) > 8 * 1024 * 1024,
    )
    root = etree.fromstring(xml, parser=parser)

    def ival(el: Any, attr: str = "w") -> int:
        if el is None:
            return 0
        try:
            return int(float(el.get(w + attr) or 0))
        except ValueError:
            return 0

    def single_cell_fill(tbl: Any) -> Optional[str]:
        rows = tbl.findall(w + "tr")
        if len(rows) != 1:
            return None
        cells = rows[0].findall(w + "tc")
        if len(cells) != 1:
            return None
        shd = cells[0].find(f"{w}tcPr/{w}shd")
        fill = (shd.get(w + "fill") if shd is not None else None) or ""
        if not fill or fill.lower() == "auto":
            return None
        return fill.lower()

    def small_spacer(p: Any) -> bool:
        if p.tag != w + "p":
            return False
        if any((t.text or "").strip() for t in p.iter(w + "t")):
            return False
        if p.find(f".//{w}drawing") is not None or p.find(f".//{w}pict") is not None:
            return False
        sp = p.find(f"{w}pPr/{w}spacing")
        if sp is None or sp.get(w + "lineRule") != "exact":
            return False
        total = ival(sp, "line") + ival(sp, "before") + ival(sp, "after")
        return total <= _MAX_MERGE_GAP_TWIPS

    def geometry(tbl: Any) -> tuple[int, int]:
        ind = ival(tbl.find(f"{w}tblPr/{w}tblInd"))
        tcw = ival(tbl.find(f"{w}tr/{w}tc/{w}tcPr/{w}tcW"))
        return ind, tcw

    merged = 0
    for body in list(root.iter(w + "body", w + "tc", w + "txbxContent")):
        children = list(body)
        i = 0
        while i < len(children):
            el = children[i]
            fill = single_cell_fill(el) if el.tag == w + "tbl" else None
            if not fill:
                i += 1
                continue
            group = [el]
            spacers: list[list[Any]] = []
            j = i + 1
            while j < len(children):
                pending = []
                k = j
                while k < len(children) and small_spacer(children[k]):
                    pending.append(children[k])
                    k += 1
                if k < len(children) and children[k].tag == w + "tbl" and single_cell_fill(children[k]) == fill:
                    spacers.append(pending)
                    group.append(children[k])
                    j = k + 1
                else:
                    break
            if len(group) < 2:
                i += 1
                continue
            geos = [geometry(t) for t in group]
            left = min(g[0] for g in geos)
            right = max(g[0] + g[1] for g in geos)
            first = group[0]
            cell = first.find(f"{w}tr/{w}tc")
            # first table: anchor at the leftmost edge, widen, free the row height
            for idx, (tbl, (ind, _)) in enumerate(zip(group, geos)):
                shift = ind - left
                if shift:
                    for pind in tbl.iter(w + "ind"):
                        pind.set(w + "left", str(ival(pind, "left") + shift))
                if idx == 0:
                    continue
                for sp in spacers[idx - 1]:
                    cell.append(sp)
                src_cell = tbl.find(f"{w}tr/{w}tc")
                for child in list(src_cell):
                    if child.tag != w + "tcPr":
                        cell.append(child)
                tbl.getparent().remove(tbl)
            tbl_ind = first.find(f"{w}tblPr/{w}tblInd")
            if tbl_ind is not None:
                tbl_ind.set(w + "w", str(left))
            tcw = cell.find(f"{w}tcPr/{w}tcW")
            if tcw is not None:
                tcw.set(w + "w", str(right - left))
            for gc in first.iter(w + "gridCol"):
                gc.set(w + "w", str(max(ival(gc), right - left)))
            for trh in first.iter(w + "trHeight"):
                trh.getparent().remove(trh)
            merged += len(group) - 1
            i = j
    has_content = (
        root.find(f".//{w}tbl") is not None
        or root.find(f".//{w}drawing") is not None
        or root.find(f".//{w}pict") is not None
        or any((t.text or "").strip() for t in root.iter(w + "t"))
    )
    if not merged:
        return xml, 0, has_content
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True), merged, has_content


def _merge_shaded_line_tables(xml: bytes) -> tuple[bytes, int]:
    """Merge runs of per-line shaded tables; return (xml, merged_count)."""
    out_xml, merged, _ = _merge_shaded_line_tables_with_check(xml)
    return out_xml, merged


_MAX_ZIP_ENTRY_BYTES = 600 * 1024 * 1024   # 600 MiB single member ceiling (supports 150 MiB OOXML/EPUB)
_MAX_ZIP_TOTAL_BYTES = 2500 * 1024 * 1024  # 2.5 GiB total archive ceiling
_MAX_ZIP_ENTRIES = 50_000
_MAX_ZIP_BOMB_RATIO = 200


def _check_zip_member_safety(info: zipfile.ZipInfo, max_bytes: int) -> None:
    if info.file_size > max_bytes:
        raise ValueError(f"ZIP entry '{info.filename}' exceeds size limit ({info.file_size} > {max_bytes})")
    if info.file_size > 32 * 1024 * 1024:
        comp = max(int(info.compress_size or 0), 1)
        if info.file_size > comp * _MAX_ZIP_BOMB_RATIO:
            raise ValueError(
                f"ZIP entry '{info.filename}' exceeds compression ratio limit ({info.file_size} / {comp})"
            )


def _zip_read_bounded(z: zipfile.ZipFile, name: str, max_bytes: int = _MAX_ZIP_ENTRY_BYTES) -> bytes:
    """Safely read a ZIP member up to ``max_bytes`` (guards against zip bombs)."""
    info = z.getinfo(name)
    _check_zip_member_safety(info, max_bytes)
    chunks: list[bytes] = []
    total = 0
    with z.open(info, "r") as stream:
        while True:
            chunk = stream.read(min(1024 * 1024, (max_bytes + 1) - total))
            if not chunk:
                break
            total += len(chunk)
            if total > max_bytes:
                raise ValueError(f"ZIP entry '{name}' exceeded decompressed size cap ({max_bytes} bytes)")
            chunks.append(chunk)
    return b"".join(chunks)


def _zip_copy_member_bounded(
    zin: zipfile.ZipFile,
    zout: zipfile.ZipFile,
    info: zipfile.ZipInfo,
    max_bytes: int = _MAX_ZIP_ENTRY_BYTES,
) -> int:
    """Stream-copy ``info`` from ``zin`` into ``zout`` in 1 MiB chunks without buffering in RAM."""
    _check_zip_member_safety(info, max_bytes)
    if info.is_dir():
        zout.writestr(info, b"")
        return 0
    out_info = zipfile.ZipInfo(filename=info.filename, date_time=info.date_time)
    out_info.compress_type = info.compress_type
    out_info.external_attr = info.external_attr
    out_info.internal_attr = info.internal_attr
    out_info.create_system = info.create_system
    out_info.comment = info.comment
    out_info.extra = info.extra
    total = 0
    with zin.open(info, "r") as src_s, zout.open(out_info, "w", force_zip64=info.file_size > 0x7FFFFFFF) as dst_s:
        while True:
            chunk = src_s.read(1024 * 1024)
            if not chunk:
                break
            total += len(chunk)
            if total > max_bytes:
                raise ValueError(
                    f"ZIP entry '{info.filename}' exceeded decompressed size cap ({max_bytes} bytes)"
                )
            dst_s.write(chunk)
    return total


def _safe_xml_fromstring(data: bytes) -> ET.Element:
    """Parse XML bytes rejecting DTD/ENTITY declarations."""
    if b"<!ENTITY" in data[:16384].upper() or b"<!DOCTYPE" in data[:16384].upper():
        raise ValueError("Refusing XML with DTD/ENTITY declarations")
    return ET.fromstring(data)


def _postprocess_pdf2docx(dst: Path) -> Optional[bool]:
    """Rewrite word/document.xml with layout clean-ups; return has_content if checked."""
    tmp_name: Optional[str] = None
    try:
        with zipfile.ZipFile(dst) as zin:
            doc_info = zin.getinfo("word/document.xml")
            if doc_info.file_size > 128 * 1024 * 1024:
                # Very large document.xml is non-empty; skip full-DOM cosmetic merge to bound RAM.
                return True
            xml = _zip_read_bounded(zin, "word/document.xml", 128 * 1024 * 1024)
            new_xml, merged, has_content = _merge_shaded_line_tables_with_check(xml)
            del xml
            if not merged:
                return has_content
            fd, tmp_name = tempfile.mkstemp(prefix=".~clickshift-pp-", suffix=".tmp", dir=str(dst.parent))
            os.close(fd)
            total_copied = len(new_xml)
            with zipfile.ZipFile(tmp_name, "w", zipfile.ZIP_DEFLATED, allowZip64=True) as zout:
                for item in zin.infolist():
                    if item.filename == "word/document.xml":
                        zout.writestr(item, new_xml)
                    else:
                        total_copied += _zip_copy_member_bounded(zin, zout, item, _MAX_ZIP_ENTRY_BYTES)
                        if total_copied > _MAX_ZIP_TOTAL_BYTES:
                            raise ValueError("DOCX archive exceeded cumulative size limit")
            del new_xml
        os.replace(tmp_name, str(dst))
        tmp_name = None
        return has_content
    except Exception:  # never fail a conversion because of cosmetics
        return None
    finally:
        if tmp_name:
            try:
                os.unlink(tmp_name)
            except OSError:
                pass


BACKENDS = Backends()


# --------------------------------------------------------------------------- #
#  Backend implementations
# --------------------------------------------------------------------------- #

BackendFn = Callable[[Path, Path], None]


def _unique(path: Path) -> Path:
    """Return ``path`` if free, else name_1.ext, name_2.ext ..."""
    if not path.exists():
        return path
    stem, suf = path.stem, path.suffix
    for i in range(1, 500):
        cand = path.with_name(f"{stem}_{i}{suf}")
        if not cand.exists():
            return cand
    return path.with_name(f"{stem}_{uuid.uuid4().hex[:6]}{suf}")


# ---- LibreOffice (universal fallback, batch-friendly) ---------------------- #

_LO_FILTERS = {
    "pdf": "writer_pdf_Export",
    "docx": "MS Word 2007 XML",          # OOXML 2007+ (NOT 'MS Word 97')
    "xlsx": "MS Excel 2007 XML",
    "pptx": "MS PowerPoint 2007 XML",
    "doc": "MS Word 97",
    "xls": "MS Excel 97",
    "ppt": "MS PowerPoint 97",
    "odt": "writer8",
    "ods": "calc8",
    "odp": "impress8",
    "rtf": "Rich Text Format",
    "html": "HTML (StarWriter)",
    "txt": "Text",
    "csv": "Text - txt - csv (StarCalc)",
    "png": "draw_png_Export",
    "jpg": "draw_jpeg_Export",
    "svg": "draw_svg_Export",
}


_LO_XCU_HARDENED = (
    '<?xml version="1.0" encoding="UTF-8"?>\n'
    '<oor:items xmlns:oor="http://openoffice.org/2001/registry" '
    'xmlns:xs="http://www.w3.org/2001/XMLSchema" '
    'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">\n'
    '<item oor:path="/org.openoffice.Office.Common/Security/Scripting">'
    '<prop oor:name="BlockUntrustedRefererLinks" oor:op="fuse">'
    '<value>true</value></prop></item>\n'
    '<item oor:path="/org.openoffice.Office.Common/Security/Scripting">'
    '<prop oor:name="DisableMacrosExecution" oor:op="fuse">'
    '<value>true</value></prop></item>\n'
    '</oor:items>\n'
)


_LO_SEM = threading.Semaphore(max(2, min(4, (os.cpu_count() or 4) // 2 or 2)))


def _lo_infilter_for(src_ext: str, dst_ext: str) -> Optional[str]:
    # Crucial for PDF -> DOCX/ODT/RTF/TXT/HTML: force LibreOffice Writer import
    # instead of Draw (which rejects MS Word 2007 XML export with error 207).
    if src_ext == "pdf" and dst_ext in ("docx", "doc", "odt", "rtf", "txt", "html", "htm"):
        return "--infilter=writer_pdf_import"
    if src_ext == "pdf" and dst_ext in ("pptx", "ppt", "odp"):
        return "--infilter=impress_pdf_import"
    return None


def _lo_build_base_args(prof_uri: str, dst_ext: str, infilter: Optional[str], extra: Optional[list[str]]) -> list[str]:
    filt = _LO_FILTERS.get(dst_ext)
    args = [
        BACKENDS.libreoffice, "--headless", "--norestore", "--nologo", "--nofirststartwizard",
        f"-env:UserInstallation={prof_uri}",
    ]
    if infilter:
        args.append(infilter)
    conv_spec = f"{dst_ext}:{filt}" if filt else dst_ext
    if extra:
        conv_spec += ": " + ", ".join(extra)
    args += ["--convert-to", conv_spec]
    return args


def _scaled_backend_timeout(size_bytes: int, base_s: float = 180.0, per_mb_s: float = 5.0,
                            min_s: float = 300.0, max_s: float = 1200.0) -> float:
    mb = max(0.0, float(size_bytes) / (1024.0 * 1024.0))
    return max(min_s, min(max_s, base_s + mb * per_mb_s))


_ORIG_SUBPROCESS_RUN = subprocess.run


def _run_subprocess_job_tree(args: list[str], timeout: float) -> subprocess.CompletedProcess[bytes]:
    """Run ``args`` with a Win32 Job Object (or POSIX process group) so child trees die cleanly on timeout."""
    if subprocess.run is not _ORIG_SUBPROCESS_RUN:
        return subprocess.run(args, capture_output=True, timeout=timeout)
    if not IS_WINDOWS:
        posix_proc: Any = subprocess.Popen(
            args,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            start_new_session=True,
        )
        try:
            out, err = posix_proc.communicate(timeout=timeout)
            return subprocess.CompletedProcess(args, posix_proc.returncode or 0, out, err)
        except subprocess.TimeoutExpired:
            try:
                import signal
                killpg: Any = getattr(os, "killpg", None)
                if killpg is None:
                    raise OSError("killpg unavailable")
                killpg(posix_proc.pid, getattr(signal, "SIGKILL", 9))
            except Exception:
                posix_proc.kill()
            posix_proc.communicate()
            raise

    ctypes_mod: Any = _opt_import("ctypes")
    hjob: Any = None
    k32: Any = None
    if ctypes_mod is not None and hasattr(ctypes_mod, "WinDLL"):
        try:
            k32 = ctypes_mod.WinDLL("kernel32", use_last_error=True)
            k32.CreateJobObjectW.argtypes = [ctypes_mod.c_void_p, ctypes_mod.c_wchar_p]
            k32.CreateJobObjectW.restype = ctypes_mod.c_void_p
            k32.AssignProcessToJobObject.argtypes = [ctypes_mod.c_void_p, ctypes_mod.c_void_p]
            k32.AssignProcessToJobObject.restype = ctypes_mod.c_int
            k32.TerminateJobObject.argtypes = [ctypes_mod.c_void_p, ctypes_mod.c_uint]
            k32.TerminateJobObject.restype = ctypes_mod.c_int
            k32.CloseHandle.argtypes = [ctypes_mod.c_void_p]
            k32.CloseHandle.restype = ctypes_mod.c_int
            hjob = k32.CreateJobObjectW(None, None)
        except Exception:
            hjob = None

    creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000)
    proc = subprocess.Popen(
        args,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        creationflags=creationflags,
    )
    job_attached = False
    if hjob and k32 is not None:
        try:
            ph = int(getattr(proc, "_handle", 0) or 0)
            if ph:
                job_attached = bool(k32.AssignProcessToJobObject(hjob, ctypes_mod.c_void_p(ph)))
        except Exception:
            job_attached = False
    try:
        out, err = proc.communicate(timeout=timeout)
        return subprocess.CompletedProcess(args, proc.returncode or 0, out, err)
    except subprocess.TimeoutExpired:
        if job_attached and hjob and k32 is not None:
            try:
                k32.TerminateJobObject(hjob, 1)
            except Exception:
                pass
        try:
            proc.kill()
        except Exception:
            pass
        try:
            proc.communicate(timeout=5.0)
        except Exception:
            pass
        raise
    finally:
        if hjob and k32 is not None:
            try:
                if job_attached:
                    k32.TerminateJobObject(hjob, 0)
                k32.CloseHandle(hjob)
            except Exception:
                pass


def lo_convert(src: Path, dst: Path, extra: Optional[list[str]] = None) -> None:
    if not BACKENDS.libreoffice:
        raise RuntimeError("LibreOffice not found")
    outdir = dst.parent
    outdir.mkdir(parents=True, exist_ok=True)
    src_resolved = Path(src).resolve()
    try:
        src_bytes = src_resolved.stat().st_size
    except OSError:
        src_bytes = 0
    timeout_s = _scaled_backend_timeout(src_bytes, base_s=180.0, per_mb_s=5.0, min_s=300.0, max_s=1200.0)
    dst_ext = dst.suffix.lstrip(".").lower()
    src_ext = src_resolved.suffix.lstrip(".").lower()
    infilter = _lo_infilter_for(src_ext, dst_ext)
    same_vol_stage: Optional[Path] = None
    try:
        cand_stage = outdir / f".~clickshift-lo-{uuid.uuid4().hex[:8]}"
        cand_stage.mkdir(parents=False, exist_ok=False)
        same_vol_stage = cand_stage
    except OSError:
        same_vol_stage = None
    try:
        with _LO_SEM, tempfile.TemporaryDirectory(prefix="clickshift_lo_") as prof_tmp:
            prof_dir = Path(prof_tmp)
            user_dir = prof_dir / "user"
            user_dir.mkdir(parents=True, exist_ok=True)
            (user_dir / "registrymodifications.xcu").write_text(_LO_XCU_HARDENED, encoding="utf-8")
            stage_dir = same_vol_stage if same_vol_stage is not None else (prof_dir / "out")
            stage_dir.mkdir(parents=True, exist_ok=True)
            prof_uri = prof_dir.resolve().as_uri()
            args = _lo_build_base_args(prof_uri, dst_ext, infilter, extra)
            args += ["--outdir", str(stage_dir), str(src_resolved)]
            proc = _run_subprocess_job_tree(args, timeout=timeout_s)
            produced = stage_dir / (src_resolved.stem + dst.suffix)
            if produced.exists() and produced.stat().st_size > 0:
                try:
                    os.replace(str(produced), str(dst))
                except OSError:
                    shutil.move(str(produced), str(dst))
    finally:
        if same_vol_stage is not None:
            shutil.rmtree(same_vol_stage, ignore_errors=True)
    if not dst.exists():
        raise RuntimeError(f"LibreOffice produced no output ({proc.returncode}): "
                           f"{proc.stderr.decode(errors='replace')[:400]}")


def _lo_convert_batch(
    pairs: list[tuple[Path, Path]],
    dst_ext: str,
    infilter: Optional[str] = None,
) -> tuple[dict[Path, bool], str]:
    """Convert multiple distinct-stem files in one soffice invocation into a staging dir.

    Returns ``(succeeded_map, err_msg)`` keyed by source ``Path``.
    """
    if not BACKENDS.libreoffice or not pairs:
        return {s: False for s, _ in pairs}, "LibreOffice not found"
    ext_dot = "." + dst_ext.lstrip(".")
    ok_map: dict[Path, bool] = {s: False for s, _ in pairs}
    err_msg = ""
    total_bytes = 0
    for s_p, _ in pairs:
        try:
            total_bytes += s_p.stat().st_size
        except OSError:
            pass
    timeout_s = max(
        float(max(300, 60 * len(pairs))),
        _scaled_backend_timeout(total_bytes, base_s=180.0, per_mb_s=5.0, min_s=300.0, max_s=1200.0),
    )
    with _LO_SEM, tempfile.TemporaryDirectory(prefix="clickshift_lobatch_") as prof_tmp:
        root_tmp = Path(prof_tmp)
        user_dir = root_tmp / "user"
        stage_out = root_tmp / "out"
        user_dir.mkdir(parents=True, exist_ok=True)
        stage_out.mkdir(parents=True, exist_ok=True)
        (user_dir / "registrymodifications.xcu").write_text(_LO_XCU_HARDENED, encoding="utf-8")
        prof_uri = (root_tmp / "prof").resolve().as_uri()
        args = _lo_build_base_args(prof_uri, dst_ext, infilter, None)
        args += ["--outdir", str(stage_out)] + [str(s.resolve()) for s, _ in pairs]
        try:
            proc = _run_subprocess_job_tree(args, timeout=timeout_s)
            if proc.returncode != 0:
                err_msg = proc.stderr.decode(errors="replace")[:400]
        except Exception as exc:
            return ok_map, str(exc)
        for src_p, dst_p in pairs:
            produced = stage_out / (src_p.stem + ext_dot)
            if produced.exists() and produced.stat().st_size > 0:
                dst_p.parent.mkdir(parents=True, exist_ok=True)
                shutil.move(str(produced), str(dst_p))
                ok_map[src_p] = dst_p.exists()
    return ok_map, err_msg


def conv_libreoffice(src: Path, dst: Path) -> None:
    lo_convert(src, dst)


# ---- Microsoft Office COM (fastest & most faithful when Office is present) - #

_FILEFORMAT = {  # https://learn.microsoft.com/office/vba/api/wdwdformat etc.
    "docx": 12,   # wdFormatXMLDocument  (OOXML, Word 2007+)
    "pdf": 17,    # wdFormatPDF
    "xlsx": 51,   # xlOpenXMLWorkbook
    "pptx": 24,   # ppSaveAsOpenXMLPresentation
    "ppt": 1,     # ppSaveAsPresentation (PowerPoint)
    "odp": 35,    # ppSaveAsOpenDocumentPresentation (PowerPoint)
    "mht": 10,
    "html": 8,    # wdFormatHTML  (Word only)
    "rtf": 6,     # wdFormatRTF   (Word only)
    "txt": 2,     # wdFormatText  (Word only)
}
_WORD_ONLY_FMTS = {"html", "rtf", "txt"}
_OFFICE_EXE_NAMES = {
    "word": "winword.exe",
    "excel": "excel.exe",
    "powerpoint": "powerpnt.exe",
}


def _snapshot_process_pids(exe_name_lower: str) -> set[int]:
    """Return running PIDs matching ``exe_name_lower`` via Win32 Toolhelp32 (zero child shells)."""
    pids: set[int] = set()
    if not IS_WINDOWS or not exe_name_lower:
        return pids
    ctypes_mod: Any = _opt_import("ctypes")
    if ctypes_mod is None or not hasattr(ctypes_mod, "WinDLL"):
        return pids
    try:
        class PROCESSENTRY32W(ctypes_mod.Structure):
            _fields_ = [
                ("dwSize", ctypes_mod.c_uint32),
                ("cntUsage", ctypes_mod.c_uint32),
                ("th32ProcessID", ctypes_mod.c_uint32),
                ("th32DefaultHeapID", ctypes_mod.c_size_t),
                ("th32ModuleID", ctypes_mod.c_uint32),
                ("cntThreads", ctypes_mod.c_uint32),
                ("th32ParentProcessID", ctypes_mod.c_uint32),
                ("pcPriClassBase", ctypes_mod.c_long),
                ("dwFlags", ctypes_mod.c_uint32),
                ("szExeFile", ctypes_mod.c_wchar * 260),
            ]

        k32 = ctypes_mod.WinDLL("kernel32", use_last_error=True)
        k32.CreateToolhelp32Snapshot.argtypes = [ctypes_mod.c_uint32, ctypes_mod.c_uint32]
        k32.CreateToolhelp32Snapshot.restype = ctypes_mod.c_void_p
        k32.Process32FirstW.argtypes = [ctypes_mod.c_void_p, ctypes_mod.c_void_p]
        k32.Process32FirstW.restype = ctypes_mod.c_int
        k32.Process32NextW.argtypes = [ctypes_mod.c_void_p, ctypes_mod.c_void_p]
        k32.Process32NextW.restype = ctypes_mod.c_int
        k32.CloseHandle.argtypes = [ctypes_mod.c_void_p]
        k32.CloseHandle.restype = ctypes_mod.c_int
        TH32CS_SNAPPROCESS = 0x00000002
        snap = k32.CreateToolhelp32Snapshot(TH32CS_SNAPPROCESS, 0)
        if not snap or snap == ctypes_mod.c_void_p(-1).value:
            return pids
        try:
            pe = PROCESSENTRY32W()
            pe.dwSize = ctypes_mod.sizeof(PROCESSENTRY32W)
            ok = k32.Process32FirstW(snap, ctypes_mod.byref(pe))
            while ok:
                if str(pe.szExeFile).lower() == exe_name_lower:
                    pids.add(int(pe.th32ProcessID))
                ok = k32.Process32NextW(snap, ctypes_mod.byref(pe))
        finally:
            k32.CloseHandle(snap)
    except Exception:
        pass
    return pids


def _terminate_owned_pid(pid: Optional[int], expected_exe_lower: str) -> None:
    """Terminate ``pid`` ONLY if it still matches ``expected_exe_lower`` (never kills unrelated PIDs)."""
    if not IS_WINDOWS or not pid or pid <= 0 or pid == os.getpid():
        return
    if pid not in _snapshot_process_pids(expected_exe_lower):
        return
    ctypes_mod: Any = _opt_import("ctypes")
    if ctypes_mod is None or not hasattr(ctypes_mod, "WinDLL"):
        return
    try:
        k32 = ctypes_mod.WinDLL("kernel32", use_last_error=True)
        k32.OpenProcess.argtypes = [ctypes_mod.c_uint32, ctypes_mod.c_int, ctypes_mod.c_uint32]
        k32.OpenProcess.restype = ctypes_mod.c_void_p
        k32.TerminateProcess.argtypes = [ctypes_mod.c_void_p, ctypes_mod.c_uint]
        k32.TerminateProcess.restype = ctypes_mod.c_int
        k32.WaitForSingleObject.argtypes = [ctypes_mod.c_void_p, ctypes_mod.c_uint32]
        k32.WaitForSingleObject.restype = ctypes_mod.c_uint32
        k32.CloseHandle.argtypes = [ctypes_mod.c_void_p]
        k32.CloseHandle.restype = ctypes_mod.c_int
        PROCESS_TERMINATE = 0x0001
        SYNCHRONIZE = 0x00100000
        hproc = k32.OpenProcess(PROCESS_TERMINATE | SYNCHRONIZE, False, int(pid))
        if hproc:
            try:
                k32.TerminateProcess(hproc, 1)
                k32.WaitForSingleObject(hproc, 1500)
            finally:
                k32.CloseHandle(hproc)
    except Exception:
        pass


def _terminate_owned_pids(pids: Sequence[int] | set[int], expected_exe_lower: str) -> None:
    for p in list(pids):
        _terminate_owned_pid(p, expected_exe_lower)


def _hwnd_to_pid(hwnd: int) -> Optional[int]:
    """Resolve owning PID for a Win32 HWND via GetWindowThreadProcessId."""
    if not IS_WINDOWS or not hwnd:
        return None
    ctypes_mod: Any = _opt_import("ctypes")
    if ctypes_mod is None or not hasattr(ctypes_mod, "WinDLL"):
        return None
    try:
        u32 = ctypes_mod.WinDLL("user32", use_last_error=True)
        u32.GetWindowThreadProcessId.argtypes = [ctypes_mod.c_void_p, ctypes_mod.c_void_p]
        u32.GetWindowThreadProcessId.restype = ctypes_mod.c_uint32
        pid = ctypes_mod.c_uint32(0)
        u32.GetWindowThreadProcessId(ctypes_mod.c_void_p(int(hwnd)), ctypes_mod.byref(pid))
        return int(pid.value) if pid.value else None
    except Exception:
        return None


_WORD_PDF_WARN_SET = False


def _ensure_word_pdf_warning_disabled() -> None:
    """Suppress Word's invisible modal 'Word will now convert your PDF...' dialog via HKCU registry."""
    global _WORD_PDF_WARN_SET
    if _WORD_PDF_WARN_SET or not IS_WINDOWS or winreg is None:
        return
    if ("PYTEST_CURRENT_TEST" in os.environ or "pytest" in sys.modules) and os.environ.get("CLICKSHIFT_ALLOW_PYTEST_REGISTRY") != "1":
        _WORD_PDF_WARN_SET = True
        return
    try:
        base_key = r"Software\Microsoft\Office"
        versions: list[str] = []
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, base_key) as rk:
                i = 0
                while True:
                    try:
                        sub = winreg.EnumKey(rk, i)
                        if sub and sub[0].isdigit() and "." in sub:
                            versions.append(sub)
                        i += 1
                    except OSError:
                        break
        except OSError:
            versions = ["16.0"]
        if not versions:
            versions = ["16.0"]
        for ver in versions:
            opt_path = f"{base_key}\\{ver}\\Word\\Options"
            try:
                with winreg.CreateKeyEx(winreg.HKEY_CURRENT_USER, opt_path, 0, winreg.KEY_SET_VALUE) as ok:
                    winreg.SetValueEx(ok, "DisableConvertPdfWarning", 0, winreg.REG_DWORD, 1)
            except OSError:
                continue
        _WORD_PDF_WARN_SET = True
    except Exception:
        pass


class _OfficeStaWorker:
    """Dedicated STA thread keeping one Office COM application warm across files."""

    IDLE_TIMEOUT_S = 45.0
    CALL_TIMEOUT_S = 90.0
    MAX_JOBS_PER_INSTANCE = 30

    def __init__(self, app_name: str, progid: str) -> None:
        self.app_name = app_name
        self.progid = progid
        self._q: "queue.Queue" = queue.Queue()
        self._thread: Optional[threading.Thread] = None
        self._stop_ev: threading.Event = threading.Event()
        self._owned_pids: set[int] = set()
        self._owned_helpers: dict[str, set[int]] = {}
        self._lock = threading.Lock()

    @property
    def _owned_pid(self) -> Optional[int]:
        with self._lock:
            return max(self._owned_pids) if self._owned_pids else None

    @_owned_pid.setter
    def _owned_pid(self, value: Optional[int]) -> None:
        with self._lock:
            self._owned_pids = {int(value)} if value else set()

    def _ensure_thread(self) -> tuple[queue.Queue, threading.Event]:
        with self._lock:
            if self._thread is None or not self._thread.is_alive() or self._stop_ev.is_set():
                self._q = queue.Queue()
                self._stop_ev = threading.Event()
                q_local = self._q
                stop_local = self._stop_ev
                self._thread = threading.Thread(
                    target=self._loop,
                    args=(q_local, stop_local),
                    daemon=True,
                    name=f"clickshift-com-{self.app_name}",
                )
                self._thread.start()
            return self._q, self._stop_ev

    def submit(
        self,
        fn: Callable[[Any], None],
        timeout_s: Optional[float] = None,
        helper_exes: Sequence[str] = (),
    ) -> None:
        q_local, stop_local = self._ensure_thread()
        eff_timeout = float(timeout_s) if (timeout_s is not None and timeout_s > 0) else self.CALL_TIMEOUT_S
        pre_helpers: dict[str, set[int]] = {
            h.lower(): _snapshot_process_pids(h.lower()) for h in helper_exes if h
        }
        res_q: "queue.Queue[tuple[bool, Any]]" = queue.Queue(maxsize=1)
        cancel_ev = threading.Event()
        q_local.put((fn, res_q, cancel_ev))
        try:
            ok, payload = res_q.get(timeout=eff_timeout)
        except queue.Empty as exc:
            # Mark cancelled BEFORE terminating PIDs so detached STA thread NEVER retries & respawns zombies!
            cancel_ev.set()
            stop_local.set()
            with self._lock:
                if self._stop_ev is stop_local:
                    self._thread = None
                pids_to_kill = set(self._owned_pids)
                self._owned_pids.clear()
                helpers_to_kill: dict[str, set[int]] = {k: set(v) for k, v in self._owned_helpers.items()}
                self._owned_helpers.clear()
            for h_exe, pre_set in pre_helpers.items():
                new_h = _snapshot_process_pids(h_exe) - pre_set
                if new_h:
                    helpers_to_kill.setdefault(h_exe, set()).update(new_h)
            if pids_to_kill:
                _terminate_owned_pids(pids_to_kill, _OFFICE_EXE_NAMES.get(self.app_name, ""))
            for h_exe, h_pids in helpers_to_kill.items():
                if h_pids:
                    _terminate_owned_pids(h_pids, h_exe)
            raise TimeoutError(
                f"{self.progid} COM automation timed out after {int(eff_timeout)}s"
            ) from exc
        if pre_helpers:
            with self._lock:
                for h_exe, pre_set in pre_helpers.items():
                    new_h = _snapshot_process_pids(h_exe) - pre_set
                    if new_h:
                        self._owned_helpers.setdefault(h_exe, set()).update(new_h)
        if not ok:
            raise payload

    def shutdown(self, wait_timeout: float = 3.0) -> None:
        th: Optional[threading.Thread] = None
        with self._lock:
            self._stop_ev.set()
            if self._thread and self._thread.is_alive():
                th = self._thread
                self._q.put(None)
                self._thread = None
            pids_snap = set(self._owned_pids)
            helpers_snap = {k: set(v) for k, v in self._owned_helpers.items()}
        if th is not None and th is not threading.current_thread():
            th.join(timeout=wait_timeout)
        with self._lock:
            rem_pids = set(self._owned_pids) | pids_snap
            self._owned_pids.clear()
            rem_helpers = {k: set(v) for k, v in self._owned_helpers.items()}
            for k, v in helpers_snap.items():
                rem_helpers.setdefault(k, set()).update(v)
            self._owned_helpers.clear()
        if rem_pids:
            _terminate_owned_pids(rem_pids, _OFFICE_EXE_NAMES.get(self.app_name, ""))
        for h_exe, h_pids in rem_helpers.items():
            if h_pids:
                _terminate_owned_pids(h_pids, h_exe)

    def _spawn_app(self) -> tuple[Any, set[int]]:
        exe_lower = _OFFICE_EXE_NAMES.get(self.app_name, "")
        pre_pids = _snapshot_process_pids(exe_lower) if exe_lower else set()
        win32_client: Any = importlib.import_module("win32com.client")
        app = win32_client.DispatchEx(self.progid)
        owned_pids: set[int] = set()
        # 1. Direct HWND -> PID lookup (exact even if user already has Office open)
        for hwnd_attr in ("Hwnd", "HWND"):
            try:
                hv = int(getattr(app, hwnd_attr, 0) or 0)
                if hv:
                    hp = _hwnd_to_pid(hv)
                    if hp and hp not in pre_pids:
                        owned_pids.add(hp)
            except Exception:
                pass
        # 2. Capture ALL newly spawned Click-to-Run / DcomLaunch PIDs (strictly excluding pre_pids!)
        if exe_lower:
            new_pids: set[int] = set()
            for _ in range(5):
                post_pids = _snapshot_process_pids(exe_lower)
                new_pids = post_pids - pre_pids
                if new_pids:
                    break
                time.sleep(0.05)
            if new_pids:
                open_count = 0
                try:
                    if self.app_name == "powerpoint":
                        open_count = int(app.Presentations.Count)
                    elif self.app_name == "word":
                        open_count = int(app.Documents.Count)
                    elif self.app_name == "excel":
                        open_count = int(app.Workbooks.Count)
                except Exception:
                    open_count = 0
                if open_count == 0 or not pre_pids:
                    owned_pids.update(new_pids)
        with self._lock:
            self._owned_pids.update(owned_pids)
        if self.app_name == "powerpoint":
            attrs: tuple[tuple[str, Any], ...] = (("DisplayAlerts", 1),)
        else:
            attrs = (("Visible", False), ("DisplayAlerts", 0), ("ScreenUpdating", False))
        for attr, val in attrs:
            try:
                setattr(app, attr, val)
            except Exception:
                pass
        if self.app_name == "word":
            try:
                app.Options.ConfirmConversions = False
            except Exception:
                pass
        if _office_disable_macros_enabled():
            try:
                app.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
            except Exception:
                pass
        return app, owned_pids

    def _quit_app(self, app_ref: Any, owned_pids: Optional[set[int]] = None) -> None:
        with self._lock:
            pids = set(owned_pids or ()) | set(self._owned_pids)
            self._owned_pids.difference_update(pids)
            helpers = {k: set(v) for k, v in self._owned_helpers.items()}
            self._owned_helpers.clear()
        # Accept either a single-element list [app] (so the caller holds zero extra COM refs) or raw app
        if isinstance(app_ref, list):
            app = app_ref.pop() if app_ref else None
        else:
            app = app_ref
        app_ref = None
        if app is not None:
            try:
                if self.app_name == "word":
                    app.Quit(SaveChanges=0)
                else:
                    app.Quit()
            except Exception:
                pass
        # Drop the final COM proxy reference BEFORE polling process exit (COM refcount keeps Office alive!)
        app = None
        gc.collect()
        exe_lower = _OFFICE_EXE_NAMES.get(self.app_name, "")
        if pids and exe_lower:
            for _ in range(10):
                alive = pids & _snapshot_process_pids(exe_lower)
                if not alive:
                    break
                time.sleep(0.1)
            else:
                _terminate_owned_pids(pids, exe_lower)
        for h_exe, h_pids in helpers.items():
            if not h_pids:
                continue
            for _ in range(3):
                if not (h_pids & _snapshot_process_pids(h_exe)):
                    break
                time.sleep(0.1)
            else:
                _terminate_owned_pids(h_pids, h_exe)

    @staticmethod
    def _is_rpc_disconnect(exc: BaseException) -> bool:
        hr = getattr(exc, "hresult", None)
        if hr in (-2147023174, -2147417848, -2147418111, -2147220995, -2147023170, -2147417846):
            return True
        msg = str(exc).upper()
        return "RPC" in msg or "SERVER_UNAVAILABLE" in msg or "DISCONNECTED" in msg

    def _loop(self, q_local: "queue.Queue", stop_local: threading.Event) -> None:
        pythoncom: Any = importlib.import_module("pythoncom")
        pythoncom.CoInitialize()
        app_box: list[Any] = []
        local_pids: set[int] = set()
        jobs_on_app = 0
        try:
            while not stop_local.is_set():
                try:
                    item = q_local.get(timeout=self.IDLE_TIMEOUT_S)
                except queue.Empty:
                    self._quit_app(app_box, local_pids)
                    local_pids.clear()
                    jobs_on_app = 0
                    continue
                if item is None or stop_local.is_set():
                    break
                fn, res_q, cancel_ev = item
                if cancel_ev.is_set() or stop_local.is_set():
                    continue
                try:
                    if not app_box or jobs_on_app >= self.MAX_JOBS_PER_INSTANCE:
                        if app_box:
                            self._quit_app(app_box, local_pids)
                            local_pids.clear()
                            jobs_on_app = 0
                        new_app, local_pids = self._spawn_app()
                        app_box.append(new_app)
                        del new_app
                    try:
                        fn(app_box[0])
                        jobs_on_app += 1
                    except Exception as first_exc:
                        if cancel_ev.is_set() or stop_local.is_set() or not self._is_rpc_disconnect(first_exc):
                            raise
                        self._quit_app(app_box, local_pids)
                        local_pids.clear()
                        jobs_on_app = 0
                        if cancel_ev.is_set() or stop_local.is_set():
                            raise
                        new_app, local_pids = self._spawn_app()
                        app_box.append(new_app)
                        del new_app
                        fn(app_box[0])
                        jobs_on_app += 1
                    if not cancel_ev.is_set():
                        res_q.put((True, None))
                except Exception as exc:
                    if cancel_ev.is_set() or stop_local.is_set() or self._is_rpc_disconnect(exc):
                        self._quit_app(app_box, local_pids)
                        local_pids.clear()
                        jobs_on_app = 0
                    if not cancel_ev.is_set():
                        res_q.put((False, exc))
                    if cancel_ev.is_set() or stop_local.is_set():
                        break
        finally:
            self._quit_app(app_box, local_pids)
            local_pids.clear()
            pythoncom.CoUninitialize()


class _OfficeComPool:
    def __init__(self) -> None:
        self._workers: dict[str, _OfficeStaWorker] = {}
        self._lock = threading.Lock()

    def run(self, app_name: str, progid: str, fn: Callable[[Any], None],
            timeout_s: Optional[float] = None,
            helper_exes: Sequence[str] = ()) -> None:
        with self._lock:
            w = self._workers.get(app_name)
            if w is None:
                w = _OfficeStaWorker(app_name, progid)
                self._workers[app_name] = w
        w.submit(fn, timeout_s=timeout_s, helper_exes=helper_exes)

    def shutdown(self) -> None:
        with self._lock:
            workers = list(self._workers.values())
            self._workers.clear()
        for w in workers:
            w.shutdown()


_OFFICE_POOL = _OfficeComPool()
atexit.register(_OFFICE_POOL.shutdown)


_RELS_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
_RTF_UNSAFE_RE = re.compile(
    br"(?is)(?:\\\*\\template\b|\\template\b|\bDDEAUTO\b|\bINCLUDETEXT\b)"
)
_OFFICE_ALLOWED_DST = set(_FILEFORMAT) | {"doc", "xls", "ppt", "odt", "ods", "odp", "csv"}


def _office_disable_macros_enabled() -> bool:
    try:
        from . import monitor
        return bool(monitor.load_config().get("office_disable_macros", True))
    except Exception:
        return True


def _is_unsafe_external_rel(rel_type: str, target: str) -> bool:
    t = (target or "").strip()
    tl = t.lower()
    if t.startswith(("\\\\", "//")) or tl.startswith("file:"):
        return True
    return not rel_type.lower().endswith("/hyperlink")


def _sanitize_ooxml_for_com(src: Path, tmp_dir: Any) -> Path:
    """Strip external templates/links from OOXML `.rels` before opening in Office COM."""
    if src.suffix.lower() not in (".docx", ".xlsx", ".pptx"):
        return src
    rewrites: dict[str, bytes] = {}
    try:
        zin = zipfile.ZipFile(src, "r")
    except (zipfile.BadZipFile, OSError):
        return src
    with zin:
        infos = zin.infolist()
        if len(infos) > _MAX_ZIP_ENTRIES:
            raise ValueError("OOXML archive exceeds maximum entry count")
        for info in infos:
            if not info.filename.lower().endswith(".rels"):
                continue
            raw = _zip_read_bounded(zin, info.filename, 32 * 1024 * 1024)
            root = _safe_xml_fromstring(raw)
            kept: list[ET.Element] = []
            changed = False
            for rel in root:
                if (
                    (rel.get("TargetMode") or "").strip().lower() == "external"
                    and _is_unsafe_external_rel(rel.get("Type") or "", rel.get("Target") or "")
                ):
                    changed = True
                else:
                    kept.append(rel)
            if changed:
                root[:] = kept
                ET.register_namespace("", _RELS_NS)
                rewrites[info.filename] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
        if not rewrites:
            return src
        out_dir = tmp_dir() if callable(tmp_dir) else Path(tmp_dir)
        sanitized = out_dir / src.name
        total_copied = 0
        with zipfile.ZipFile(sanitized, "w", zipfile.ZIP_DEFLATED, allowZip64=True) as zout:
            for info in infos:
                if info.filename in rewrites:
                    payload = rewrites[info.filename]
                    total_copied += len(payload)
                    zout.writestr(info, payload)
                else:
                    total_copied += _zip_copy_member_bounded(zin, zout, info, _MAX_ZIP_ENTRY_BYTES)
                if total_copied > _MAX_ZIP_TOTAL_BYTES:
                    raise ValueError("OOXML archive exceeded cumulative decompressed size limit")
    return sanitized


def _check_rtf_for_com(src: Path) -> None:
    if src.suffix.lower() != ".rtf":
        return
    try:
        chunk_bytes = 1024 * 1024
        overlap = b""
        with open(src, "rb") as fh:
            while True:
                chunk = fh.read(chunk_bytes)
                if not chunk:
                    break
                buf = overlap + chunk
                if _RTF_UNSAFE_RE.search(buf):
                    raise RuntimeError("Refusing unsafe external template/DDE reference in RTF via Office COM")
                overlap = buf[-64:]
    except RuntimeError:
        raise
    except OSError:
        return


def conv_office_com(src: Path, dst: Path) -> None:
    if not IS_WINDOWS:
        raise RuntimeError("Office COM requires Windows")
    ext = dst.suffix.lstrip(".").lower()
    if ext not in _OFFICE_ALLOWED_DST:
        raise RuntimeError(f"Unsupported Office COM target extension: .{ext}")
    s_in = src.suffix.lstrip(".").lower()
    if s_in in ((OFFICE_SHEET_IN - {"txt"}) | {"tsv"}) and ext in ("xlsx", "pdf", "csv", "xls"):
        if "excel" in BACKENDS.office_app or s_in not in ("csv", "tsv") or ext != "pdf":
            app_name = "excel"
        else:
            app_name = "word"
    elif s_in in OFFICE_SLIDE_IN and ext in ("pptx", "pdf", "ppt", "odp"):
        app_name = "powerpoint"
    else:
        app_name = "word"
    progid = BACKENDS.office_app.get(app_name)
    if not progid:
        raise RuntimeError(f"Microsoft {app_name.title()} not installed")
    _check_rtf_for_com(src)
    try:
        src_bytes = src.stat().st_size
    except OSError:
        src_bytes = 0
    com_timeout_s = _scaled_backend_timeout(
        src_bytes, base_s=90.0, per_mb_s=4.5, min_s=_OfficeStaWorker.CALL_TIMEOUT_S, max_s=900.0
    )
    if app_name == "word" and s_in in ("html", "htm") and src_bytes > 2 * 1024 * 1024:
        com_timeout_s = min(com_timeout_s, 45.0)
    if app_name == "word" and s_in == "pdf":
        _ensure_word_pdf_warning_disabled()
        # Guard against multi-hundred-page PDF textbooks stalling Word COM PDF reflow
        if BACKENDS.pymupdf:
            try:
                _fdoc = _import_fitz().open(str(src))
                try:
                    if len(_fdoc) > 150:
                        raise RuntimeError(f"PDF has {len(_fdoc)} pages; skipping Word COM PDF reflow (>150 pages)")
                finally:
                    _fdoc.close()
            except RuntimeError:
                raise
            except Exception:
                pass
        com_timeout_s = min(com_timeout_s, 45.0 if src_bytes <= 5 * 1024 * 1024 else 90.0)
    wanted = Path(dst)
    wanted.parent.mkdir(parents=True, exist_ok=True)
    if wanted.exists():
        wanted = _unique(wanted)
    stage_target = wanted.parent / f".~clickshift-com-{uuid.uuid4().hex[:8]}{wanted.suffix}"
    dst_abs = str(stage_target.resolve())
    disable_macros = _office_disable_macros_enabled()

    tmp_obj: Optional[tempfile.TemporaryDirectory] = None

    def _lazy_tmp_dir() -> Path:
        nonlocal tmp_obj
        if tmp_obj is None:
            tmp_obj = tempfile.TemporaryDirectory(prefix="clickshift_com_")
        return Path(tmp_obj.name)

    try:
        safe_src = _sanitize_ooxml_for_com(src.resolve(), _lazy_tmp_dir)
        # Stage UTF-8 CSV/TSV with UTF-8 BOM so Excel decodes Arabic & Unicode instead of Windows-1252 mojibake
        if app_name == "excel" and s_in in ("csv", "tsv"):
            try:
                raw_csv = safe_src.read_bytes()
                if (
                    raw_csv
                    and not raw_csv.startswith((b"\xef\xbb\xbf", b"\xff\xfe", b"\xfe\xff"))
                    and any(b >= 0x80 for b in raw_csv)
                ):
                    raw_csv.decode("utf-8")
                    bom_path = _lazy_tmp_dir() / safe_src.name
                    bom_path.write_bytes(b"\xef\xbb\xbf" + raw_csv)
                    safe_src = bom_path
            except Exception:
                pass
        src_abs = str(safe_src.resolve())

        def _do_convert(app: Any) -> None:
            if disable_macros:
                try:
                    app.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
                except Exception:
                    pass
            if app_name == "word":
                try:
                    app.DisplayAlerts = 0  # wdAlertsNone
                    app.Options.ConfirmConversions = False
                except Exception:
                    pass
                doc = app.Documents.Open(
                    src_abs,
                    ConfirmConversions=False,
                    ReadOnly=True,
                    AddToRecentFiles=False,
                    Visible=False,
                    NoEncodingDialog=True,
                )
                try:
                    fmt = _FILEFORMAT.get(ext)
                    if ext == "pdf":
                        doc.ExportAsFixedFormat(dst_abs, 17)  # wdExportFormatPDF
                    elif ext == "txt":
                        # Positional SaveAs2(wdFormatEncodedText=7, Encoding=65001 UTF-8) preserves Arabic & Unicode cleanly
                        try:
                            doc.SaveAs2(dst_abs, 7, False, "", False, "", False, False, False, False, False, 65001)
                        except Exception:
                            txt_u = str(doc.Content.Text or "").replace("\r\x07", "\n").replace("\x07", "\t").replace("\r", "\n")
                            Path(dst_abs).write_text(txt_u, encoding="utf-8-sig")
                    elif ext in ("html", "htm"):
                        try:
                            doc.WebOptions.Encoding = 65001  # msoEncodingUTF8
                        except Exception:
                            pass
                        doc.SaveAs2(dst_abs, FileFormat=8)
                    elif fmt is not None:
                        doc.SaveAs2(dst_abs, FileFormat=fmt)
                    else:
                        doc.SaveAs2(dst_abs)
                finally:
                    doc.Close(SaveChanges=False)
            elif app_name == "excel":
                wb = app.Workbooks.Open(src_abs, UpdateLinks=0, ReadOnly=True, IgnoreReadOnlyRecommended=True)
                try:
                    if ext == "pdf":
                        # Auto-fit columns and fit wide CSV/sheet tables to 1 page wide so headers never clip or turn into #######
                        try:
                            for ws in wb.Worksheets:
                                ur = ws.UsedRange
                                ncols_u = int(getattr(getattr(ur, "Columns", None), "Count", 0) or 0)
                                ws.Columns.AutoFit()
                                if s_in in ("csv", "tsv") or ncols_u >= 6:
                                    ps = ws.PageSetup
                                    if ncols_u >= 6:
                                        ps.Orientation = 2  # xlLandscape
                                    ps.Zoom = False
                                    ps.FitToPagesWide = 1
                                    ps.FitToPagesTall = False
                        except Exception:
                            pass
                        wb.ExportAsFixedFormat(0, dst_abs)  # xlTypePDF = 0
                    else:
                        wb.SaveAs(dst_abs, FileFormat=_FILEFORMAT.get(ext, 51))
                finally:
                    wb.Close(SaveChanges=False)
            else:  # powerpoint
                try:
                    app.DisplayAlerts = 1  # ppAlertsNone
                except Exception:
                    pass
                pres = app.Presentations.Open(src_abs, ReadOnly=-1, Untitled=0, WithWindow=0)
                try:
                    if ext == "pdf":
                        pres.SaveAs(dst_abs, 32)  # ppSaveAsPDF
                    else:
                        pres.SaveAs(dst_abs, _FILEFORMAT.get(ext, 24))
                finally:
                    try:
                        pres.Close()
                    except Exception:
                        pass

        helper_exes = ("pdfreflow.exe",) if (app_name == "word" and s_in == "pdf") else ()
        _OFFICE_POOL.run(app_name, progid, _do_convert, timeout_s=com_timeout_s, helper_exes=helper_exes)
    except Exception:
        try:
            stage_target.unlink(missing_ok=True)
        except OSError:
            pass
        raise
    finally:
        if tmp_obj is not None:
            try:
                tmp_obj.cleanup()
            except OSError:
                shutil.rmtree(tmp_obj.name, ignore_errors=True)
    out_file = Path(dst_abs)
    if not out_file.exists():
        raise RuntimeError("Office COM produced no output")
    if out_file != wanted.resolve():
        out_file.replace(wanted)


# ---- pdf2docx + PyMuPDF/pypdf fallbacks (PDF -> DOCX) ---------------------- #

def conv_pdf2docx(src: Path, dst: Path) -> None:
    _ensure_stdio()
    _patch_pdf2docx_compat()
    # Fast pre-flight: pdf2docx does not support scanned/zero-text PDFs or Arabic RTL scripts
    if BACKENDS.pymupdf:
        try:
            _fdoc = _import_fitz().open(str(src))
            try:
                n_pg = len(_fdoc)
                if n_pg == 0:
                    raise RuntimeError("PDF has 0 pages")
                sample_idxs = sorted({0, n_pg // 2, max(0, n_pg - 1)}) if n_pg >= 3 else list(range(n_pg))
                sample_txt = "\n".join((_fdoc[i].get_text("text") or "") for i in sample_idxs)
                word_cnt = len(re.findall(r"\w{2,}", sample_txt))
                if word_cnt < 5 and n_pg >= 3:
                    raise RuntimeError("pdf2docx skipped: scanned/image-only PDF (routing to Word/PyMuPDF fallback)")
                ar_cnt = len(re.findall(r"[\u0600-\u06FF\uFE70-\uFEFF]", sample_txt))
                if ar_cnt >= 25 and ar_cnt / max(1, len(sample_txt)) >= 0.15:
                    raise RuntimeError("pdf2docx skipped: Arabic/RTL PDF (routing to Word COM / Unicode fallback)")
            finally:
                _fdoc.close()
        except RuntimeError:
            raise
        except Exception:
            pass
    pdf2docx_mod: Any = importlib.import_module("pdf2docx")
    cv = pdf2docx_mod.Converter(str(src))
    try:
        cv.convert(str(dst), start=0, end=None)
    finally:
        cv.close()
    if not dst.exists() or dst.stat().st_size == 0:
        raise RuntimeError("pdf2docx produced no output file")
    has_content = _postprocess_pdf2docx(dst)
    if has_content is False:
        dst.unlink(missing_ok=True)
        raise RuntimeError("pdf2docx produced an empty DOCX (likely scanned PDF)")
    # Fallback emptiness check only if XML postprocess could not inspect word/document.xml
    if has_content is None and BACKENDS.python_docx:
        try:
            if dst.stat().st_size < 16 * 1024 * 1024:
                docx: Any = importlib.import_module("docx")
                d = docx.Document(str(dst))
                if not (any(p.text.strip() for p in d.paragraphs) or d.tables or d.inline_shapes):
                    dst.unlink(missing_ok=True)
                    raise RuntimeError("pdf2docx produced an empty DOCX (likely scanned PDF)")
        except RuntimeError:
            raise
        except Exception:
            pass


_PYPDF_PARA_RE = re.compile(r"\n\s*\n")
_WR_HEAD_RE = re.compile(r"^(#{1,6})\s+(.*)$")
_WR_BULLET_RE = re.compile(r"^\s*[-*+]\s+")
_WR_NUM_RE = re.compile(r"^\s*\d+[.)]\s+")
_WR_QUOTE_RE = re.compile(r"^>\s?")
_RICH_MD_RE = re.compile(r"(\*\*[^*\n]+\*\*|`[^`\n]+`)")
_EPUB_SCRIPT_RE = re.compile(r"(?is)<script\b[^>]*>.*?</script>|<style\b[^>]*>.*?</style>")
_EPUB_BREAK_RE = re.compile(r"(?i)</(p|div|h[1-6]|li|br)>")
_EPUB_TAG_RE = re.compile(r"(?s)<[^>]+>")
_EPUB_WS_RE = re.compile(r"[ \t]+")
_EPUB_NL_RE = re.compile(r"\n\s*\n+")


def _adaptive_scan_dpi(page: Any, target_dpi: int = 200, max_pixels: int = 24_000_000) -> int:
    """Compute scan/raster DPI bounded by ``max_pixels`` so oversized pages never spike RAM."""
    w_in = max(0.1, float(page.rect.width) / 72.0)
    h_in = max(0.1, float(page.rect.height) / 72.0)
    est_px = (w_in * target_dpi) * (h_in * target_dpi)
    if est_px <= max_pixels:
        return target_dpi
    scaled = int((max_pixels / (w_in * h_in)) ** 0.5)
    return max(72, min(target_dpi, scaled))


def conv_pdf_to_docx_pymupdf(src: Path, dst: Path) -> None:
    """High-reliability PDF -> DOCX via PyMuPDF (fitz) + python-docx.

    Preserves headings, bold/italic text runs, and embedded images; if a page
    is scanned (image-only with no text), renders the page into the Word
    document using adaptive-DPI JPEG so large scanned PDFs stay fast and compact.
    """
    fitz: Any = _import_fitz()
    docx: Any = importlib.import_module("docx")
    docx_shared: Any = importlib.import_module("docx.shared")
    Inches = docx_shared.Inches
    Pt = docx_shared.Pt

    pdf = fitz.open(str(src))
    if len(pdf) == 0:
        pdf.close()
        raise RuntimeError("PDF has 0 pages")
    doc = docx.Document()
    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(11)
    text_flags = getattr(fitz, "TEXTFLAGS_DICT", 0) & ~getattr(fitz, "TEXT_PRESERVE_IMAGES", 0)
    total_pages = len(pdf)

    try:
        for page_idx, page in enumerate(pdf):
            _report_subprogress(page_idx + 1, total_pages, f"Page {page_idx + 1} of {total_pages}")
            if page_idx > 0:
                doc.add_page_break()
            pdict = page.get_text("dict", flags=text_flags) if text_flags else page.get_text("dict")
            blocks = pdict.get("blocks", []) if isinstance(pdict, dict) else []
            wrote_any_text = False
            for b in blocks:
                if b.get("type") == 0:  # text block
                    for line in b.get("lines", []):
                        spans = line.get("spans", [])
                        if not spans:
                            continue
                        line_text = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]", "", "".join(s.get("text", "") for s in spans)).strip()
                        if not line_text:
                            continue
                        wrote_any_text = True
                        max_size = max((float(s.get("size", 11.0)) for s in spans), default=11.0)
                        if max_size >= 18.0:
                            doc.add_heading(line_text, level=1)
                        elif max_size >= 14.5:
                            doc.add_heading(line_text, level=2)
                        else:
                            p = doc.add_paragraph()
                            runs_buf: list[tuple[bool, bool, list[str]]] = []
                            for s in spans:
                                txt = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]", "", s.get("text", ""))
                                if not txt:
                                    continue
                                flags = int(s.get("flags", 0))
                                font_name = (s.get("font") or "").lower()
                                is_b = bool((flags & 16) or "bold" in font_name)
                                is_i = bool((flags & 2) or "italic" in font_name or "oblique" in font_name)
                                if runs_buf and runs_buf[-1][0] == is_b and runs_buf[-1][1] == is_i:
                                    runs_buf[-1][2].append(txt)
                                else:
                                    runs_buf.append((is_b, is_i, [txt]))
                            for is_b, is_i, parts in runs_buf:
                                r = p.add_run("".join(parts))
                                if is_b:
                                    r.bold = True
                                if is_i:
                                    r.italic = True
            # If the page had no extractable text (e.g. scanned page), embed rendered page image
            if not wrote_any_text:
                scan_dpi = _adaptive_scan_dpi(page, target_dpi=200, max_pixels=20_000_000)
                pix = page.get_pixmap(dpi=scan_dpi, alpha=False)
                try:
                    img_bytes = pix.tobytes("jpeg", jpg_quality=90)
                except TypeError:
                    img_bytes = pix.tobytes("jpeg")
                with io.BytesIO(img_bytes) as bio:
                    doc.add_picture(bio, width=Inches(6.2))
            else:
                # Also preserve embedded raster figures/charts on text pages (bounded & deduped per page)
                seen_page_xrefs: set[int] = set()
                for img_t in page.get_images(full=True)[:6]:
                    xref = int(img_t[0])
                    if xref in seen_page_xrefs:
                        continue
                    seen_page_xrefs.add(xref)
                    try:
                        img_info = pdf.extract_image(xref)
                        blob = img_info.get("image") if isinstance(img_info, dict) else None
                        iw = int(img_info.get("width", 0) or 0) if isinstance(img_info, dict) else 0
                        ih = int(img_info.get("height", 0) or 0) if isinstance(img_info, dict) else 0
                        if not blob or iw < 32 or ih < 32:
                            continue
                        stream = _normalize_image_stream(blob)
                        if stream is not None:
                            w_in = min(5.8, max(1.2, iw / 110.0))
                            doc.add_picture(stream, width=Inches(w_in))
                    except Exception:
                        continue
    finally:
        pdf.close()
    doc.save(str(dst))


def conv_pdf_to_docx_pypdf(src: Path, dst: Path) -> None:
    """Pure-Python fallback PDF -> DOCX via pypdf + python-docx."""
    pypdf_mod: Any = importlib.import_module("pypdf")
    docx: Any = importlib.import_module("docx")
    docx_shared: Any = importlib.import_module("docx.shared")
    PdfReader = pypdf_mod.PdfReader
    Pt = docx_shared.Pt

    reader = PdfReader(str(src), strict=True)
    if len(reader.pages) == 0:
        raise RuntimeError("PDF has 0 pages")
    doc = docx.Document()
    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(11)
    wrote_any = False
    for idx, page in enumerate(reader.pages):
        if idx > 0:
            doc.add_page_break()
        txt = (page.extract_text() or "").strip()
        if txt:
            wrote_any = True
            for para in _PYPDF_PARA_RE.split(txt):
                clean = para.strip()
                if clean:
                    doc.add_paragraph(clean)
    if not wrote_any:
        raise RuntimeError("pypdf extracted no text from PDF")
    doc.save(str(dst))


# ---- Pillow image pipeline (C-speed) --------------------------------------- #

_IMG_QUALITY = {"jpg": 95, "jpeg": 95, "webp": 95, "avif": 60, "heic": 60,
                "jxl": 90, "tiff": 90, "png": None}
_MAX_SAFE_IMAGE_PIXELS = 400_000_000  # 400 MP: supports 150 MB posters/blueprints while blocking gigapixel bombs
_WEBP_MAX_SIDE = 16_383
_PIL_PIXEL_LOCK = threading.Lock()


@contextlib.contextmanager
def _allow_large_images(Image: Any):
    """Raise Pillow's decompression ceiling safely up to ``_MAX_SAFE_IMAGE_PIXELS``."""
    with _PIL_PIXEL_LOCK:
        prev = getattr(Image, "MAX_IMAGE_PIXELS", None)
        if prev is not None and prev < _MAX_SAFE_IMAGE_PIXELS:
            Image.MAX_IMAGE_PIXELS = _MAX_SAFE_IMAGE_PIXELS
    try:
        yield
    finally:
        pass


def _exif_orientation(im: Any) -> int:
    try:
        exif = im.getexif()
        return int(exif.get(274, 1)) if exif else 1
    except Exception:
        return 1


def conv_pillow(src: Path, dst: Path) -> None:
    Image: Any = importlib.import_module("PIL.Image")
    ext = dst.suffix.lstrip(".").lower()
    if ext == "jpg":
        ext = "jpeg"
    with _allow_large_images(Image), Image.open(src) as im_orig:
        if _exif_orientation(im_orig) != 1:
            ImageOps: Any = importlib.import_module("PIL.ImageOps")
            im = ImageOps.exif_transpose(im_orig) or im_orig
        else:
            im = im_orig
        if ext == "ico" and (im.width > 256 or im.height > 256):
            im = im.copy()
            im.thumbnail((256, 256), Image.LANCZOS)
        elif ext == "webp" and (im.width > _WEBP_MAX_SIDE or im.height > _WEBP_MAX_SIDE):
            scale = _WEBP_MAX_SIDE / float(max(im.width, im.height))
            nw = max(1, min(_WEBP_MAX_SIDE, int(round(im.width * scale))))
            nh = max(1, min(_WEBP_MAX_SIDE, int(round(im.height * scale))))
            im = im.resize((nw, nh), Image.LANCZOS)
        if ext in ("jpeg", "bmp") and (
            im.mode in ("RGBA", "LA", "PA")
            or (im.mode == "P" and "transparency" in getattr(im, "info", {}))
        ):
            rgba = im.convert("RGBA")
            bg = Image.new("RGBA", rgba.size, (255, 255, 255, 255))
            im = Image.alpha_composite(bg, rgba).convert("RGB")
        elif ext in ("jpeg", "bmp") and im.mode not in ("RGB", "L"):
            im = im.convert("RGB")
        elif ext == "ico" and im.mode not in ("RGBA", "RGB"):
            im = im.convert("RGBA")
        save_kw: dict[str, Any] = {}
        q = _IMG_QUALITY.get(ext)
        if q is not None and ext in ("jpeg", "webp"):
            save_kw["quality"] = q
        if ext == "ico":
            # Always include exact (im.width, im.height) frame so Pillow never drops the max resolution on non-square or tiny images
            ico_sizes = [(im.width, im.height)]
            if im.width == im.height:
                for s_cand in (128, 64, 48, 32, 16):
                    if s_cand < im.width:
                        ico_sizes.append((s_cand, s_cand))
            save_kw["sizes"] = ico_sizes
        if ext == "webp":
            src_suf = src.suffix.lstrip(".").lower()
            is_palette_or_icon = (
                src_suf in ("gif", "ico", "bmp") or getattr(im_orig, "mode", "") == "P"
            )
            if is_palette_or_icon and (im.width * im.height) <= 4_000_000:
                save_kw["lossless"] = True
                save_kw["method"] = 4
            else:
                save_kw["method"] = 4 if (im.width * im.height) <= 25_000_000 else 2
        if ext in ("tif", "tiff"):
            save_kw["compression"] = "tiff_adobe_deflate"
        if ext == "png" and (im.width * im.height) <= 16_000_000:
            save_kw["optimize"] = True
        if ext == "jpeg":
            save_kw["subsampling"] = 0     # 4:4:4 = maximum fidelity
            exif_bytes = im.info.get("exif", b"")
            if exif_bytes:
                save_kw["exif"] = exif_bytes
        im.save(dst, **save_kw)


# ---- Text-family conversions ----------------------------------------------- #

def _detect_text_encoding(path: Path) -> str:
    """Detect text file encoding from a 64 KiB header sample in O(1) RAM."""
    try:
        with open(path, "rb") as fh:
            sample = fh.read(65_536)
    except OSError:
        return "utf-8"
    if not sample:
        return "utf-8"
    if sample.startswith(b"\xef\xbb\xbf"):
        return "utf-8-sig"
    if sample.startswith((b"\xff\xfe", b"\xfe\xff")):
        return "utf-16"
    try:
        sample.decode("utf-8")
        return "utf-8"
    except UnicodeDecodeError as exc:
        # Multibyte UTF-8 split right at the 64 KiB sample boundary is still valid UTF-8
        if len(sample) == 65_536 and exc.start >= 65_532:
            try:
                sample[: exc.start].decode("utf-8")
                return "utf-8"
            except UnicodeDecodeError:
                pass
    if BACKENDS.chardet:
        try:
            chardet: Any = importlib.import_module("chardet")
            guess = chardet.detect(sample)
            enc = guess.get("encoding")
            if enc:
                b"x".decode(enc)
                return str(enc)
        except Exception:
            pass
    return "utf-8"


def _read_text_auto(path: Path) -> tuple[str, str]:
    enc = _detect_text_encoding(path)
    raw = path.read_bytes()
    if not raw:
        return "", enc
    try:
        return raw.decode(enc), enc
    except (UnicodeDecodeError, LookupError):
        return raw.decode("utf-8", errors="replace"), "utf-8"


def _stream_tell_bytes(rfh: Any, fallback_pos: int, max_bytes: int) -> int:
    """Return accurate byte offset of a text reader (handling UTF-16 and multi-byte UTF-8)."""
    buf = getattr(rfh, "buffer", None)
    if buf is not None:
        try:
            return min(max_bytes, max(0, int(buf.tell())))
        except Exception:
            pass
    return min(max_bytes, max(0, fallback_pos))


def _html_to_markdown(raw_html: str) -> str:
    """Convert HTML into clean GitHub-Flavored Markdown/text (stripping <style>/<script>/base64 bloat)."""
    from html.parser import HTMLParser

    class _Parser(HTMLParser):
        def __init__(self) -> None:
            super().__init__(convert_charrefs=True)
            self.parts: list[str] = []
            self.skip_depth = 0
            self.in_pre = False
            self.in_title = False
            self.title_buf: list[str] = []
            self.has_heading = False
            self.in_table = False
            self.rows: list[list[str]] = []
            self.cur_row: list[str] = []
            self.cur_cell: Optional[list[str]] = None
            self.link_href: Optional[str] = None
            self.link_buf: list[str] = []

        def _emit(self, s: str) -> None:
            if self.cur_cell is not None:
                self.cur_cell.append(s)
            elif self.link_href is not None:
                self.link_buf.append(s)
            else:
                self.parts.append(s)

        def _flush_table(self) -> None:
            if not self.rows:
                return
            ncols = max((len(r) for r in self.rows), default=0)
            if ncols >= 1:
                md_rows: list[str] = []
                for idx, r in enumerate(self.rows):
                    padded = [c.replace("|", "\\|").replace("\n", " ").strip() for c in r] + [""] * (ncols - len(r))
                    md_rows.append("| " + " | ".join(padded[:ncols]) + " |")
                    if idx == 0:
                        md_rows.append("| " + " | ".join("---" for _ in range(ncols)) + " |")
                self.parts.append("\n\n" + "\n".join(md_rows) + "\n\n")
            self.rows.clear()

        def handle_starttag(self, tag: str, attrs: list[tuple[str, Optional[str]]]) -> None:
            t = tag.lower()
            if t in ("script", "style", "noscript", "svg", "template"):
                self.skip_depth += 1
                return
            if self.skip_depth > 0:
                return
            if t == "title":
                self.in_title = True
                return
            if t in ("h1", "h2", "h3", "h4", "h5", "h6"):
                self.has_heading = True
                lvl = int(t[1])
                self._emit(f"\n\n{'#' * lvl} ")
            elif t in ("p", "div", "section", "article", "header", "footer", "blockquote"):
                self._emit("\n\n> " if t == "blockquote" else "\n\n")
            elif t == "br":
                self._emit("\n")
            elif t == "hr":
                self._emit("\n\n---\n\n")
            elif t == "li":
                self._emit("\n- ")
            elif t == "pre":
                self.in_pre = True
                self._emit("\n\n```\n")
            elif t == "code" and not self.in_pre:
                self._emit("`")
            elif t in ("strong", "b"):
                self._emit("**")
            elif t in ("em", "i"):
                self._emit("*")
            elif t == "a":
                amap = dict(attrs)
                href = (amap.get("href") or "").strip()
                if href and not href.lower().startswith(("javascript:", "data:")):
                    self.link_href = href
                    self.link_buf = []
            elif t == "table":
                self.in_table = True
                self.rows = []
            elif t == "tr" and self.in_table:
                self.cur_row = []
            elif t in ("td", "th") and self.in_table:
                self.cur_cell = []

        def handle_endtag(self, tag: str) -> None:
            t = tag.lower()
            if t in ("script", "style", "noscript", "svg", "template"):
                self.skip_depth = max(0, self.skip_depth - 1)
                return
            if self.skip_depth > 0:
                return
            if t == "title":
                self.in_title = False
                return
            if t in ("h1", "h2", "h3", "h4", "h5", "h6", "p", "div", "section", "article", "blockquote"):
                self._emit("\n\n")
            elif t == "pre":
                self.in_pre = False
                self._emit("\n```\n\n")
            elif t == "code" and not self.in_pre:
                self._emit("`")
            elif t in ("strong", "b"):
                self._emit("**")
            elif t in ("em", "i"):
                self._emit("*")
            elif t == "a" and self.link_href is not None:
                label = "".join(self.link_buf).strip()
                href = self.link_href
                self.link_href = None
                self.link_buf = []
                if label:
                    self._emit(f"[{label}]({href})" if label != href else label)
            elif t in ("td", "th") and self.cur_cell is not None:
                self.cur_row.append(" ".join("".join(self.cur_cell).split()))
                self.cur_cell = None
            elif t == "tr" and self.in_table:
                if any(c.strip() for c in self.cur_row):
                    self.rows.append(self.cur_row)
                self.cur_row = []
            elif t == "table" and self.in_table:
                self.in_table = False
                self._flush_table()

        def handle_data(self, data: str) -> None:
            if self.skip_depth > 0:
                return
            if self.in_title:
                self.title_buf.append(data)
                return
            if self.in_pre:
                self._emit(data)
            else:
                cleaned = re.sub(r"[ \t\r\n]+", " ", data)
                if cleaned:
                    self._emit(cleaned)

    p = _Parser()
    p.feed(raw_html)
    p.close()
    body = "".join(p.parts)
    if not p.has_heading and p.title_buf:
        title = " ".join("".join(p.title_buf).split()).strip()
        if title:
            body = f"# {title}\n\n" + body
    body = re.sub(r"[ \t]+\n", "\n", body)
    body = re.sub(r"\n{3,}", "\n\n", body)
    return body.strip() + "\n"


def conv_text_generic(src: Path, dst: Path) -> None:
    ext = dst.suffix.lstrip(".").lower()
    src_ext = src.suffix.lstrip(".").lower()
    if ext not in TEXT_EXTS:
        raise RuntimeError(f"unsupported text target .{ext}")
    try:
        src_size = src.stat().st_size
    except OSError:
        src_size = 0
    if src_size <= 8 * 1024 * 1024:
        text, _enc = _read_text_auto(src)
        text = text.replace("\x00", "")
        if src_ext in ("html", "htm") and ext in ("md", "markdown", "txt"):
            text = _html_to_markdown(text)
            if ext == "txt":
                text = re.sub(r"^#{1,6}\s+", "", text, flags=re.M)
            dst.write_text(text, encoding="utf-8-sig")
            return
        if ext in (TEXT_EXTS - {"html", "htm"}):
            dst.write_text(text, encoding="utf-8-sig")
        else:
            body = _html_mod.escape(text)
            dst.write_text(
                "<!DOCTYPE html><html><head><meta charset='utf-8'><title>"
                f"{_html_mod.escape(src.stem)}</title></head><body><pre>{body}</pre></body></html>",
                encoding="utf-8",
            )
        return

    enc = _detect_text_encoding(src)
    chunk_chars = 1024 * 1024
    done_chars = 0
    with open(src, "r", encoding=enc, errors="replace") as rfh:
        if ext in ("html", "htm"):
            with open(dst, "w", encoding="utf-8") as wfh:
                wfh.write(
                    "<!DOCTYPE html><html><head><meta charset='utf-8'><title>"
                    f"{_html_mod.escape(src.stem)}</title></head><body><pre>"
                )
                while True:
                    chunk = rfh.read(chunk_chars)
                    if not chunk:
                        break
                    wfh.write(_html_mod.escape(chunk.replace("\x00", "")))
                    done_chars += len(chunk)
                    done_bytes = _stream_tell_bytes(rfh, done_chars, src_size)
                    _report_subprogress(done_bytes, max(1, src_size), "Streaming HTML")
                wfh.write("</pre></body></html>")
        else:
            with open(dst, "w", encoding="utf-8-sig") as wfh:
                while True:
                    chunk = rfh.read(chunk_chars)
                    if not chunk:
                        break
                    wfh.write(chunk.replace("\x00", ""))
                    done_chars += len(chunk)
                    done_bytes = _stream_tell_bytes(rfh, done_chars, src_size)
                    _report_subprogress(done_bytes, max(1, src_size), "Streaming text")


_MD_HEURISTIC = re.compile(r"^(#{1,6}\s|[*-]\s|\d+.\s|>\s|`|\*\*)", re.M)
_XML_CTRL_STRIP_TRANS = dict.fromkeys(
    [c for c in range(32) if c not in (9, 10, 13)] + [0xFFFE, 0xFFFF], None
)


def _docx_xml_safe(s: str) -> str:
    return _xml_escape(s.translate(_XML_CTRL_STRIP_TRANS))


def _stream_large_text_to_docx(src: Path, dst: Path, enc: str, md: bool) -> None:
    """Stream-write an arbitrarily large (>15 MiB) plain-text or Markdown file into OOXML .docx in O(1) RAM."""
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '<Override PartName="/word/styles.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
        "</Types>"
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
        'Target="word/document.xml"/>'
        "</Relationships>"
    )
    doc_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
        'Target="styles.xml"/>'
        "</Relationships>"
    )
    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:styles xmlns:w="{_W_NS}">'
        '<w:docDefaults><w:rPrDefault><w:rPr>'
        '<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/>'
        '<w:sz w:val="22"/><w:szCs w:val="22"/>'
        "</w:rPr></w:rPrDefault></w:docDefaults>"
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
        '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/>'
        '<w:rPr><w:b/><w:sz w:val="36"/></w:rPr></w:style>'
        '<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/>'
        '<w:rPr><w:b/><w:sz w:val="30"/></w:rPr></w:style>'
        '<w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/>'
        '<w:rPr><w:b/><w:sz w:val="26"/></w:rPr></w:style>'
        '<w:style w:type="paragraph" w:styleId="Heading4"><w:name w:val="heading 4"/>'
        '<w:rPr><w:b/><w:sz w:val="24"/></w:rPr></w:style>'
        "</w:styles>"
    )
    try:
        total_bytes = max(1, src.stat().st_size)
    except OSError:
        total_bytes = 1

    def _runs_xml(line_s: str) -> str:
        if not md or ("**" not in line_s and "`" not in line_s):
            return f'<w:r><w:t xml:space="preserve">{_docx_xml_safe(line_s)}</w:t></w:r>'
        out_r: list[str] = []
        for part in _RICH_MD_RE.split(line_s):
            if not part:
                continue
            if part.startswith("**") and part.endswith("**") and len(part) > 4:
                out_r.append(
                    f'<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">{_docx_xml_safe(part[2:-2])}</w:t></w:r>'
                )
            elif part.startswith("`") and part.endswith("`") and len(part) > 2:
                out_r.append(
                    '<w:r><w:rPr><w:rFonts w:ascii="Consolas" w:hAnsi="Consolas"/></w:rPr>'
                    f'<w:t xml:space="preserve">{_docx_xml_safe(part[1:-1])}</w:t></w:r>'
                )
            else:
                out_r.append(f'<w:r><w:t xml:space="preserve">{_docx_xml_safe(part)}</w:t></w:r>')
        return "".join(out_r)

    with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED, allowZip64=True) as zout:
        zout.writestr("[Content_Types].xml", content_types.encode("utf-8"))
        zout.writestr("_rels/.rels", root_rels.encode("utf-8"))
        zout.writestr("word/_rels/document.xml.rels", doc_rels.encode("utf-8"))
        zout.writestr("word/styles.xml", styles_xml.encode("utf-8"))
        doc_info = zipfile.ZipInfo("word/document.xml")
        doc_info.compress_type = zipfile.ZIP_DEFLATED
        with zout.open(doc_info, "w", force_zip64=True) as raw_doc, open(
            src, "r", encoding=enc, errors="replace"
        ) as rfh:
            wbuf: list[str] = [
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                f'<w:document xmlns:w="{_W_NS}"><w:body>'
            ]
            wbuf_chars = len(wbuf[0])
            seen_chars = 0
            in_code = False
            for raw_line in rfh:
                seen_chars += len(raw_line)
                line = raw_line.rstrip("\r\n")
                if md and line.strip().startswith("```"):
                    in_code = not in_code
                    continue
                if in_code:
                    pxml = (
                        "<w:p><w:r><w:rPr>"
                        '<w:rFonts w:ascii="Consolas" w:hAnsi="Consolas"/><w:sz w:val="18"/>'
                        f'</w:rPr><w:t xml:space="preserve">{_docx_xml_safe(line)}</w:t></w:r></w:p>'
                    )
                else:
                    hm = _WR_HEAD_RE.match(line) if md else None
                    if hm:
                        lvl = min(len(hm.group(1)), 4)
                        pxml = (
                            f'<w:p><w:pPr><w:pStyle w:val="Heading{lvl}"/></w:pPr>'
                            f'<w:r><w:t xml:space="preserve">{_docx_xml_safe(hm.group(2).strip())}</w:t></w:r></w:p>'
                        )
                    elif md and _WR_BULLET_RE.match(line):
                        mb = _WR_BULLET_RE.match(line)
                        rest = line[mb.end():] if mb else line
                        pxml = f"<w:p><w:pPr><w:ind w:left=\"360\"/></w:pPr>{_runs_xml('• ' + rest)}</w:p>"
                    elif md and _WR_QUOTE_RE.match(line):
                        mq = _WR_QUOTE_RE.match(line)
                        rest = line[mq.end():] if mq else line
                        pxml = f"<w:p><w:pPr><w:ind w:left=\"360\"/></w:pPr>{_runs_xml(rest)}</w:p>"
                    else:
                        pxml = f"<w:p>{_runs_xml(line)}</w:p>"
                wbuf.append(pxml)
                wbuf_chars += len(pxml)
                if wbuf_chars >= 524_288:
                    raw_doc.write("".join(wbuf).encode("utf-8"))
                    wbuf.clear()
                    wbuf_chars = 0
                    done_bytes = _stream_tell_bytes(rfh, seen_chars, total_bytes)
                    _report_subprogress(done_bytes, total_bytes, "Streaming DOCX")
            wbuf.append("</w:body></w:document>")
            raw_doc.write("".join(wbuf).encode("utf-8"))


def _write_text_to_docx(text: str, dst: Path, md: bool) -> None:
    docx: Any = importlib.import_module("docx")
    docx_shared: Any = importlib.import_module("docx.shared")
    Pt = docx_shared.Pt
    text = text.translate(_XML_CTRL_STRIP_TRANS)
    lines = text.splitlines()
    d = docx.Document()
    style = d.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(11)
    in_code = False
    code_buf: list[str] = []
    for line in lines:
        if md and line.strip().startswith("```"):
            if in_code:
                p = d.add_paragraph("\n".join(code_buf))
                for r in p.runs:
                    r.font.name = "Consolas"
                    r.font.size = Pt(9)
                code_buf = []
            in_code = not in_code
            continue
        if in_code:
            code_buf.append(line)
            continue
        m = _WR_HEAD_RE.match(line) if md else None
        if m:
            d.add_heading(m.group(2).strip(), level=min(len(m.group(1)), 4))
            continue
        if md:
            mb = _WR_BULLET_RE.match(line)
            if mb:
                d.add_paragraph(line[mb.end():], style="List Bullet")
                continue
            mn = _WR_NUM_RE.match(line)
            if mn:
                d.add_paragraph(line[mn.end():], style="List Number")
                continue
            mq = _WR_QUOTE_RE.match(line)
            if mq:
                p = d.add_paragraph(line[mq.end():])
                p.paragraph_format.left_indent = Pt(18)
                continue
        _add_rich_md_paragraph(d, line, md)
    if code_buf:
        d.add_paragraph("\n".join(code_buf))
    d.save(dst)


def conv_text_to_docx(src: Path, dst: Path) -> None:
    try:
        src_size = src.stat().st_size
    except OSError:
        src_size = 0
    if src_size > 15 * 1024 * 1024:
        enc = _detect_text_encoding(src)
        with open(src, "r", encoding=enc, errors="replace") as fh:
            head = fh.read(4096)
        md = src.suffix.lstrip(".").lower() in ("md", "markdown") or bool(_MD_HEURISTIC.search(head))
        _stream_large_text_to_docx(src, dst, enc=enc, md=md)
        return
    text, _ = _read_text_auto(src)
    src_ext_l = src.suffix.lstrip(".").lower()
    if src_ext_l in ("html", "htm"):
        text = _html_to_markdown(text)
        md = True
    else:
        md = src_ext_l in ("md", "markdown") or bool(_MD_HEURISTIC.search(text[:4000]))
    _write_text_to_docx(text, dst, md=md)


def _add_rich_md_paragraph(doc, line: str, md: bool) -> None:
    p = doc.add_paragraph()
    if not md or ("**" not in line and "`" not in line):
        p.add_run(line)
        return
    parts = _RICH_MD_RE.split(line)
    for part in parts:
        if part.startswith("**") and part.endswith("**"):
            p.add_run(part[2:-2]).bold = True
        elif part.startswith("`") and part.endswith("`"):
            r = p.add_run(part[1:-1])
            r.font.name = "Consolas"
        else:
            p.add_run(part)


def conv_html_to_docx(src: Path, dst: Path) -> None:
    # route through LibreOffice: it maps real HTML/CSS structure into OOXML
    lo_convert(src, dst)


def _iter_docx_table_rows_text(tbl_elm: Any) -> list[list[str]]:
    """Extract cell text rows directly from ``w:tbl`` XML in O(R * C) time (avoids python-docx O(R^2 * C^2))."""
    w_tr = f"{{{_W_NS}}}tr"
    w_tc = f"{{{_W_NS}}}tc"
    w_p = f"{{{_W_NS}}}p"
    w_t = f"{{{_W_NS}}}t"
    rows_out: list[list[str]] = []
    for tr in tbl_elm.findall(w_tr):
        row_cells: list[str] = []
        for tc in tr.findall(w_tc):
            paras: list[str] = []
            for p in tc.findall(w_p):
                pt = "".join(t.text for t in p.iter(w_t) if t.text)
                if pt:
                    paras.append(pt)
            if not paras:
                fallback = "".join(t.text for t in tc.iter(w_t) if t.text)
                row_cells.append(fallback.strip())
            else:
                row_cells.append("\n".join(paras).strip())
        if row_cells:
            rows_out.append(row_cells)
    return rows_out


def conv_epub_extract(src: Path, dst: Path) -> None:
    ext = dst.suffix.lstrip(".").lower()
    with zipfile.ZipFile(src) as z:
        all_infos = z.infolist()
        if len(all_infos) > _MAX_ZIP_ENTRIES:
            raise ValueError(f"EPUB archive exceeds maximum entries ({len(all_infos)} > {_MAX_ZIP_ENTRIES})")
        name_set = {i.filename for i in all_infos}
        fallback_names = sorted(n for n in name_set if n.lower().endswith((".xhtml", ".html", ".htm")))
        names = fallback_names
        total_read = 0
        # respect OPF spine reading order when available
        try:
            container_bytes = _zip_read_bounded(z, "META-INF/container.xml", _MAX_ZIP_ENTRY_BYTES)
            total_read += len(container_bytes)
            root = _safe_xml_fromstring(container_bytes)
            rootfiles = root.findall(".//{urn:oasis:names:tc:opendocument:xmlns:container}rootfile")
            opf_path = rootfiles[0].get("full-path") if rootfiles else None
            if opf_path:
                opf_parent = Path(opf_path).parent.as_posix()
                opf_prefix = "" if opf_parent in ("", ".") else (opf_parent.rstrip("/") + "/")
                opf_bytes = _zip_read_bounded(z, opf_path, _MAX_ZIP_ENTRY_BYTES)
                total_read += len(opf_bytes)
                opf = _safe_xml_fromstring(opf_bytes)
                ns = {"p": "http://www.idpf.org/2007/opf", "c": "http://www.idpf.org/2007/opf"}
                manifest: dict[str, str] = {}
                for it in opf.findall(".//p:manifest/p:item", ns):
                    item_id = it.get("id")
                    item_href = it.get("href")
                    if item_id and item_href:
                        manifest[item_id] = item_href.split("#", 1)[0]
                ordered: list[str] = []
                seen_sp: set[str] = set()
                for it in opf.findall(".//p:spine/p:itemref", ns):
                    idref = it.get("idref")
                    href = manifest.get(idref) if idref else None
                    if href:
                        cand = (opf_prefix + href).replace("\\", "/").lstrip("./")
                        if cand in name_set and cand not in seen_sp:
                            seen_sp.add(cand)
                            ordered.append(cand)
                if ordered:
                    names = ordered
        except ValueError:
            raise
        except Exception:
            pass

        def _iter_chapter_texts():
            nonlocal total_read
            tot_ch = max(1, len(names))
            for idx, n in enumerate(names, 1):
                _report_subprogress(idx, tot_ch, f"Chapter {idx} of {tot_ch}")
                remaining = _MAX_ZIP_TOTAL_BYTES - total_read
                if remaining <= 0:
                    raise ValueError("EPUB exceeded maximum cumulative decompressed size")
                try:
                    raw_entry = _zip_read_bounded(z, n, min(_MAX_ZIP_ENTRY_BYTES, remaining))
                    total_read += len(raw_entry)
                    html = raw_entry.decode("utf-8", errors="replace")
                except KeyError:
                    continue
                html = _EPUB_SCRIPT_RE.sub(" ", html)
                html = _EPUB_BREAK_RE.sub("\n", html)
                text = _EPUB_TAG_RE.sub(" ", html)
                text = _EPUB_WS_RE.sub(" ", text)
                text = _EPUB_NL_RE.sub("\n\n", text).strip()
                if text:
                    yield text

        if ext in ("html", "htm"):
            with open(dst, "w", encoding="utf-8") as wfh:
                wfh.write("<!DOCTYPE html><html><head><meta charset='utf-8'></head><body><pre>")
                first = True
                for ch_txt in _iter_chapter_texts():
                    if not first:
                        wfh.write("\n\n\n")
                    first = False
                    wfh.write(_html_mod.escape(ch_txt))
                wfh.write("\n</pre></body></html>")
            return

        if ext == "docx":
            tmp_txt = dst.parent / f".~clickshift-epub-{uuid.uuid4().hex[:8]}.txt"
            try:
                with open(tmp_txt, "w", encoding="utf-8") as tfh:
                    first = True
                    for ch_txt in _iter_chapter_texts():
                        if not first:
                            tfh.write("\n\n\n")
                        first = False
                        tfh.write(ch_txt)
                    tfh.write("\n")
                conv_text_to_docx(tmp_txt, dst)
            finally:
                tmp_txt.unlink(missing_ok=True)
            return

        with open(dst, "w", encoding="utf-8-sig") as wfh:
            first = True
            for ch_txt in _iter_chapter_texts():
                if not first:
                    wfh.write("\n\n\n")
                first = False
                wfh.write(ch_txt)
            wfh.write("\n")


def conv_docx_to_text(src: Path, dst: Path) -> None:
    docx: Any = importlib.import_module("docx")
    d = docx.Document(str(src))
    w_p = f"{{{_W_NS}}}p"
    w_tbl = f"{{{_W_NS}}}tbl"
    w_t = f"{{{_W_NS}}}t"
    with open(dst, "w", encoding="utf-8-sig") as wfh:
        first = True
        for child in d.element.body:
            if child.tag == w_p:
                if not first:
                    wfh.write("\n")
                first = False
                wfh.write("".join(t.text for t in child.iter(w_t) if t.text))
            elif child.tag == w_tbl:
                for row_cells in _iter_docx_table_rows_text(child):
                    if not first:
                        wfh.write("\n")
                    first = False
                    wfh.write("\t".join(c.replace("\n", " ") for c in row_cells))


def _load_transposed_rgb(src: Path) -> Any:
    """Open an image with EXIF orientation applied and alpha composited onto white."""
    Image: Any = importlib.import_module("PIL.Image")
    with _allow_large_images(Image), Image.open(src) as raw:
        if _exif_orientation(raw) != 1:
            ImageOps: Any = importlib.import_module("PIL.ImageOps")
            im = ImageOps.exif_transpose(raw)
        else:
            im = raw
        if im.mode in ("RGBA", "LA") or (im.mode == "P" and "transparency" in im.info):
            rgba = im.convert("RGBA") if im.mode != "RGBA" else im
            bg = Image.new("RGB", rgba.size, (255, 255, 255))
            bg.paste(rgba, mask=rgba.getchannel("A"))
            return bg
        if im.mode == "RGB":
            if im is raw:
                raw.load()
                return raw.copy()
            return im
        return im.convert("RGB")


def _image_to_embed_stream(src: Path, max_side: int = 6000) -> tuple[io.BytesIO, int, int]:
    """Return (JPEG/PNG BytesIO, width_px, height_px) for embedding into DOCX/PPTX."""
    Image: Any = importlib.import_module("PIL.Image")
    with _allow_large_images(Image), Image.open(src) as raw:
        fmt = (raw.format or "").upper()
        orient = _exif_orientation(raw)
        orig_mode = raw.mode
        w0, h0 = raw.size
        # Zero-reencode fast path for compatible JPEG and PNG files within embed bounds
        if orient == 1 and max(w0, h0) <= max_side:
            if fmt == "JPEG" and orig_mode in ("RGB", "L"):
                return io.BytesIO(src.read_bytes()), w0, h0
            if fmt == "PNG" and orig_mode in ("RGB", "RGBA", "L", "LA", "P"):
                return io.BytesIO(src.read_bytes()), w0, h0
        if orient != 1:
            ImageOps: Any = importlib.import_module("PIL.ImageOps")
            im = ImageOps.exif_transpose(raw)
        else:
            im = raw
        has_alpha = im.mode in ("RGBA", "LA") or (im.mode == "P" and "transparency" in im.info)
        if max(im.width, im.height) > max_side:
            scale = max_side / float(max(im.width, im.height))
            im = im.resize(
                (max(1, int(round(im.width * scale))), max(1, int(round(im.height * scale)))),
                Image.LANCZOS,
            )
        w, h = im.size
        buf = io.BytesIO()
        if has_alpha:
            if im.mode not in ("RGBA", "LA"):
                im = im.convert("RGBA")
            im.save(buf, format="PNG")
        elif orig_mode in ("1", "P") or (fmt in ("PNG", "GIF", "BMP") and (w * h) <= 2_000_000):
            if im.mode not in ("RGB", "L"):
                im = im.convert("RGB")
            im.save(buf, format="PNG")
        else:
            if im.mode not in ("RGB", "L"):
                im = im.convert("RGB")
            im.save(buf, format="JPEG", quality=90)
        buf.seek(0)
        return buf, w, h


def conv_images_to_pdf(srcs: list[Path], dst: Path) -> None:
    """Combine one or more images (in exact order) into a multi-page PDF using O(1) RAM."""
    if not srcs:
        raise ValueError("No images provided")
    if not BACKENDS.pillow:
        if len(srcs) == 1:
            lo_convert(srcs[0], dst)
            return
        raise RuntimeError("Pillow is required to combine images into PDF")
    Image: Any = importlib.import_module("PIL.Image")
    total_imgs = len(srcs)
    if BACKENDS.pymupdf:
        fitz: Any = _import_fitz()
        doc = fitz.open()
        try:
            for idx, p in enumerate(srcs, 1):
                _report_subprogress(idx, total_imgs, f"Image {idx} of {total_imgs}")
                raw_inserted = False
                with _allow_large_images(Image), Image.open(p) as hdr:
                    fmt = (hdr.format or "").upper()
                    orient = _exif_orientation(hdr)
                    w_px, h_px = hdr.size
                    mode = hdr.mode
                if orient == 1 and (
                    (fmt == "JPEG" and mode in ("RGB", "L"))
                    or (fmt == "PNG" and mode in ("RGB", "RGBA", "L", "LA"))
                ):
                    w_pt = max(1.0, float(w_px) * 72.0 / 200.0)
                    h_pt = max(1.0, float(h_px) * 72.0 / 200.0)
                    page = doc.new_page(width=w_pt, height=h_pt)
                    page.insert_image(page.rect, stream=p.read_bytes())
                    raw_inserted = True
                if not raw_inserted:
                    im = _load_transposed_rgb(p)
                    buf = io.BytesIO()
                    try:
                        w_px, h_px = im.size
                        w_pt = max(1.0, float(w_px) * 72.0 / 200.0)
                        h_pt = max(1.0, float(h_px) * 72.0 / 200.0)
                        if mode in ("1", "P") and (w_px * h_px) <= 4_000_000:
                            im.save(buf, format="PNG")
                        else:
                            im.save(buf, format="JPEG", quality=92)
                        page = doc.new_page(width=w_pt, height=h_pt)
                        page.insert_image(page.rect, stream=buf.getvalue())
                    finally:
                        buf.close()
                        im.close()
            doc.save(str(dst), deflate=True, garbage=1)
        finally:
            doc.close()
        return

    first_im = _load_transposed_rgb(srcs[0])
    _report_subprogress(1, total_imgs, f"Image 1 of {total_imgs}")

    def _iter_rest():
        for idx, p in enumerate(srcs[1:], 2):
            _report_subprogress(idx, total_imgs, f"Image {idx} of {total_imgs}")
            nxt = _load_transposed_rgb(p)
            try:
                yield nxt
            finally:
                nxt.close()

    try:
        first_im.save(
            dst,
            "PDF",
            resolution=200.0,
            save_all=True,
            append_images=_iter_rest(),
        )
    finally:
        first_im.close()


def conv_image_to_pdf(src: Path, dst: Path) -> None:
    conv_images_to_pdf([src], dst)


def conv_images_to_docx(srcs: list[Path], dst: Path) -> None:
    """Combine one or more images (in exact order) into a Word document (.docx)."""
    if not srcs:
        raise ValueError("No images provided")
    docx_mod: Any = importlib.import_module("docx")
    docx_shared: Any = importlib.import_module("docx.shared")
    docx_text_enum: Any = importlib.import_module("docx.enum.text")
    Inches = docx_shared.Inches
    Pt = docx_shared.Pt
    WD_ALIGN_PARAGRAPH = docx_text_enum.WD_ALIGN_PARAGRAPH

    doc = docx_mod.Document()
    sec = doc.sections[0]
    sec.top_margin = Inches(0.6)
    sec.bottom_margin = Inches(0.6)
    sec.left_margin = Inches(0.6)
    sec.right_margin = Inches(0.6)
    # Leave a small height cushion so Word's line-descent / rounding never pushes
    # an exact-fit image or its break onto a blank separator page.
    max_w_in = float(sec.page_width.inches - sec.left_margin.inches - sec.right_margin.inches) - 0.05
    max_h_in = float(sec.page_height.inches - sec.top_margin.inches - sec.bottom_margin.inches) - 0.15

    for idx, src in enumerate(srcs):
        _report_subprogress(idx + 1, len(srcs), f"Image {idx + 1} of {len(srcs)}")
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.0
        if idx > 0:
            p.paragraph_format.page_break_before = True
        stream, w_px, h_px = _image_to_embed_stream(src)
        scale = min(max_w_in / max(1, w_px), max_h_in / max(1, h_px))
        try:
            p.add_run().add_picture(
                stream,
                width=Inches(max(0.5, w_px * scale)),
                height=Inches(max(0.5, h_px * scale)),
            )
        finally:
            stream.close()

    doc.save(str(dst))


def conv_images_to_pptx(srcs: list[Path], dst: Path) -> None:
    """Combine one or more images (in exact order) into a widescreen PowerPoint (.pptx)."""
    if not srcs:
        raise ValueError("No images provided")
    pptx_mod: Any = importlib.import_module("pptx")
    pptx_util: Any = importlib.import_module("pptx.util")
    Inches = pptx_util.Inches

    prs = pptx_mod.Presentation()
    SLIDE_W, SLIDE_H = 13.333, 7.5
    MARGIN = 0.25
    prs.slide_width = Inches(SLIDE_W)
    prs.slide_height = Inches(SLIDE_H)
    blank_layout = prs.slide_layouts[min(6, len(prs.slide_layouts) - 1)]
    avail_w = SLIDE_W - 2 * MARGIN
    avail_h = SLIDE_H - 2 * MARGIN

    for idx, src in enumerate(srcs, 1):
        _report_subprogress(idx, len(srcs), f"Image {idx} of {len(srcs)}")
        slide = prs.slides.add_slide(blank_layout)
        stream, w_px, h_px = _image_to_embed_stream(src)
        scale = min(avail_w / max(1, w_px), avail_h / max(1, h_px))
        w_in = w_px * scale
        h_in = h_px * scale
        left = (SLIDE_W - w_in) / 2.0
        top = (SLIDE_H - h_in) / 2.0
        try:
            slide.shapes.add_picture(
                stream, Inches(left), Inches(top), width=Inches(w_in), height=Inches(h_in)
            )
        finally:
            stream.close()

    prs.save(str(dst))


_SVG_HDR_RE = re.compile(r"^\s*(?:<\?xml[^>]*\?>\s*)?(?:<!DOCTYPE[^>]*>\s*)?", re.I)
_SVG_ID_REF_RE = re.compile(r'(\bid=")([^"]+)"|(url\(#)([^)]+)\)|((?:xlink:)?href="#)([^"]+)"')


def conv_pdf_to_html_fidelity(src: Path, dst: Path) -> None:
    """Pixel-faithful PDF -> HTML: every page becomes an inline SVG produced by
    MuPDF with exact embedded font glyph paths, vector shapes, gradients, masks,
    and raster images, laid out like a PDF viewer."""
    fitz: Any = _import_fitz()
    doc = fitz.open(str(src))
    try:
        if doc.needs_pass:
            raise RuntimeError("PDF is password protected")
        title = _html_mod.escape((doc.metadata or {}).get("title") or src.stem)
        with open(dst, "w", encoding="utf-8") as out_fh:
            out_fh.write(
                "<!DOCTYPE html>\n<html lang=\"en\"><head><meta charset=\"utf-8\">"
                "<meta name=\"viewport\" content=\"width=device-width,initial-scale=1\">"
                f"<title>{title}</title><style>"
                "html,body{margin:0;background:#525659}"
                "body{padding:24px 12px;display:flex;flex-direction:column;align-items:center;gap:24px}"
                ".page{width:100%;background:#fff;box-shadow:0 2px 10px rgba(0,0,0,.45);overflow:hidden}"
                ".page>svg{display:block;width:100%;height:100%}"
                "@media print{html,body{background:#fff;padding:0;gap:0}"
                ".page{box-shadow:none;max-width:none!important;page-break-after:always}}"
                "</style></head><body>\n"
            )
            use_text_paths = len(doc) <= 60
            if use_text_paths:
                try:
                    use_text_paths = src.stat().st_size <= 25 * 1024 * 1024
                except OSError:
                    pass
            for i, page in enumerate(doc, start=1):
                _report_subprogress(i, len(doc), f"Page {i} of {len(doc)}")
                svg = page.get_svg_image(matrix=fitz.Identity, text_as_path=use_text_paths)
                head = _SVG_HDR_RE.sub("", svg[:512], count=1)
                svg = head + svg[512:] if len(svg) > 512 else head
                prefix = f"p{i}_"

                def _prefix_svg_id(m: re.Match) -> str:
                    if m.group(1) is not None:
                        return f'{m.group(1)}{prefix}{m.group(2)}"'
                    if m.group(3) is not None:
                        return f"{m.group(3)}{prefix}{m.group(4)})"
                    return f'{m.group(5)}{prefix}{m.group(6)}"'

                svg = _SVG_ID_REF_RE.sub(_prefix_svg_id, svg)
                w, h = page.rect.width, page.rect.height
                out_fh.write(
                    f'<section class="page" id="page-{i}" style="aspect-ratio:{w:.2f}/{h:.2f};'
                    f'max-width:{w * 4 / 3:.0f}px">{svg}</section>\n'
                )
            out_fh.write("</body></html>\n")
    finally:
        doc.close()


_WIN_OCR_STREAM_PS = r"""
$ErrorActionPreference = 'Stop'
[Console]::InputEncoding  = [System.Text.Encoding]::UTF8
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
try {
    Add-Type -AssemblyName System.Runtime.WindowsRuntime
    $asTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
        $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1'
    })[0]
    function Await($WinRtTask, $ResultType) {
        $asTask = $asTaskGeneric.MakeGenericMethod($ResultType)
        $netTask = $asTask.Invoke($null, @($WinRtTask))
        $netTask.Wait(-1) | Out-Null
        return $netTask.Result
    }
    function Escape-Json([string]$s) {
        if ($null -eq $s) { return "" }
        $sbEsc = New-Object System.Text.StringBuilder ($s.Length + 8)
        for ($i = 0; $i -lt $s.Length; $i++) {
            $ch = $s[$i]
            $code = [int][char]$ch
            if ($ch -eq '\') { [void]$sbEsc.Append('\\') }
            elseif ($ch -eq '"') { [void]$sbEsc.Append('\"') }
            elseif ($code -eq 13) { [void]$sbEsc.Append('\r') }
            elseif ($code -eq 10) { [void]$sbEsc.Append('\n') }
            elseif ($code -eq 9)  { [void]$sbEsc.Append('\t') }
            elseif ($code -lt 32) { [void]$sbEsc.Append(' ') }
            else { [void]$sbEsc.Append($ch) }
        }
        return $sbEsc.ToString()
    }
    $null = [Windows.Storage.StorageFile, Windows.Storage, ContentType = WindowsRuntime]
    $null = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics.Imaging, ContentType = WindowsRuntime]
    $null = [Windows.Graphics.Imaging.SoftwareBitmap, Windows.Graphics.Imaging, ContentType = WindowsRuntime]
    $null = [Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType = WindowsRuntime]

    $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()
    if ($null -eq $engine) {
        $langs = [Windows.Media.Ocr.OcrEngine]::AvailableRecognizerLanguages
        if ($langs.Count -gt 0) {
            $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage($langs[0])
        }
    }
    if ($null -eq $engine) {
        [Console]::Out.WriteLine('{"ready":false,"error":"No Windows OCR recognizer languages available"}')
        [Console]::Out.Flush()
        exit 0
    }
    [Console]::Out.WriteLine('{"ready":true}')
    [Console]::Out.Flush()
} catch {
    [Console]::Out.WriteLine('{"ready":false,"error":"init failed"}')
    [Console]::Out.Flush()
    exit 0
}

while ($true) {
    $lineIn = [Console]::In.ReadLine()
    if ($null -eq $lineIn) { break }
    $imgPath = $lineIn.Trim()
    if ([string]::IsNullOrEmpty($imgPath)) { continue }
    if ($imgPath -eq '__QUIT__') { break }
    try {
        $file = Await ([Windows.Storage.StorageFile]::GetFileFromPathAsync($imgPath)) ([Windows.Storage.StorageFile])
        $stream = Await ($file.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
        try {
            $decoder = Await ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
            $maxDim = [uint32][Windows.Media.Ocr.OcrEngine]::MaxImageDimension
            $origW = [uint32]$decoder.PixelWidth
            $origH = [uint32]$decoder.PixelHeight
            $scaleBack = 1.0
            if ($maxDim -gt 0 -and ($origW -gt $maxDim -or $origH -gt $maxDim)) {
                $ratio = [double]$maxDim / [double]([math]::Max($origW, $origH))
                $newW = [uint32][math]::Max(1, [math]::Floor($origW * $ratio))
                $newH = [uint32][math]::Max(1, [math]::Floor($origH * $ratio))
                $scaleBack = [double]$origW / [double]$newW
                $xform = New-Object Windows.Graphics.Imaging.BitmapTransform
                $xform.ScaledWidth = $newW
                $xform.ScaledHeight = $newH
                $xform.InterpolationMode = [Windows.Graphics.Imaging.BitmapInterpolationMode]::Linear
                $bitmap = Await ($decoder.GetSoftwareBitmapAsync($decoder.BitmapPixelFormat, $decoder.BitmapAlphaMode, $xform, [Windows.Graphics.Imaging.ExifOrientationMode]::RespectExifOrientation, [Windows.Graphics.Imaging.ColorManagementMode]::DoNotColorManage)) ([Windows.Graphics.Imaging.SoftwareBitmap])
            } else {
                $bitmap = Await ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
            }
            try {
                $res = Await ($engine.RecognizeAsync($bitmap)) ([Windows.Media.Ocr.OcrResult])
                $sb = New-Object System.Text.StringBuilder 4096
                [void]$sb.Append('{"ok":true,"lines":[')
                $firstLn = $true
                foreach ($ln in $res.Lines) {
                    if (-not $firstLn) { [void]$sb.Append(',') }
                    $firstLn = $false
                    [void]$sb.Append('{"t":"').Append((Escape-Json $ln.Text)).Append('","w":[')
                    $firstW = $true
                    foreach ($w in $ln.Words) {
                        if (-not $firstW) { [void]$sb.Append(',') }
                        $firstW = $false
                        $r = $w.BoundingRect
                        [void]$sb.Append('["').Append((Escape-Json $w.Text)).Append('",')
                        [void]$sb.Append([math]::Round($r.X * $scaleBack, 1)).Append(',')
                        [void]$sb.Append([math]::Round($r.Y * $scaleBack, 1)).Append(',')
                        [void]$sb.Append([math]::Round($r.Width * $scaleBack, 1)).Append(',')
                        [void]$sb.Append([math]::Round($r.Height * $scaleBack, 1)).Append(']')
                    }
                    [void]$sb.Append(']}')
                }
                [void]$sb.Append(']}')
                [Console]::Out.WriteLine($sb.ToString())
                [Console]::Out.Flush()
            } finally {
                if ($null -ne $bitmap) { $bitmap.Dispose() }
            }
        } finally {
            if ($null -ne $stream) { $stream.Dispose() }
        }
    } catch {
        [Console]::Out.WriteLine('{"ok":false,"lines":[]}')
        [Console]::Out.Flush()
    }
}
"""


class _PdfOcrSession:
    """Streaming, bounded-disk OCR session for scanned or vector-outlined PDF pages.

    Uses Windows 10/11 built-in ``Windows.Media.Ocr.OcrEngine`` via a single
    Job-Object-governed worker process (zero external binary dependencies) and
    falls back to ``tesseract`` TSV output when available on other platforms.
    """

    def __init__(self) -> None:
        self._tmp_obj: Optional[tempfile.TemporaryDirectory[str]] = None
        self._tmp_dir: Optional[Path] = None
        self._proc: Optional[subprocess.Popen[str]] = None
        self._out_q: "queue.Queue[Optional[str]]" = queue.Queue()
        self._hjob: Any = None
        self._k32: Any = None
        self._job_attached = False
        self._mode: str = "uninitialized"
        self._tesseract_bin: Optional[str] = None

    def _ensure_started(self) -> bool:
        if self._mode != "uninitialized":
            return self._mode in ("winrt", "tesseract")
        if os.environ.get("CLICKSHIFT_DISABLE_OCR") == "1":
            self._mode = "disabled"
            return False
        self._tmp_obj = tempfile.TemporaryDirectory(prefix="clickshift_ocr_")
        self._tmp_dir = Path(self._tmp_obj.name)

        if IS_WINDOWS:
            ps_exe = os.path.join(
                os.environ.get("SystemRoot", r"C:\Windows"),
                "System32", "WindowsPowerShell", "v1.0", "powershell.exe",
            )
            if not os.path.isfile(ps_exe):
                ps_exe = shutil.which("powershell.exe") or shutil.which("powershell") or ""
            if ps_exe:
                try:
                    script_path = self._tmp_dir / "ocr_worker.ps1"
                    script_path.write_text(_WIN_OCR_STREAM_PS, encoding="utf-8")
                    ctypes_mod: Any = _opt_import("ctypes")
                    if ctypes_mod is not None and hasattr(ctypes_mod, "WinDLL"):
                        try:
                            k32 = ctypes_mod.WinDLL("kernel32", use_last_error=True)
                            k32.CreateJobObjectW.argtypes = [ctypes_mod.c_void_p, ctypes_mod.c_wchar_p]
                            k32.CreateJobObjectW.restype = ctypes_mod.c_void_p
                            k32.AssignProcessToJobObject.argtypes = [ctypes_mod.c_void_p, ctypes_mod.c_void_p]
                            k32.AssignProcessToJobObject.restype = ctypes_mod.c_int
                            k32.TerminateJobObject.argtypes = [ctypes_mod.c_void_p, ctypes_mod.c_uint]
                            k32.TerminateJobObject.restype = ctypes_mod.c_int
                            k32.CloseHandle.argtypes = [ctypes_mod.c_void_p]
                            k32.CloseHandle.restype = ctypes_mod.c_int
                            self._hjob = k32.CreateJobObjectW(None, None)
                            self._k32 = k32
                        except Exception:
                            self._hjob = None
                            self._k32 = None
                    creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000)
                    proc = subprocess.Popen(
                        [ps_exe, "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", str(script_path)],
                        stdin=subprocess.PIPE,
                        stdout=subprocess.PIPE,
                        stderr=subprocess.DEVNULL,
                        text=True,
                        encoding="utf-8",
                        errors="replace",
                        bufsize=1,
                        creationflags=creationflags,
                    )
                    self._proc = proc
                    if self._hjob and self._k32 is not None and ctypes_mod is not None:
                        try:
                            ph = int(getattr(proc, "_handle", 0) or 0)
                            if ph:
                                self._job_attached = bool(
                                    self._k32.AssignProcessToJobObject(self._hjob, ctypes_mod.c_void_p(ph))
                                )
                        except Exception:
                            self._job_attached = False

                    def _reader(stdout_pipe: Any, q: "queue.Queue[Optional[str]]") -> None:
                        try:
                            for raw_ln in stdout_pipe:
                                q.put(raw_ln)
                        except Exception:
                            pass
                        finally:
                            q.put(None)

                    threading.Thread(target=_reader, args=(proc.stdout, self._out_q), daemon=True).start()
                    ready_line = self._out_q.get(timeout=15.0)
                    if ready_line:
                        info = json.loads(ready_line.strip())
                        if info.get("ready"):
                            self._mode = "winrt"
                            return True
                except Exception:
                    pass
                self._stop_proc()

        tess = shutil.which("tesseract")
        if tess:
            self._tesseract_bin = tess
            self._mode = "tesseract"
            return True

        self._mode = "unavailable"
        return False

    def ocr_page(self, page: Any, target_dpi: int = 180) -> list[dict[str, Any]]:
        """Render ``page`` once and return OCR lines in PDF-point coordinates:
        ``[{"t": line_str, "w": [(word_str, x0_pt, y0_pt, x1_pt, y1_pt), ...]}, ...]``.
        """
        if not self._ensure_started() or self._tmp_dir is None:
            return []
        dpi = _adaptive_scan_dpi(page, target_dpi=target_dpi, max_pixels=16_000_000)
        pt_scale = 72.0 / float(dpi)
        img_path = self._tmp_dir / "page_ocr.png"
        try:
            pix = page.get_pixmap(dpi=dpi, alpha=False)
            pix.save(str(img_path))
            del pix
        except Exception:
            return []

        try:
            if self._mode == "winrt" and self._proc is not None and self._proc.stdin is not None:
                try:
                    self._proc.stdin.write(str(img_path) + "\n")
                    self._proc.stdin.flush()
                    resp_line = self._out_q.get(timeout=30.0)
                except Exception:
                    self._stop_proc()
                    self._mode = "unavailable"
                    return []
                if not resp_line:
                    self._stop_proc()
                    self._mode = "unavailable"
                    return []
                payload = json.loads(resp_line)
                if not payload.get("ok"):
                    return []
                out_lines: list[dict[str, Any]] = []
                for ln in payload.get("lines", ()):
                    txt = (ln.get("t") or "").strip()
                    if not txt:
                        continue
                    words_pt: list[tuple[str, float, float, float, float]] = []
                    for w in ln.get("w", ()):
                        if len(w) >= 5 and str(w[0]).strip():
                            wx0 = float(w[1]) * pt_scale
                            wy0 = float(w[2]) * pt_scale
                            wx1 = (float(w[1]) + max(0.5, float(w[3]))) * pt_scale
                            wy1 = (float(w[2]) + max(0.5, float(w[4]))) * pt_scale
                            words_pt.append((str(w[0]), wx0, wy0, wx1, wy1))
                    if words_pt:
                        out_lines.append({"t": txt, "w": words_pt})
                return out_lines

            if self._mode == "tesseract" and self._tesseract_bin:
                proc_t = _run_subprocess_job_tree(
                    [self._tesseract_bin, str(img_path), "stdout", "--dpi", str(dpi), "tsv"],
                    timeout=30.0,
                )
                if proc_t.returncode != 0:
                    return []
                tsv_text = proc_t.stdout.decode("utf-8", errors="replace")
                grouped: dict[tuple[int, int, int], list[tuple[str, float, float, float, float]]] = {}
                for row_idx, row in enumerate(tsv_text.splitlines()):
                    if row_idx == 0 or not row.strip():
                        continue
                    cols = row.split("\t")
                    if len(cols) < 12 or cols[0] != "5":
                        continue
                    w_str = cols[11].strip()
                    if not w_str:
                        continue
                    try:
                        conf = float(cols[10])
                        if conf < 0:
                            continue
                        key = (int(cols[2]), int(cols[3]), int(cols[4]))
                        lx = float(cols[6]) * pt_scale
                        ly = float(cols[7]) * pt_scale
                        lw = max(0.5, float(cols[8])) * pt_scale
                        lh = max(0.5, float(cols[9])) * pt_scale
                    except ValueError:
                        continue
                    grouped.setdefault(key, []).append((w_str, lx, ly, lx + lw, ly + lh))
                return [
                    {"t": " ".join(w[0] for w in ws), "w": ws}
                    for ws in grouped.values()
                    if ws
                ]
        except Exception:
            return []
        finally:
            with contextlib.suppress(OSError):
                img_path.unlink(missing_ok=True)
        return []

    def _stop_proc(self) -> None:
        proc = self._proc
        self._proc = None
        if proc is not None:
            with contextlib.suppress(Exception):
                if proc.stdin is not None:
                    proc.stdin.write("__QUIT__\n")
                    proc.stdin.flush()
                    proc.stdin.close()
            if self._job_attached and self._hjob and self._k32 is not None:
                with contextlib.suppress(Exception):
                    self._k32.TerminateJobObject(self._hjob, 0)
            with contextlib.suppress(Exception):
                proc.kill()
            with contextlib.suppress(Exception):
                proc.wait(timeout=2.0)
        if self._hjob and self._k32 is not None:
            with contextlib.suppress(Exception):
                self._k32.CloseHandle(self._hjob)
        self._hjob = None
        self._k32 = None
        self._job_attached = False

    def close(self) -> None:
        self._stop_proc()
        if self._tmp_obj is not None:
            with contextlib.suppress(Exception):
                self._tmp_obj.cleanup()
            self._tmp_obj = None
            self._tmp_dir = None

    def __enter__(self) -> "_PdfOcrSession":
        return self

    def __exit__(self, exc_type: Any, exc: Any, tb: Any) -> None:
        self.close()


def _pdf_page_has_visual_content(page: Any, drawings: Optional[list[Any]] = None) -> bool:
    """Return True if ``page`` has embedded images or vector paths that could depict text."""
    try:
        if page.get_images():
            return True
    except Exception:
        pass
    if drawings is not None:
        return len(drawings) > 0
    try:
        return len(page.get_drawings()) > 0
    except Exception:
        return False


def conv_pdf_to_text(src: Path, dst: Path) -> None:
    ext = dst.suffix.lstrip(".").lower()
    if BACKENDS.pymupdf:
        fitz: Any = _import_fitz()
        doc = fitz.open(str(src))
        try:
            if getattr(doc, "needs_pass", False):
                raise RuntimeError("PDF is password protected")
            if len(doc) == 0:
                raise RuntimeError("PDF has 0 pages")
            if ext in ("html", "htm"):
                with open(dst, "w", encoding="utf-8") as out_fh:
                    out_fh.write("<!DOCTYPE html><html><head><meta charset='utf-8'></head><body>\n")
                    for idx, page in enumerate(doc):
                        _report_subprogress(idx + 1, len(doc), f"Page {idx + 1} of {len(doc)}")
                        if idx > 0:
                            out_fh.write("\n<hr/>\n")
                        out_fh.write(page.get_text("html"))
                    out_fh.write("\n</body></html>")
                return
            wrote_any = False
            with _PdfOcrSession() as ocr_sess, open(dst, "w", encoding="utf-8-sig") as out_fh:
                for idx, page in enumerate(doc):
                    _report_subprogress(idx + 1, len(doc), f"Page {idx + 1} of {len(doc)}")
                    page_txt = (page.get_text("text") or "").strip()
                    if not page_txt and _pdf_page_has_visual_content(page):
                        ocr_lines = ocr_sess.ocr_page(page)
                        if ocr_lines:
                            ocr_sorted = sorted(
                                ocr_lines,
                                key=lambda ln: (round(min(w[2] for w in ln["w"]) / 4.0), min(w[1] for w in ln["w"])),
                            )
                            page_txt = "\n".join(ln["t"] for ln in ocr_sorted if ln["t"].strip()).strip()
                    if idx > 0:
                        out_fh.write("\n\n")
                    if page_txt:
                        wrote_any = True
                        out_fh.write(page_txt)
            if not wrote_any:
                dst.unlink(missing_ok=True)
                raise RuntimeError("PDF contains no extractable or recognizable text")
            return
        finally:
            doc.close()
    try:
        pypdf_mod: Any = importlib.import_module("pypdf")
        PdfReader = pypdf_mod.PdfReader
    except ImportError:
        lo_convert(src, dst)
        return
    reader = PdfReader(str(src))
    if len(reader.pages) == 0:
        raise RuntimeError("PDF has 0 pages")
    text = "\n".join((page.extract_text() or "") for page in reader.pages)
    if ext in ("html", "htm"):
        body = _html_mod.escape(text)
        dst.write_text(
            f"<!DOCTYPE html><html><head><meta charset='utf-8'></head><body><pre>{body}</pre></body></html>",
            encoding="utf-8",
        )
    else:
        if not text.strip():
            raise RuntimeError("PDF contains no extractable text")
        dst.write_text(text, encoding="utf-8-sig")


# --------------------------------------------------------------------------- #
#  Structured PDF -> Markdown (PyMuPDF layout & typography analysis)
# --------------------------------------------------------------------------- #

_PDF_PUA_MAP = str.maketrans({
    "\ue084": "<", "\ue085": ">", "\ue086": "≤", "\ue087": "≥",
    "\ue09e": "(", "\ue09f": ")", "\ue0a0": "[", "\ue0a1": "]",
    "\ue0c1": "λ", "\uf0b7": "•", "\uf0a7": "▪", "\uf076": "✓",
})
_MD_MONO_RE = re.compile(r"(courier|consolas|mono|menlo|monaco|inconsolata|fira|sourcecode)", re.I)
_MD_SYM_RE = re.compile(r"(opensymbol|wingdings|webdings|zapfdingbats|^symbol$)", re.I)
_MD_BULLET_RE = re.compile(r"^([•◦▪▫●○■□–—-]|\uf0b7|\*)\s+(.*)$")
_MD_SOLO_BULLET_RE = re.compile(r"^([•◦▪▫●○■□]|\*)$")
_MD_NUM_RE = re.compile(r"^(\d{1,3})[.)]\s+(.*)$")
_MD_SOLO_NUM_RE = re.compile(r"^(\d{1,3})\)$")
_MD_REF_RE = re.compile(r"^(\[\d{1,4}\])\s+(.*)$")
_MD_SOLO_REF_RE = re.compile(r"^(\[\d{1,4}\])$")
_MD_SPACES_RE = re.compile(r" {2,}")
_MD_WORD_RE = re.compile(r"[A-Za-z]{4,}")
_MD_MATH_OR_OP_RE = re.compile(r"[={}<>≤≥∑⋅]|^\w\s*=")
_MD_TRAILING_COMMA_RE = re.compile(r"[,;]$")
_MD_TRAILING_PUNCT_RE = re.compile(r"[,;:!?]$")
_MD_NUM_PREFIX_RE = re.compile(r"^\d+(\.\d+)*\.")
_MD_WS_COLLAPSE_RE = re.compile(r"\s+")
_MD_TRAILING_WORD_RE = re.compile(r"[A-Za-z]+$")
_MD_LEADING_WORD_RE = re.compile(r"^[A-Za-z]+")
_MD_STAR_SPACE_RE = re.compile(r"\* \*")
_MD_DBL_STAR_SPACE_RE = re.compile(r"\*\* \*\*")
_MD_PAGE_NUM_RE = re.compile(r"(?:page\s*)?\d{1,4}|[-–—]\s*\d{1,4}\s*[-–—]", re.I)


def _md_clean_text(s: str) -> str:
    s = s.translate(_PDF_PUA_MAP).replace("\u00a0", " ").replace("\ufeff", "")
    return _MD_SPACES_RE.sub(" ", s)


def _md_is_mono(font: str) -> bool:
    return bool(_MD_MONO_RE.search(font or ""))


def _md_is_sym(font: str) -> bool:
    return bool(_MD_SYM_RE.search(font or ""))


def _md_is_bold(font: str, flags: int) -> bool:
    fl = (font or "").lower()
    return bool(flags & 16) or "bold" in fl or "black" in fl


def _md_is_italic(font: str, flags: int) -> bool:
    fl = (font or "").lower()
    return bool(flags & 2) or "italic" in fl or "oblique" in fl


def _md_analyze_typography(doc: Any, text_flags: int = 0) -> tuple[float, list[float], set[str], dict[int, list]]:
    """Return (body_size, heading_tiers_desc, doc_words_lower, cached_page_blocks)."""
    size_counts: Counter[float] = Counter()
    words: set[str] = set()
    cached_blocks: dict[int, list] = {}
    n_analyze = min(len(doc), 60)
    total_md_steps = max(1, n_analyze + len(doc))
    for i in range(n_analyze):
        _report_subprogress(i + 1, total_md_steps, f"Analyzing page {i + 1} of {len(doc)}")
        page = doc[i]
        pdict = page.get_text("dict", flags=text_flags) if text_flags else page.get_text("dict")
        text_blocks = [b for b in pdict.get("blocks", ()) if b.get("type") == 0]
        cached_blocks[i] = text_blocks
        for b in text_blocks:
            for ln in b["lines"]:
                line_txt: list[str] = []
                for sp in ln["spans"]:
                    txt = sp["text"]
                    stripped = txt.strip()
                    if not stripped:
                        continue
                    line_txt.append(txt)
                    if not _md_is_mono(sp["font"]) and not _md_is_sym(sp["font"]):
                        size_counts[round(sp["size"], 1)] += len(stripped)
                for w in _MD_WORD_RE.findall("".join(line_txt)):
                    words.add(w.lower())

    body_size = size_counts.most_common(1)[0][0] if size_counts else 11.0
    large = sorted((sz for sz, cnt in size_counts.items() if sz >= body_size * 1.11 and cnt >= 3), reverse=True)
    tiers: list[float] = []
    for sz in large:
        if not tiers or abs(tiers[-1] - sz) > 1.2:
            tiers.append(sz)
    return body_size, tiers[:4], words, cached_blocks


def _md_heading_level(size: float, body_size: float, tiers: list[float],
                      is_bold: bool, has_sym: bool, text: str, line_count: int) -> int:
    if not text or has_sym or len(text) <= 1 or len(text) > 160 or line_count > 3:
        return 0
    first_ch = text[:1]
    if first_ch.islower() or first_ch in "•◦▪▫●○■□([-\"'" or _MD_TRAILING_COMMA_RE.search(text):
        return 0
    if _MD_MATH_OR_OP_RE.search(text):
        return 0
    for idx, tier_sz in enumerate(tiers):
        if abs(size - tier_sz) <= 1.2 or size >= tier_sz - 0.5:
            return min(idx + 1, 4)
    if size >= body_size * 1.11 and not _MD_TRAILING_COMMA_RE.search(text):
        return 2 if size < body_size * 1.35 else 1
    if is_bold and line_count == 1 and len(text) <= 72:
        if not _MD_TRAILING_PUNCT_RE.search(text) and (not text.endswith(".") or _MD_NUM_PREFIX_RE.match(text)):
            if not _MD_REF_RE.match(text) and not text.startswith("©") and len(text.split()) <= 10:
                return min(len(tiers) + 1, 4) if tiers else 3
    return 0


def _md_diagram_boxes(page: Any, drawings: Optional[list[Any]] = None) -> list[tuple[float, float, float, float]]:
    """Cluster dense non-frame vector drawings into diagram regions via sweep-line."""
    pw, ph = page.rect.width, page.rect.height
    raw_drawings = drawings if drawings is not None else page.get_drawings()
    if len(raw_drawings) > 2500:
        return []
    rects = []
    for d in raw_drawings:
        r = d.get("rect")
        if not r or (r.width > pw * 0.88 and r.height > ph * 0.85) or (r.width < 1 and r.height < 1):
            continue
        rects.append((r.x0, r.y0, r.x1, r.y1))
        if len(rects) >= 1500:
            break
    if len(rects) < 4:
        return []
    pad = 14.0
    active: list[list[Any]] = []
    retired: list[list[Any]] = []
    for x0, y0, x1, y1 in sorted(rects, key=lambda r: (r[1], r[0])):
        still_active: list[list[Any]] = []
        hit = None
        for c in active:
            cb = c[0]
            if cb[3] + pad < y0:
                retired.append(c)
                continue
            still_active.append(c)
            if not (x1 + pad < cb[0] or x0 - pad > cb[2] or y1 + pad < cb[1]):
                if hit is None:
                    hit = c
                else:
                    # Merge overlapping active cluster directly
                    hb = hit[0]
                    hb[0], hb[1] = min(hb[0], cb[0]), min(hb[1], cb[1])
                    hb[2], hb[3] = max(hb[2], cb[2]), max(hb[3], cb[3])
                    hit[1] += c[1]
                    still_active.pop()
        active = still_active
        if hit is not None:
            cb = hit[0]
            cb[0], cb[1], cb[2], cb[3] = min(cb[0], x0), min(cb[1], y0), max(cb[2], x1), max(cb[3], y1)
            hit[1] += 1
        else:
            active.append([[x0, y0, x1, y1], 1])
    clusters = retired + active
    changed = True
    while changed and len(clusters) > 1:
        changed = False
        nxt: list[list[Any]] = []
        for b, cnt in sorted(clusters, key=lambda c: (c[0][1], c[0][0])):
            hit = next(
                (o for o in nxt if not (b[2] + pad < o[0][0] or b[0] - pad > o[0][2] or b[3] + pad < o[0][1] or b[1] - pad > o[0][3])),
                None,
            )
            if hit is not None:
                ob = hit[0]
                ob[0], ob[1], ob[2], ob[3] = min(ob[0], b[0]), min(ob[1], b[1]), max(ob[2], b[2]), max(ob[3], b[3])
                hit[1] += cnt
                changed = True
            else:
                nxt.append([b, cnt])
        clusters = nxt
    return [(b[0], b[1], b[2], b[3]) for b, cnt in clusters if cnt >= 4 and (b[2] - b[0]) >= 35 and (b[3] - b[1]) >= 20]


def _md_overlap(inner: tuple[float, float, float, float],
                outer: tuple[float, float, float, float], pad: float = 0.0) -> float:
    ix0, iy0 = max(inner[0], outer[0] - pad), max(inner[1], outer[1] - pad)
    ix1, iy1 = min(inner[2], outer[2] + pad), min(inner[3], outer[3] + pad)
    if ix1 <= ix0 or iy1 <= iy0:
        return 0.0
    return ((ix1 - ix0) * (iy1 - iy0)) / max((inner[2] - inner[0]) * (inner[3] - inner[1]), 1.0)


def _md_real_tables(page: Any) -> list[tuple[tuple[float, float, float, float], str]]:
    """Extract genuine grid tables while ignoring sparse flowchart diagram boxes."""
    out: list[tuple[tuple[float, float, float, float], str]] = []
    try:
        finder = page.find_tables()
    except Exception:
        return out
    for t in getattr(finder, "tables", []):
        if t.row_count < 2 or t.col_count < 2:
            continue
        rows = t.extract()
        if not rows:
            continue
        non_empty = [sum(1 for c in row if c and c.strip()) for row in rows]
        if sum(1 for k in non_empty if k >= 2) < 2 or sum(non_empty) < (t.row_count * t.col_count) * 0.5:
            continue
        if max((len((c or "").splitlines()) for row in rows for c in row), default=1) > 4:
            continue
        clean = [[_MD_WS_COLLAPSE_RE.sub(" ", (c or "")).strip().replace("|", "\\|") for c in row] for row in rows]
        hdr = "| " + " | ".join(clean[0]) + " |"
        sep = "| " + " | ".join("---" for _ in clean[0]) + " |"
        body = ["| " + " | ".join(r) + " |" for r in clean[1:]]
        tb = t.bbox
        out.append(((float(tb[0]), float(tb[1]), float(tb[2]), float(tb[3])), "\n".join([hdr, sep, *body])))
    return out


def _md_format_spans(spans: list[dict]) -> str:
    runs: list[tuple[str, str]] = []
    for sp in spans:
        txt = _md_clean_text(sp["text"])
        if not txt:
            continue
        if _md_is_sym(sp["font"]):
            st = ""
        elif _md_is_mono(sp["font"]):
            st = "c"
        else:
            b, it = _md_is_bold(sp["font"], sp["flags"]), _md_is_italic(sp["font"], sp["flags"])
            st = "bi" if (b and it) else ("b" if b else ("i" if it else ""))
        if runs and runs[-1][0] == st:
            runs[-1] = (st, runs[-1][1] + txt)
        else:
            runs.append((st, txt))
    wrap = {"b": "**", "i": "*", "bi": "***", "c": "`"}
    parts = []
    for st, txt in runs:
        m = wrap.get(st)
        if not m or not txt.strip():
            parts.append(txt)
            continue
        lead = txt[: len(txt) - len(txt.lstrip())]
        trail = txt[len(txt.rstrip()) :]
        parts.append(f"{lead}{m}{txt.strip()}{m}{trail}")
    return "".join(parts)


def _md_join_lines(lines: list[str], doc_words: set[str]) -> str:
    out = ""
    for raw in lines:
        seg = raw.strip()
        if not seg:
            continue
        if not out:
            out = seg
            continue
        if out.endswith("-") and len(out) >= 2 and out[-2].isalpha() and seg[0].islower():
            lw = _MD_TRAILING_WORD_RE.findall(out[:-1])
            rw = _MD_LEADING_WORD_RE.findall(seg)
            out = (out[:-1] + seg) if (lw and rw and (lw[0] + rw[0]).lower() in doc_words) else (out + seg)
        else:
            out = out + " " + seg
    return _MD_STAR_SPACE_RE.sub(" ", _MD_DBL_STAR_SPACE_RE.sub(" ", out))


def _md_merge_split_markers(raw_lines: list[str], styled_lines: list[str]) -> tuple[list[str], list[str]]:
    p_out, s_out, i = [], [], 0
    while i < len(raw_lines):
        rp = raw_lines[i]
        sp = styled_lines[i] if i < len(styled_lines) else rp
        if (_MD_SOLO_NUM_RE.match(rp) or _MD_SOLO_BULLET_RE.match(rp) or _MD_SOLO_REF_RE.match(rp)) and i + 1 < len(raw_lines):
            sp_n = styled_lines[i + 1] if i + 1 < len(styled_lines) else raw_lines[i + 1]
            p_out.append(f"{rp} {raw_lines[i + 1]}")
            s_out.append(f"{sp} {sp_n}")
            i += 2
        else:
            p_out.append(rp)
            s_out.append(sp)
            i += 1
    return p_out, s_out


_MD_DIGITS_NORM_RE = re.compile(r"\d+")
_MD_SLASH_PAGE_RE = re.compile(r"^\d{1,4}\s*/\s*\d{1,4}$")
_MD_OCR_SUBBULLET_RE = re.compile(r"^o\s+(?=[A-Z0-9*\"'`(\[])")
_MD_SECTION_START_RE = re.compile(
    r"^(?:User prompt:|Response:|Part\s+\d+|Slide\s+\d+|Step\s+\d+|Table\s+[IVX0-9]+|Abstract\b|References\b)",
    re.I,
)


def _md_blocks_have_text(blocks: Sequence[dict[str, Any]]) -> bool:
    return any(
        sp.get("text", "").strip()
        for b in blocks
        for ln in b.get("lines", ())
        for sp in ln.get("spans", ())
    )


def _dedup_sorted_coords(vals: Sequence[float], tol: float = 4.0) -> list[float]:
    if not vals:
        return []
    out: list[float] = []
    cur_sum = 0.0
    cur_cnt = 0
    last_v = 0.0
    for v in sorted(vals):
        if cur_cnt == 0 or (v - last_v) <= tol:
            cur_sum += v
            cur_cnt += 1
            last_v = v
        else:
            out.append(cur_sum / cur_cnt)
            cur_sum = v
            cur_cnt = 1
            last_v = v
    if cur_cnt:
        out.append(cur_sum / cur_cnt)
    return out


def _ocr_vector_tables(
    drawings: Sequence[dict[str, Any]],
    pw: float,
    ph: float,
    ocr_lines: Sequence[dict[str, Any]],
) -> list[tuple[tuple[float, float, float, float], str]]:
    """Reconstruct bordered Markdown tables on vector-outlined/OCR pages in O(N) without PyMuPDF glyph stalls."""
    if not drawings or not ocr_lines:
        return []
    big_rects: list[tuple[float, float, float, float]] = []
    for d in drawings:
        r = d.get("rect")
        if r is None:
            continue
        w, h = float(r.width), float(r.height)
        if w > pw * 0.92 and h > ph * 0.90:
            continue
        if w > 24.0 or h > 14.0:
            big_rects.append((float(r.x0), float(r.y0), float(r.x1), float(r.y1)))
            if len(big_rects) >= 4000:
                break
    if len(big_rects) < 4:
        return []

    pad = 4.0
    clusters: list[tuple[list[float], list[tuple[float, float, float, float]]]] = []
    for rx0, ry0, rx1, ry1 in sorted(big_rects, key=lambda it: (it[1], it[0])):
        hit_idx: Optional[int] = None
        for idx, (cb, items) in enumerate(clusters):
            if not (rx1 + pad < cb[0] or rx0 - pad > cb[2] or ry1 + pad < cb[1] or ry0 - pad > cb[3]):
                if hit_idx is None:
                    cb[0], cb[1] = min(cb[0], rx0), min(cb[1], ry0)
                    cb[2], cb[3] = max(cb[2], rx1), max(cb[3], ry1)
                    items.append((rx0, ry0, rx1, ry1))
                    hit_idx = idx
                else:
                    hb, hitems = clusters[hit_idx]
                    hb[0], hb[1] = min(hb[0], cb[0]), min(hb[1], cb[1])
                    hb[2], hb[3] = max(hb[2], cb[2]), max(hb[3], cb[3])
                    hitems.extend(items)
                    cb[0], cb[1], cb[2], cb[3] = 1e9, 1e9, -1e9, -1e9
                    items.clear()
        if hit_idx is None:
            clusters.append(([rx0, ry0, rx1, ry1], [(rx0, ry0, rx1, ry1)]))

    all_words: list[tuple[str, float, float, float, float]] = [
        w for ln in ocr_lines for w in ln.get("w", ())
    ]
    if not all_words:
        return []

    tables_out: list[tuple[tuple[float, float, float, float], str]] = []
    for cb, items in clusters:
        if len(items) < 4:
            continue
        cw = cb[2] - cb[0]
        ch = cb[3] - cb[1]
        if cw < 80.0 or ch < 24.0:
            continue
        raw_ys: list[float] = []
        raw_xs: list[float] = []
        for x0, y0, x1, y1 in items:
            rw, rh = x1 - x0, y1 - y0
            if rh <= 3.5 and rw >= 24.0:
                raw_ys.append((y0 + y1) * 0.5)
            elif rw >= max(40.0, cw * 0.45) and rh >= 12.0:
                raw_ys.append(y0)
                raw_ys.append(y1)
            if rw <= 3.5 and rh >= 12.0:
                raw_xs.append((x0 + x1) * 0.5)
            elif 20.0 <= rw <= cw * 0.92 and rh >= 12.0:
                raw_xs.append(x0)
                raw_xs.append(x1)
        ys = _dedup_sorted_coords(raw_ys, tol=4.0)
        xs = _dedup_sorted_coords(raw_xs, tol=5.0)
        if len(ys) < 3 or len(xs) < 3:
            continue
        n_rows = len(ys) - 1
        n_cols = len(xs) - 1
        if n_rows > 120 or n_cols > 20:
            continue

        grid: list[list[list[tuple[float, float, str]]]] = [
            [[] for _ in range(n_cols)] for _ in range(n_rows)
        ]
        tx0, ty0, tx1, ty1 = xs[0], ys[0], xs[-1], ys[-1]
        for wtxt, wx0, wy0, wx1, wy1 in all_words:
            wmx = (wx0 + wx1) * 0.5
            wmy = (wy0 + wy1) * 0.5
            if wmx < tx0 - 4.0 or wmx > tx1 + 4.0 or wmy < ty0 - 4.0 or wmy > ty1 + 4.0:
                continue
            r_hit = -1
            for ri in range(n_rows):
                if (ys[ri] - (4.0 if ri == 0 else 0.5)) <= wmy <= (ys[ri + 1] + (4.0 if ri == n_rows - 1 else 0.5)):
                    r_hit = ri
                    break
            c_hit = -1
            for ci in range(n_cols):
                if (xs[ci] - (4.0 if ci == 0 else 0.5)) <= wmx <= (xs[ci + 1] + (4.0 if ci == n_cols - 1 else 0.5)):
                    c_hit = ci
                    break
            if r_hit >= 0 and c_hit >= 0:
                grid[r_hit][c_hit].append((wy0, wx0, wtxt))

        rows_str: list[list[str]] = []
        for ri in range(n_rows):
            row_cells: list[str] = []
            for ci in range(n_cols):
                cell_words = grid[ri][ci]
                if not cell_words:
                    row_cells.append("")
                else:
                    cell_words.sort(key=lambda it: (round(it[0] / 4.0), it[1]))
                    txt = _MD_WS_COLLAPSE_RE.sub(" ", " ".join(w[2] for w in cell_words)).strip().replace("|", "\\|")
                    row_cells.append(txt)
            if any(row_cells):
                rows_str.append(row_cells)

        if len(rows_str) < 2:
            continue
        non_empty = [sum(1 for c in row if c) for row in rows_str]
        if sum(1 for k in non_empty if k >= 2) < 2 or sum(non_empty) < (len(rows_str) * n_cols) * 0.45:
            continue
        hdr = "| " + " | ".join(rows_str[0]) + " |"
        sep = "| " + " | ".join("---" for _ in rows_str[0]) + " |"
        body = ["| " + " | ".join(r) + " |" for r in rows_str[1:]]
        tables_out.append(((tx0, ty0, tx1, ty1), "\n".join([hdr, sep, *body])))

    return tables_out


def _ocr_margin_norm_key(text: str) -> str:
    return _MD_DIGITS_NORM_RE.sub("#", _MD_WS_COLLAPSE_RE.sub(" ", text).strip().lower())


def _is_extreme_margin_bbox(ly0: float, ly1: float, ph: float) -> bool:
    return ph > 0 and (ly1 <= ph * 0.052 or ly0 >= ph * 0.935)


def _ocr_line_geometry(ln: dict[str, Any]) -> Optional[tuple[float, float, float, float, str, float]]:
    words = ln.get("w", ())
    txt = (ln.get("t") or "").strip()
    if not words or not txt:
        return None
    lx0 = min(w[1] for w in words)
    ly0 = min(w[2] for w in words)
    lx1 = max(w[3] for w in words)
    ly1 = max(w[4] for w in words)
    alpha_heights = sorted(
        max(1.0, w[4] - w[2])
        for w in words
        if any(ch.isalnum() for ch in w[0])
    )
    if alpha_heights:
        dom_sz = alpha_heights[len(alpha_heights) // 2]
    else:
        dom_sz = max(1.0, ly1 - ly0)
    return (lx0, ly0, lx1, ly1, txt, round(dom_sz, 1))


_MD_SOLO_OCR_MARKER_RE = re.compile(r"^(?:[•◦▪▫●○■□–—*-]|\d{1,3}[.)])$")


def _ocr_lines_to_blocks(
    ocr_lines: Sequence[dict[str, Any]],
    tbl_boxes: Sequence[tuple[float, float, float, float]],
    ph: float,
    repeated_margins: set[str],
) -> list[dict[str, Any]]:
    """Group OCR lines into PyMuPDF-compatible text block dicts for structured Markdown formatting."""
    raw_parsed: list[tuple[float, float, float, float, str, float]] = []
    for ln in ocr_lines:
        geom = _ocr_line_geometry(ln)
        if geom is None:
            continue
        lx0, ly0, lx1, ly1, txt, sz = geom
        if any(_md_overlap((lx0, ly0, lx1, ly1), tb) >= 0.5 for tb in tbl_boxes):
            continue
        if _is_extreme_margin_bbox(ly0, ly1, ph):
            if _MD_SLASH_PAGE_RE.match(txt) or _ocr_margin_norm_key(txt) in repeated_margins:
                continue
        elif (ly0 >= ph * 0.90 or ly1 <= ph * 0.08) and _MD_SLASH_PAGE_RE.match(txt):
            continue
        raw_parsed.append(geom)

    if not raw_parsed:
        return []

    raw_parsed.sort(key=lambda g: (round(g[1] / 5.0), g[0]))

    # Merge detached solo bullets/numbers ('•', '1.') with the text line sitting to their right on the same row
    parsed: list[tuple[float, float, float, float, str, float]] = []
    idx_p = 0
    while idx_p < len(raw_parsed):
        cx0, cy0, cx1, cy1, ctxt, csz = raw_parsed[idx_p]
        if _MD_SOLO_OCR_MARKER_RE.match(ctxt) and (idx_p + 1) < len(raw_parsed):
            nx0, ny0, nx1, ny1, ntxt, nsz = raw_parsed[idx_p + 1]
            nh = max(4.0, ny1 - ny0)
            cur_ymid = (cy0 + cy1) * 0.5
            if nx0 >= cx0 and (ny0 - nh * 0.6) <= cur_ymid <= (ny1 + nh * 0.6):
                marker = "•" if ctxt in ("*", "-", "–", "—") else ctxt
                parsed.append((cx0, min(cy0, ny0), nx1, max(cy1, ny1), f"{marker} {ntxt}", nsz))
                idx_p += 2
                continue
        if _MD_SOLO_OCR_MARKER_RE.match(ctxt) and len(ctxt) == 1 and ctxt not in "0123456789":
            # Drop stray isolated noise dot that had no text beside it
            idx_p += 1
            continue
        parsed.append((cx0, cy0, cx1, cy1, ctxt, csz))
        idx_p += 1

    if not parsed:
        return []

    base_x0 = min(g[0] for g in parsed)
    blocks: list[dict[str, Any]] = []
    cur_lines: list[tuple[float, float, float, float, str, float]] = []

    def _flush_cur() -> None:
        if not cur_lines:
            return
        bx0 = min(x[0] for x in cur_lines)
        by0 = min(x[1] for x in cur_lines)
        bx1 = max(x[2] for x in cur_lines)
        by1 = max(x[3] for x in cur_lines)
        blocks.append({
            "type": 0,
            "bbox": (bx0, by0, bx1, by1),
            "lines": [
                {
                    "bbox": (lx0, ly0, lx1, ly1),
                    "spans": [{"text": ltxt, "size": lsz, "font": "OCR", "flags": 0}],
                }
                for lx0, ly0, lx1, ly1, ltxt, lsz in cur_lines
            ],
        })
        cur_lines.clear()

    for lx0, ly0, lx1, ly1, txt, sz in parsed:
        if lx0 > base_x0 + 18.0 and _MD_OCR_SUBBULLET_RE.match(txt):
            txt = "◦ " + txt[1:].lstrip()
        is_list_start = bool(_MD_BULLET_RE.match(txt) or _MD_NUM_RE.match(txt) or _MD_REF_RE.match(txt))
        if not cur_lines:
            cur_lines.append((lx0, ly0, lx1, ly1, txt, sz))
            continue
        px0, py0, px1, py1, ptxt, psz = cur_lines[-1]
        bx0 = cur_lines[0][0]
        max_w = max(x[2] - x[0] for x in cur_lines)
        v_gap = ly0 - py1
        ref_h = max(py1 - py0, ly1 - ly0, 4.0)
        size_diff = abs(sz - psz) / max(sz, psz, 1.0)
        first_ch = txt[:1]
        is_wrapped_continuation = (
            not is_list_start
            and _MD_SECTION_START_RE.match(txt) is None
            and 0.0 <= v_gap <= ref_h * 0.80
            and abs(lx0 - bx0) <= 34.0
            and size_diff <= 0.32
            and (first_ch.islower() or first_ch in "([\"'" or not ptxt.rstrip().endswith((".", ":", "?", "!")))
        )
        if is_wrapped_continuation:
            new_block = False
        else:
            new_block = (
                v_gap > ref_h * 0.75
                or v_gap < -ref_h * 0.45
                or lx0 > px1 + 18.0
                or abs(lx0 - bx0) > 34.0
                or size_diff > 0.30
                or is_list_start
                or _MD_SECTION_START_RE.match(txt) is not None
                or (max_w > 180.0 and (px1 - bx0) < max_w * 0.65 and first_ch.isupper())
            )
        if new_block:
            _flush_cur()
        cur_lines.append((lx0, ly0, lx1, ly1, txt, sz))

    _flush_cur()
    return blocks


def _compute_tiers_from_counts(
    size_counts: Counter[float], default_body: float = 11.0, min_ratio: float = 1.28
) -> tuple[float, list[float]]:
    body_size = size_counts.most_common(1)[0][0] if size_counts else default_body
    large = sorted((sz for sz, cnt in size_counts.items() if sz >= body_size * min_ratio and cnt >= 3), reverse=True)
    tiers: list[float] = []
    for sz in large:
        if not tiers or abs(tiers[-1] - sz) > max(1.0, body_size * 0.14):
            tiers.append(sz)
    return body_size, tiers[:4]


def conv_pdf_to_md_structured(src: Path, dst: Path, force_ocr: bool = False, ocr_dpi: int = 180) -> None:
    """Convert PDF to clean structured GitHub-Flavored Markdown via PyMuPDF + built-in OCR fallback."""
    fitz: Any = _import_fitz()
    doc = fitz.open(str(src))
    try:
        if doc.needs_pass:
            raise RuntimeError("PDF is password protected")
        if len(doc) == 0:
            raise RuntimeError("PDF has 0 pages")
        text_flags = getattr(fitz, "TEXTFLAGS_DICT", 0) & ~getattr(fitz, "TEXT_PRESERVE_IMAGES", 0)
        body_size, tiers, doc_words, cached_blocks = _md_analyze_typography(doc, text_flags=text_flags)

        ocr_pages_raw: dict[int, tuple[float, float, list[dict[str, Any]], list[tuple[tuple[float, float, float, float], str]]]] = {}
        margin_page_hits: Counter[str] = Counter()
        ocr_size_counts: Counter[float] = Counter()

        n_analyze_done = min(len(doc), 60)
        total_md_steps = max(1, n_analyze_done + len(doc))

        # Pass 1 for textless visual pages (zero cost on normal digital PDFs unless force_ocr=True)
        with _PdfOcrSession() as ocr_sess:
            for page_idx, page in enumerate(doc):
                blocks_probe = cached_blocks.get(page_idx)
                if blocks_probe is None:
                    pdict_p = page.get_text("dict", flags=text_flags) if text_flags else page.get_text("dict")
                    blocks_probe = [b for b in pdict_p.get("blocks", ()) if b.get("type") == 0]
                    cached_blocks[page_idx] = blocks_probe
                if not force_ocr and _md_blocks_have_text(blocks_probe):
                    continue
                try:
                    p_drawings = page.get_drawings()
                except Exception:
                    p_drawings = []
                if not force_ocr and not _pdf_page_has_visual_content(page, drawings=p_drawings):
                    continue
                _report_subprogress(
                    n_analyze_done + min(page_idx + 1, max(1, len(doc) - 1)),
                    total_md_steps,
                    f"OCR page {page_idx + 1} of {len(doc)}",
                )
                ocr_lines = ocr_sess.ocr_page(page, target_dpi=ocr_dpi)
                if not ocr_lines:
                    continue
                pw_p, ph_p = float(page.rect.width), float(page.rect.height)
                vec_tables = _ocr_vector_tables(p_drawings, pw_p, ph_p, ocr_lines)
                ocr_pages_raw[page_idx] = (pw_p, ph_p, ocr_lines, vec_tables)
                seen_margin_keys: set[str] = set()
                tbl_b_tmp = [tb for tb, _ in vec_tables]
                for oln in ocr_lines:
                    geom = _ocr_line_geometry(oln)
                    if geom is None:
                        continue
                    lx0, ly0, lx1, ly1, ltxt, lsz = geom
                    if _is_extreme_margin_bbox(ly0, ly1, ph_p):
                        mkey = _ocr_margin_norm_key(ltxt)
                        if mkey and mkey not in seen_margin_keys:
                            seen_margin_keys.add(mkey)
                            margin_page_hits[mkey] += 1
                        continue
                    if any(_md_overlap((lx0, ly0, lx1, ly1), tb) >= 0.5 for tb in tbl_b_tmp):
                        continue
                    if len(ocr_pages_raw) <= 60:
                        ocr_size_counts[lsz] += len(ltxt)
                    for w_match in _MD_WORD_RE.findall(ltxt):
                        doc_words.add(w_match.lower())

        min_repeat_pages = 3 if len(doc) >= 3 else 999999
        repeated_margins = {k for k, cnt in margin_page_hits.items() if cnt >= min_repeat_pages}
        ocr_body_size, ocr_tiers = _compute_tiers_from_counts(ocr_size_counts, default_body=6.4)

        items_all: list[tuple[str, str]] = []
        pending_code: list[str] = []

        for page_idx, page in enumerate(doc):
            _report_subprogress(n_analyze_done + page_idx + 1, total_md_steps, f"Page {page_idx + 1} of {len(doc)}")
            ph = float(page.rect.height)
            ocr_entry = ocr_pages_raw.pop(page_idx, None)
            if ocr_entry is not None:
                _pw_o, ph_o, ocr_lines_p, tables = ocr_entry
                diag_boxes: list[tuple[float, float, float, float]] = []
                tbl_boxes = [tb for tb, _ in tables]
                blocks = _ocr_lines_to_blocks(ocr_lines_p, tbl_boxes, ph_o, repeated_margins)
                cur_body_size, cur_tiers = ocr_body_size, ocr_tiers
                cached_blocks.pop(page_idx, None)
            else:
                try:
                    page_drawings = page.get_drawings()
                except Exception:
                    page_drawings = []
                diag_boxes = _md_diagram_boxes(page, drawings=page_drawings)
                tables = _md_real_tables(page) if len(page_drawings) <= 2500 else []
                tbl_boxes = [tb for tb, _ in tables]
                blocks = cached_blocks.pop(page_idx, None)
                if blocks is None:
                    pdict = page.get_text("dict", flags=text_flags) if text_flags else page.get_text("dict")
                    blocks = [b for b in pdict.get("blocks", ()) if b.get("type") == 0]
                cur_body_size, cur_tiers = body_size, tiers

            blocks.sort(key=lambda b: (round(b["bbox"][1] / 5.0), b["bbox"][0]))

            page_items: list[tuple[float, str, str]] = [(tb[1], "table", md) for tb, md in tables]
            for b in blocks:
                rb = b["bbox"]
                bbox: tuple[float, float, float, float] = (float(rb[0]), float(rb[1]), float(rb[2]), float(rb[3]))
                if any(_md_overlap(bbox, tb) >= 0.5 for tb in tbl_boxes):
                    continue
                spans = [sp for ln in b["lines"] for sp in ln["spans"] if sp["text"].strip()]
                if not spans:
                    continue
                raw_lines = [_md_clean_text("".join(sp["text"] for sp in ln["spans"])).strip() for ln in b["lines"]]
                raw_lines = [x for x in raw_lines if x]
                plain = " ".join(raw_lines).strip()
                if not plain:
                    continue
                if (bbox[1] > ph * 0.87 or bbox[3] < ph * 0.08) and (
                    _MD_PAGE_NUM_RE.fullmatch(plain) or _MD_SLASH_PAGE_RE.fullmatch(plain)
                ):
                    continue
                size_hist: dict[float, int] = {}
                for sp in spans:
                    sz = round(sp["size"], 1)
                    size_hist[sz] = size_hist.get(sz, 0) + len(sp["text"].strip())
                dom_size = max(size_hist.items(), key=lambda kv: kv[1])[0]
                dom_bold = all(_md_is_bold(sp["font"], sp["flags"]) for sp in spans)
                has_sym = any(_md_is_sym(sp["font"]) for sp in spans)
                all_mono = all(_md_is_mono(sp["font"]) for sp in spans)

                if dom_size < cur_body_size * 0.85 and any(_md_overlap(bbox, db, pad=28.0) >= 0.5 for db in diag_boxes):
                    continue

                if all_mono:
                    min_x = min(ln["bbox"][0] for ln in b["lines"] if any(sp["text"].strip() for sp in ln["spans"]))
                    char_w = max(dom_size * 0.58, 3.0)
                    code_lines = []
                    for ln in b["lines"]:
                        lt = "".join(sp["text"] for sp in ln["spans"]).replace("\u00a0", " ").rstrip()
                        if not lt.strip():
                            continue
                        if lt == lt.lstrip():
                            lt = (" " * max(0, int(round((ln["bbox"][0] - min_x) / char_w)))) + lt
                        code_lines.append(lt)
                    body = "\n".join(code_lines)
                    lang = "c" if ("#include " in body or ("double " in body and "{" in body)) else ""
                    page_items.append((bbox[1], "code", f"```{lang}\n{body}\n```"))
                    continue

                if ocr_entry is not None:
                    first_plain_ch = plain[:1]
                    if (
                        dom_size < cur_body_size * 1.28
                        or first_plain_ch.islower()
                        or first_plain_ch in "•◦▪▫●○■□([-\"'"
                        or (plain.endswith(".") and not _MD_NUM_PREFIX_RE.match(plain))
                        or len(plain) > 100
                    ):
                        h_lvl = 0
                    else:
                        h_lvl = _md_heading_level(dom_size, cur_body_size, cur_tiers, dom_bold, has_sym, plain, len(raw_lines))
                else:
                    h_lvl = _md_heading_level(dom_size, cur_body_size, cur_tiers, dom_bold, has_sym, plain, len(raw_lines))
                if h_lvl:
                    page_items.append((bbox[1], "h", f"{'#' * h_lvl} {_md_clean_text(_md_join_lines(raw_lines, doc_words)).strip()}"))
                    continue

                styled = [x for x in (_md_format_spans(ln["spans"]).strip() for ln in b["lines"]) if x]
                raw_m, styled_m = _md_merge_split_markers(raw_lines, styled)
                if any(_MD_BULLET_RE.match(p) or _MD_NUM_RE.match(p) or _MD_REF_RE.match(p) for p in raw_m):
                    items_md, cur, pfx = [], [], ""
                    for pl, sl in zip(raw_m, styled_m):
                        mb, mn, mr = _MD_BULLET_RE.match(pl), _MD_NUM_RE.match(pl), _MD_REF_RE.match(pl)
                        if mb or mn or mr:
                            if cur:
                                items_md.append(f"{pfx}{_md_join_lines(cur, doc_words)}")
                            if mb is not None:
                                pfx = "- "
                                cur = [_MD_BULLET_RE.sub(r"\2", sl, 1)]
                            elif mr is not None:
                                pfx = "- "
                                cur = [sl]
                            elif mn is not None:
                                pfx = f"{mn.group(1)}. "
                                cur = [_MD_NUM_RE.sub(r"\2", sl, 1)]
                        else:
                            cur.append(sl)
                    if cur:
                        items_md.append(f"{pfx}{_md_join_lines(cur, doc_words)}")
                    page_items.append((bbox[1], "list", "\n".join(items_md)))
                    continue

                para_md = (
                    "  \n".join(styled)
                    if len(raw_lines) <= 4 and all(len(x) < 42 and not x.endswith(".") for x in raw_lines)
                    else _md_join_lines(styled, doc_words)
                )
                page_items.append((bbox[1], "para", para_md))

            page_items.sort(key=lambda it: it[0])
            for _y0, kind, md in page_items:
                if kind == "code" and md.startswith("```\n"):
                    pending_code.append(md[4:-4])
                else:
                    if pending_code:
                        items_all.append(("code", "```\n" + "\n\n".join(pending_code) + "\n```"))
                        pending_code.clear()
                    items_all.append((kind, md))
        if pending_code:
            items_all.append(("code", "```\n" + "\n\n".join(pending_code) + "\n```"))
            pending_code.clear()

        non_empty_pieces = [val.strip() for _k, val in items_all if val.strip()]
        if not non_empty_pieces:
            raise RuntimeError("PDF contains no extractable or recognizable text")

        with open(dst, "w", encoding="utf-8") as wfh:
            wfh.write("\n\n".join(non_empty_pieces))
            wfh.write("\n")
    finally:
        doc.close()


# --------------------------------------------------------------------------- #
#  Presentations (PDF / DOCX <-> PPTX)
# --------------------------------------------------------------------------- #

_PPTX_EMU_PER_PT = 12700.0
_PPTX_EMU_PER_IN = 914400.0
_PPTX_MAX_PT = 4032.0  # PowerPoint OOXML max slide side = 56 in
_PPTX_MIN_PT = 72.0    # 1 in minimum


def _clamp_slide_pts(w_pt: float, h_pt: float) -> tuple[float, float]:
    """Clamp slide dimensions (in points) within PowerPoint's supported bounds."""
    if w_pt <= 0 or h_pt <= 0:
        return (960.0, 540.0)
    top = max(w_pt, h_pt)
    if top > _PPTX_MAX_PT:
        scale = _PPTX_MAX_PT / top
        w_pt *= scale
        h_pt *= scale
    return (max(_PPTX_MIN_PT, w_pt), max(_PPTX_MIN_PT, h_pt))


def _rgb_int_to_tuple(color_int: int) -> tuple[int, int, int]:
    """Unpack PyMuPDF packed 0xRRGGBB integer into (r, g, b) bytes."""
    return ((color_int >> 16) & 0xFF, (color_int >> 8) & 0xFF, color_int & 0xFF)


def _normalize_image_bytes(blob: bytes, max_side: int = 6000) -> Optional[tuple[bytes, str]]:
    """Return ``(normalized_bytes, mime_type)`` preserving PNG/JPEG directly and using JPEG for opaque photos."""
    if not blob:
        return None
    if BACKENDS.pillow:
        try:
            Image: Any = importlib.import_module("PIL.Image")
            with _allow_large_images(Image), Image.open(io.BytesIO(blob)) as im:
                fmt = (im.format or "").upper()
                orig_mode = im.mode
                if max(im.width, im.height) <= max_side:
                    if fmt == "PNG" and orig_mode in ("RGB", "RGBA", "L", "LA", "P"):
                        return blob, "image/png"
                    if fmt == "JPEG" and orig_mode in ("RGB", "L"):
                        return blob, "image/jpeg"
                has_alpha = orig_mode in ("RGBA", "LA") or (orig_mode == "P" and "transparency" in im.info)
                if max(im.width, im.height) > max_side:
                    scale = max_side / float(max(im.width, im.height))
                    im = im.resize(
                        (max(1, int(round(im.width * scale))), max(1, int(round(im.height * scale)))),
                        Image.LANCZOS,
                    )
                out = io.BytesIO()
                if has_alpha:
                    if im.mode not in ("RGBA", "LA"):
                        im = im.convert("RGBA")
                    im.save(out, format="PNG")
                    return out.getvalue(), "image/png"
                if orig_mode in ("1", "P") or (fmt in ("PNG", "GIF", "BMP") and (im.width * im.height) <= 2_000_000):
                    if im.mode not in ("RGB", "L"):
                        im = im.convert("RGB")
                    im.save(out, format="PNG")
                    return out.getvalue(), "image/png"
                if im.mode not in ("RGB", "L"):
                    im = im.convert("RGB")
                im.save(out, format="JPEG", quality=90)
                return out.getvalue(), "image/jpeg"
        except Exception:
            return None
    mime = "image/jpeg" if blob[:3] == b"\xff\xd8\xff" else "image/png"
    return blob, mime


def _normalize_image_stream(blob: bytes) -> Optional[io.BytesIO]:
    """Ensure image bytes are in a universally accepted raster format (PNG/JPEG)."""
    res = _normalize_image_bytes(blob)
    return io.BytesIO(res[0]) if res is not None else None


_DML_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
_PML_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
_REL_NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

_THEME_ENUM_KEY_MAP = {
    "DARK_1": "dk1",
    "LIGHT_1": "lt1",
    "DARK_2": "dk2",
    "LIGHT_2": "lt2",
    "ACCENT_1": "accent1",
    "ACCENT_2": "accent2",
    "ACCENT_3": "accent3",
    "ACCENT_4": "accent4",
    "ACCENT_5": "accent5",
    "ACCENT_6": "accent6",
    "HYPERLINK": "hlink",
    "FOLLOWED_HYPERLINK": "folhlink",
    "BACKGROUND_1": "bg1",
    "TEXT_1": "tx1",
    "BACKGROUND_2": "bg2",
    "TEXT_2": "tx2",
}


def _hex6_to_rgb01(hex_str: str) -> Optional[tuple[float, float, float]]:
    h = (hex_str or "").strip().lstrip("#")
    if len(h) != 6:
        return None
    try:
        r, g, b = _rgb_int_to_tuple(int(h, 16))
        return (r / 255.0, g / 255.0, b / 255.0)
    except ValueError:
        return None


def _apply_ooxml_color_mods(
    rgb01: tuple[float, float, float], color_elm: Any
) -> tuple[float, float, float]:
    """Apply OOXML DrawingML lumMod/lumOff/tint/shade modifiers to normalized RGB."""
    r, g, b = rgb01
    for child in color_elm:
        tag = child.tag.rsplit("}", 1)[-1]
        try:
            val = int(child.get("val", "0")) / 100000.0
        except (TypeError, ValueError):
            continue
        if tag == "lumMod":
            h, lum, s = colorsys.rgb_to_hls(r, g, b)
            r, g, b = colorsys.hls_to_rgb(h, max(0.0, min(1.0, lum * val)), s)
        elif tag == "lumOff":
            h, lum, s = colorsys.rgb_to_hls(r, g, b)
            r, g, b = colorsys.hls_to_rgb(h, max(0.0, min(1.0, lum + val)), s)
        elif tag == "tint":
            r = r * val + (1.0 - val)
            g = g * val + (1.0 - val)
            b = b * val + (1.0 - val)
        elif tag == "shade":
            r *= val
            g *= val
            b *= val
    return (max(0.0, min(1.0, r)), max(0.0, min(1.0, g)), max(0.0, min(1.0, b)))


def _pptx_extract_theme_colors(prs: Any) -> dict[str, tuple[float, float, float]]:
    """Build theme scheme color map (dk1, lt1, accent1..6, bg1, tx1...) for a Presentation."""
    colors: dict[str, tuple[float, float, float]] = {
        "dk1": (0.0, 0.0, 0.0),
        "lt1": (1.0, 1.0, 1.0),
        "dk2": (0.15, 0.2, 0.3),
        "lt2": (0.94, 0.95, 0.96),
    }
    try:
        masters = list(getattr(prs, "slide_masters", ()) or ())
        if not masters:
            return colors
        master = masters[0]
        # Theme XML from slide master relationships
        for rel in master.part.rels.values():
            if str(getattr(rel, "reltype", "")).lower().endswith("/theme"):
                blob = getattr(rel.target_part, "blob", None)
                if blob:
                    root = _safe_xml_fromstring(blob)
                    scheme = root.find(f".//{{{_DML_NS}}}clrScheme")
                    if scheme is not None:
                        for entry in scheme:
                            slot = entry.tag.rsplit("}", 1)[-1].lower()
                            srgb = entry.find(f"{{{_DML_NS}}}srgbClr")
                            sysc = entry.find(f"{{{_DML_NS}}}sysClr")
                            hex_val = (
                                srgb.get("val") if srgb is not None
                                else (sysc.get("lastClr") or sysc.get("val") if sysc is not None else "")
                            )
                            rgb = _hex6_to_rgb01(hex_val or "")
                            if rgb is not None:
                                colors[slot] = rgb
                break
        # Color map aliases (bg1/tx1/bg2/tx2 -> dk1/lt1/...)
        cmap = master._element.find(f"{{{_PML_NS}}}clrMap")
        for alias in ("bg1", "tx1", "bg2", "tx2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folhlink"):
            target = (cmap.get(alias) if cmap is not None else None) or {
                "bg1": "lt1", "tx1": "dk1", "bg2": "lt2", "tx2": "dk2",
            }.get(alias, alias)
            tkey = target.lower()
            if tkey in colors:
                colors[alias] = colors[tkey]
    except Exception:
        pass
    colors.setdefault("bg1", colors["lt1"])
    colors.setdefault("tx1", colors["dk1"])
    colors.setdefault("bg2", colors["lt2"])
    colors.setdefault("tx2", colors["dk2"])
    return colors


def _pptx_resolve_xml_color(
    elm: Any, theme_map: Optional[dict[str, tuple[float, float, float]]] = None
) -> Optional[tuple[float, float, float]]:
    """Resolve explicit srgbClr/schemeClr/sysClr element inside a DrawingML node."""
    if elm is None:
        return None
    srgb = elm.find(f"{{{_DML_NS}}}srgbClr")
    if srgb is not None:
        rgb = _hex6_to_rgb01(srgb.get("val") or "")
        return _apply_ooxml_color_mods(rgb, srgb) if rgb is not None else None
    scheme = elm.find(f"{{{_DML_NS}}}schemeClr")
    if scheme is not None and theme_map:
        key = (scheme.get("val") or "").strip().lower()
        rgb = theme_map.get(key)
        if rgb is not None:
            return _apply_ooxml_color_mods(rgb, scheme)
    sysc = elm.find(f"{{{_DML_NS}}}sysClr")
    if sysc is not None:
        rgb = _hex6_to_rgb01(sysc.get("lastClr") or sysc.get("val") or "")
        return _apply_ooxml_color_mods(rgb, sysc) if rgb is not None else None
    return None


def _pptx_color_rgb01(
    color_format: Any, theme_map: Optional[dict[str, tuple[float, float, float]]] = None
) -> Optional[tuple[float, float, float]]:
    """Extract normalized RGB01 from a python-pptx ColorFormat (supports RGB and Theme/Scheme)."""
    if color_format is None:
        return None
    try:
        xclr = getattr(color_format, "_xClr", None)
        if xclr is not None:
            resolved = _pptx_resolve_xml_color(xclr, theme_map)
            if resolved is not None:
                return resolved
        ctype = getattr(color_format, "type", None)
        if getattr(color_format, "rgb", None) is not None:
            r, g, b = _rgb_int_to_tuple(int(str(color_format.rgb), 16))
            return (r / 255.0, g / 255.0, b / 255.0)
        if theme_map and ctype is not None:
            tc = getattr(color_format, "theme_color", None)
            tc_name = getattr(tc, "name", "") if tc is not None else ""
            slot = _THEME_ENUM_KEY_MAP.get(tc_name)
            if slot and slot in theme_map:
                rgb = theme_map[slot]
                br = float(getattr(color_format, "brightness", 0.0) or 0.0)
                if br > 0.0:
                    return (rgb[0] * (1.0 - br) + br, rgb[1] * (1.0 - br) + br, rgb[2] * (1.0 - br) + br)
                if br < 0.0:
                    f = 1.0 + br
                    return (rgb[0] * f, rgb[1] * f, rgb[2] * f)
                return rgb
    except Exception:
        pass
    return None


def _pptx_luminance(rgb01: tuple[float, float, float]) -> float:
    return 0.2126 * rgb01[0] + 0.7152 * rgb01[1] + 0.0722 * rgb01[2]


def _pptx_contrast_rgb01(
    fg: tuple[float, float, float], bg: tuple[float, float, float]
) -> tuple[float, float, float]:
    """Ensure foreground text remains legible against the effective background color."""
    if abs(_pptx_luminance(fg) - _pptx_luminance(bg)) >= 0.22:
        return fg
    return (0.08, 0.09, 0.12) if _pptx_luminance(bg) >= 0.5 else (0.96, 0.97, 0.98)


def _group_xfrm_affine(sh: Any) -> tuple[float, float, float, float]:
    """Return (dx, dy, sx, sy) mapping child group EMUs into parent space."""
    try:
        elm = sh._element
        xfrm = elm.find(f"{{{_PML_NS}}}grpSpPr/{{{_DML_NS}}}xfrm")
        if xfrm is None:
            xfrm = elm.find(f"{{{_DML_NS}}}xfrm")
        if xfrm is not None:
            off = xfrm.find(f"{{{_DML_NS}}}off")
            ext = xfrm.find(f"{{{_DML_NS}}}ext")
            cho = xfrm.find(f"{{{_DML_NS}}}chOff")
            che = xfrm.find(f"{{{_DML_NS}}}chExt")
            gx = float(off.get("x", 0) or 0) if off is not None else float(getattr(sh, "left", 0) or 0)
            gy = float(off.get("y", 0) or 0) if off is not None else float(getattr(sh, "top", 0) or 0)
            gw = float(ext.get("cx", 0) or 0) if ext is not None else float(getattr(sh, "width", 0) or 0)
            gh = float(ext.get("cy", 0) or 0) if ext is not None else float(getattr(sh, "height", 0) or 0)
            cx = float(cho.get("x", 0) or 0) if cho is not None else 0.0
            cy = float(cho.get("y", 0) or 0) if cho is not None else 0.0
            cw = float(che.get("cx", 0) or 0) if che is not None else 0.0
            ch = float(che.get("cy", 0) or 0) if che is not None else 0.0
            gsx = (gw / cw) if (cw > 0 and gw > 0) else 1.0
            gsy = (gh / ch) if (ch > 0 and gh > 0) else 1.0
            return (gx - cx * gsx, gy - cy * gsy, gsx, gsy)
    except Exception:
        pass
    gx = float(getattr(sh, "left", 0) or 0)
    gy = float(getattr(sh, "top", 0) or 0)
    return (gx, gy, 1.0, 1.0)


def _iter_pptx_shapes_transformed(
    shapes: Any, ox: float = 0.0, oy: float = 0.0, sx: float = 1.0, sy: float = 1.0
) -> list[tuple[float, float, float, float, Any]]:
    """Collect leaf shapes in draw order with slide-level (left_emu, top_emu, width_emu, height_emu)."""
    out: list[tuple[float, float, float, float, Any]] = []
    for sh in shapes:
        sub_shapes = getattr(sh, "shapes", None)
        if sub_shapes is not None:
            dx, dy, gsx, gsy = _group_xfrm_affine(sh)
            out.extend(
                _iter_pptx_shapes_transformed(
                    sub_shapes, ox + sx * dx, oy + sy * dy, sx * gsx, sy * gsy
                )
            )
        else:
            x = ox + sx * float(getattr(sh, "left", 0) or 0)
            y = oy + sy * float(getattr(sh, "top", 0) or 0)
            w = sx * float(getattr(sh, "width", 0) or 0)
            h = sy * float(getattr(sh, "height", 0) or 0)
            out.append((x, y, w, h, sh))
    return out


def _flatten_pptx_shapes(shapes: Any, _sort: bool = True) -> list[tuple[int, int, Any]]:
    """Collect leaf shapes recursively, sorted top-to-bottom then left-to-right."""
    items = [(int(y), int(x), sh) for x, y, _w, _h, sh in _iter_pptx_shapes_transformed(shapes)]
    if _sort:
        items.sort(key=lambda t: (t[0], t[1]))
    return items


def _pptx_blip_blob(elm: Any, part: Any) -> Optional[bytes]:
    """Extract embedded image bytes from a direct or spPr/bgPr blipFill."""
    if elm is None or part is None:
        return None
    try:
        blip = elm.find(f"{{{_DML_NS}}}blipFill/{{{_DML_NS}}}blip")
        if blip is None:
            blip = elm.find(f"{{{_PML_NS}}}spPr/{{{_DML_NS}}}blipFill/{{{_DML_NS}}}blip")
        if blip is None:
            blip = elm.find(f"{{{_DML_NS}}}spPr/{{{_DML_NS}}}blipFill/{{{_DML_NS}}}blip")
        if blip is None:
            blip = elm.find(f"{{{_PML_NS}}}bgPr/{{{_DML_NS}}}blipFill/{{{_DML_NS}}}blip")
        if blip is not None:
            rid = blip.get(f"{{{_REL_NS_R}}}embed")
            if rid:
                return getattr(part.related_part(rid), "blob", None)
    except Exception:
        pass
    return None


def _pptx_shape_image_blob(shape: Any) -> Optional[bytes]:
    """Return image bytes for Picture shapes and picture-filled shapes."""
    if hasattr(shape, "image"):
        try:
            blob = shape.image.blob
            if blob:
                return blob
        except Exception:
            pass
    return _pptx_blip_blob(getattr(shape, "_element", None), getattr(shape, "part", None))


def conv_pdf_to_pptx(src: Path, dst: Path) -> None:
    """Convert PDF pages to PowerPoint slides (.pptx) via PyMuPDF + python-pptx.

    Text pages emit positioned editable textboxes and extracted images; scanned
    or textless pages fall back to a 200 DPI page image so nothing is dropped.
    """
    fitz: Any = _import_fitz()
    pptx_mod: Any = importlib.import_module("pptx")
    pptx_util: Any = importlib.import_module("pptx.util")
    pptx_color: Any = importlib.import_module("pptx.dml.color")
    Pt = pptx_util.Pt
    RGBColor = pptx_color.RGBColor
    text_flags = getattr(fitz, "TEXTFLAGS_DICT", 0) & ~getattr(fitz, "TEXT_PRESERVE_IMAGES", 0)

    pdf = fitz.open(str(src))
    try:
        if getattr(pdf, "needs_pass", False):
            raise RuntimeError("PDF is password protected")
        if len(pdf) == 0:
            raise RuntimeError("PDF has 0 pages")

        sw, sh = _clamp_slide_pts(float(pdf[0].rect.width), float(pdf[0].rect.height))
        prs = pptx_mod.Presentation()
        prs.slide_width = Pt(sw)
        prs.slide_height = Pt(sh)
        blank_layout = prs.slide_layouts[min(6, len(prs.slide_layouts) - 1)]
        xref_cache: dict[int, Optional[bytes]] = {}
        xref_cache_bytes = 0
        MAX_XREF_CACHE_BYTES = 64 * 1024 * 1024

        for p_idx, page in enumerate(pdf, 1):
            _report_subprogress(p_idx, len(pdf), f"Page {p_idx} of {len(pdf)}")
            slide = prs.slides.add_slide(blank_layout)
            pw = max(1.0, float(page.rect.width))
            ph = max(1.0, float(page.rect.height))
            scale = min(sw / pw, sh / ph)
            ox = (sw - pw * scale) / 2.0
            oy = (sh - ph * scale) / 2.0

            pdict = page.get_text("dict", flags=text_flags) if text_flags else page.get_text("dict")
            blocks = pdict.get("blocks", []) if isinstance(pdict, dict) else []
            text_blocks = [b for b in blocks if b.get("type") == 0]
            has_text = any(
                "".join(s.get("text", "") for s in ln.get("spans", [])).strip()
                for b in text_blocks
                for ln in b.get("lines", [])
            )

            if not has_text:
                scan_dpi = _adaptive_scan_dpi(page, target_dpi=200, max_pixels=20_000_000)
                pix = page.get_pixmap(dpi=scan_dpi, alpha=False)
                try:
                    scan_bytes = pix.tobytes("jpeg", jpg_quality=90)
                except TypeError:
                    scan_bytes = pix.tobytes("jpeg")
                with io.BytesIO(scan_bytes) as stream:
                    slide.shapes.add_picture(
                        stream, Pt(ox), Pt(oy), Pt(pw * scale), Pt(ph * scale)
                    )
                continue

            # Place extracted raster images first so text sits cleanly on top
            seen_img_rects: set[tuple[int, int, int, int]] = set()
            for img_info in page.get_images(full=True):
                xref = img_info[0]
                if xref in xref_cache:
                    raw_norm = xref_cache[xref]
                else:
                    raw_norm = None
                    try:
                        extracted = pdf.extract_image(xref)
                    except Exception:
                        extracted = None
                    if extracted and extracted.get("image"):
                        norm_pair = _normalize_image_bytes(extracted["image"])
                        if norm_pair is not None:
                            raw_norm = norm_pair[0]
                    if raw_norm is not None:
                        while xref_cache and (xref_cache_bytes + len(raw_norm)) > MAX_XREF_CACHE_BYTES:
                            oldest_k = next(iter(xref_cache))
                            old_v = xref_cache.pop(oldest_k)
                            if old_v is not None:
                                xref_cache_bytes = max(0, xref_cache_bytes - len(old_v))
                        if len(raw_norm) <= MAX_XREF_CACHE_BYTES:
                            xref_cache[xref] = raw_norm
                            xref_cache_bytes += len(raw_norm)
                    else:
                        xref_cache[xref] = None
                if raw_norm is None:
                    continue
                try:
                    rects = page.get_image_rects(xref)
                except Exception:
                    rects = []
                for rect in rects:
                    rw = float(rect.width)
                    rh = float(rect.height)
                    if rw < 4.0 or rh < 4.0:
                        continue
                    key = (round(rect.x0), round(rect.y0), round(rw), round(rh))
                    if key in seen_img_rects:
                        continue
                    seen_img_rects.add(key)
                    with io.BytesIO(raw_norm) as img_stream:
                        try:
                            slide.shapes.add_picture(
                                img_stream,
                                Pt(ox + rect.x0 * scale),
                                Pt(oy + rect.y0 * scale),
                                Pt(rw * scale),
                                Pt(rh * scale),
                            )
                        except Exception:
                            pass

            for b in text_blocks:
                lines = b.get("lines", [])
                non_empty_lines = [
                    ln for ln in lines
                    if "".join(s.get("text", "") for s in ln.get("spans", [])).strip()
                ]
                if not non_empty_lines:
                    continue
                bx0, by0, bx1, by1 = b.get("bbox", (0.0, 0.0, pw, ph))
                bw = max(24.0, (bx1 - bx0) * scale + 6.0)
                bh = max(14.0, (by1 - by0) * scale + 4.0)
                tb = slide.shapes.add_textbox(
                    Pt(max(0.0, ox + bx0 * scale)),
                    Pt(max(0.0, oy + by0 * scale)),
                    Pt(min(bw, sw)),
                    Pt(min(bh, sh)),
                )
                tf = tb.text_frame
                tf.word_wrap = True
                tf.margin_left = Pt(1)
                tf.margin_right = Pt(1)
                tf.margin_top = Pt(1)
                tf.margin_bottom = Pt(1)

                for l_idx, ln in enumerate(non_empty_lines):
                    p = tf.paragraphs[0] if l_idx == 0 else tf.add_paragraph()
                    p.space_before = Pt(0)
                    p.space_after = Pt(1)
                    for sp in ln.get("spans", []):
                        txt = sp.get("text", "")
                        if not txt:
                            continue
                        run = p.add_run()
                        run.text = txt
                        fsize = max(6.0, min(96.0, float(sp.get("size", 11.0)) * scale * 0.96))
                        run.font.size = Pt(fsize)
                        flags = int(sp.get("flags", 0) or 0)
                        if flags & 16:
                            run.font.bold = True
                        if flags & 2:
                            run.font.italic = True
                        color_val = sp.get("color")
                        if isinstance(color_val, int):
                            r, g, bl = _rgb_int_to_tuple(color_val)
                            run.font.color.rgb = RGBColor(r, g, bl)

        prs.save(str(dst))
    finally:
        pdf.close()


def _clean_xml_text(s: str) -> str:
    if not s:
        return ""
    return s.translate(_PDF_PUA_MAP).translate(_XML_CTRL_STRIP_TRANS)


def _safe_docx_run_size_pt(srun: Any) -> Optional[float]:
    """Read run font size in points safely, even when third-party DOCX writers store floats like '43.92'."""
    try:
        sz = srun.font.size
        if sz is not None:
            return float(sz.pt)
    except (ValueError, TypeError, AttributeError):
        pass
    try:
        rpr = getattr(getattr(srun, "_r", None), "rPr", None)
        if rpr is not None:
            sz_el = rpr.find(f"{{{_W_NS}}}sz")
            if sz_el is not None:
                raw_v = sz_el.get(f"{{{_W_NS}}}val") or sz_el.get("val")
                if raw_v:
                    return float(raw_v) / 2.0
    except Exception:
        pass
    return None


def _collect_docx_part_images(part_elem: Any, related_parts: dict[str, Any], seen_digests: set[bytes]) -> list[bytes]:
    """Extract unique embedded image blobs from any DOCX XML container (header, footer, or table)."""
    out: list[bytes] = []
    if part_elem is None or not related_parts:
        return out
    _, rids = _scan_docx_paragraph(part_elem, check_break=False)
    for rid in rids:
        part = related_parts.get(rid)
        blob = getattr(part, "blob", None) if part is not None else None
        if isinstance(blob, (bytes, bytearray)) and blob:
            b = bytes(blob)
            dig = hashlib.sha256(b).digest()
            if dig not in seen_digests:
                seen_digests.add(dig)
                out.append(b)
    return out


def _collect_docx_header_images(doc: Any, seen_digests: set[bytes]) -> list[bytes]:
    """Collect logos/images embedded in DOCX section headers so PDF/PPTX exports preserve them."""
    blobs: list[bytes] = []
    for sec in getattr(doc, "sections", ()) or ():
        for hdr_attr in ("header", "first_page_header"):
            try:
                hdr = getattr(sec, hdr_attr, None)
                if hdr is None or getattr(hdr, "is_linked_to_previous", False):
                    continue
                h_rel = getattr(getattr(hdr, "part", None), "related_parts", {}) or {}
                blobs.extend(_collect_docx_part_images(getattr(hdr, "_element", None), h_rel, seen_digests))
            except Exception:
                continue
    return blobs


def _copy_docx_runs_to_pptx_para(src_p: Any, dst_p: Any, Pt: Any, RGBColor: Any, base_pt: float) -> None:
    """Copy run text and basic inline formatting from a python-docx paragraph to pptx."""
    if not getattr(src_p, "runs", None):
        r = dst_p.add_run()
        r.text = _clean_xml_text(src_p.text)
        r.font.size = Pt(base_pt)
        return
    for srun in src_p.runs:
        if not srun.text:
            continue
        trun = dst_p.add_run()
        trun.text = _clean_xml_text(srun.text)
        if srun.bold is not None:
            trun.font.bold = bool(srun.bold)
        if srun.italic is not None:
            trun.font.italic = bool(srun.italic)
        if srun.underline is not None:
            trun.font.underline = bool(srun.underline)
        sz_pt = _safe_docx_run_size_pt(srun)
        if sz_pt is not None:
            trun.font.size = Pt(max(8.0, min(48.0, sz_pt)))
        else:
            trun.font.size = Pt(base_pt)
        rgb = getattr(getattr(srun.font, "color", None), "rgb", None)
        if rgb is not None and len(str(rgb)) == 6:
            try:
                val = int(str(rgb), 16)
                trun.font.color.rgb = RGBColor(*_rgb_int_to_tuple(val))
            except Exception:
                pass
    if not dst_p.runs and src_p.text.strip():
        r = dst_p.add_run()
        r.text = _clean_xml_text(src_p.text)
        r.font.size = Pt(base_pt)


_DRAWING_BLIP_TAG = "{http://schemas.openxmlformats.org/drawingml/2006/main}blip"
_VML_IMAGE_TAG = "{urn:schemas-microsoft-com:vml}imagedata"
_REL_EMBED_ATTR = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed"
_REL_ID_ATTR = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
_W_BR_TAG = f"{{{_W_NS}}}br"
_W_TYPE_ATTR = f"{{{_W_NS}}}type"


def _scan_docx_paragraph(child: Any, check_break: bool = True) -> tuple[bool, list[str]]:
    has_break = False
    rids: list[str] = []
    for node in child.iter():
        t = node.tag
        if check_break and not has_break and t == _W_BR_TAG and node.get(_W_TYPE_ATTR) == "page":
            has_break = True
        elif t == _DRAWING_BLIP_TAG:
            rid = node.get(_REL_EMBED_ATTR)
            if rid:
                rids.append(rid)
        elif t == _VML_IMAGE_TAG:
            rid = node.get(_REL_ID_ATTR)
            if rid:
                rids.append(rid)
    return has_break, rids


def conv_docx_to_pptx(src: Path, dst: Path) -> None:
    """Convert Word (.docx) to widescreen PowerPoint (.pptx), splitting on headings/page breaks."""
    docx_mod: Any = importlib.import_module("docx")
    docx_para_mod: Any = importlib.import_module("docx.text.paragraph")
    docx_tbl_mod: Any = importlib.import_module("docx.table")
    pptx_mod: Any = importlib.import_module("pptx")
    pptx_util: Any = importlib.import_module("pptx.util")
    pptx_color: Any = importlib.import_module("pptx.dml.color")
    pptx_align: Any = importlib.import_module("pptx.enum.text")
    Inches = pptx_util.Inches
    Pt = pptx_util.Pt
    RGBColor = pptx_color.RGBColor
    PP_ALIGN = pptx_align.PP_ALIGN

    doc = docx_mod.Document(str(src))
    prs = pptx_mod.Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[min(6, len(prs.slide_layouts) - 1)]

    MARGIN_X = 0.7
    BODY_W = 11.93
    BODY_TOP_TITLED = 1.45
    BODY_TOP_PLAIN = 0.65
    BODY_BOTTOM = 6.95

    current_slide: Any = None
    current_title = ""
    current_tf: Any = None
    y_cursor = BODY_TOP_PLAIN
    slide_has_content = False

    def _new_slide(title_text: str = "") -> Any:
        nonlocal current_slide, current_title, current_tf, y_cursor, slide_has_content
        slide = prs.slides.add_slide(blank_layout)
        current_slide = slide
        current_title = title_text.strip()
        current_tf = None
        slide_has_content = False
        if current_title:
            tb = slide.shapes.add_textbox(Inches(MARGIN_X), Inches(0.45), Inches(BODY_W), Inches(0.85))
            tf = tb.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            r = p.add_run()
            r.text = current_title
            r.font.size = Pt(28)
            r.font.bold = True
            r.font.color.rgb = RGBColor(0x1E, 0x29, 0x3B)
            y_cursor = BODY_TOP_TITLED
        else:
            y_cursor = BODY_TOP_PLAIN
        return slide

    def _ensure_body_tf() -> Any:
        nonlocal current_tf
        slide = current_slide if current_slide is not None else _new_slide()
        if current_tf is None:
            tb = slide.shapes.add_textbox(
                Inches(MARGIN_X),
                Inches(y_cursor),
                Inches(BODY_W),
                Inches(max(0.8, BODY_BOTTOM - y_cursor)),
            )
            current_tf = tb.text_frame
            current_tf.word_wrap = True
        return current_tf

    related_parts = getattr(doc.part, "related_parts", {}) or {}
    seen_img_digests: set[bytes] = set()
    # Preserve logos/images embedded in DOCX headers on the opening slide
    for h_blob in _collect_docx_header_images(doc, seen_img_digests)[:4]:
        stream = _normalize_image_stream(h_blob)
        if stream is None:
            continue
        slide_target = current_slide if current_slide is not None else _new_slide()
        try:
            pic = slide_target.shapes.add_picture(stream, Inches(MARGIN_X), Inches(y_cursor), height=Inches(1.1))
            if pic.width > Inches(BODY_W):
                ratio = float(Inches(BODY_W)) / float(pic.width)
                pic.width = Inches(BODY_W)
                pic.height = int(float(pic.height) * ratio)
            y_cursor += (float(pic.height) / _PPTX_EMU_PER_IN) + 0.15
            current_tf = None
            slide_has_content = True
        except Exception:
            pass

    children = list(doc.element.body)
    total_body_nodes = max(1, len(children))
    idx = 0
    while idx < len(children):
        child = children[idx]
        idx += 1
        if idx == 1 or idx == total_body_nodes or (idx % 25 == 0):
            _report_subprogress(idx, total_body_nodes, f"Block {idx} of {total_body_nodes}")
        tag = child.tag.rsplit("}", 1)[-1]

        if tag == "p":
            para = docx_para_mod.Paragraph(child, doc)
            text = para.text.strip()
            style_name = (getattr(para.style, "name", "") or "").lower()
            has_break = bool(getattr(para.paragraph_format, "page_break_before", False))
            found_break, rids = _scan_docx_paragraph(child, check_break=not has_break)
            if found_break:
                has_break = True

            if has_break and current_slide is not None and (slide_has_content or current_title):
                _new_slide()

            img_blobs: list[bytes] = []
            if rids:
                rel_parts = getattr(getattr(para, "part", None), "related_parts", related_parts) or {}
                for rid in rids:
                    part = rel_parts.get(rid)
                    blob = getattr(part, "blob", None) if part is not None else None
                    if blob:
                        img_blobs.append(blob)

            if style_name == "title" and text:
                title_slide = prs.slides.add_slide(blank_layout)
                tb = title_slide.shapes.add_textbox(Inches(1.0), Inches(2.4), Inches(11.333), Inches(1.4))
                tf = tb.text_frame
                tf.word_wrap = True
                p0 = tf.paragraphs[0]
                p0.alignment = PP_ALIGN.CENTER
                r0 = p0.add_run()
                r0.text = text
                r0.font.size = Pt(38)
                r0.font.bold = True
                r0.font.color.rgb = RGBColor(0x0F, 0x17, 0x2A)
                if idx < len(children) and children[idx].tag.rsplit("}", 1)[-1] == "p":
                    nxt = docx_para_mod.Paragraph(children[idx], doc)
                    if (getattr(nxt.style, "name", "") or "").lower() == "subtitle" and nxt.text.strip():
                        p1 = tf.add_paragraph()
                        p1.alignment = PP_ALIGN.CENTER
                        p1.space_before = Pt(10)
                        r1 = p1.add_run()
                        r1.text = nxt.text.strip()
                        r1.font.size = Pt(20)
                        r1.font.color.rgb = RGBColor(0x47, 0x55, 0x69)
                        idx += 1
                current_slide = None
                current_tf = None
                slide_has_content = False
                continue

            if style_name in ("heading 1", "heading 2") and text:
                if current_slide is None or slide_has_content or current_title:
                    _new_slide(text)
                else:
                    _new_slide(text)
                continue

            if not text and not img_blobs:
                continue

            if text:
                is_subhead = style_name.startswith("heading ")
                is_list = style_name.startswith("list") or bool(getattr(getattr(para._p, "pPr", None), "numPr", None) is not None)
                line_est = max(1, (len(text) // 85) + 1 + text.count("\n"))
                step_in = line_est * 0.34 + (0.16 if is_subhead else 0.10)
                if current_slide is None:
                    _new_slide()
                elif y_cursor + step_in > BODY_BOTTOM and slide_has_content:
                    cont = f"{current_title} (cont.)" if current_title and not current_title.endswith("(cont.)") else current_title
                    _new_slide(cont)

                tf = _ensure_body_tf()
                p_out = tf.paragraphs[0] if not slide_has_content else tf.add_paragraph()
                p_out.space_before = Pt(6 if is_subhead else 3)
                p_out.space_after = Pt(4)
                if is_list:
                    _copy_bullet_prefix = True
                else:
                    _copy_bullet_prefix = False
                if _copy_bullet_prefix and not text.startswith(("•", "-", "*")):
                    br = p_out.add_run()
                    br.text = "• "
                    br.font.size = Pt(16)
                _copy_docx_runs_to_pptx_para(para, p_out, Pt, RGBColor, 18.0 if is_subhead else 16.0)
                if is_subhead:
                    for rr in p_out.runs:
                        rr.font.bold = True
                y_cursor += step_in
                slide_has_content = True

            for blob in img_blobs:
                stream = _normalize_image_stream(blob)
                if stream is None:
                    continue
                if current_slide is None or (y_cursor > BODY_BOTTOM - 2.0 and slide_has_content):
                    cont = f"{current_title} (cont.)" if current_title and not current_title.endswith("(cont.)") else current_title
                    slide_target = _new_slide(cont)
                else:
                    slide_target = current_slide
                avail_h = max(1.6, BODY_BOTTOM - y_cursor)
                pic_h = min(3.4, avail_h)
                try:
                    pic = slide_target.shapes.add_picture(stream, Inches(MARGIN_X), Inches(y_cursor), height=Inches(pic_h))
                    if pic.width > Inches(BODY_W):
                        ratio = float(Inches(BODY_W)) / float(pic.width)
                        pic.width = Inches(BODY_W)
                        pic.height = int(float(pic.height) * ratio)
                    y_cursor += (float(pic.height) / _PPTX_EMU_PER_IN) + 0.2
                    current_tf = None
                    slide_has_content = True
                except Exception:
                    pass

        elif tag == "tbl":
            rows_txt = _iter_docx_table_rows_text(child)
            nrows = len(rows_txt)
            ncols = max((len(r) for r in rows_txt), default=0)
            if nrows == 0 or ncols == 0:
                continue
            MAX_ROWS_PER_SLIDE = 22
            header_row = rows_txt[0]
            data_rows = rows_txt[1:] if nrows > 1 else []
            chunks_rows: list[list[list[str]]] = []
            if nrows <= MAX_ROWS_PER_SLIDE:
                chunks_rows.append(rows_txt)
            else:
                step_r = MAX_ROWS_PER_SLIDE - 1
                for off in range(0, len(data_rows), step_r):
                    chunks_rows.append([header_row] + data_rows[off : off + step_r])
            for chunk_idx, sub_rows in enumerate(chunks_rows):
                sub_n = len(sub_rows)
                est_h = min(5.4, max(0.8, sub_n * 0.44))
                if chunk_idx > 0 or current_slide is None or (y_cursor + est_h > BODY_BOTTOM and slide_has_content):
                    cont = f"{current_title} (cont.)" if current_title and not current_title.endswith("(cont.)") else current_title
                    slide_target = _new_slide(cont)
                else:
                    slide_target = current_slide
                tbl_shape = slide_target.shapes.add_table(
                    sub_n, ncols, Inches(MARGIN_X), Inches(y_cursor), Inches(BODY_W), Inches(est_h)
                )
                ptbl = tbl_shape.table
                for r_idx, row_vals in enumerate(sub_rows):
                    for c_idx in range(min(ncols, len(row_vals))):
                        cell = ptbl.cell(r_idx, c_idx)
                        cell.text = _clean_xml_text(row_vals[c_idx].strip())
                        for p in cell.text_frame.paragraphs:
                            for rr in p.runs:
                                rr.font.size = Pt(12)
                                if r_idx == 0:
                                    rr.font.bold = True
                y_cursor += est_h + 0.22
                current_tf = None
                slide_has_content = True
            # Also extract any images embedded inside table cells (e.g. header/signature logos in Arabic forms)
            for t_blob in _collect_docx_part_images(child, related_parts, seen_img_digests)[:4]:
                stream = _normalize_image_stream(t_blob)
                if stream is None:
                    continue
                if current_slide is None or (y_cursor > BODY_BOTTOM - 1.5 and slide_has_content):
                    cont = f"{current_title} (cont.)" if current_title and not current_title.endswith("(cont.)") else current_title
                    slide_target = _new_slide(cont)
                else:
                    slide_target = current_slide
                try:
                    pic = slide_target.shapes.add_picture(stream, Inches(MARGIN_X), Inches(y_cursor), height=Inches(min(2.2, max(1.0, BODY_BOTTOM - y_cursor))))
                    if pic.width > Inches(BODY_W):
                        ratio = float(Inches(BODY_W)) / float(pic.width)
                        pic.width = Inches(BODY_W)
                        pic.height = int(float(pic.height) * ratio)
                    y_cursor += (float(pic.height) / _PPTX_EMU_PER_IN) + 0.18
                    current_tf = None
                    slide_has_content = True
                except Exception:
                    pass

    if len(prs.slides) == 0:
        _new_slide(src.stem)
    prs.save(str(dst))


def _rgb01_to_bytes(rgb01: tuple[float, float, float]) -> tuple[int, int, int]:
    return (
        max(0, min(255, int(round(rgb01[0] * 255)))),
        max(0, min(255, int(round(rgb01[1] * 255)))),
        max(0, min(255, int(round(rgb01[2] * 255)))),
    )


def conv_pptx_to_docx(src: Path, dst: Path) -> None:
    """Convert PowerPoint (.pptx) slides to a structured Word document (.docx)."""
    pptx_mod: Any = importlib.import_module("pptx")
    pptx_shapes_enum: Any = importlib.import_module("pptx.enum.shapes")
    docx_mod: Any = importlib.import_module("docx")
    docx_shared: Any = importlib.import_module("docx.shared")
    Inches = docx_shared.Inches
    Pt = docx_shared.Pt
    DocxRGB = docx_shared.RGBColor
    MSO_SHAPE_TYPE = pptx_shapes_enum.MSO_SHAPE_TYPE

    prs = pptx_mod.Presentation(str(src))
    theme_map = _pptx_extract_theme_colors(prs)
    doc = docx_mod.Document()
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(11)

    if len(prs.slides) == 0:
        doc.add_heading(src.stem, level=1)
        doc.save(str(dst))
        return

    for s_idx, slide in enumerate(prs.slides):
        _report_subprogress(s_idx + 1, len(prs.slides), f"Slide {s_idx + 1} of {len(prs.slides)}")
        if s_idx > 0:
            doc.add_page_break()
        title_shape = None
        try:
            title_shape = slide.shapes.title
        except Exception:
            title_shape = None

        title_text = ""
        if title_shape is not None and getattr(title_shape, "has_text_frame", False):
            title_text = _clean_xml_text(title_shape.text_frame.text.strip())
        if title_text:
            doc.add_heading(title_text, level=1)
        else:
            doc.add_heading(f"Slide {s_idx + 1}", level=2)

        for _top, _left, sh in _flatten_pptx_shapes(slide.shapes):
            if title_shape is not None and sh == title_shape:
                continue

            if getattr(sh, "has_table", False):
                stbl = sh.table
                nrows = len(stbl.rows)
                ncols = len(stbl.columns) if nrows else 0
                if nrows > 0 and ncols > 0:
                    dtbl = doc.add_table(rows=nrows, cols=ncols)
                    try:
                        dtbl.style = "Table Grid"
                    except Exception:
                        pass
                    if nrows * ncols <= 400:
                        for r_idx, row in enumerate(stbl.rows):
                            for c_idx in range(min(ncols, len(row.cells))):
                                txt = _clean_xml_text(row.cells[c_idx].text.strip())
                                dcell = dtbl.cell(r_idx, c_idx)
                                dcell.text = ""
                                dp = dcell.paragraphs[0]
                                dr = dp.add_run(txt)
                                if r_idx == 0:
                                    dr.bold = True
                    else:
                        # Linear XML population avoids O(R^2 * C^2) python-docx dtbl.cell() lookup on huge tables
                        w_tr = f"{{{_W_NS}}}tr"
                        w_tc = f"{{{_W_NS}}}tc"
                        w_p = f"{{{_W_NS}}}p"
                        oxml_ns: Any = importlib.import_module("docx.oxml")
                        OxmlElement = oxml_ns.OxmlElement
                        qn = importlib.import_module("docx.oxml.ns").qn
                        xml_trs = dtbl._tbl.findall(w_tr)
                        for r_idx, (row, tr_el) in enumerate(zip(stbl.rows, xml_trs)):
                            xml_tcs = tr_el.findall(w_tc)
                            for c_idx in range(min(ncols, len(row.cells), len(xml_tcs))):
                                txt = _clean_xml_text(row.cells[c_idx].text.strip())
                                if not txt:
                                    continue
                                p_el = xml_tcs[c_idx].find(w_p)
                                if p_el is None:
                                    p_el = OxmlElement("w:p")
                                    xml_tcs[c_idx].append(p_el)
                                r_el = OxmlElement("w:r")
                                if r_idx == 0:
                                    rpr = OxmlElement("w:rPr")
                                    rpr.append(OxmlElement("w:b"))
                                    r_el.append(rpr)
                                t_el = OxmlElement("w:t")
                                t_el.set(qn("xml:space"), "preserve")
                                t_el.text = txt
                                r_el.append(t_el)
                                p_el.append(r_el)
                    doc.add_paragraph("")
                continue

            img_blob = _pptx_shape_image_blob(sh)
            if img_blob or getattr(sh, "shape_type", None) == MSO_SHAPE_TYPE.PICTURE:
                if img_blob:
                    stream = _normalize_image_stream(img_blob)
                    if stream is not None:
                        w_in = (float(sh.width or 0) / _PPTX_EMU_PER_IN) if getattr(sh, "width", None) else 4.5
                        w_in = max(0.8, min(6.2, w_in))
                        try:
                            doc.add_picture(stream, width=Inches(w_in))
                        except Exception:
                            pass
                continue

            if getattr(sh, "has_text_frame", False):
                for p in sh.text_frame.paragraphs:
                    ptext = _clean_xml_text(p.text.strip())
                    if not ptext:
                        continue
                    lvl = int(getattr(p, "level", 0) or 0)
                    style = "List Bullet" if lvl > 0 else None
                    try:
                        dp = doc.add_paragraph(style=style) if style else doc.add_paragraph()
                    except Exception:
                        dp = doc.add_paragraph()
                    if lvl > 1:
                        dp.paragraph_format.left_indent = Inches(0.25 * lvl)
                    if p.runs:
                        for pr in p.runs:
                            rtxt = _clean_xml_text(pr.text)
                            if not rtxt:
                                continue
                            dr = dp.add_run(rtxt)
                            if pr.font.bold is not None:
                                dr.bold = bool(pr.font.bold)
                            if pr.font.italic is not None:
                                dr.italic = bool(pr.font.italic)
                            if pr.font.underline is not None:
                                dr.underline = bool(pr.font.underline)
                            if pr.font.size is not None:
                                dr.font.size = Pt(max(8.0, min(28.0, float(pr.font.size.pt))))
                            rgb01 = _pptx_color_rgb01(pr.font.color, theme_map)
                            if rgb01 is not None:
                                # Keep text legible on white Word pages even from dark slides
                                safe_rgb = _pptx_contrast_rgb01(rgb01, (1.0, 1.0, 1.0))
                                dr.font.color.rgb = DocxRGB(*_rgb01_to_bytes(safe_rgb))
                    else:
                        dp.add_run(ptext)

        try:
            if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
                notes = _clean_xml_text(slide.notes_slide.notes_text_frame.text.strip())
                if notes:
                    np = doc.add_paragraph()
                    nr = np.add_run(f"Notes: {notes}")
                    nr.italic = True
                    nr.font.size = Pt(9.5)
                    nr.font.color.rgb = DocxRGB(0x64, 0x74, 0x8B)
        except Exception:
            pass

    doc.save(str(dst))


def _pptx_fill_rgb01(
    fill: Any,
    pptx_dml: Any = None,
    theme_map: Optional[dict[str, tuple[float, float, float]]] = None,
) -> Optional[tuple[float, float, float]]:
    """Extract normalized (0..1) RGB fill color from a python-pptx FillFormat if solid or gradient."""
    if fill is None:
        return None
    try:
        if pptx_dml is None:
            pptx_dml = importlib.import_module("pptx.enum.dml")
        ftype = getattr(fill, "type", None)
        if ftype == pptx_dml.MSO_FILL.SOLID:
            return _pptx_color_rgb01(getattr(fill, "fore_color", None), theme_map)
        if ftype == pptx_dml.MSO_FILL.GRADIENT:
            xpr = getattr(fill, "_xPr", None)
            if xpr is not None:
                gs = xpr.find(f"{{{_DML_NS}}}gradFill/{{{_DML_NS}}}gsLst/{{{_DML_NS}}}gs")
                if gs is not None:
                    return _pptx_resolve_xml_color(gs, theme_map)
    except Exception:
        pass
    return None


def _pptx_slide_bg(
    slide: Any,
    pptx_dml: Any,
    theme_map: Optional[dict[str, tuple[float, float, float]]],
) -> tuple[Optional[tuple[float, float, float]], Optional[bytes]]:
    """Resolve slide background color and optional background image following layout/master fallback."""
    candidates = [slide]
    try:
        if getattr(slide, "slide_layout", None) is not None:
            candidates.append(slide.slide_layout)
        if getattr(slide, "slide_master", None) is not None:
            candidates.append(slide.slide_master)
    except Exception:
        pass
    for obj in candidates:
        try:
            bg = obj.background
            rgb = _pptx_fill_rgb01(getattr(bg, "fill", None), pptx_dml, theme_map)
            blob = _pptx_blip_blob(getattr(bg, "_element", None), getattr(obj, "part", None))
            if rgb is not None or blob is not None:
                return rgb, blob
        except Exception:
            continue
    return None, None


def _pptx_line_stroke(
    shape: Any,
    pptx_dml: Any,
    theme_map: Optional[dict[str, tuple[float, float, float]]],
) -> tuple[Optional[tuple[float, float, float]], float]:
    """Extract shape outline (rgb01, width_pt) if visible."""
    try:
        ln = getattr(shape, "line", None)
        if ln is None:
            return None, 0.0
        rgb = _pptx_fill_rgb01(getattr(ln, "fill", None), pptx_dml, theme_map)
        if rgb is None:
            rgb = _pptx_color_rgb01(getattr(ln, "color", None), theme_map)
        if rgb is None:
            return None, 0.0
        w_emu = getattr(ln, "width", None)
        w_pt = max(0.5, min(4.0, float(w_emu) / _PPTX_EMU_PER_PT)) if w_emu else 0.75
        return rgb, w_pt
    except Exception:
        return None, 0.0


def _pptx_para_bullet_prefix(p: Any, txt: str) -> str:
    stripped = txt.lstrip()
    if stripped.startswith(("•", "-", "*", "▪", "◦", "–", "—")):
        return ""
    try:
        ppr = getattr(p, "_p", None)
        if ppr is not None:
            ppr_el = ppr.find(f"{{{_DML_NS}}}pPr")
            if ppr_el is not None:
                if ppr_el.find(f"{{{_DML_NS}}}buNone") is not None:
                    return ""
                buchar = ppr_el.find(f"{{{_DML_NS}}}buChar")
                if buchar is not None:
                    ch = buchar.get("char") or "•"
                    return f"{ch} "
                if ppr_el.find(f"{{{_DML_NS}}}buAutoNum") is not None:
                    return "• "
        if int(getattr(p, "level", 0) or 0) > 0:
            return "• "
    except Exception:
        pass
    return ""


def _pptx_extract_para_runs(
    p: Any,
    base_fs: float,
    default_col: tuple[float, float, float],
    theme_map: Optional[dict[str, tuple[float, float, float]]],
    eff_bg: Optional[tuple[float, float, float]],
) -> list[tuple[str, float, bool, bool, tuple[float, float, float]]]:
    """Return non-empty styled runs [(text, size_pt, bold, italic, rgb01)] for one paragraph."""
    p_font = getattr(p, "font", None)
    p_fs = float(p_font.size.pt) if getattr(p_font, "size", None) is not None else base_fs
    p_bold = bool(getattr(p_font, "bold", False)) if getattr(p_font, "bold", None) is not None else False
    p_italic = bool(getattr(p_font, "italic", False)) if getattr(p_font, "italic", None) is not None else False
    p_col = _pptx_color_rgb01(getattr(p_font, "color", None), theme_map) or default_col

    raw_runs: list[tuple[str, float, bool, bool, tuple[float, float, float]]] = []
    for rn in getattr(p, "runs", ()) or ():
        rtxt = rn.text or ""
        if not rtxt:
            continue
        rf = rn.font
        rfs = float(rf.size.pt) if getattr(rf, "size", None) is not None else p_fs
        rfs = max(6.0, min(60.0, rfs))
        rb = bool(rf.bold) if rf.bold is not None else p_bold
        ri = bool(rf.italic) if rf.italic is not None else p_italic
        rcol = _pptx_color_rgb01(getattr(rf, "color", None), theme_map) or p_col
        if eff_bg is not None:
            rcol = _pptx_contrast_rgb01(rcol, eff_bg)
        raw_runs.append((rtxt, rfs, rb, ri, rcol))

    if not raw_runs:
        ptxt = p.text or ""
        if ptxt.strip():
            col = _pptx_contrast_rgb01(p_col, eff_bg) if eff_bg is not None else p_col
            raw_runs.append((ptxt, max(6.0, min(60.0, p_fs)), p_bold, p_italic, col))

    if raw_runs:
        prefix = _pptx_para_bullet_prefix(p, "".join(r[0] for r in raw_runs))
        if prefix:
            t0, fs0, b0, i0, c0 = raw_runs[0]
            raw_runs[0] = (prefix + t0, fs0, b0, i0, c0)
    return raw_runs


_PDF_WIN_FONT_ARCHIVE: Any = None
_PDF_WIN_FONT_CSS: Optional[str] = None


def _get_pdf_unicode_font_env(fitz: Any) -> tuple[str, Any, str]:
    """Return ``(css, archive, font_family)`` using a real Windows Unicode/Arabic TTF when available."""
    global _PDF_WIN_FONT_ARCHIVE, _PDF_WIN_FONT_CSS
    if _PDF_WIN_FONT_CSS is not None:
        return _PDF_WIN_FONT_CSS, _PDF_WIN_FONT_ARCHIVE, ("csuni, sans-serif" if _PDF_WIN_FONT_CSS else "sans-serif")
    if IS_WINDOWS:
        font_dir = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
        for reg_name, bold_name in (("arial.ttf", "arialbd.ttf"), ("tahoma.ttf", "tahomabd.ttf"), ("segoeui.ttf", "segoeuib.ttf")):
            if (font_dir / reg_name).exists():
                try:
                    _PDF_WIN_FONT_ARCHIVE = fitz.Archive(str(font_dir))
                    rules = [f"@font-face {{ font-family: csuni; font-weight: normal; src: url({reg_name}); }}"]
                    if (font_dir / bold_name).exists():
                        rules.append(f"@font-face {{ font-family: csuni; font-weight: bold; src: url({bold_name}); }}")
                    _PDF_WIN_FONT_CSS = "\n".join(rules)
                    return _PDF_WIN_FONT_CSS, _PDF_WIN_FONT_ARCHIVE, "csuni, sans-serif"
                except Exception:
                    pass
    _PDF_WIN_FONT_CSS = ""
    _PDF_WIN_FONT_ARCHIVE = None
    return "", None, "sans-serif"


def _pdf_fit_text_block(
    page: Any,
    probe_state: dict[str, Any],
    draw_box: Any,
    expanded_box: Any,
    runs: list[tuple[str, float, bool, bool, tuple[float, float, float]]],
    align_val: int,
    align_css: str,
    fitz: Any,
) -> float:
    """Render styled runs inside draw_box (never dropping text on overflow or non-Latin glyphs)."""
    # Strip embedded NUL/control bytes so output PDF text never contains \x00 corruption
    clean_runs = [(_clean_xml_text(r[0]), r[1], r[2], r[3], r[4]) for r in runs]
    runs = [r for r in clean_runs if r[0]]
    full_txt = "".join(r[0] for r in runs)
    if not full_txt.strip():
        return 0.0
    # Guard degenerate / inverted / off-slide rectangles so PyMuPDF never throws ValueError
    coords = (draw_box.x0, draw_box.y0, draw_box.x1, draw_box.y1)
    if not all(math.isfinite(c) for c in coords) or draw_box.width < 2.0 or draw_box.height < 2.0:
        sw = float(probe_state.get("sw", 720.0))
        sh = float(probe_state.get("sh", 405.0))
        x0 = max(2.0, min(sw - 20.0, float(draw_box.x0) if math.isfinite(draw_box.x0) else 2.0))
        y0 = max(2.0, min(sh - 14.0, float(draw_box.y0) if math.isfinite(draw_box.y0) else 2.0))
        draw_box = fitz.Rect(x0, y0, min(sw - 2.0, max(x0 + 24.0, x0 + abs(float(draw_box.width or 24.0)))), min(sh - 2.0, max(y0 + 12.0, y0 + abs(float(draw_box.height or 12.0)))))
    ecoords = (expanded_box.x0, expanded_box.y0, expanded_box.x1, expanded_box.y1)
    if not all(math.isfinite(c) for c in ecoords) or expanded_box.width < 2.0 or expanded_box.height < 2.0:
        expanded_box = draw_box

    needs_unicode = any(ord(ch) > 0x7F for ch in full_txt)
    distinct_styles = {(r[2], r[3], r[4], round(r[1], 1)) for r in runs}
    if (needs_unicode or len(distinct_styles) > 1) and hasattr(page, "insert_htmlbox"):
        f_css, f_arch, f_fam = _get_pdf_unicode_font_env(fitz) if needs_unicode else ("", None, "sans-serif")
        spans_html: list[str] = []
        for rtxt, rfs, rb, ri, rcol in runs:
            rr, gg, bb = _rgb01_to_bytes(rcol)
            style_bits = [
                f"font-size:{rfs:.1f}pt",
                f"color:rgb({rr},{gg},{bb})",
                f"font-family:{f_fam}",
            ]
            if rb:
                style_bits.append("font-weight:bold")
            if ri:
                style_bits.append("font-style:italic")
            esc = _html_mod.escape(rtxt).replace("\n", "<br/>")
            spans_html.append(f'<span style="{";".join(style_bits)}">{esc}</span>')
        html_str = (
            f'<p dir="auto" style="margin:0;padding:0;line-height:1.18;text-align:{align_css};">'
            + "".join(spans_html)
            + "</p>"
        )
        try:
            kw_h: dict[str, Any] = {"scale_low": 0.35}
            if f_css and f_arch is not None:
                kw_h["css"] = f_css
                kw_h["archive"] = f_arch
            spare, _scale = page.insert_htmlbox(draw_box, html_str, **kw_h)
            if spare < 0:
                kw_h["scale_low"] = 0.25
                spare, _scale = page.insert_htmlbox(expanded_box, html_str, **kw_h)
                base_h = max(expanded_box.height, 12.0)
                return max(runs[0][1] * 1.25, min(draw_box.height, base_h - max(0.0, float(spare))))
            return max(runs[0][1] * 1.15, float(draw_box.height) - max(0.0, float(spare)))
        except Exception:
            pass

    txt = full_txt
    fs, bold, italic, col_rgb = runs[0][1], runs[0][2], runs[0][3], runs[0][4]
    fname = "hebi" if (bold and italic) else ("hebo" if bold else ("heit" if italic else "helv"))
    used_fs = fs
    rc = page.insert_textbox(draw_box, txt, fontsize=used_fs, fontname=fname, color=col_rgb, align=align_val)
    if rc < 0:
        min_fs = 4.5
        step = 1.5
        steps = int(max(0.0, fs - min_fs) // step)
        if steps > 0:
            probe_page = probe_state.get("page")
            if probe_page is None:
                pdoc = fitz.open()
                probe_state["doc"] = pdoc
                probe_page = pdoc.new_page(width=probe_state["sw"], height=probe_state["sh"])
                probe_state["page"] = probe_page
            pbox = fitz.Rect(0.0, 0.0, max(10.0, draw_box.width), max(6.0, draw_box.height))
            lo, hi = 1, steps
            best_fs: Optional[float] = None
            while lo <= hi:
                mid = (lo + hi) // 2
                cand = fs - step * mid
                if probe_page.insert_textbox(
                    pbox, txt, fontsize=cand, fontname=fname, color=col_rgb, align=align_val
                ) >= 0:
                    best_fs = cand
                    hi = mid - 1
                else:
                    lo = mid + 1
            if best_fs is not None:
                used_fs = best_fs
                rc = page.insert_textbox(
                    draw_box, txt, fontsize=used_fs, fontname=fname, color=col_rgb, align=align_val
                )
        if rc < 0:
            used_fs = min(fs, 7.5)
            rc2 = page.insert_textbox(
                expanded_box, txt, fontsize=used_fs, fontname=fname, color=col_rgb, align=align_val
            )
            if rc2 < 0:
                used_fs = min(fs, 7.0)
                page.insert_text(
                    (draw_box.x0, min(probe_state["sh"] - 2.0, draw_box.y0 + used_fs)),
                    txt,
                    fontsize=used_fs,
                    fontname=fname,
                    color=col_rgb,
                )
    est_lines = max(
        1,
        int((len(txt) * used_fs * 0.52) // max(20.0, draw_box.width)) + txt.count("\n") + 1,
    )
    return est_lines * used_fs * 1.24


def conv_pptx_to_pdf(src: Path, dst: Path) -> None:
    """Pure-Python PPTX -> PDF renderer via python-pptx + PyMuPDF (no Office/LO required)."""
    pptx_mod: Any = importlib.import_module("pptx")
    pptx_shapes_enum: Any = importlib.import_module("pptx.enum.shapes")
    pptx_dml: Any = importlib.import_module("pptx.enum.dml")
    pptx_align: Any = importlib.import_module("pptx.enum.text")
    fitz: Any = _import_fitz()

    prs = pptx_mod.Presentation(str(src))
    theme_map = _pptx_extract_theme_colors(prs)
    sw = float(prs.slide_width or 914400 * 10) / _PPTX_EMU_PER_PT
    sh = float(prs.slide_height or int(914400 * 5.625)) / _PPTX_EMU_PER_PT
    pdf = fitz.open()
    probe_state: dict[str, Any] = {"doc": None, "page": None, "sw": sw, "sh": sh}
    xref_by_digest: dict[bytes, Optional[int]] = {}

    def _insert_dedup_image(target_page: Any, target_rect: Any, blob: bytes) -> None:
        digest = hashlib.sha256(blob).digest()
        if digest in xref_by_digest:
            existing_xref = xref_by_digest[digest]
            if existing_xref:
                target_page.insert_image(target_rect, xref=existing_xref)
            return
        norm_pair = _normalize_image_bytes(blob)
        if norm_pair is None:
            xref_by_digest[digest] = None
            return
        new_xref = target_page.insert_image(target_rect, stream=norm_pair[0])
        xref_by_digest[digest] = int(new_xref) if new_xref else None

    align_map = {
        pptx_align.PP_ALIGN.CENTER: (fitz.TEXT_ALIGN_CENTER, "center"),
        pptx_align.PP_ALIGN.RIGHT: (fitz.TEXT_ALIGN_RIGHT, "right"),
        pptx_align.PP_ALIGN.JUSTIFY: (fitz.TEXT_ALIGN_JUSTIFY, "justify"),
    }

    try:
        if len(prs.slides) == 0:
            pdf.new_page(width=sw, height=sh)
        for s_idx, slide in enumerate(prs.slides, 1):
            _report_subprogress(s_idx, len(prs.slides), f"Slide {s_idx} of {len(prs.slides)}")
            page = pdf.new_page(width=sw, height=sh)
            bg_rgb, bg_blob = _pptx_slide_bg(slide, pptx_dml, theme_map)
            if bg_rgb is not None:
                page.draw_rect(page.rect, color=None, fill=bg_rgb)
            if bg_blob:
                try:
                    _insert_dedup_image(page, page.rect, bg_blob)
                except Exception:
                    pass
            eff_slide_bg: Optional[tuple[float, float, float]] = (
                bg_rgb if bg_rgb is not None else (None if bg_blob else (1.0, 1.0, 1.0))
            )

            for x_emu, y_emu, w_emu, h_emu, shape in _iter_pptx_shapes_transformed(slide.shapes):
                x0 = x_emu / _PPTX_EMU_PER_PT
                y0 = y_emu / _PPTX_EMU_PER_PT
                w = w_emu / _PPTX_EMU_PER_PT
                h = h_emu / _PPTX_EMU_PER_PT
                stype = getattr(shape, "shape_type", None)

                # Connectors / lines may have 0 width or 0 height
                if stype == getattr(pptx_shapes_enum.MSO_SHAPE_TYPE, "LINE", None) or (
                    (w <= 0.5) ^ (h <= 0.5)
                ):
                    lrgb, lw = _pptx_line_stroke(shape, pptx_dml, theme_map)
                    if lrgb is not None:
                        page.draw_line(
                            fitz.Point(x0, y0),
                            fitz.Point(x0 + w, y0 + h),
                            color=lrgb,
                            width=lw,
                        )
                    continue
                if w <= 0.5 or h <= 0.5:
                    continue
                rect = fitz.Rect(x0, y0, x0 + w, y0 + h)

                img_blob = _pptx_shape_image_blob(shape)
                if img_blob or stype == pptx_shapes_enum.MSO_SHAPE_TYPE.PICTURE:
                    if img_blob:
                        try:
                            _insert_dedup_image(page, rect, img_blob)
                        except Exception:
                            pass
                    continue

                if getattr(shape, "has_table", False):
                    tbl = shape.table
                    col_ws = [float(c.width) / _PPTX_EMU_PER_PT for c in tbl.columns]
                    row_hs = [float(r.height) / _PPTX_EMU_PER_PT for r in tbl.rows]
                    cy = y0
                    for r_idx, row in enumerate(tbl.rows):
                        rh = row_hs[r_idx] if r_idx < len(row_hs) and row_hs[r_idx] > 0 else (h / max(1, len(tbl.rows)))
                        cx = x0
                        for c_idx in range(len(tbl.columns)):
                            cw = col_ws[c_idx] if c_idx < len(col_ws) and col_ws[c_idx] > 0 else (w / max(1, len(tbl.columns)))
                            crect = fitz.Rect(cx, cy, cx + cw, cy + rh)
                            cfill = _pptx_fill_rgb01(row.cells[c_idx].fill, pptx_dml, theme_map) or (
                                (0.94, 0.96, 0.98) if r_idx == 0 else None
                            )
                            page.draw_rect(crect, color=(0.72, 0.76, 0.82), width=0.6, fill=cfill)
                            ctext = row.cells[c_idx].text.strip()
                            if ctext:
                                eff_cbg = cfill or eff_slide_bg or (1.0, 1.0, 1.0)
                                c_runs = []
                                tf_cell = getattr(row.cells[c_idx], "text_frame", None)
                                if tf_cell is not None:
                                    for cp in tf_cell.paragraphs:
                                        if cp.text.strip():
                                            pruns = _pptx_extract_para_runs(
                                                cp, 10.0, (0.08, 0.09, 0.12), theme_map, eff_cbg
                                            )
                                            if pruns:
                                                if c_runs:
                                                    t0, s0, b0, it0, c0 = pruns[0]
                                                    pruns[0] = ("\n" + t0, s0, b0, it0, c0)
                                                c_runs.extend(pruns)
                                if not c_runs:
                                    c_runs = [(ctext, 10.0, r_idx == 0, False, _pptx_contrast_rgb01((0.08, 0.09, 0.12), eff_cbg))]
                                elif r_idx == 0:
                                    c_runs = [(t, s, True, it, co) for t, s, _b, it, co in c_runs]
                                pad_cx = min(3.0, cw * 0.06)
                                pad_cy = min(2.0, rh * 0.06)
                                inner = fitz.Rect(cx + pad_cx, cy + pad_cy, cx + cw - pad_cx, cy + rh - pad_cy)
                                exp_inner = fitz.Rect(cx + pad_cx, cy + pad_cy, min(sw - 2.0, cx + max(cw, 60.0)), sh - 2.0)
                                if inner.width > 2 and inner.height > 2:
                                    _pdf_fit_text_block(
                                        page, probe_state, inner, exp_inner, c_runs, fitz.TEXT_ALIGN_LEFT, "left", fitz
                                    )
                            cx += cw
                        cy += rh
                    continue

                fill_rgb = _pptx_fill_rgb01(getattr(shape, "fill", None), pptx_dml, theme_map)
                line_rgb, line_w = _pptx_line_stroke(shape, pptx_dml, theme_map)
                if fill_rgb is not None or line_rgb is not None:
                    page.draw_rect(rect, color=line_rgb, width=line_w if line_rgb else 0.0, fill=fill_rgb)

                if getattr(shape, "has_text_frame", False):
                    eff_shape_bg = fill_rgb if fill_rgb is not None else eff_slide_bg
                    para_items: list[tuple[list[tuple[str, float, bool, bool, tuple[float, float, float]]], int, str, float]] = []
                    for p in shape.text_frame.paragraphs:
                        if not p.text.strip():
                            continue
                        runs = _pptx_extract_para_runs(p, 16.0, (0.08, 0.09, 0.12), theme_map, eff_shape_bg)
                        if runs:
                            al_pdf, al_css = align_map.get(getattr(p, "alignment", None), (fitz.TEXT_ALIGN_LEFT, "left"))
                            indent_x = min(w * 0.3, float(getattr(p, "level", 0) or 0) * 12.0)
                            para_items.append((runs, al_pdf, al_css, indent_x))

                    if para_items:
                        pad_x = min(2.0, w * 0.04)
                        pad_y = min(1.5, h * 0.04)
                        cur_y = max(0.0, y0 + pad_y)
                        box_bottom = max(cur_y + 12.0, y0 + h - pad_y)
                        slide_bottom = max(box_bottom, sh - 4.0)
                        for p_idx, (runs, al_pdf, al_css, indent_x) in enumerate(para_items):
                            if cur_y >= slide_bottom - 2.0:
                                break
                            # Allow trailing paragraphs slightly past tight shape height without clipping
                            avail_bottom = box_bottom if cur_y < box_bottom - 4.0 else slide_bottom
                            right_x = max(x0 + pad_x + indent_x + 12.0, x0 + w - pad_x)
                            box = fitz.Rect(
                                x0 + pad_x + indent_x,
                                cur_y,
                                min(sw - 2.0, right_x),
                                min(slide_bottom, avail_bottom),
                            )
                            exp_box = fitz.Rect(
                                box.x0,
                                cur_y,
                                min(sw - 2.0, max(box.x1, box.x0 + 80.0)),
                                sh - 2.0,
                            )
                            used_h = _pdf_fit_text_block(
                                page, probe_state, box, exp_box, runs, al_pdf, al_css, fitz
                            )
                            cur_y += used_h + 2.5

        try:
            pdf.subset_fonts()
        except Exception:
            pass
        pdf.save(str(dst), deflate=True, garbage=3)
    finally:
        if probe_state["doc"] is not None:
            try:
                probe_state["doc"].close()
            except Exception:
                pass
        pdf.close()


def conv_pptx_to_text(src: Path, dst: Path) -> None:
    """Extract PPTX slides cleanly into plain text (.txt), Markdown (.md), or HTML (.html) with streaming I/O."""
    pptx_mod: Any = importlib.import_module("pptx")
    prs = pptx_mod.Presentation(str(src))
    ext = dst.suffix.lstrip(".").lower()
    total_slides = max(1, len(prs.slides))

    if ext in ("html", "htm"):
        sw_px = int(round((float(prs.slide_width or 914400 * 10) / _PPTX_EMU_PER_PT) * 1.15))
        MAX_B64_TOTAL = 96 * 1024 * 1024  # cap cumulative inline base64 to keep browser-openable HTML
        b64_used = 0
        with open(dst, "w", encoding="utf-8") as wfh:
            wfh.write(
                "<!DOCTYPE html>\n<html><head><meta charset=\"utf-8\"/>"
                f"<title>{_html_mod.escape(src.stem)}</title>"
                "<style>body{font-family:system-ui,Segoe UI,Arial,sans-serif;background:#f1f5f9;"
                "color:#0f172a;margin:24px auto;max-width:"
                f"{max(640, min(1100, sw_px))}px;padding:0 16px;}}"
                ".slide{background:#fff;border:1px solid #cbd5e1;border-radius:8px;"
                "padding:24px 28px;margin-bottom:20px;box-shadow:0 1px 3px rgba(0,0,0,.06);}"
                "h2{margin:0 0 12px 0;color:#1e293b;border-bottom:1px solid #e2e8f0;padding-bottom:8px;}"
                "table{border-collapse:collapse;width:100%;margin:12px 0;}"
                "th,td{border:1px solid #cbd5e1;padding:6px 10px;text-align:left;}"
                "th{background:#f8fafc;}"
                ".notes{margin-top:14px;padding:8px 12px;background:#f8fafc;"
                "border-left:3px solid #94a3b8;color:#475569;font-size:0.92em;}"
                "</style></head><body>\n"
            )
            if len(prs.slides) == 0:
                wfh.write(f"<p>{_html_mod.escape(src.stem)}</p>\n")
            for s_idx, slide in enumerate(prs.slides, 1):
                _report_subprogress(s_idx, total_slides, f"Slide {s_idx} of {total_slides}")
                title_shape = None
                try:
                    title_shape = slide.shapes.title
                except Exception:
                    title_shape = None
                title_txt = (
                    title_shape.text_frame.text.strip()
                    if title_shape is not None and getattr(title_shape, "has_text_frame", False)
                    else ""
                ) or f"Slide {s_idx}"
                wfh.write(f'<section class="slide">\n<h2>{_html_mod.escape(title_txt)}</h2>\n')
                for _top, _left, sh in _flatten_pptx_shapes(slide.shapes):
                    if title_shape is not None and sh == title_shape:
                        continue
                    if getattr(sh, "has_table", False):
                        stbl = sh.table
                        wfh.write("<table>")
                        for r_idx, row in enumerate(stbl.rows):
                            tag = "th" if r_idx == 0 else "td"
                            cells = "".join(
                                f"<{tag}>{_html_mod.escape(c.text.strip())}</{tag}>" for c in row.cells
                            )
                            wfh.write(f"<tr>{cells}</tr>")
                        wfh.write("</table>\n")
                        continue
                    blob = _pptx_shape_image_blob(sh)
                    if blob and b64_used < MAX_B64_TOTAL:
                        norm_pair = _normalize_image_bytes(blob, max_side=2400)
                        if norm_pair is not None:
                            b64 = base64.b64encode(norm_pair[0]).decode("ascii")
                            b64_used += len(b64)
                            wfh.write(
                                f'<p><img src="data:{norm_pair[1]};base64,{b64}" alt="Slide image" '
                                'style="max-width:100%;height:auto;border-radius:4px;"/></p>\n'
                            )
                        continue
                    if getattr(sh, "has_text_frame", False):
                        for p in sh.text_frame.paragraphs:
                            ptxt = p.text.strip()
                            if not ptxt:
                                continue
                            lvl = int(getattr(p, "level", 0) or 0)
                            pad_px = lvl * 18
                            style = f' style="margin-left:{pad_px}px"' if pad_px else ""
                            prefix = "&bull; " if lvl > 0 else ""
                            wfh.write(f"<p{style}>{prefix}{_html_mod.escape(ptxt)}</p>\n")
                try:
                    if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
                        notes = slide.notes_slide.notes_text_frame.text.strip()
                        if notes:
                            wfh.write(
                                f'<div class="notes"><strong>Notes:</strong> {_html_mod.escape(notes)}</div>\n'
                            )
                except Exception:
                    pass
                wfh.write("</section>\n")
            wfh.write("</body></html>\n")
        return

    is_md = ext in ("md", "markdown")
    with open(dst, "w", encoding="utf-8" if is_md else "utf-8-sig") as wfh:
        wrote_any = False
        for s_idx, slide in enumerate(prs.slides, 1):
            _report_subprogress(s_idx, total_slides, f"Slide {s_idx} of {total_slides}")
            slide_lines: list[str] = []
            if s_idx > 1:
                slide_lines.append("")
                if is_md:
                    slide_lines.append("---")
                    slide_lines.append("")
            title_shape = None
            try:
                title_shape = slide.shapes.title
            except Exception:
                title_shape = None
            title_txt = (
                title_shape.text_frame.text.strip()
                if title_shape is not None and getattr(title_shape, "has_text_frame", False)
                else ""
            )
            heading = title_txt or f"Slide {s_idx}"
            slide_lines.append(f"## {heading}" if is_md else f"=== {heading} ===")

            for _top, _left, sh in _flatten_pptx_shapes(slide.shapes):
                if title_shape is not None and sh == title_shape:
                    continue
                if getattr(sh, "has_table", False):
                    stbl = sh.table
                    nrows = len(stbl.rows)
                    if nrows > 0:
                        if is_md:
                            slide_lines.append("")
                        for r_idx, row in enumerate(stbl.rows):
                            cells = [c.text.replace("\n", " ").strip() for c in row.cells]
                            if is_md:
                                slide_lines.append("| " + " | ".join(cells) + " |")
                                if r_idx == 0:
                                    slide_lines.append("| " + " | ".join("---" for _ in cells) + " |")
                            else:
                                slide_lines.append("\t".join(cells))
                    continue
                if getattr(sh, "has_text_frame", False):
                    for p in sh.text_frame.paragraphs:
                        ptxt = p.text.strip()
                        if not ptxt:
                            continue
                        lvl = int(getattr(p, "level", 0) or 0)
                        if is_md and lvl > 0:
                            slide_lines.append(f"{'  ' * (lvl - 1)}- {ptxt}")
                        elif lvl > 0:
                            slide_lines.append(f"{'  ' * lvl}* {ptxt}")
                        else:
                            slide_lines.append(ptxt)
            try:
                if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
                    notes = slide.notes_slide.notes_text_frame.text.strip()
                    if notes:
                        slide_lines.append(f"\n> Notes: {notes}" if is_md else f"\n[Notes] {notes}")
            except Exception:
                pass
            block_txt = "\n".join(slide_lines)
            if wrote_any:
                wfh.write("\n")
            else:
                block_txt = block_txt.lstrip("\n")
                wrote_any = True
            wfh.write(block_txt)
        wfh.write("\n")


def conv_via_pptx_to_text(src: Path, dst: Path) -> None:
    """Convert legacy/open slide formats (.ppt/.odp) -> temp .pptx -> text/md/html."""
    with tempfile.TemporaryDirectory(prefix="clickshift_slidetxt_") as td:
        tmp_pptx = Path(td) / f"{src.stem}.pptx"
        if IS_WINDOWS and "powerpoint" in BACKENDS.office_app:
            conv_office_com(src, tmp_pptx)
        else:
            lo_convert(src, tmp_pptx)
        if not tmp_pptx.exists():
            raise RuntimeError(f"Failed intermediate conversion {src.suffix} -> pptx")
        conv_pptx_to_text(tmp_pptx, dst)


def conv_pptx_to_odp(src: Path, dst: Path) -> None:
    """Pure-Python PPTX -> OpenDocument Presentation (.odp) converter with streaming media writes."""
    pptx_mod: Any = importlib.import_module("pptx")
    pptx_shapes_enum: Any = importlib.import_module("pptx.enum.shapes")
    pptx_dml: Any = importlib.import_module("pptx.enum.dml")

    prs = pptx_mod.Presentation(str(src))
    theme_map = _pptx_extract_theme_colors(prs)
    sw_in = float(prs.slide_width or 914400 * 10) / _PPTX_EMU_PER_IN
    sh_in = float(prs.slide_height or int(914400 * 5.625)) / _PPTX_EMU_PER_IN
    total_slides = max(1, len(prs.slides))

    manifest_entries: list[tuple[str, str]] = [
        ("/", "application/vnd.oasis.opendocument.presentation"),
        ("styles.xml", "text/xml"),
        ("content.xml", "text/xml"),
    ]
    pic_by_digest: dict[bytes, Optional[str]] = {}
    pic_idx = 0
    bg_styles: list[str] = []
    pages_xml: list[str] = []

    with zipfile.ZipFile(dst, "w", allowZip64=True) as zout:
        # Per OASIS ODF 1.2, `mimetype` MUST be the first entry and stored uncompressed
        zout.writestr("mimetype", b"application/vnd.oasis.opendocument.presentation", compress_type=zipfile.ZIP_STORED)

        for s_idx, slide in enumerate(prs.slides, 1):
            _report_subprogress(s_idx, total_slides, f"Slide {s_idx} of {total_slides}")
            bg_rgb, _bg_blob = _pptx_slide_bg(slide, pptx_dml, theme_map)
            dp_style_name = f"dp{s_idx}"
            if bg_rgb is not None:
                rr, gg, bb = _rgb01_to_bytes(bg_rgb)
                bg_styles.append(
                    f'<style:style style:name="{dp_style_name}" style:family="drawing-page">'
                    f'<style:drawing-page-properties draw:fill="solid" '
                    f'draw:fill-color="#{rr:02x}{gg:02x}{bb:02x}"/></style:style>'
                )
            else:
                bg_styles.append(
                    f'<style:style style:name="{dp_style_name}" style:family="drawing-page"/>'
                )

            frames: list[str] = []
            for x_emu, y_emu, w_emu, h_emu, sh in _iter_pptx_shapes_transformed(slide.shapes):
                x_in = max(0.0, x_emu / _PPTX_EMU_PER_IN)
                y_in = max(0.0, y_emu / _PPTX_EMU_PER_IN)
                w_in = max(0.1, w_emu / _PPTX_EMU_PER_IN)
                h_in = max(0.1, h_emu / _PPTX_EMU_PER_IN)
                pos = (
                    f'svg:x="{x_in:.3f}in" svg:y="{y_in:.3f}in" '
                    f'svg:width="{w_in:.3f}in" svg:height="{h_in:.3f}in"'
                )

                img_blob = _pptx_shape_image_blob(sh)
                if img_blob or getattr(sh, "shape_type", None) == pptx_shapes_enum.MSO_SHAPE_TYPE.PICTURE:
                    if img_blob:
                        digest = hashlib.sha256(img_blob).digest()
                        if digest in pic_by_digest:
                            href = pic_by_digest[digest]
                        else:
                            norm_pair = _normalize_image_bytes(img_blob)
                            if norm_pair is not None:
                                pic_idx += 1
                                ext_img = "jpg" if norm_pair[1] == "image/jpeg" else "png"
                                href = f"Pictures/img_{pic_idx}.{ext_img}"
                                zout.writestr(href, norm_pair[0], compress_type=zipfile.ZIP_STORED)
                                manifest_entries.append((href, norm_pair[1]))
                                pic_by_digest[digest] = href
                            else:
                                href = None
                                pic_by_digest[digest] = None
                        if href:
                            frames.append(
                                f'<draw:frame draw:style-name="gr1" {pos}>'
                                f'<draw:image xlink:href="{href}" xlink:type="simple" '
                                'xlink:show="embed" xlink:actuate="onLoad"/></draw:frame>'
                            )
                    continue

                if getattr(sh, "has_table", False):
                    stbl = sh.table
                    ncols = len(stbl.columns)
                    if ncols > 0 and len(stbl.rows) > 0:
                        cols_xml = "".join("<table:table-column/>" for _ in range(ncols))
                        rows_xml: list[str] = []
                        for row in stbl.rows:
                            cells_xml = "".join(
                                f'<table:table-cell><text:p>{_xml_escape(c.text.strip())}</text:p></table:table-cell>'
                                for c in row.cells
                            )
                            rows_xml.append(f"<table:table-row>{cells_xml}</table:table-row>")
                        frames.append(
                            f'<draw:frame draw:style-name="gr1" {pos}>'
                            f"<table:table>{cols_xml}{''.join(rows_xml)}</table:table></draw:frame>"
                        )
                    continue

                if getattr(sh, "has_text_frame", False):
                    paras_xml: list[str] = []
                    for p in sh.text_frame.paragraphs:
                        ptxt = p.text
                        if ptxt.strip():
                            paras_xml.append(f"<text:p>{_xml_escape(ptxt)}</text:p>")
                    if paras_xml:
                        frames.append(
                            f'<draw:frame draw:style-name="gr1" {pos}>'
                            f"<draw:text-box>{''.join(paras_xml)}</draw:text-box></draw:frame>"
                        )

            notes_xml = ""
            try:
                if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
                    notes = slide.notes_slide.notes_text_frame.text.strip()
                    if notes:
                        notes_xml = (
                            '<presentation:notes draw:style-name="dp1">'
                            '<draw:frame draw:style-name="gr1" svg:x="0.5in" svg:y="1.0in" '
                            'svg:width="7.0in" svg:height="5.0in"><draw:text-box>'
                            f"<text:p>{_xml_escape(notes)}</text:p>"
                            "</draw:text-box></draw:frame></presentation:notes>"
                        )
            except Exception:
                pass

            pages_xml.append(
                f'<draw:page draw:name="Slide {s_idx}" draw:style-name="{dp_style_name}" '
                f'draw:master-page-name="Default">{"".join(frames)}{notes_xml}</draw:page>'
            )

        styles_xml = (
            '<?xml version="1.0" encoding="UTF-8"?>\n'
            '<office:document-styles '
            'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
            'xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" '
            'xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" '
            'xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" '
            'office:version="1.2">\n'
            "<office:automatic-styles>"
            '<style:page-layout style:name="PM1">'
            f'<style:page-layout-properties fo:page-width="{sw_in:.3f}in" '
            f'fo:page-height="{sh_in:.3f}in" style:print-orientation="landscape"/>'
            "</style:page-layout>"
            '<style:style style:name="dp1" style:family="drawing-page"/>'
            "</office:automatic-styles>\n"
            "<office:master-styles>"
            '<style:master-page style:name="Default" style:page-layout-name="PM1" draw:style-name="dp1"/>'
            "</office:master-styles>\n"
            "</office:document-styles>"
        )
        content_xml = (
            '<?xml version="1.0" encoding="UTF-8"?>\n'
            '<office:document-content '
            'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
            'xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" '
            'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" '
            'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" '
            'xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" '
            'xmlns:presentation="urn:oasis:names:tc:opendocument:xmlns:presentation:1.0" '
            'xmlns:xlink="http://www.w3.org/1999/xlink" '
            'xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" '
            'office:version="1.2">\n'
            "<office:automatic-styles>"
            '<style:style style:name="gr1" style:family="graphic"/>'
            + "".join(bg_styles)
            + "</office:automatic-styles>\n"
            "<office:body><office:presentation>"
            + ("".join(pages_xml) if pages_xml else '<draw:page draw:name="Slide 1" draw:master-page-name="Default"/>')
            + "</office:presentation></office:body>\n"
            "</office:document-content>"
        )
        manifest_xml = (
            '<?xml version="1.0" encoding="UTF-8"?>\n'
            '<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.2">\n'
            + "".join(
                f'  <manifest:file-entry manifest:media-type="{m}" manifest:full-path="{p}"/>\n'
                for p, m in manifest_entries
            )
            + "</manifest:manifest>"
        )

        zout.writestr("META-INF/manifest.xml", manifest_xml.encode("utf-8"), compress_type=zipfile.ZIP_DEFLATED)
        zout.writestr("styles.xml", styles_xml.encode("utf-8"), compress_type=zipfile.ZIP_DEFLATED)
        zout.writestr("content.xml", content_xml.encode("utf-8"), compress_type=zipfile.ZIP_DEFLATED)


def conv_via_docx_to_pptx(src: Path, dst: Path) -> None:
    """Convert non-DOCX documents (txt/md/html/doc/odt/rtf) -> temp .docx -> .pptx."""
    s = src.suffix.lstrip(".").lower()
    with tempfile.TemporaryDirectory(prefix="clickshift_pptx_") as td:
        tmp_docx = Path(td) / f"{src.stem}.docx"
        if s in TEXT_EXTS:
            if s in ("html", "htm") and BACKENDS.libreoffice:
                conv_html_to_docx(src, tmp_docx)
            else:
                conv_text_to_docx(src, tmp_docx)
        elif IS_WINDOWS and "word" in BACKENDS.office_app:
            conv_office_com(src, tmp_docx)
        else:
            lo_convert(src, tmp_docx)
        if not tmp_docx.exists():
            raise RuntimeError(f"Failed intermediate conversion {s} -> docx")
        conv_docx_to_pptx(tmp_docx, dst)


def conv_via_pptx_to_docx(src: Path, dst: Path) -> None:
    """Convert legacy/open slide formats (.ppt/.odp) -> temp .pptx -> .docx."""
    with tempfile.TemporaryDirectory(prefix="clickshift_docx_") as td:
        tmp_pptx = Path(td) / f"{src.stem}.pptx"
        if IS_WINDOWS and "powerpoint" in BACKENDS.office_app:
            conv_office_com(src, tmp_pptx)
        else:
            lo_convert(src, tmp_pptx)
        if not tmp_pptx.exists():
            raise RuntimeError(f"Failed intermediate conversion {src.suffix} -> pptx")
        conv_pptx_to_docx(tmp_pptx, dst)


def _docx_pdf_draw_text(
    page: Any,
    box: Any,
    text: str,
    fs: float,
    bold: bool,
    fitz: Any,
    color: tuple[float, float, float] = (0.08, 0.09, 0.12),
) -> float:
    """Render DOCX text into a PDF box with full Unicode/Arabic/RTL support via PyMuPDF insert_htmlbox."""
    clean = _clean_xml_text(text)
    if not clean.strip():
        return 0.0
    if box.width < 2.0 or box.height < 2.0:
        return 0.0
    has_non_ascii = any(ord(ch) > 0x7F for ch in clean)
    if has_non_ascii and hasattr(page, "insert_htmlbox"):
        f_css, f_arch, f_fam = _get_pdf_unicode_font_env(fitz)
        has_ar = bool(re.search(r"[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF]", clean))
        direction = "rtl" if has_ar else "auto"
        align = "right" if has_ar else "left"
        weight = "bold" if bold else "normal"
        rr, gg, bb = _rgb01_to_bytes(color)
        esc = _html_mod.escape(clean).replace("\n", "<br/>")
        html_str = (
            f'<p dir="{direction}" style="margin:0;padding:0;font-family:{f_fam};'
            f'font-size:{fs:.1f}pt;font-weight:{weight};line-height:1.28;text-align:{align};'
            f'color:rgb({rr},{gg},{bb});">{esc}</p>'
        )
        try:
            kw_h: dict[str, Any] = {"scale_low": 0.5}
            if f_css and f_arch is not None:
                kw_h["css"] = f_css
                kw_h["archive"] = f_arch
            spare, _scale = page.insert_htmlbox(box, html_str, **kw_h)
            used = float(box.height) - max(0.0, float(spare))
            return max(fs * 1.32, used)
        except Exception:
            pass
    fname = "hebo" if bold else "helv"
    page.insert_textbox(box, clean, fontsize=fs, fontname=fname, color=color)
    lines_est = max(1, int((len(clean) * fs * 0.52) // max(20.0, float(box.width))) + clean.count("\n") + 1)
    return lines_est * fs * 1.32


def conv_docx_to_pdf(src: Path, dst: Path) -> None:
    """Pure-Python DOCX -> PDF fallback via python-docx + PyMuPDF (with Unicode/Arabic + header/table images)."""
    docx_mod: Any = importlib.import_module("docx")
    docx_para_mod: Any = importlib.import_module("docx.text.paragraph")
    fitz: Any = _import_fitz()

    doc = docx_mod.Document(str(src))
    pdf = fitz.open()
    PAGE_W, PAGE_H = 595.0, 842.0  # A4 in pt
    MARGIN_X, MARGIN_Y = 54.0, 54.0
    BODY_W = PAGE_W - 2 * MARGIN_X
    BOTTOM_Y = PAGE_H - MARGIN_Y

    page = pdf.new_page(width=PAGE_W, height=PAGE_H)
    y = MARGIN_Y

    def _next_page() -> None:
        nonlocal page, y
        page = pdf.new_page(width=PAGE_W, height=PAGE_H)
        y = MARGIN_Y

    try:
        xref_by_rid: dict[str, Optional[int]] = {}
        seen_img_digests: set[bytes] = set()
        related_parts = getattr(doc.part, "related_parts", {}) or {}

        def _embed_blob(blob: bytes, max_h: float = 140.0) -> None:
            nonlocal y
            norm_pair = _normalize_image_bytes(blob)
            if norm_pair is None:
                return
            if y + max_h > BOTTOM_Y and y > MARGIN_Y + 4.0:
                _next_page()
            rect = fitz.Rect(MARGIN_X, y, MARGIN_X + min(BODY_W, 340.0), min(BOTTOM_Y, y + max_h))
            try:
                page.insert_image(rect, stream=norm_pair[0])
                y += min(max_h, rect.height) + 8.0
            except Exception:
                pass

        # Preserve logos/images embedded in DOCX headers at the top of page 1
        for h_blob in _collect_docx_header_images(doc, seen_img_digests)[:4]:
            _embed_blob(h_blob, max_h=84.0)

        body_children = list(doc.element.body)
        total_nodes = max(1, len(body_children))
        for b_idx, child in enumerate(body_children, 1):
            if b_idx == 1 or b_idx == total_nodes or (b_idx % 25 == 0):
                _report_subprogress(b_idx, total_nodes, f"Block {b_idx} of {total_nodes}")
            tag = child.tag.rsplit("}", 1)[-1]
            if tag == "p":
                para = docx_para_mod.Paragraph(child, doc)
                p_break = bool(getattr(para.paragraph_format, "page_break_before", False))
                xml_break, rids = _scan_docx_paragraph(child, check_break=not p_break)
                if (p_break or xml_break) and y > MARGIN_Y + 4.0:
                    _next_page()

                text = _clean_xml_text(para.text.strip())
                style_name = (getattr(para.style, "name", "") or "").lower()
                if text:
                    if style_name == "title":
                        fs, is_bold, sp_after = 20.0, True, 10.0
                    elif style_name.startswith("heading 1"):
                        fs, is_bold, sp_after = 16.0, True, 8.0
                    elif style_name.startswith("heading"):
                        fs, is_bold, sp_after = 13.0, True, 6.0
                    else:
                        fs, is_bold, sp_after = 11.0, False, 5.0
                    if style_name.startswith("list") and not text.startswith(("•", "-", "*")):
                        text = f"• {text}"
                    lines_est = max(1, int((len(text) * fs * 0.56) // BODY_W) + text.count("\n") + 1)
                    needed = lines_est * fs * 1.38 + sp_after
                    if y + needed > BOTTOM_Y and y > MARGIN_Y + 4.0:
                        _next_page()
                    box = fitz.Rect(MARGIN_X, y, MARGIN_X + BODY_W, BOTTOM_Y)
                    used_h = _docx_pdf_draw_text(page, box, text, fs, is_bold, fitz)
                    y += max(fs * 1.3, used_h) + sp_after

                for rid in rids:
                    rid_s = str(rid)
                    img_h = 180.0
                    if rid_s in xref_by_rid:
                        cached_xref = xref_by_rid[rid_s]
                        if cached_xref:
                            if y + img_h > BOTTOM_Y and y > MARGIN_Y + 4.0:
                                _next_page()
                            rect = fitz.Rect(MARGIN_X, y, MARGIN_X + min(BODY_W, 360.0), min(BOTTOM_Y, y + img_h))
                            try:
                                page.insert_image(rect, xref=cached_xref)
                                y += img_h + 8.0
                            except Exception:
                                pass
                        continue
                    part = related_parts.get(rid_s)
                    blob = getattr(part, "blob", None)
                    if not isinstance(blob, (bytes, bytearray)) or not blob:
                        xref_by_rid[rid_s] = None
                        continue
                    seen_img_digests.add(hashlib.sha256(bytes(blob)).digest())
                    norm_pair = _normalize_image_bytes(bytes(blob))
                    if norm_pair is None:
                        xref_by_rid[rid_s] = None
                        continue
                    if y + img_h > BOTTOM_Y and y > MARGIN_Y + 4.0:
                        _next_page()
                    rect = fitz.Rect(MARGIN_X, y, MARGIN_X + min(BODY_W, 360.0), min(BOTTOM_Y, y + img_h))
                    try:
                        ins_xref = page.insert_image(rect, stream=norm_pair[0])
                        xref_by_rid[rid_s] = int(ins_xref) if ins_xref else None
                        y += img_h + 8.0
                    except Exception:
                        xref_by_rid[rid_s] = None

            elif tag == "tbl":
                rows_txt = _iter_docx_table_rows_text(child)
                nrows = len(rows_txt)
                ncols = max((len(r) for r in rows_txt), default=0)
                if nrows > 0 and ncols > 0:
                    cw = BODY_W / ncols
                    for r_idx, row_vals in enumerate(rows_txt):
                        max_lines = max(
                            (max(1, int((len(c) * 9.5 * 0.58) // max(18.0, cw - 6.0)) + c.count("\n") + 1)
                             for c in row_vals),
                            default=1,
                        )
                        rh = max(22.0, min(140.0, max_lines * 13.5 + 6.0))
                        if y + rh > BOTTOM_Y and y > MARGIN_Y + 4.0:
                            _next_page()
                        for c_idx in range(ncols):
                            crect = fitz.Rect(MARGIN_X + c_idx * cw, y, MARGIN_X + (c_idx + 1) * cw, y + rh)
                            page.draw_rect(
                                crect,
                                color=(0.72, 0.76, 0.82),
                                width=0.6,
                                fill=(0.94, 0.96, 0.98) if r_idx == 0 else None,
                            )
                            ctext = _clean_xml_text(row_vals[c_idx].strip()) if c_idx < len(row_vals) else ""
                            if ctext:
                                inner = fitz.Rect(crect.x0 + 3, crect.y0 + 2, crect.x1 - 3, crect.y1 - 2)
                                _docx_pdf_draw_text(page, inner, ctext, 9.5, r_idx == 0, fitz)
                        y += rh
                    y += 8.0
                # Also embed any images living inside table cells
                for t_blob in _collect_docx_part_images(child, related_parts, seen_img_digests)[:4]:
                    _embed_blob(t_blob, max_h=120.0)

        try:
            pdf.subset_fonts()
        except Exception:
            pass
        pdf.save(str(dst), deflate=True, garbage=2)
    finally:
        pdf.close()


# --------------------------------------------------------------------------- #
#  Multi-page documents -> image folders (every page becomes one image)
# --------------------------------------------------------------------------- #

# Sources that contain pages/slides/sheets and must never be reduced to one image.
PAGED_IN = {"pdf", "doc", "docx", "odt", "rtf", "ppt", "pptx", "odp",
            "xls", "xlsx", "ods", "epub", "xps"}
PAGE_IMAGE_EXTS = {"png", "jpg", "jpeg", "webp", "bmp", "tif", "tiff", "gif", "avif", "jxl"}
PAGE_RENDER_DPI = 200


def is_pages_to_images(src: Path, dst_ext: str) -> bool:
    return (src.suffix.lstrip(".").lower() in PAGED_IN
            and dst_ext.lstrip(".").lower() in PAGE_IMAGE_EXTS)


def _unique_dir(path: Path) -> Path:
    """Return ``path`` if free, else name_1, name_2 ... (folder variant of _unique)."""
    if not path.exists():
        return path
    for i in range(1, 500):
        cand = path.with_name(f"{path.name}_{i}")
        if not cand.exists():
            return cand
    return path.with_name(f"{path.name}_{uuid.uuid4().hex[:6]}")


def _dir_size(path: Path) -> int:
    total = 0
    try:
        for p in path.rglob("*"):
            if p.is_file():
                total += p.stat().st_size
    except OSError:
        pass
    return total


def _render_pdf_pages(pdf_path: Path, out_dir: Path, ext: str) -> int:
    """Render every page of ``pdf_path`` into ``out_dir`` as page_001.<ext> ...; return page count."""
    fitz: Any = _import_fitz()
    ext = ext.lstrip(".").lower()
    pil_fmt = {"jpg": "JPEG", "jpeg": "JPEG", "png": "PNG", "webp": "WEBP", "bmp": "BMP",
               "tif": "TIFF", "tiff": "TIFF", "gif": "GIF", "avif": "AVIF", "jxl": "JXL"}[ext]
    doc = fitz.open(str(pdf_path))
    try:
        if getattr(doc, "needs_pass", False):
            raise RuntimeError("PDF is password protected")
        n = len(doc)
        if n == 0:
            raise RuntimeError("Document has 0 pages")
        width = max(3, len(str(n)))
        out_dir.mkdir(parents=True, exist_ok=True)
        # 64 MP ceiling (~8000x8000 px) preserves full 200 DPI on A4..A1 blueprints while bounding per-page RAM
        max_page_px = 64_000_000
        if ext in ("png", "jpg", "jpeg"):
            for i, page in enumerate(doc, start=1):
                _report_subprogress(i, n, f"Rendering page {i} of {n}")
                dpi = _adaptive_scan_dpi(page, target_dpi=PAGE_RENDER_DPI, max_pixels=max_page_px)
                pix = page.get_pixmap(dpi=dpi, alpha=False)
                out_file = str(out_dir / f"page_{i:0{width}d}.{ext}")
                if ext == "png":
                    pix.save(out_file)
                else:
                    try:
                        pix.save(out_file, jpg_quality=92)
                    except TypeError:
                        pix.save(out_file)
            return n
        if not BACKENDS.pillow:
            raise RuntimeError(f"Pillow is required to write .{ext} pages")
        Image: Any = importlib.import_module("PIL.Image")
        kwargs: dict[str, Any] = {}
        if pil_fmt == "WEBP":
            kwargs = {"quality": 90}
        elif pil_fmt == "TIFF":
            kwargs = {"compression": "tiff_adobe_deflate"}

        def _encode_one(pw: int, ph: int, samples: bytes, target_str: str) -> None:
            im = Image.frombytes("RGB", (pw, ph), samples)
            try:
                if pil_fmt == "WEBP" and (im.width > _WEBP_MAX_SIDE or im.height > _WEBP_MAX_SIDE):
                    scale = _WEBP_MAX_SIDE / float(max(im.width, im.height))
                    im = im.resize(
                        (max(1, int(round(im.width * scale))), max(1, int(round(im.height * scale)))),
                        Image.LANCZOS,
                    )
                elif pil_fmt == "GIF":
                    im = im.convert("P", palette=Image.ADAPTIVE)
                im.save(target_str, format=pil_fmt, **kwargs)
            finally:
                im.close()

        in_worker_pool = threading.current_thread().name.startswith("ThreadPoolExecutor")
        if n == 1 or in_worker_pool:
            for i, page in enumerate(doc, start=1):
                _report_subprogress(i, n, f"Rendering page {i} of {n}")
                dpi = _adaptive_scan_dpi(page, target_dpi=PAGE_RENDER_DPI, max_pixels=max_page_px)
                pix = page.get_pixmap(dpi=dpi, alpha=False)
                _encode_one(pix.width, pix.height, pix.samples, str(out_dir / f"page_{i:0{width}d}.{ext}"))
            return n

        max_workers = max(2, min(4, os.cpu_count() or 2))
        pending: list[Any] = []
        with ThreadPoolExecutor(max_workers=max_workers, thread_name_prefix="clickshift-imgenc") as pool:
            for i, page in enumerate(doc, start=1):
                _report_subprogress(i, n, f"Rendering page {i} of {n}")
                dpi = _adaptive_scan_dpi(page, target_dpi=PAGE_RENDER_DPI, max_pixels=max_page_px)
                pix = page.get_pixmap(dpi=dpi, alpha=False)
                target = str(out_dir / f"page_{i:0{width}d}.{ext}")
                pending.append(pool.submit(_encode_one, pix.width, pix.height, pix.samples, target))
                if len(pending) >= max_workers * 2:
                    pending.pop(0).result()
            for fut in pending:
                fut.result()
        return n
    finally:
        doc.close()


def conv_pages_to_image_folder(
    src: Path,
    out_dir: Path,
    ext: str,
    pdf_routes: Optional[Sequence[Route]] = None,
    on_pdf_attempt: Optional[Callable[[str, float, bool], None]] = None,
) -> None:
    """Convert a multi-page document into a folder (``out_dir``) holding one image per page."""
    s = src.suffix.lstrip(".").lower()
    try:
        if s in ("pdf", "xps", "epub"):
            _render_pdf_pages(src, out_dir, ext)
            return
        with tempfile.TemporaryDirectory(prefix="clickshift_pages_") as td:
            tmp_pdf = Path(td) / f"{src.stem}.pdf"
            last_err = ""
            candidates = list(pdf_routes) if pdf_routes is not None else _routes_for(s, "pdf")
            for r in candidates:
                t_sub = time.perf_counter()
                try:
                    r.fn(src, tmp_pdf)
                    if tmp_pdf.exists() and tmp_pdf.stat().st_size > 0:
                        if on_pdf_attempt is not None:
                            try:
                                on_pdf_attempt(r.name, (time.perf_counter() - t_sub) * 1000.0, True)
                            except Exception:
                                pass
                        break
                    last_err = f"{r.name}: produced empty PDF"
                except Exception as exc:
                    if on_pdf_attempt is not None:
                        try:
                            on_pdf_attempt(r.name, (time.perf_counter() - t_sub) * 1000.0, False)
                        except Exception:
                            pass
                    last_err = f"{r.name}: {type(exc).__name__}: {exc}"
                    tmp_pdf.unlink(missing_ok=True)
            if not tmp_pdf.exists():
                raise RuntimeError(f"Could not render pages ({last_err or 'no PDF route available'})")
            _render_pdf_pages(tmp_pdf, out_dir, ext)
    except Exception:
        shutil.rmtree(out_dir, ignore_errors=True)  # never leave a half-filled folder
        raise


# --------------------------------------------------------------------------- #
#  Routing table
# --------------------------------------------------------------------------- #

@dataclass
class Route:
    name: str
    fn: BackendFn
    weight: int = 0   # static preference: higher = try first


_ROUTES_LOCK = threading.Lock()
_ROUTES_CACHE: dict[
    tuple[str, str],
    tuple[int, bool, tuple[tuple[str, Any], ...], tuple[Route, ...]],
] = {}


def _snapshot_backend_val(val: Any) -> Any:
    return tuple(sorted(val.items())) if isinstance(val, dict) else val


def _routes_for(src_ext: str, dst_ext: str) -> list[Route]:
    s, d = src_ext.lower().lstrip("."), dst_ext.lower().lstrip(".")
    if s == d:
        return []
    b_id = id(BACKENDS)
    cached = _ROUTES_CACHE.get((s, d))
    if cached is not None:
        c_bid, c_win, c_deps, c_routes = cached
        if (
            c_bid == b_id
            and c_win == IS_WINDOWS
            and all(_snapshot_backend_val(getattr(BACKENDS, k)) == v for k, v in c_deps)
        ):
            return list(c_routes)

    accessed: dict[str, Any] = {}

    def _b(attr: str) -> Any:
        if attr not in accessed:
            accessed[attr] = getattr(BACKENDS, attr)
        return accessed[attr]

    def _has_office() -> bool:
        return IS_WINDOWS and bool(_b("office_app"))

    def _has_word() -> bool:
        return IS_WINDOWS and "word" in _b("office_app")

    def _has_excel() -> bool:
        return IS_WINDOWS and "excel" in _b("office_app")

    def _has_ppt() -> bool:
        return IS_WINDOWS and "powerpoint" in _b("office_app")

    routes: list[Route] = []

    def add(name: str, fn: BackendFn, w: int = 0):
        routes.append(Route(name, fn, w))

    # same family shortcuts ---------------------------------------------------
    if s in IMAGE_EXTS and d in IMAGE_EXTS:
        if _b("pillow"):
            add("pillow", conv_pillow, 100)
        add("libreoffice", conv_libreoffice, 20)
    elif s == "pdf" and d == "docx":
        if _b("pdf2docx"):
            add("pdf2docx", conv_pdf2docx, 95)
        if _has_word():
            # Word 2013+ PDF reflow: excellent for text-centric PDFs
            add("office-com", conv_office_com, 85)
        if _b("pymupdf") and _b("python_docx"):
            add("pymupdf-docx", conv_pdf_to_docx_pymupdf, 75)
        add("libreoffice", conv_libreoffice, 65)
        if _b("pypdf") and _b("python_docx"):
            add("pypdf-docx", conv_pdf_to_docx_pypdf, 50)
    elif s == "pdf" and d == "pptx":
        if _b("pymupdf") and _b("python_pptx"):
            add("pymupdf-python-pptx", conv_pdf_to_pptx, 95)
        add("libreoffice", conv_libreoffice, 40)
    elif s == "pdf" and d in ("md", "markdown"):
        if _b("pymupdf"):
            add("pymupdf-md", conv_pdf_to_md_structured, 99)
        else:
            add("pypdf", conv_pdf_to_text, 90)
        add("libreoffice", conv_libreoffice, 40)
    elif s == "pdf" and d in ("txt", "csv", "html", "htm"):
        if d in ("html", "htm") and _b("pymupdf"):
            add("pymupdf-html", conv_pdf_to_html_fidelity, 99)
        else:
            add("pypdf", conv_pdf_to_text, 90 if d not in ("html", "htm") else 45)
        if d in _WORD_ONLY_FMTS and _has_word():
            add("office-com", conv_office_com, 60)
        add("libreoffice", conv_libreoffice, 40)
    elif s == "pdf" and d in ("odt", "rtf"):
        if d == "rtf" and _has_word():
            add("office-com", conv_office_com, 85)
        add("libreoffice", conv_libreoffice, 75)
    elif s in PAGED_IN and d in PAGE_IMAGE_EXTS:
        if _b("pymupdf") and (d == "png" or _b("pillow")):
            _page_img_ext = d
            add("pages-to-images", lambda src_, dst_, _e=_page_img_ext: conv_pages_to_image_folder(src_, dst_, _e), 100)
        if s == "pdf":
            add("libreoffice", conv_libreoffice, 30)
    elif s in IMAGE_EXTS and d == "pdf":
        if _b("pillow"):
            add("pillow-pdf", conv_image_to_pdf, 100)
        add("libreoffice", conv_libreoffice, 30)
    elif s in IMAGE_EXTS and d == "docx":
        if _b("pillow") and _b("python_docx"):
            add("pillow-python-docx", lambda s_, d_: conv_images_to_docx([s_], d_), 100)
    elif s in IMAGE_EXTS and d == "pptx":
        if _b("pillow") and _b("python_pptx"):
            add("pillow-python-pptx", lambda s_, d_: conv_images_to_pptx([s_], d_), 100)
    elif s == "docx" and d == "pptx":
        if _b("python_docx") and _b("python_pptx"):
            add("python-docx-python-pptx", conv_docx_to_pptx, 95)
        add("libreoffice", conv_libreoffice, 30)
    elif s in (OFFICE_DOC_IN | {"md", "markdown", "rst"}) - {"docx"} and d == "pptx":
        if s in TEXT_EXTS and _b("python_docx") and _b("python_pptx"):
            add("text-python-docx-python-pptx", conv_via_docx_to_pptx, 85)
        elif _b("python_docx") and _b("python_pptx") and (_has_word() or _b("libreoffice")):
            add("via-python-docx-python-pptx", conv_via_docx_to_pptx, 85)
        add("libreoffice", conv_libreoffice, 30)
    elif s == "pptx" and d == "docx":
        if _b("python_pptx") and _b("python_docx"):
            add("python-pptx-python-docx", conv_pptx_to_docx, 95)
        add("libreoffice", conv_libreoffice, 30)
    elif s in ("ppt", "odp") and d == "docx":
        if _b("python_pptx") and _b("python_docx") and (_has_ppt() or _b("libreoffice")):
            add("via-python-pptx-python-docx", conv_via_pptx_to_docx, 85)
        add("libreoffice", conv_libreoffice, 30)
    elif s == "pptx" and d in ("txt", "md", "markdown", "html", "htm", "rtf"):
        if d in ("txt", "md", "markdown", "html", "htm") and _b("python_pptx"):
            add("python-pptx-text", conv_pptx_to_text, 90)
        add("libreoffice", conv_libreoffice, 50)
    elif s in ("ppt", "odp") and d in ("txt", "md", "markdown", "html", "htm"):
        if _b("python_pptx") and (_has_ppt() or _b("libreoffice")):
            add("via-python-pptx-text", conv_via_pptx_to_text, 80)
        add("libreoffice", conv_libreoffice, 50)
    elif s in OFFICE_SLIDE_IN and d in ("pptx", "ppt", "odp", "pdf"):
        if _has_ppt():
            add("office-com", conv_office_com, 100)
        add("libreoffice", conv_libreoffice, 70)
        if s == "pptx" and d == "pdf" and _b("python_pptx") and _b("pymupdf"):
            add("python-pptx-pymupdf-pdf", conv_pptx_to_pdf, 50)
        if s == "pptx" and d == "odp" and _b("python_pptx"):
            add("python-pptx-odp", conv_pptx_to_odp, 35)
    elif s in ("docx",) and d in TEXT_EXTS - {"docx"}:
        if s == "docx" and d in ("txt", "md", "log"):
            add("python-docx", conv_docx_to_text, 90)
        if d in _WORD_ONLY_FMTS and _has_word():
            add("office-com", conv_office_com, 45)
        add("libreoffice", conv_libreoffice, 50)
    elif s in (TEXT_EXTS - {"csv", "tsv"}) and d == "pdf":
        if _has_word():
            # Word opens txt/md/html and exports a perfect PDF
            add("office-com", conv_office_com, 85)
        if _b("libreoffice"):
            add("libreoffice", conv_libreoffice, 60)
    elif s in TEXT_EXTS and d == "docx":
        if _b("python_docx"):
            if s in ("html", "htm") and _b("libreoffice"):
                add("libreoffice-html", conv_html_to_docx, 80)
            add("python-docx-md", conv_text_to_docx, 70)
        add("libreoffice", conv_libreoffice, 50)
    elif s == "epub":
        if _b("python_docx") and d == "docx":
            add("epub->docx", conv_epub_extract, 80)
        if d in ("txt", "md", "html", "htm"):
            add("epub-extract", conv_epub_extract, 90)
        add("libreoffice", conv_libreoffice, 30)
    elif s in TEXT_EXTS and d in TEXT_EXTS:
        add("text-passthru", conv_text_generic, 100)
        if s in (OFFICE_DOC_IN - {"txt", "md", "markdown", "csv", "tsv", "log"}) and d in ("html", "txt"):
            if _has_office():
                add("office-com", conv_office_com, 60)
            add("libreoffice", conv_libreoffice, 40)
    elif s in ("doc", "xls", "odt", "ods", "rtf") and d in ("docx", "xlsx", "pptx", "pdf"):
        if _has_office():
            add("office-com", conv_office_com, 100)
        add("libreoffice", conv_libreoffice, 70)
    elif s in (OFFICE_DOC_IN | OFFICE_SHEET_IN | {"tsv"}) and d == "pdf":
        if s in ((OFFICE_SHEET_IN - {"txt"}) | {"tsv"}):
            if _has_excel():
                add("office-com", conv_office_com, 100)
            add("libreoffice", conv_libreoffice, 70)
            if s in ("csv", "tsv") and _has_word() and not _has_excel():
                add("office-com", conv_office_com, 55)
        else:
            if _has_office():
                add("office-com", conv_office_com, 100)
            add("libreoffice", conv_libreoffice, 70)
            if s == "docx" and _b("python_docx") and _b("pymupdf"):
                add("python-docx-pymupdf-pdf", conv_docx_to_pdf, 45)
    elif s in OFFICE_DOC_IN and d in ("docx", "odt", "rtf", "html"):
        if _has_office():
            add("office-com", conv_office_com, 100)
        add("libreoffice", conv_libreoffice, 70)
        if d == "docx" and _b("python_docx"):
            add("python-docx-md", conv_text_to_docx, 65)
        if s in TEXT_EXTS and d in ("html", "htm"):
            add("text-passthru", conv_text_generic, 90)
    elif s in ("docx", "xlsx", "pptx") and d in ("pdf", "odt", "ods", "odp", "rtf", "html", "txt", "csv"):
        if d == "pdf" and _has_office():
            add("office-com", conv_office_com, 100)
        elif s == "docx" and d in _WORD_ONLY_FMTS and _has_word():
            add("office-com", conv_office_com, 45)
        add("libreoffice", conv_libreoffice, 70)
    else:
        known_targets = (
            IMAGE_EXTS | TEXT_EXTS | OFFICE_DOC_IN | OFFICE_SHEET_IN | OFFICE_SLIDE_IN
            | {"pdf", "docx", "xlsx", "pptx", "doc", "xls", "ppt", "odt", "ods", "odp", "rtf", "epub", "xps"}
        )
        if s in (SUPPORTED_INPUT_EXTS | TEXT_EXTS) and d in known_targets:
            if s in TEXT_EXTS and d in TEXT_EXTS:
                add("text-passthru", conv_text_generic, 50)
            add("libreoffice", conv_libreoffice, 10)
            if d in _OFFICE_ALLOWED_DST and _has_office():
                add("office-com", conv_office_com, 5)

    # prune routes whose deps are missing
    live: list[Route] = []
    for r in routes:
        if r.name.startswith("pillow") and not _b("pillow"):
            continue
        if ("python-docx" in r.name) and not _b("python_docx"):
            continue
        if ("python-pptx" in r.name) and not _b("python_pptx"):
            continue
        if ("pymupdf" in r.name or "pages-to-images" in r.name) and not _b("pymupdf"):
            continue
        if r.name == "office-com" and not (IS_WINDOWS and _b("office_app")):
            continue
        if r.name.startswith("libreoffice") and not _b("libreoffice"):
            continue
        if r.name == "pdf2docx" and not _b("pdf2docx"):
            continue
        live.append(r)
    live.sort(key=lambda r: -r.weight)

    deps = tuple((k, _snapshot_backend_val(v)) for k, v in sorted(accessed.items()))
    with _ROUTES_LOCK:
        if len(_ROUTES_CACHE) > 512:
            _ROUTES_CACHE.clear()
        _ROUTES_CACHE[(s, d)] = (b_id, IS_WINDOWS, deps, tuple(live))
    return live


# --------------------------------------------------------------------------- #
#  Engine
# --------------------------------------------------------------------------- #

_MEM_GATE_TLS = threading.local()


class _MemoryBudgetGate:
    """Reentrant weighted memory budget so parallel 150 MB jobs never OOM while small files stay lock-free."""

    def __init__(self, budget_mb: int = 1024) -> None:
        self.budget_mb = max(256, int(budget_mb))
        self._in_use_mb = 0
        self._cond = threading.Condition()

    def _cost_mb(self, size_bytes: int) -> int:
        if size_bytes < 32 * 1024 * 1024:
            return 0
        mb = size_bytes / (1024.0 * 1024.0)
        return min(self.budget_mb, max(256, int(round(mb * 4.5))))

    @contextlib.contextmanager
    def acquire(self, size_bytes: int):
        depth = int(getattr(_MEM_GATE_TLS, "depth", 0) or 0)
        if depth > 0:
            _MEM_GATE_TLS.depth = depth + 1
            try:
                yield
            finally:
                _MEM_GATE_TLS.depth = depth
            return

        cost = self._cost_mb(size_bytes)
        if cost <= 0:
            _MEM_GATE_TLS.depth = 1
            try:
                yield
            finally:
                _MEM_GATE_TLS.depth = 0
            return

        with self._cond:
            while self._in_use_mb > 0 and (self._in_use_mb + cost) > self.budget_mb:
                self._cond.wait()
            self._in_use_mb += cost
        _MEM_GATE_TLS.depth = 1
        try:
            yield
        finally:
            _MEM_GATE_TLS.depth = 0
            with self._cond:
                self._in_use_mb = max(0, self._in_use_mb - cost)
                self._cond.notify_all()


_GLOBAL_MEMORY_GATE = _MemoryBudgetGate(budget_mb=1024)


def _adjust_routes_for_scale(src: Path, src_size: int, dst_ext: str, routes: list[Route]) -> list[Route]:
    """Demote high-memory Python layout reconstructors ONLY on huge-page-count documents (>250 pages)."""
    if len(routes) <= 1:
        return routes
    s = src.suffix.lstrip(".").lower()
    d = dst_ext.lstrip(".").lower()
    if s == "pdf" and d == "docx" and src_size >= 20 * 1024 * 1024 and BACKENDS.pymupdf:
        try:
            fitz: Any = _import_fitz()
            with fitz.open(str(src)) as doc:
                n_pages = len(doc)
        except Exception:
            n_pages = 0
        if n_pages > 250:
            adjusted: list[Route] = []
            for r in routes:
                if r.name == "pdf2docx":
                    adjusted.append(Route(r.name, r.fn, 55))
                else:
                    adjusted.append(r)
            adjusted.sort(key=lambda rt: -rt.weight)
            return adjusted
    return routes


class ConversionEngine:
    """Thread-safe orchestrator with optional ML backend selection."""

    def __init__(self, enable_ml: bool = True, history_file: Optional[Path] = None) -> None:
        self.enable_ml = enable_ml and os.environ.get("CLICKSHIFT_DISABLE_ML") != "1"
        self._selector: Any = None
        self.cloud: Any = None
        if self.enable_ml:
            try:
                from .learning import BanditSelector
                from .monitor import DATA_DIR   # honours CLICKSHIFT_HOME env var
                self._selector = BanditSelector(history_file or (DATA_DIR / "history.jsonl"))
            except Exception:
                self._selector = None
            if self._selector is not None:
                try:
                    from .cloud import CloudSync
                    cloud = CloudSync(self._selector)
                    self._selector.attach_cloud(cloud)
                    self.cloud = cloud
                    cloud.start()          # no-op unless cloud_sync is on
                except Exception:
                    self.cloud = None
        self._pool = ThreadPoolExecutor(max_workers=max(2, (os.cpu_count() or 4)))
        self._lock = threading.Lock()
        self._mem_gate = _GLOBAL_MEMORY_GATE

    # -- single ------------------------------------------------------------- #
    def convert(self, src: str | Path, dst_ext: str, out_dir: Optional[str | Path] = None,
                out_path: Optional[str | Path] = None) -> ConversionResult:
        from . import debuglog
        dbg_mode = debuglog.get_mode()
        sess = debuglog.new_session(src, dst_ext) if dbg_mode != debuglog.MODE_OFF else None
        src = Path(src)
        try:
            src_st = src.stat()
        except OSError:
            res = ConversionResult(str(src), "", "-", 0, False, "source file not found")
            if sess is not None:
                sess.update(ok=False, final_error=res.error, attempts=[],
                            planned_out="", out_path="")
                debuglog.finalize(sess, res)
            return res
        src_size = src_st.st_size
        dst_ext = _norm_ext(dst_ext)
        if not dst_ext:
            res = ConversionResult(str(src), "", "-", 0, False, "missing target extension")
            if sess is not None:
                sess.update(ok=False, final_error=res.error, attempts=[],
                            planned_out="", out_path="")
                debuglog.finalize(sess, res)
            return res
        base = Path(out_path) if out_path else (Path(out_dir) if out_dir else src.parent) / (src.stem + dst_ext)
        pages_mode = is_pages_to_images(src, dst_ext)
        if pages_mode:
            # every page -> one image, collected in a folder named after the document
            folder = Path(out_path) if out_path else (Path(out_dir) if out_dir else src.parent) / src.stem
            base = _unique_dir(folder)
        else:
            base = _unique(Path(base))
        if sess is not None:
            sess["planned_out"] = str(base)
            sess["dst_ext"] = dst_ext
            sess["bytes_in"] = src_size
        routes = _adjust_routes_for_scale(src, src_size, dst_ext, _routes_for(src.suffix, dst_ext))
        if sess is not None:
            sess["routes_static"] = [r.name for r in routes]
        sel = self._selector
        ml_vec: Any = None
        sel_feat = bool(sel is not None and hasattr(sel, "extract_features"))
        if sel is not None:
            if sel_feat:
                ml_vec = sel.extract_features(src, dst_ext, src_size=src_size)
            if hasattr(sel, "rank_debug"):
                routes, ml_info = (
                    sel.rank_debug(src, dst_ext, routes, features=ml_vec, src_size=src_size)
                    if sel_feat else sel.rank_debug(src, dst_ext, routes)
                )
                if sess is not None:
                    sess["ml"].update(ml_info)
            else:
                routes = (
                    sel.rank(src, dst_ext, routes, features=ml_vec, src_size=src_size)
                    if sel_feat else sel.rank(src, dst_ext, routes)
                )
        if sess is not None:
            sess["routes"] = [{"name": r.name, "weight": r.weight} for r in routes]
        if not routes:
            res = ConversionResult(str(src), dst_ext, "-", 0, False,
                                   f"No conversion path known for {src.suffix} -> {dst_ext}")
            if sess is not None:
                sess.update(ok=False, final_error=res.error, attempts=[])
                debuglog.finalize(sess, res)
            return res
        from . import quality_gate
        use_review = quality_gate.review_enabled()
        t0 = time.perf_counter()
        err = ""
        attempts: Optional[list[dict]] = [] if sess is not None else None
        heal_events: list[str] = []
        mkdir_done = False
        remaining_routes = list(routes)
        # (score, stage_path, backend_name, review_report, att_ms)
        best_cand: Optional[tuple[float, Path, str, Any, float]] = None
        last_review: Any = None
        src_ext_norm = src.suffix.lstrip(".").lower()
        dst_ext_norm = dst_ext.lstrip(".").lower()

        def _publish_stage(stage_p: Optional[Path]) -> None:
            if stage_p is not None and stage_p.exists():
                try:
                    os.replace(str(stage_p), str(base))
                except OSError:
                    shutil.move(str(stage_p), str(base))

        def _record_sel(
            bname: str,
            a_ms: float,
            ok_flag: bool,
            quality_score: Optional[float] = None,
            defects: Optional[Sequence[str]] = None,
        ) -> None:
            if sel is None:
                return
            if getattr(sel, "supports_quality_feedback", False):
                sel.record(
                    src, dst_ext, bname, a_ms, ok_flag,
                    features=ml_vec, src_size=src_size,
                    quality_score=quality_score, defects=defects,
                )
            elif sel_feat:
                sel.record(src, dst_ext, bname, a_ms, ok_flag, features=ml_vec, src_size=src_size)
            else:
                sel.record(src, dst_ext, bname, a_ms, ok_flag)

        with self._mem_gate.acquire(src_size):
            try:
                while remaining_routes:
                    r = remaining_routes.pop(0)
                    ta = time.perf_counter()
                    stage_file: Optional[Path] = None
                    try:
                        if not mkdir_done:
                            base.parent.mkdir(parents=True, exist_ok=True)
                            mkdir_done = True
                        if (
                            pages_mode
                            and r.name == "pages-to-images"
                            and sel is not None
                            and src_ext_norm not in ("pdf", "xps", "epub")
                        ):
                            pdf_candidates = _routes_for(src.suffix, "pdf")
                            pdf_ml_vec = sel.extract_features(src, ".pdf", src_size=src_size) if sel_feat else None
                            ranked_pdf = (
                                sel.rank(src, ".pdf", pdf_candidates, features=pdf_ml_vec, src_size=src_size)
                                if sel_feat else sel.rank(src, ".pdf", pdf_candidates)
                            )
                            def _record_pdf_sub(bname: str, sub_ms: float, sub_ok: bool) -> None:
                                if sel_feat:
                                    sel.record(src, ".pdf", bname, sub_ms, sub_ok,
                                               features=pdf_ml_vec, src_size=src_size)
                                else:
                                    sel.record(src, ".pdf", bname, sub_ms, sub_ok)
                            conv_pages_to_image_folder(
                                src,
                                base,
                                dst_ext_norm,
                                pdf_routes=ranked_pdf,
                                on_pdf_attempt=_record_pdf_sub,
                            )
                        elif pages_mode:
                            r.fn(src, base)
                        else:
                            stage_cand = base.parent / f".~clickshift-{uuid.uuid4().hex[:10]}{base.suffix}"
                            stage_file = stage_cand
                            r.fn(src, stage_cand)

                        review_obj: Any = None
                        if use_review:
                            target_check = base if pages_mode else (stage_file if stage_file is not None else base)
                            review_obj = quality_gate.review_conversion(
                                src, target_check, src_ext_norm, dst_ext_norm,
                                backend=r.name, pages_mode=pages_mode,
                            )
                            last_review = review_obj
                            if not review_obj.approved:
                                heal_events.append(f"Attempt [{r.name}] rejected: {review_obj.summary()}")
                                # Self-healing Pass A: targeted in-place / parameter repair before switching backend
                                healed_ok = False
                                if not pages_mode and stage_file is not None and stage_file.exists():
                                    if dst_ext_norm in ("md", "markdown") and quality_gate.heal_markdown_file(stage_file, review_obj.defects):
                                        rev_after = quality_gate.review_conversion(
                                            src, stage_file, src_ext_norm, dst_ext_norm, backend=r.name, pages_mode=False
                                        )
                                        heal_events.append(f"Self-heal [markdown-repair]: {rev_after.summary()}")
                                        review_obj = rev_after
                                        last_review = rev_after
                                        healed_ok = rev_after.approved
                                    elif src_ext_norm in IMAGE_EXTS and dst_ext_norm in IMAGE_EXTS:
                                        rep_stage = base.parent / f".~clickshift-heal-{uuid.uuid4().hex[:8]}{base.suffix}"
                                        try:
                                            if quality_gate.heal_image_conversion(src, rep_stage, dst_ext_norm, review_obj.defects):
                                                rev_after = quality_gate.review_conversion(
                                                    src, rep_stage, src_ext_norm, dst_ext_norm, backend=f"{r.name}+heal", pages_mode=False
                                                )
                                                heal_events.append(f"Self-heal [image-repair]: {rev_after.summary()}")
                                                if rev_after.approved or rev_after.score > review_obj.score:
                                                    with contextlib.suppress(OSError):
                                                        stage_file.unlink(missing_ok=True)
                                                    stage_file = rep_stage
                                                    rep_stage = None  # type: ignore[assignment]
                                                    review_obj = rev_after
                                                    last_review = rev_after
                                                    healed_ok = rev_after.approved
                                        finally:
                                            if rep_stage is not None:
                                                with contextlib.suppress(OSError):
                                                    rep_stage.unlink(missing_ok=True)
                                    elif r.name == "pymupdf-md" and (set(review_obj.defect_codes) & {"EMPTY_TEXT", "OCR_GARBAGE"}):
                                        rep_stage = base.parent / f".~clickshift-ocr-{uuid.uuid4().hex[:8]}{base.suffix}"
                                        try:
                                            conv_pdf_to_md_structured(src, rep_stage, force_ocr=True, ocr_dpi=240)
                                            rev_after = quality_gate.review_conversion(
                                                src, rep_stage, src_ext_norm, dst_ext_norm, backend="pymupdf-md+ocr240", pages_mode=False
                                            )
                                            heal_events.append(f"Self-heal [force-ocr-240dpi]: {rev_after.summary()}")
                                            if rev_after.approved or rev_after.score > review_obj.score:
                                                with contextlib.suppress(OSError):
                                                    stage_file.unlink(missing_ok=True)
                                                stage_file = rep_stage
                                                rep_stage = None  # type: ignore[assignment]
                                                review_obj = rev_after
                                                last_review = rev_after
                                                healed_ok = rev_after.approved
                                        except Exception as heal_exc:
                                            heal_events.append(f"Self-heal [force-ocr-240dpi] failed: {heal_exc}")
                                        finally:
                                            if rep_stage is not None:
                                                with contextlib.suppress(OSError):
                                                    rep_stage.unlink(missing_ok=True)

                                if not healed_ok:
                                    att_ms = (time.perf_counter() - ta) * 1000
                                    err = f"Quality review rejected [{r.name}]: {review_obj.summary()}"
                                    if attempts is not None:
                                        attempts.append({
                                            "backend": r.name, "ok": False, "ms": att_ms,
                                            "error": err, "traceback": "",
                                        })
                                    _record_sel(
                                        r.name, att_ms, False,
                                        quality_score=review_obj.score,
                                        defects=review_obj.defect_codes,
                                    )
                                    if (
                                        not pages_mode
                                        and not review_obj.has_fatal_defect
                                        and stage_file is not None
                                        and stage_file.exists()
                                        and (best_cand is None or review_obj.score > best_cand[0])
                                    ):
                                        if best_cand is not None:
                                            with contextlib.suppress(OSError):
                                                best_cand[1].unlink(missing_ok=True)
                                        best_cand = (review_obj.score, stage_file, r.name, review_obj, att_ms)
                                        stage_file = None
                                    else:
                                        if stage_file is not None:
                                            with contextlib.suppress(OSError):
                                                stage_file.unlink(missing_ok=True)
                                            stage_file = None
                                        if pages_mode:
                                            shutil.rmtree(base, ignore_errors=True)
                                    # Self-healing Pass B: re-prioritize remaining routes using captured defects
                                    remaining_routes = quality_gate.rank_remaining_routes_for_defects(
                                        remaining_routes, review_obj.defects
                                    )
                                    continue

                        # Approved (or review disabled) -> atomically publish stage to destination
                        if not pages_mode and stage_file is not None:
                            _publish_stage(stage_file)
                            stage_file = None
                        now = time.perf_counter()
                        ms = (now - t0) * 1000
                        att_ms = (now - ta) * 1000
                        if attempts is not None:
                            attempts.append({"backend": r.name, "ok": True, "ms": att_ms,
                                             "error": "", "traceback": ""})
                        _record_sel(
                            r.name, att_ms, True,
                            quality_score=(review_obj.score if review_obj is not None else 1.0),
                            defects=(review_obj.defect_codes if review_obj is not None else ()),
                        )
                        if pages_mode:
                            out_bytes = _dir_size(base) if base.is_dir() else 0
                        else:
                            try:
                                out_bytes = base.stat().st_size
                            except OSError:
                                out_bytes = 0
                        rev_dict = review_obj.as_dict() if review_obj is not None else None
                        res = ConversionResult(str(src), str(base), r.name, ms, True,
                                               bytes_in=src_size, bytes_out=out_bytes, review=rev_dict)
                        if sess is not None:
                            sess.update(ok=True, winning_backend=r.name, total_ms=ms,
                                        attempts=attempts, out_path=str(base),
                                        bytes_out=out_bytes, review=rev_dict,
                                        heal_events=heal_events)
                            debuglog.finalize(sess, res)
                        return res
                    except Exception as exc:  # try next backend
                        att_ms = (time.perf_counter() - ta) * 1000
                        if stage_file is not None:
                            with contextlib.suppress(OSError):
                                stage_file.unlink(missing_ok=True)
                        if pages_mode:
                            shutil.rmtree(base, ignore_errors=True)
                        else:
                            with contextlib.suppress(OSError):
                                base.unlink(missing_ok=True)
                        _record_sel(r.name, att_ms, False, quality_score=0.0, defects=("EXCEPTION",))
                        err = f"{type(exc).__name__}: {exc}"
                        if attempts is not None:
                            tb_str = debuglog._fmt_exc(exc)
                            attempts.append({"backend": r.name, "ok": False, "ms": att_ms,
                                             "error": err, "traceback": tb_str})
                        if dbg_mode != debuglog.MODE_OFF:
                            traceback.print_exc()
                        if src_size >= 20 * 1024 * 1024:
                            gc.collect()

                # No attempt reached full strict approval: deliver best valid non-fatal candidate if one exists
                if best_cand is not None and best_cand[1].exists():
                    _b_score, b_stage, b_name, b_rev, _b_ms = best_cand
                    best_cand = None
                    _publish_stage(b_stage)
                    ms = (time.perf_counter() - t0) * 1000
                    try:
                        out_bytes = base.stat().st_size
                    except OSError:
                        out_bytes = 0
                    rev_dict = b_rev.as_dict()
                    heal_events.append(f"Delivered best valid fallback [{b_name}]: {b_rev.summary()}")
                    res = ConversionResult(str(src), str(base), b_name, ms, True,
                                           bytes_in=src_size, bytes_out=out_bytes, review=rev_dict)
                    if sess is not None:
                        sess.update(ok=True, winning_backend=b_name, total_ms=ms,
                                    attempts=attempts, out_path=str(base),
                                    bytes_out=out_bytes, review=rev_dict,
                                    heal_events=heal_events)
                        debuglog.finalize(sess, res)
                    return res
            finally:
                if best_cand is not None:
                    with contextlib.suppress(OSError):
                        best_cand[1].unlink(missing_ok=True)

        ms = (time.perf_counter() - t0) * 1000
        rev_dict = last_review.as_dict() if last_review is not None else None
        res = ConversionResult(str(src), str(base), routes[0].name, ms, False, err, review=rev_dict)
        if sess is not None:
            sess.update(ok=False, final_error=err, attempts=attempts,
                        total_ms=ms, out_path=str(base), review=rev_dict,
                        heal_events=heal_events)
            debuglog.finalize(sess, res)
        return res

    # -- combine multiple images -> single pdf/docx/pptx -------------------- #
    def combine_images(self, srcs: Sequence[str | Path], dst_ext: str,
                       out_dir: Optional[str | Path] = None,
                       out_path: Optional[str | Path] = None,
                       step_progress: Optional[Callable[[dict[str, Any]], None]] = None) -> ConversionResult:
        from . import debuglog
        paths = [Path(s) for s in srcs if Path(s).exists()]
        ext = _norm_ext(dst_ext)
        if not paths:
            return ConversionResult("", "", "-", 0, False, "no source images found")
        if ext not in (".pdf", ".docx", ".pptx"):
            return ConversionResult(str(paths[0]), "", "-", 0, False,
                                    f"unsupported combine target: {dst_ext}")
        base = Path(out_path) if out_path else (Path(out_dir) if out_dir else paths[0].parent) / (paths[0].stem + ext)
        base = _unique(Path(base))
        dbg_mode = debuglog.get_mode()
        sess = debuglog.new_session(paths[0], ext) if dbg_mode != debuglog.MODE_OFF else None
        bytes_in = sum((p.stat().st_size for p in paths), 0)
        if sess is not None:
            sess["planned_out"] = str(base)
            sess["dst_ext"] = ext
            sess["bytes_in"] = bytes_in
        backend_name = {".pdf": "pillow-pdf", ".docx": "pillow-python-docx", ".pptx": "pillow-python-pptx"}[ext]
        fn = {".pdf": conv_images_to_pdf, ".docx": conv_images_to_docx, ".pptx": conv_images_to_pptx}[ext]
        t0 = time.perf_counter()

        def _sub_cb(done_u: int, tot_u: int, det: str) -> None:
            if step_progress is not None and tot_u > 0:
                try:
                    step_progress({
                        "file": paths[min(max(0, done_u - 1), len(paths) - 1)].name,
                        "dst_ext": ext.lstrip("."),
                        "file_idx": min(max(0, done_u - 1), len(paths) - 1),
                        "total_files": len(paths),
                        "sub_frac": done_u / float(tot_u),
                        "detail": det,
                    })
                except Exception:
                    pass

        from . import quality_gate
        use_review = quality_gate.review_enabled()
        stage_comb: Optional[Path] = None
        try:
            base.parent.mkdir(parents=True, exist_ok=True)
            stage_comb = base.parent / f".~clickshift-comb-{uuid.uuid4().hex[:10]}{base.suffix}"
            with subprogress_scope(_sub_cb if step_progress is not None else None):
                fn(paths, stage_comb)
            rev_dict: Optional[dict[str, Any]] = None
            if use_review:
                rev_c = quality_gate.review_conversion(
                    paths[0], stage_comb, paths[0].suffix, ext, backend=backend_name, pages_mode=False
                )
                # Ensure combined document has all len(paths) pages/slides
                dst_p = int(rev_c.metrics.get("dst_pages") or 0)
                if ext in (".pdf", ".pptx") and dst_p > 0 and dst_p != len(paths):
                    rev_c.defects.append(quality_gate.Defect(
                        "MISSING_PAGES", "critical",
                        f"Combined {len(paths)} images into {dst_p} page(s)/slide(s)",
                        repair_hint="switch_backend",
                        metrics={"expected_pages": len(paths), "dst_pages": dst_p},
                    ))
                    rev_c.approved = False
                    rev_c.score = quality_gate._compute_score(rev_c.score, rev_c.defects)
                rev_dict = rev_c.as_dict()
                if not rev_c.approved and rev_c.has_fatal_defect:
                    raise RuntimeError(f"Quality review rejected combined output: {rev_c.summary()}")
            try:
                os.replace(str(stage_comb), str(base))
            except OSError:
                shutil.move(str(stage_comb), str(base))
            stage_comb = None
            ms = (time.perf_counter() - t0) * 1000
            try:
                bytes_out = base.stat().st_size
            except OSError:
                bytes_out = 0
            res = ConversionResult(str(paths[0]), str(base), backend_name, ms, True,
                                   bytes_in=bytes_in, bytes_out=bytes_out, review=rev_dict)
            if sess is not None:
                sess.update(ok=True, winning_backend=backend_name, total_ms=ms,
                            out_path=str(base), bytes_out=bytes_out, review=rev_dict)
                debuglog.finalize(sess, res)
            return res
        except Exception as exc:
            if stage_comb is not None:
                with contextlib.suppress(OSError):
                    stage_comb.unlink(missing_ok=True)
            ms = (time.perf_counter() - t0) * 1000
            err = f"{type(exc).__name__}: {exc}"
            res = ConversionResult(str(paths[0]), str(base), backend_name, ms, False, err,
                                   bytes_in=bytes_in)
            if sess is not None:
                sess.update(ok=False, final_error=err, total_ms=ms, out_path=str(base),
                            attempts=[{"backend": backend_name, "ok": False, "ms": ms,
                                       "error": err, "traceback": debuglog._fmt_exc(exc)}])
                debuglog.finalize(sess, res)
            return res

    # -- batch -------------------------------------------------------------- #
    def convert_many(self, jobs: list[tuple[str, str]],
                     progress: Optional[Callable[[ConversionResult], None]] = None,
                     step_progress: Optional[Callable[[dict[str, Any]], None]] = None) -> list[ConversionResult]:
        if not jobs:
            return []
        n_jobs = len(jobs)

        def _convert_with_steps(idx: int, src_s: str, dst_e: str) -> ConversionResult:
            if step_progress is None:
                return self.convert(src_s, dst_e)
            src_name = Path(src_s).name
            clean_dst = str(dst_e).lstrip(".")
            last_emit = [0.0]
            try:
                step_progress({
                    "file": src_name,
                    "dst_ext": clean_dst,
                    "file_idx": idx,
                    "total_files": n_jobs,
                    "sub_frac": 0.0,
                    "detail": "",
                })
            except Exception:
                pass

            def _sub_cb(done_u: int, tot_u: int, det: str) -> None:
                if tot_u <= 0:
                    return
                now_t = time.perf_counter()
                if done_u < tot_u and (now_t - last_emit[0]) < 0.06:
                    return
                last_emit[0] = now_t
                try:
                    step_progress({
                        "file": src_name,
                        "dst_ext": clean_dst,
                        "file_idx": idx,
                        "total_files": n_jobs,
                        "sub_frac": done_u / float(tot_u),
                        "detail": det,
                    })
                except Exception:
                    pass

            with subprogress_scope(_sub_cb):
                return self.convert(src_s, dst_e)

        if len(jobs) == 1:
            res = _convert_with_steps(0, jobs[0][0], jobs[0][1])
            if progress:
                try:
                    progress(res)
                except Exception:
                    pass
            return [res]

        def _emit(res: ConversionResult) -> None:
            if progress:
                try:
                    progress(res)
                except Exception:
                    pass

        n_jobs = len(jobs)
        results: list[Optional[ConversionResult]] = [None] * n_jobs
        sel = self._selector
        batch_ctx = (
            sel.batch_persistence()
            if sel is not None and hasattr(sel, "batch_persistence")
            else contextlib.nullcontext()
        )
        with batch_ctx:
            remaining: list[tuple[int, str, str]] = []
            lo_groups: dict[tuple[str, Optional[str]], list[tuple[int, str, str, Path, Path, str, int, Any]]] = {}
            reserved_outs: set[str] = set()
            sel_feat = bool(sel is not None and hasattr(sel, "extract_features"))
            has_bandit_data = (
                bool(sel is not None and (not hasattr(sel, "bandit") or sel.bandit.total_samples() > 0))
            )

            for idx, (s, e) in enumerate(jobs):
                dst_ext = _norm_ext(e)
                src_p = Path(s)
                if not dst_ext or is_pages_to_images(src_p, dst_ext):
                    remaining.append((idx, s, e))
                    continue
                routes = _routes_for(src_p.suffix, dst_ext)
                if not routes or not any(r.name == "libreoffice" and r.fn is conv_libreoffice for r in routes):
                    remaining.append((idx, s, e))
                    continue
                if not has_bandit_data and (routes[0].name != "libreoffice" or routes[0].fn is not conv_libreoffice):
                    remaining.append((idx, s, e))
                    continue
                try:
                    src_st = src_p.stat()
                except OSError:
                    remaining.append((idx, s, e))
                    continue
                src_size = src_st.st_size
                if src_size > 32 * 1024 * 1024:
                    # Large files run individually so they get same-volume staging and dedicated timeouts
                    remaining.append((idx, s, e))
                    continue
                ml_vec = None
                if sel is not None:
                    if sel_feat:
                        ml_vec = sel.extract_features(src_p, dst_ext, src_size=src_size)
                        routes = sel.rank(src_p, dst_ext, routes, features=ml_vec, src_size=src_size)
                    else:
                        routes = sel.rank(src_p, dst_ext, routes)
                if routes and routes[0].name == "libreoffice" and routes[0].fn is conv_libreoffice:
                    infilter = _lo_infilter_for(src_p.suffix.lstrip(".").lower(), dst_ext.lstrip("."))
                    base = _unique(src_p.parent / (src_p.stem + dst_ext))
                    norm_out = os.path.normcase(os.path.abspath(str(base)))
                    if norm_out in reserved_outs:
                        remaining.append((idx, s, e))
                        continue
                    reserved_outs.add(norm_out)
                    lo_groups.setdefault((dst_ext, infilter), []).append(
                        (idx, s, e, src_p, base, dst_ext, src_size, ml_vec)
                    )
                else:
                    remaining.append((idx, s, e))

            if lo_groups:
                from . import debuglog
                dbg_mode = debuglog.get_mode()
                for (dst_ext, infilter), items in lo_groups.items():
                    if len(items) < 2:
                        for item in items:
                            remaining.append((item[0], item[1], item[2]))
                        continue
                    # Split into sub-batches with distinct file stems so LibreOffice
                    # --outdir filenames never collide inside the staging directory.
                    sub_batches: list[list[tuple[int, str, str, Path, Path, str, int, Any]]] = []
                    MAX_BATCH_BYTES = 96 * 1024 * 1024
                    for item in items:
                        stem_key = item[3].stem.lower()
                        item_sz = item[6]
                        placed = False
                        for sb in sub_batches:
                            sb_bytes = sum(it[6] for it in sb)
                            if (
                                stem_key not in {it[3].stem.lower() for it in sb}
                                and (sb_bytes + item_sz) <= MAX_BATCH_BYTES
                            ):
                                sb.append(item)
                                placed = True
                                break
                        if not placed:
                            sub_batches.append([item])
                    for sb in sub_batches:
                        if len(sb) < 2:
                            remaining.append((sb[0][0], sb[0][1], sb[0][2]))
                            continue
                        pairs = [(it[3], it[4]) for it in sb]
                        t0 = time.perf_counter()
                        ok_map, _ = _lo_convert_batch(pairs, dst_ext.lstrip("."), infilter)
                        per_ms = ((time.perf_counter() - t0) * 1000) / len(sb)
                        for idx, s, e, src_p, base, de, bytes_in, ml_vec in sb:
                            if ok_map.get(src_p) and base.exists():
                                from . import quality_gate
                                batch_rev: Optional[dict[str, Any]] = None
                                if quality_gate.review_enabled():
                                    b_rev_obj = quality_gate.review_conversion(
                                        src_p, base, src_p.suffix, de, backend="libreoffice", pages_mode=False
                                    )
                                    if not b_rev_obj.approved:
                                        with contextlib.suppress(OSError):
                                            base.unlink(missing_ok=True)
                                        if sel is not None:
                                            if sel_feat:
                                                sel.record(src_p, de, "libreoffice", per_ms, False,
                                                           features=ml_vec, src_size=bytes_in)
                                            else:
                                                sel.record(src_p, de, "libreoffice", per_ms, False)
                                        remaining.append((idx, s, e))
                                        continue
                                    batch_rev = b_rev_obj.as_dict()
                                if sel is not None:
                                    if sel_feat:
                                        sel.record(src_p, de, "libreoffice", per_ms, True,
                                                   features=ml_vec, src_size=bytes_in)
                                    else:
                                        sel.record(src_p, de, "libreoffice", per_ms, True)
                                try:
                                    out_bytes = base.stat().st_size
                                except OSError:
                                    out_bytes = 0
                                res = ConversionResult(
                                    str(src_p), str(base), "libreoffice", per_ms, True,
                                    bytes_in=bytes_in, bytes_out=out_bytes, review=batch_rev,
                                )
                                if dbg_mode == debuglog.MODE_ALWAYS:
                                    sess = debuglog.new_session(src_p, de)
                                    sess.update(
                                        ok=True, winning_backend="libreoffice", total_ms=per_ms,
                                        planned_out=str(base), out_path=str(base),
                                        dst_ext=de, bytes_in=bytes_in, bytes_out=out_bytes,
                                        routes_static=["libreoffice"],
                                        routes=[{"name": "libreoffice", "weight": 0}],
                                        attempts=[{"backend": "libreoffice", "ok": True,
                                                   "ms": per_ms, "error": "", "traceback": ""}],
                                    )
                                    debuglog.finalize(sess, res)
                                results[idx] = res
                                _emit(res)
                            else:
                                remaining.append((idx, s, e))

            if len(remaining) == 1:
                idx, s, e = remaining[0]
                res = _convert_with_steps(idx, s, e)
                results[idx] = res
                _emit(res)
            elif remaining:
                fut_map = {self._pool.submit(_convert_with_steps, idx, s, e): idx for idx, s, e in remaining}
                for fut in as_completed(fut_map):
                    idx = fut_map[fut]
                    res = fut.result()
                    results[idx] = res
                    _emit(res)
        return [r for r in results if r is not None]

    def shutdown(self) -> None:
        self._pool.shutdown(wait=False)
        _OFFICE_POOL.shutdown()
        if self.cloud is not None:
            try:
                self.cloud.stop()
            except Exception:
                pass


ENGINE_SINGLETON: Optional[ConversionEngine] = None
_ENGINE_LOCK = threading.Lock()


def get_engine(**kw) -> ConversionEngine:
    global ENGINE_SINGLETON
    with _ENGINE_LOCK:
        if ENGINE_SINGLETON is None:
            ENGINE_SINGLETON = ConversionEngine(**kw)
    return ENGINE_SINGLETON
