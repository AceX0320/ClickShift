"""Adversarial verification of ClickShift's strict built-in OutputQualityGate
and self-healing reconversion loop across both images and documents.
"""
from __future__ import annotations

import io
import sys
import threading
import time
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))

import pytest

from clickshift import debuglog, engine, quality_gate


# --------------------------------------------------------------------------- #
#  1. Adversarial Image Review & Self-Healing Tests
# --------------------------------------------------------------------------- #

def _make_detailed_rgba_png(path: Path, size: tuple[int, int] = (120, 80)) -> None:
    from PIL import Image, ImageDraw

    im = Image.new("RGBA", size, (0, 0, 0, 0))  # transparent background (>50% transparent)
    draw = ImageDraw.Draw(im)
    draw.rectangle([20, 15, 100, 65], fill=(30, 110, 210, 255))
    draw.ellipse([45, 25, 80, 55], fill=(230, 180, 40, 255))
    im.save(path, format="PNG")


def test_image_review_catches_all_adversarial_image_mistakes_and_heals(tmp_path):
    from PIL import Image, ImageDraw, ImageFilter

    src_rgba = tmp_path / "logo_rgba.png"
    _make_detailed_rgba_png(src_rgba)

    # A) Corrupt / non-image bytes masquerading as .jpg -> CORRUPT_IMAGE
    bad_jpg = tmp_path / "bad.jpg"
    bad_jpg.write_bytes(b"not a jpeg at all")
    rep = quality_gate.review_conversion(src_rgba, bad_jpg, "png", "jpg", backend="pillow")
    assert not rep.approved
    assert "CORRUPT_IMAGE" in rep.defect_codes

    # B) Wrong format (PNG saved with .jpg extension) -> WRONG_OUTPUT_FORMAT
    wrong_fmt = tmp_path / "wrong_fmt.jpg"
    with Image.open(src_rgba) as im:
        im.convert("RGB").save(wrong_fmt, format="PNG")
    rep = quality_gate.review_conversion(src_rgba, wrong_fmt, "png", "jpg", backend="pillow")
    assert not rep.approved
    assert "WRONG_OUTPUT_FORMAT" in rep.defect_codes

    # C) Transparent PNG flattened onto BLACK background -> BLACK_ALPHA_BG -> auto-healed!
    black_bg_jpg = tmp_path / "black_bg.jpg"
    with Image.open(src_rgba) as im:
        im.convert("RGB").save(black_bg_jpg, format="JPEG", quality=95)  # naive convert drops alpha -> black!
    rep = quality_gate.review_conversion(src_rgba, black_bg_jpg, "png", "jpg", backend="pillow")
    assert not rep.approved
    assert "BLACK_ALPHA_BG" in rep.defect_codes

    healed_jpg = tmp_path / "healed_white.jpg"
    assert quality_gate.heal_image_conversion(src_rgba, healed_jpg, "jpg", rep.defects)
    rep_healed = quality_gate.review_conversion(src_rgba, healed_jpg, "png", "jpg", backend="pillow+heal")
    assert rep_healed.approved, rep_healed.summary()

    # D) Orientation mismatch (90-deg rotated portrait vs landscape) -> ORIENTATION_MISMATCH
    rot_png = tmp_path / "rotated.png"
    with Image.open(src_rgba) as im:
        im.rotate(90, expand=True).save(rot_png, format="PNG")
    rep = quality_gate.review_conversion(src_rgba, rot_png, "png", "png", backend="pillow")
    assert not rep.approved
    assert "ORIENTATION_MISMATCH" in rep.defect_codes

    # E) Aspect distortion (stretched) -> ASPECT_DISTORTION
    stretched = tmp_path / "stretched.png"
    with Image.open(src_rgba) as im:
        im.resize((240, 80)).save(stretched, format="PNG")
    rep = quality_gate.review_conversion(src_rgba, stretched, "png", "png", backend="pillow")
    assert not rep.approved
    assert "ASPECT_DISTORTION" in rep.defect_codes

    # F) Solid black washout -> ALL_BLACK_IMAGE
    src_photo = tmp_path / "photo.png"
    ph = Image.new("RGB", (120, 80), (240, 240, 240))
    d = ImageDraw.Draw(ph)
    d.rectangle([10, 10, 110, 70], fill=(20, 90, 200))
    d.line([10, 10, 110, 70], fill=(240, 60, 40), width=5)
    ph.save(src_photo, format="PNG")

    all_black = tmp_path / "all_black.jpg"
    Image.new("RGB", (120, 80), (0, 0, 0)).save(all_black, format="JPEG", quality=95)
    rep = quality_gate.review_conversion(src_photo, all_black, "png", "jpg", backend="pillow")
    assert not rep.approved
    assert "ALL_BLACK_IMAGE" in rep.defect_codes

    # G) Color channel corruption (RGB -> BGR channel swap) -> COLOR_CHANNEL_CORRUPT
    swapped = tmp_path / "bgr_swap.jpg"
    r, g, b = ph.split()
    Image.merge("RGB", (b, g, r)).save(swapped, format="JPEG", quality=95)
    rep = quality_gate.review_conversion(src_photo, swapped, "png", "jpg", backend="pillow")
    assert not rep.approved
    assert "COLOR_CHANNEL_CORRUPT" in rep.defect_codes

    # H) Severe blur / low fidelity -> LOW_IMAGE_FIDELITY
    blurry = tmp_path / "blurry.jpg"
    ph.filter(ImageFilter.GaussianBlur(radius=9)).save(blurry, format="JPEG", quality=10)
    rep = quality_gate.review_conversion(src_photo, blurry, "png", "jpg", backend="pillow")
    assert not rep.approved
    assert "LOW_IMAGE_FIDELITY" in rep.defect_codes

    # I) Alpha-capable target (.webp) dropping transparency -> LOST_ALPHA_CHANNEL
    flat_webp = tmp_path / "flat.webp"
    with Image.open(src_rgba) as im:
        white = Image.new("RGBA", im.size, (255, 255, 255, 255))
        Image.alpha_composite(white, im).convert("RGB").save(flat_webp, format="WEBP", quality=95)
    rep = quality_gate.review_conversion(src_rgba, flat_webp, "png", "webp", backend="pillow")
    assert "LOST_ALPHA_CHANNEL" in rep.defect_codes


# --------------------------------------------------------------------------- #
#  2. Adversarial Document Review & Self-Healing Tests
# --------------------------------------------------------------------------- #

def test_document_review_catches_container_rId_pages_text_arabic_md_and_visual_mistakes(tmp_path):
    import pymupdf as fitz
    import docx
    import pptx

    # Build a clean 3-page PDF source with text + Arabic + years
    src_pdf = tmp_path / "source.pdf"
    pdoc = fitz.open()
    for i in range(3):
        pg = pdoc.new_page(width=595, height=842)
        pg.insert_text(
            (60, 80),
            f"Page {i + 1}: ClickShift Quality Assurance Report 2024 and 2025.\n"
            "Detailed architectural evaluation covering documents, tables, and visual integrity.\n"
            "Every paragraph must be preserved accurately without silent text truncation.",
            fontsize=12,
        )
    pdoc.save(str(src_pdf))
    pdoc.close()

    # A) Corrupt PDF container -> CORRUPT_CONTAINER
    bad_pdf = tmp_path / "corrupt.pdf"
    bad_pdf.write_bytes(b"NOT A PDF HEADER")
    rep = quality_gate.review_conversion(src_pdf, bad_pdf, "docx", "pdf", backend="office-com")
    assert not rep.approved
    assert "CORRUPT_CONTAINER" in rep.defect_codes

    # B) Blank output PDF pages -> BLANK_PAGE
    blank_pdf = tmp_path / "blank_out.pdf"
    bdoc = fitz.open()
    for _ in range(3):
        bdoc.new_page(width=595, height=842)
    bdoc.save(str(blank_pdf))
    bdoc.close()
    rep = quality_gate.review_conversion(src_pdf, blank_pdf, "pdf", "pdf", backend="test")
    assert not rep.approved
    assert "BLANK_PAGE" in rep.defect_codes or "EMPTY_TEXT" in rep.defect_codes

    # C) All-black output PDF pages -> ALL_BLACK_PAGE
    black_pdf = tmp_path / "black_out.pdf"
    kdoc = fitz.open()
    for _ in range(3):
        pg = kdoc.new_page(width=595, height=842)
        pg.draw_rect(fitz.Rect(0, 0, 595, 842), color=(0, 0, 0), fill=(0, 0, 0))
    kdoc.save(str(black_pdf))
    kdoc.close()
    rep = quality_gate.review_conversion(src_pdf, black_pdf, "pdf", "pdf", backend="test")
    assert not rep.approved
    assert "ALL_BLACK_PAGE" in rep.defect_codes

    # D) Broken OOXML image relationship (rId99 missing from _rels) -> BROKEN_MEDIA_REL
    broken_docx = tmp_path / "broken_rel.docx"
    ddoc = docx.Document()
    ddoc.add_paragraph("Page 1: ClickShift Quality Assurance Report 2024 and 2025.")
    ddoc.save(str(broken_docx))
    # Inject a dangling <a:blip r:embed="rId99"/> into word/document.xml
    with zipfile.ZipFile(broken_docx, "r") as zin:
        items = {n: zin.read(n) for n in zin.namelist()}
    doc_xml = items["word/document.xml"].decode("utf-8")
    dangling = (
        '<w:p><w:r><w:drawing>'
        '<a:blip xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="rId99"/>'
        '</w:drawing></w:r></w:p>'
    )
    items["word/document.xml"] = doc_xml.replace("</w:body>", dangling + "</w:body>").encode("utf-8")
    with zipfile.ZipFile(broken_docx, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for k, v in items.items():
            zout.writestr(k, v)
    rep = quality_gate.review_conversion(src_pdf, broken_docx, "pdf", "docx", backend="pdf2docx")
    assert not rep.approved
    assert "BROKEN_MEDIA_REL" in rep.defect_codes

    # E) Fixed-layout PDF (3 pages) -> PPTX with only 2 slides -> MISSING_PAGES
    short_pptx = tmp_path / "short.pptx"
    prs = pptx.Presentation()
    for i in range(2):
        s = prs.slides.add_slide(prs.slide_layouts[1])
        s.shapes.title.text = f"Slide {i + 1}"
    prs.save(str(short_pptx))
    rep = quality_gate.review_conversion(src_pdf, short_pptx, "pdf", "pptx", backend="pymupdf-python-pptx")
    assert not rep.approved
    assert "MISSING_PAGES" in rep.defect_codes

    # F) Severe text loss + mojibake -> SEVERE_TEXT_LOSS & MOJIBAKE_CORRUPTION
    bad_txt = tmp_path / "truncated_moji.txt"
    bad_txt.write_text("Ã© Ã© â€™ â€œ â€œ \ufffd\ufffd\ufffd\ufffd\ufffd\ufffd tiny", encoding="utf-8")
    rep = quality_gate.review_conversion(src_pdf, bad_txt, "pdf", "txt", backend="pypdf")
    assert not rep.approved
    assert "SEVERE_TEXT_LOSS" in rep.defect_codes
    assert "MOJIBAKE_CORRUPTION" in rep.defect_codes

    # G) Arabic RTL corruption (Presentation Forms-B + reversed Arabic words + reversed years)
    src_ar = tmp_path / "arabic_src.txt"
    src_ar.write_text(
        "في هذا التقرير لعام 2024 وعام 2025 من المشروع على النظام إلى المستخدم مع التحقق عن النتائج في كل مرحلة.\n" * 3,
        encoding="utf-8",
    )
    bad_ar = tmp_path / "arabic_corrupt.md"
    bad_ar.write_text(
        "يف اذه ريرقتلا ماعل 4202 ماعو 5202 نم عورشملا ىلع ماظنلا ىلإ مدختسملا عم ققحتلا نع جئاتنلا "
        "\uFEFB\uFE91\uFEAE\uFE8E\uFE97\uFEAD\uFEAA\uFE94\uFEB3\uFEAA\uFE94\uFEAE\uFE8E\uFE97\n" * 3,
        encoding="utf-8",
    )
    rep = quality_gate.review_conversion(src_ar, bad_ar, "txt", "md", backend="pdf2docx")
    assert not rep.approved
    assert "ARABIC_RTL_CORRUPT" in rep.defect_codes
    assert "exclude_pdf2docx_prefer_office_or_arabic_extractor" in rep.repair_hints

    # H) Markdown structural defects (unclosed code fence + broken table + lowercase false headings) -> auto-healed!
    src_md_txt = tmp_path / "doc_src.txt"
    src_md_txt.write_text("Overview section with code and summary table data alpha beta gamma delta.\n", encoding="utf-8")
    broken_md = tmp_path / "broken.md"
    broken_md.write_text(
        "# Overview\n\n"
        "#### lowercase wrapped tail one.\n\n"
        "#### lowercase wrapped tail two.\n\n"
        "#### lowercase wrapped tail three.\n\n"
        "| Col A | Col B | Col C |\n"
        "| --- | --- |\n"
        "| alpha | beta |\n\n"
        "```python\n"
        "print('gamma delta summary table data')\n",
        encoding="utf-8",
    )
    rep = quality_gate.review_conversion(src_md_txt, broken_md, "txt", "md", backend="pymupdf-md")
    assert not rep.approved
    assert {"UNCLOSED_CODE_FENCE", "BROKEN_MD_TABLE", "FALSE_HEADINGS"} <= set(rep.defect_codes)

    assert quality_gate.heal_markdown_file(broken_md, rep.defects)
    rep_after = quality_gate.review_conversion(src_md_txt, broken_md, "txt", "md", backend="pymupdf-md")
    assert rep_after.approved, rep_after.summary()


# --------------------------------------------------------------------------- #
#  3. End-to-End Self-Healing Reconversion Loop in ConversionEngine.convert()
# --------------------------------------------------------------------------- #

def test_engine_self_healing_rejects_broken_backend_heals_and_never_delivers_garbage(tmp_path, monkeypatch):
    from PIL import Image

    # Case 1: Image route writes black-background JPEG -> Gate catches BLACK_ALPHA_BG -> Self-Heal Pass A repairs it!
    src_png = tmp_path / "icon_alpha.png"
    _make_detailed_rgba_png(src_png)

    def _buggy_black_bg_jpg(s: Path, d: Path) -> None:
        with Image.open(s) as im:
            im.convert("RGB").save(d, format="JPEG", quality=95)

    monkeypatch.setenv("CLICKSHIFT_HOME", str(tmp_path / "cs_home"))
    monkeypatch.setenv("CLICKSHIFT_DEBUG_REPORTS", "always")

    with pytest.MonkeyPatch.context() as mp:
        mp.setattr(
            engine,
            "_routes_for",
            lambda _s, _d: [engine.Route("pillow", _buggy_black_bg_jpg, 100)],
        )
        eng = engine.ConversionEngine(enable_ml=False)
        try:
            res = eng.convert(src_png, "jpg")
        finally:
            eng.shutdown()

    assert res.ok, res.error
    assert res.review is not None and res.review["approved"] is True
    # Confirm the delivered file truly has white background (not black!)
    with Image.open(res.target) as final_im:
        px = final_im.convert("RGB").getpixel((2, 2))
        assert min(px) > 235, f"Expected self-healed white matte background, got {px}"

    # Verify debug report captured the rejection & self-healing trace
    dbg_files = list((tmp_path / "cs_home" / "debug").glob("*.clickshift-debug.txt"))
    assert dbg_files
    dbg_txt = dbg_files[0].read_text(encoding="utf-8")
    assert "[QUALITY REVIEW & SELF-HEALING]" in dbg_txt
    assert "BLACK_ALPHA_BG" in dbg_txt
    assert "Self-heal [image-repair]" in dbg_txt

    # Case 2: Backend 1 emits Arabic-corrupted output -> Gate rejects & re-ranks -> Backend 2 wins!
    src_ar = tmp_path / "report_ar.txt"
    src_ar.write_text(
        "في هذا التقرير لعام 2024 وعام 2025 من المشروع على النظام إلى المستخدم مع التحقق عن النتائج.\n" * 3,
        encoding="utf-8",
    )
    called_order: list[str] = []

    def _bad_arabic_route(_s: Path, d: Path) -> None:
        called_order.append("pdf2docx")
        d.write_text(
            "يف اذه ريرقتلا ماعل 4202 ماعو 5202 نم عورشملا ىلع ماظنلا ىلإ مدختسملا عم ققحتلا نع جئاتنلا "
            "\uFEFB\uFE91\uFEAE\uFE8E\uFE97\uFEAD\uFEAA\uFE94\uFEB3\uFEAA\uFE94\uFEAE\uFE8E\uFE97\n" * 3,
            encoding="utf-8",
        )

    def _low_prio_other(_s: Path, d: Path) -> None:
        called_order.append("pypdf")
        d.write_text("empty", encoding="utf-8")

    def _good_office_route(s: Path, d: Path) -> None:
        called_order.append("office-com")
        d.write_text(s.read_text(encoding="utf-8"), encoding="utf-8")

    with pytest.MonkeyPatch.context() as mp:
        mp.setattr(
            engine,
            "_routes_for",
            lambda _s, _d: [
                engine.Route("pdf2docx", _bad_arabic_route, 95),
                engine.Route("pypdf", _low_prio_other, 80),
                engine.Route("office-com", _good_office_route, 70),
            ],
        )
        eng = engine.ConversionEngine(enable_ml=False)
        try:
            res_ar = eng.convert(src_ar, "md")
        finally:
            eng.shutdown()

    assert res_ar.ok and res_ar.backend == "office-com"
    # Gate promoted office-com ahead of pypdf specifically because defect was ARABIC_RTL_CORRUPT!
    assert called_order == ["pdf2docx", "office-com"]
    assert res_ar.review is not None and res_ar.review["approved"] is True

    # Case 3: ALL backends emit corrupt/garbage files -> Engine refuses to deliver broken file!
    def _corrupt_route(_s: Path, d: Path) -> None:
        d.write_bytes(b"corrupt junk not a pdf")

    out_refused = tmp_path / "refused_out.pdf"
    with pytest.MonkeyPatch.context() as mp:
        mp.setattr(
            engine,
            "_routes_for",
            lambda _s, _d: [engine.Route("bad-backend", _corrupt_route, 100)],
        )
        eng = engine.ConversionEngine(enable_ml=False)
        try:
            res_fail = eng.convert(src_ar, "pdf", out_path=out_refused)
        finally:
            eng.shutdown()

    assert not res_fail.ok
    assert "Quality review rejected" in res_fail.error
    assert not out_refused.exists()


def test_office_sta_worker_timeout_does_not_respawn_zombies(monkeypatch):
    """Regression: timing out on a hung COM call must set cancel_ev BEFORE killing
    owned PIDs so the detached STA thread never catches RPC_DISCONNECTED and respawns Office."""
    spawn_count = 0
    quit_count = 0
    killed_pids: list[tuple[set[int], str]] = []

    class _FakeApp:
        def Quit(self, *args, **kwargs):
            nonlocal quit_count
            quit_count += 1

    class _FakePythonCom:
        @staticmethod
        def CoInitialize():
            pass

        @staticmethod
        def CoUninitialize():
            pass

    worker = engine._OfficeStaWorker("word", "Word.Application")

    def _fake_spawn():
        nonlocal spawn_count
        spawn_count += 1
        pid = 90000 + spawn_count
        with worker._lock:
            worker._owned_pids.add(pid)
        return _FakeApp(), {pid}

    def _fake_terminate(pids, exe_lower):
        killed_pids.append((set(pids), exe_lower))

    monkeypatch.setattr(worker, "_spawn_app", _fake_spawn)
    monkeypatch.setattr(engine, "_terminate_owned_pids", _fake_terminate)
    monkeypatch.setattr(engine, "_snapshot_process_pids", lambda _exe: set())
    real_import = engine.importlib.import_module
    monkeypatch.setattr(
        engine.importlib,
        "import_module",
        lambda name, *a, **kw: _FakePythonCom if name == "pythoncom" else real_import(name, *a, **kw),
    )

    unblock = threading.Event()

    def _hung_fn(_app):
        unblock.wait(timeout=3.0)
        # Simulate COM throwing RPC_E_DISCONNECTED after the PID was terminated
        raise RuntimeError("(-2147023174, 'The RPC server is unavailable.')")

    with pytest.raises(TimeoutError):
        worker.submit(_hung_fn, timeout_s=0.15)

    unblock.set()
    time.sleep(0.2)
    worker.shutdown()

    # Must have spawned ONCE (never respawned on disconnect after cancel!) and killed that exact PID
    assert spawn_count == 1
    assert any(90001 in pids and exe == "winword.exe" for pids, exe in killed_pids)


def test_conv_office_com_excel_pdf_uses_xltypepdf_zero_and_word_utf8_txt(tmp_path, monkeypatch):
    """Regression: Excel ExportAsFixedFormat must pass Type=0 (xlTypePDF), and Word txt must use UTF-8 (65001)."""
    recorded: list[tuple] = []

    class _FakeWorkbook:
        def ExportAsFixedFormat(self, fmt_type, filename):
            recorded.append(("excel_pdf", fmt_type))
            Path(filename).write_bytes(b"%PDF-1.4\n%fake\n")

        def Close(self, SaveChanges=False):
            pass

    class _FakeExcel:
        class Workbooks:
            @staticmethod
            def Open(*args, **kwargs):
                return _FakeWorkbook()

    class _FakeDoc:
        def SaveAs2(self, filename, *args, **kwargs):
            fmt = args[0] if len(args) >= 1 else kwargs.get("FileFormat")
            enc = args[10] if len(args) >= 11 else kwargs.get("Encoding")
            recorded.append(("word_txt", fmt, enc))
            Path(filename).write_text("مرحبا Hello", encoding="utf-8")

        def Close(self, SaveChanges=False):
            pass

    class _FakeWord:
        class Options:
            ConfirmConversions = True

        class Documents:
            @staticmethod
            def Open(*args, **kwargs):
                return _FakeDoc()

    def _fake_pool_run(app_name, progid, fn, timeout_s=None, helper_exes=()):
        fn(_FakeExcel() if app_name == "excel" else _FakeWord())

    monkeypatch.setattr(engine, "IS_WINDOWS", True)
    monkeypatch.setattr(engine.BACKENDS, "office_app", {"excel": "Excel.Application", "word": "Word.Application"})
    monkeypatch.setattr(engine._OFFICE_POOL, "run", _fake_pool_run)

    src_csv = tmp_path / "data.csv"
    src_csv.write_text("a,b\n1,2\n", encoding="utf-8")
    dst_pdf = tmp_path / "data.pdf"
    engine.conv_office_com(src_csv, dst_pdf)
    assert dst_pdf.exists()
    assert ("excel_pdf", 0) in recorded

    src_docx = tmp_path / "arabic.docx"
    src_docx.write_bytes(b"fake")
    dst_txt = tmp_path / "arabic.txt"
    engine.conv_office_com(src_docx, dst_txt)
    assert dst_txt.exists()
    assert ("word_txt", 7, 65001) in recorded


def test_pymupdf_docx_strips_xml_control_chars(tmp_path):
    """Regression: PDFs with NULL/control bytes must not crash python-docx with XML-incompatible ValueError."""
    fitz = pytest.importorskip("pymupdf")
    pytest.importorskip("docx")
    pdf_path = tmp_path / "ctrl.pdf"
    doc = fitz.open()
    page = doc.new_page()
    page.insert_text((72, 72), "Hello\x00\x01\x0b\x0c\x1fWorld 2026")
    doc.save(str(pdf_path))
    doc.close()

    out_docx = tmp_path / "ctrl.docx"
    engine.conv_pdf_to_docx_pymupdf(pdf_path, out_docx)
    assert out_docx.exists() and out_docx.stat().st_size > 1000
    rep = quality_gate.review_conversion(pdf_path, out_docx, "pdf", "docx", backend="pymupdf-docx")
    assert rep.approved, rep.summary()


def test_loop1_real_world_image_and_document_fixes(tmp_path):
    """Regression suite for real-world bugs surfaced by Loop 0 corpus audit."""
    from PIL import Image, ImageDraw
    import docx

    # 1. Non-square & 1x1 PNG -> ICO must keep full resolution up to 256px (not drop to 64px or corrupt)
    wide_png = tmp_path / "wide.png"
    im_w = Image.new("RGBA", (512, 204), (20, 90, 180, 255))
    im_w.save(wide_png, format="PNG")
    out_ico = tmp_path / "wide.ico"
    engine.conv_pillow(wide_png, out_ico)
    rep_ico = quality_gate.review_conversion(wide_png, out_ico, "png", "ico", backend="pillow")
    assert rep_ico.approved, rep_ico.summary()
    with Image.open(out_ico) as ico_im:
        assert ico_im.size == (256, 102)

    tiny_png = tmp_path / "tiny1x1.png"
    Image.new("RGBA", (1, 1), (255, 255, 255, 255)).save(tiny_png, format="PNG")
    tiny_ico = tmp_path / "tiny1x1.ico"
    engine.conv_pillow(tiny_png, tiny_ico)
    rep_tiny = quality_gate.review_conversion(tiny_png, tiny_ico, "png", "ico", backend="pillow")
    assert rep_tiny.approved, rep_tiny.summary()

    # 2. Palette GIF -> WebP must use lossless encoding (PSNR >= 40 dB, crisp borders)
    gif_src = tmp_path / "icon.gif"
    g_im = Image.new("RGBA", (32, 32), (255, 255, 255, 0))
    d = ImageDraw.Draw(g_im)
    d.rectangle([4, 4, 27, 27], outline=(0, 0, 0, 255), fill=(80, 180, 255, 255))
    g_im.convert("P").save(gif_src, format="GIF")
    webp_out = tmp_path / "icon.webp"
    engine.conv_pillow(gif_src, webp_out)
    rep_webp = quality_gate.review_conversion(gif_src, webp_out, "gif", "webp", backend="pillow")
    assert rep_webp.approved and rep_webp.metrics.get("psnr_db", 0) >= 40.0, rep_webp.summary()

    # 3. HTML -> MD & DOCX must strip <style> CSS and emit real Markdown/DOCX text
    htm_src = tmp_path / "report.htm"
    htm_src.write_text(
        "<html><head><title>Audit</title><style>body{font-family:Arial;color:#111;border:1px solid red;}</style></head>"
        "<body><h1>Threat Summary</h1><p>Critical findings across <b>three</b> services.</p></body></html>",
        encoding="utf-8",
    )
    md_out = tmp_path / "report.md"
    engine.conv_text_generic(htm_src, md_out)
    md_txt = md_out.read_text(encoding="utf-8")
    assert "font-family" not in md_txt and "# Threat Summary" in md_txt
    rep_hmd = quality_gate.review_conversion(htm_src, md_out, "htm", "md", backend="text-passthru")
    assert rep_hmd.approved, rep_hmd.summary()

    docx_from_htm = tmp_path / "report_htm.docx"
    engine.conv_text_to_docx(htm_src, docx_from_htm)
    rep_hdocx = quality_gate.review_conversion(htm_src, docx_from_htm, "htm", "docx", backend="python-docx-md")
    assert rep_hdocx.approved, rep_hdocx.summary()

    # 4. TXT with embedded NUL bytes -> DOCX / HTML / MD must sanitize cleanly
    nul_txt = tmp_path / "forensic.txt"
    nul_txt.write_bytes(b"Header: NGERFUBM02\x00\x01\x02\r\nPayload decoded cleanly.\r\n")
    nul_docx = tmp_path / "forensic.docx"
    engine.conv_text_to_docx(nul_txt, nul_docx)
    assert quality_gate.review_conversion(nul_txt, nul_docx, "txt", "docx", backend="python-docx-md").approved
    nul_html = tmp_path / "forensic.html"
    engine.conv_text_generic(nul_txt, nul_html)
    assert quality_gate.review_conversion(nul_txt, nul_html, "txt", "html", backend="text-passthru").approved

    # 5. Arabic DOCX with header logo -> PDF via python-docx-pymupdf-pdf must preserve BOTH Arabic text and logo
    ar_docx = tmp_path / "arabic_header.docx"
    logo_png = tmp_path / "logo.png"
    Image.new("RGB", (80, 40), (30, 80, 160)).save(logo_png, format="PNG")
    wd = docx.Document()
    wd.sections[0].header.paragraphs[0].add_run().add_picture(str(logo_png))
    wd.add_heading("نموذج استقصاء الطالب عن التدريب العملي", level=1)
    wd.add_paragraph("المهارات العملية المكتسبة من عملية التدريب وتقييم الطالب للبرنامج التدريبي بالكامل.")
    wd.save(str(ar_docx))
    ar_pdf = tmp_path / "arabic_header.pdf"
    engine.conv_docx_to_pdf(ar_docx, ar_pdf)
    rep_ar_pdf = quality_gate.review_conversion(ar_docx, ar_pdf, "docx", "pdf", backend="python-docx-pymupdf-pdf")
    assert rep_ar_pdf.approved, rep_ar_pdf.summary()
    assert rep_ar_pdf.metrics.get("arabic_chars", 0) >= 30

    # 6. Dark-theme slide PDF with bright white text must NOT be falsely rejected as ALL_BLACK_PAGE
    fitz = pytest.importorskip("pymupdf")
    dark_pdf = tmp_path / "dark_theme.pdf"
    fdoc = fitz.open()
    pg = fdoc.new_page(width=720, height=405)
    pg.draw_rect(pg.rect, fill=(0.04, 0.05, 0.08))
    pg.insert_text((80, 180), "THE UBER DATA BREACH (2016) & THE COVERUP", fontsize=26, color=(1, 1, 1))
    fdoc.save(str(dark_pdf))
    fdoc.close()
    src_txt_ref = tmp_path / "dark_theme.txt"
    src_txt_ref.write_text("THE UBER DATA BREACH (2016) & THE COVERUP", encoding="utf-8")
    rep_dark = quality_gate.review_conversion(src_txt_ref, dark_pdf, "txt", "pdf", backend="office-com")
    assert "ALL_BLACK_PAGE" not in rep_dark.defect_codes, rep_dark.summary()
