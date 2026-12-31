import os
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))
os.environ.setdefault("CLICKSHIFT_HOME", str(Path(__file__).parent / "_tmp_home"))

import numpy as np  # noqa: E402
from clickshift.learning import BanditSelector, _features, DIM  # noqa: E402
from clickshift.engine import Route  # noqa: E402


def make_routes():
    return [Route("fast", lambda s, d: None, 90), Route("slow", lambda s, d: None, 60)]


def test_features_dim():
    p = Path(__file__)
    f = _features(p, ".docx")
    assert len(f) == DIM


def test_bandit_learns_faster_backend(tmp_path):
    sel = BanditSelector(history_file=tmp_path / "h.jsonl")
    src = tmp_path / "doc.pdf"
    src.write_bytes(b"%PDF-1.7 fake")
    routes = make_routes()

    # simulate: 'fast' always ~100ms, 'slow' always ~900ms
    for i in range(24):
        ranked = sel.rank(src, ".docx", routes)
        chosen = ranked[0]
        ms = 100 if chosen.name == "fast" else 900
        sel.record(src, ".docx", chosen.name, ms, True)

    final = sel.rank(src, ".docx", routes)
    assert final[0].name == "fast", "bandit should converge to the faster backend"


def test_state_persists(tmp_path):
    sel = BanditSelector(history_file=tmp_path / "h.jsonl")
    src = tmp_path / "d.pdf"
    src.write_bytes(b"x")
    sel.record(src, ".docx", "fast", 120, True)
    sel2 = BanditSelector(history_file=tmp_path / "h.jsonl")
    assert sum(sel2.bandit.n.values()) >= 1


def test_content_aware_features_distinguish_scanned_vs_text_pdf(tmp_path):
    text_pdf = tmp_path / "text.pdf"
    scan_pdf = tmp_path / "scan.pdf"
    text_pdf.write_bytes(b"%PDF-1.7\n/Type /Page\n/Font /F1\n/Font /F2\n" + b"a" * 500)
    scan_pdf.write_bytes(b"%PDF-1.7\n/Type /Page\n/Subtype /Image\n/Subtype /Image\n" + b"a" * 500)
    f_text = _features(text_pdf, ".docx")
    f_scan = _features(scan_pdf, ".docx")
    assert len(f_text) == DIM and len(f_scan) == DIM
    # media_ratio (index 7) is higher for the image-heavy PDF than the font-only PDF
    assert f_scan[7] > f_text[7]


def test_sherman_morrison_matches_exact_inverse(tmp_path):
    sel = BanditSelector(history_file=tmp_path / "h.jsonl")
    rng = np.random.default_rng(42)
    arm = "pdf>docx|pdf2docx"
    for _ in range(15):
        x = rng.normal(size=DIM)
        x[0] = 1.0
        sel.bandit.update(arm, x, float(rng.uniform(-1.0, 1.0)))
    exact_inv = np.linalg.inv(sel.bandit.A[arm])
    assert np.allclose(sel.bandit.A_inv[arm], exact_inv, atol=1e-6)


def test_batch_persistence_and_history_tail_compaction(tmp_path, monkeypatch):
    from clickshift import learning as learning_mod

    src = tmp_path / "sample.txt"
    src.write_text("hello world", encoding="utf-8")
    sel = learning_mod.BanditSelector(history_file=tmp_path / "h.jsonl")

    saves = 0
    orig_save = sel._save_state

    def counted_save():
        nonlocal saves
        saves += 1
        orig_save()

    monkeypatch.setattr(sel, "_save_state", counted_save)
    with sel.batch_persistence():
        for i in range(5):
            sel.record(src, ".html", "text-passthru", 10.0 + i, True)
        assert saves == 0
    assert saves == 1
    assert len(sel.history_file.read_text(encoding="utf-8").splitlines()) == 5

    # Synthetic >1 MB history triggers binary tail compaction keeping <= 3000 valid lines
    big_line = '{"pair":"txt>html","arm":"txt>html|text-passthru","ms":5.0,"ok":true,"reward":1.0,"file":"abc.txt","t":1}\n'
    repeat = (1_050_000 // len(big_line)) + 10
    sel.history_file.write_text(big_line * repeat, encoding="utf-8")
    sel.record(src, ".html", "text-passthru", 12.0, True)
    kept_lines = sel.history_file.read_text(encoding="utf-8").splitlines()
    assert 1 <= len(kept_lines) <= 3000
    assert kept_lines[-1].startswith("{") and kept_lines[-1].endswith("}")


def test_gbdt_rstts_resists_single_30s_hang_and_protects_quality(tmp_path):
    """Regression for the pptx>pdf poisoning incident:
    A single 30s PowerPoint COM timeout must NOT permanently lock pptx>pdf onto a
    lower-fidelity fast fallback (quality=0.45)."""
    sel = BanditSelector(history_file=tmp_path / "h.jsonl")
    assert sel.priors.loaded, "bundled flat-JSON GBDT priors should load with zero ML deps"

    src = tmp_path / "slides.pptx"
    src.write_bytes(b"PK\x03\x04ppt/slides/slide1.xml" + b"x" * 1024)
    routes = [
        Route("office-com", lambda s, d: None, 100),
        Route("python-pptx-pymupdf-pdf", lambda s, d: None, 50),
    ]

    # Inject a single 30-second PowerPoint hang + 3 fast low-quality fallback runs
    sel.record(src, ".pdf", "office-com", 30_000.0, False, quality_score=0.0, defects=("EXCEPTION",))
    for _ in range(3):
        sel.record(
            src, ".pdf", "python-pptx-pymupdf-pdf", 250.0, False,
            quality_score=0.45, defects=("NULL_BYTE_CORRUPTION",),
        )

    # Single timeout must NOT trip the F=2 circuit breaker AND quality floor keeps office-com #1
    ranked, dbg = sel.rank_debug(src, ".pdf", routes)
    assert ranked[0].name == "office-com", f"Expected office-com #1, got {dbg}"
    assert "office-com" not in dbg["cooldown_arms"]


def test_circuit_breaker_cooldown_and_recovery_and_defect_memory(tmp_path):
    """Two consecutive crashes trip temporary cooldown (3 turns), then recover automatically;
    Arabic defect memory permanently demotes the offending backend on Arabic files."""
    sel = BanditSelector(history_file=tmp_path / "h.jsonl")
    src_ar = tmp_path / "arabic.pdf"
    # Embed >=12 UTF-8 Arabic 0xD8/0xD9 bytes so fast header probe tags it as Arabic
    src_ar.write_bytes(b"%PDF-1.7\n" + "نموذج استقصاء الطالب عن التدريب العملي".encode("utf-8") * 3)

    routes = [
        Route("pdf2docx", lambda s, d: None, 95),
        Route("office-com", lambda s, d: None, 85),
    ]
    # Layer 0 + defect memory must prefer office-com over pdf2docx on Arabic PDFs
    sel.record(src_ar, ".docx", "pdf2docx", 300.0, False, quality_score=0.20, defects=("ARABIC_RTL_CORRUPT",))
    ranked_ar = sel.rank(src_ar, ".docx", routes)
    assert ranked_ar[0].name == "office-com"

    # Two consecutive crashes on arm 'a' trip cooldown=3, then recover after 3 ranking ticks
    r2 = [Route("arm_a", lambda s, d: None, 95), Route("arm_b", lambda s, d: None, 80)]
    src_txt = tmp_path / "n.txt"
    src_txt.write_text("plain ascii note", encoding="utf-8")
    sel.record(src_txt, ".docx", "arm_a", 500.0, False, quality_score=0.0, defects=("EXCEPTION",))
    sel.record(src_txt, ".docx", "arm_a", 500.0, False, quality_score=0.0, defects=("EXCEPTION",))
    ranked_cd, dbg_cd = sel.rank_debug(src_txt, ".docx", r2)
    assert "arm_a" in dbg_cd["cooldown_arms"]
    assert ranked_cd[0].name == "arm_b"
    # Exhaust remaining 2 cooldown ticks -> arm_a is eligible again
    sel.rank(src_txt, ".docx", r2)
    sel.rank(src_txt, ".docx", r2)
    _, dbg_rec = sel.rank_debug(src_txt, ".docx", r2)
    assert "arm_a" not in dbg_rec["cooldown_arms"]

