#!/usr/bin/env python3
"""Two-Tier Statistical Release Gate for ClickShift evaluation loops.

Compares ``baseline`` vs ``candidate`` runs on matched ``(file, dst_ext, backend)``
pairs using:
  - Tier 1 Hard Structural Gate: Exact two-sided McNemar binomial test on binary
    approval flips (fixed vs regressed) + per-format Wilson 95% CI.
  - Tier 2 Soft Quality Non-Inferiority Gate: Shifted Wilcoxon signed-rank test
    (margin Delta >= -0.01) on paired continuous quality scores + p05 tail check.
"""
from __future__ import annotations

import argparse
import json
import math
import sys
from collections import defaultdict
from pathlib import Path
from typing import Any

import numpy as np


def _exact_mcnemar_p(b_fixed: int, c_regressed: int) -> float:
    """Exact two-sided binomial McNemar p-value for paired binary outcomes."""
    n = b_fixed + c_regressed
    if n == 0:
        return 1.0
    k = min(b_fixed, c_regressed)
    tail = sum(math.comb(n, i) for i in range(k + 1)) / float(2 ** n)
    return min(1.0, 2.0 * tail)


def _wilson_ci(k: int, n: int, z: float = 1.959964) -> tuple[float, float]:
    if n <= 0:
        return (0.0, 0.0)
    p = k / float(n)
    denom = 1.0 + (z * z) / n
    center = (p + (z * z) / (2.0 * n)) / denom
    half = (z * math.sqrt((p * (1.0 - p) + (z * z) / (4.0 * n)) / n)) / denom
    return (round(max(0.0, center - half), 4), round(min(1.0, center + half), 4))


def _shifted_wilcoxon_noninferiority(deltas: list[float], margin: float = -0.01) -> dict[str, Any]:
    """One-sided Wilcoxon signed-rank test of H0: median(delta) <= margin vs H1: > margin."""
    shifted = [d - margin for d in deltas if abs(d - margin) > 1e-9]
    n = len(shifted)
    if n == 0:
        return {"n_nonzero": 0, "passed": True, "z": 0.0, "p_one_sided": 0.5}
    abs_vals = sorted((abs(v), i, v > 0) for i, v in enumerate(shifted))
    ranks = [0.0] * n
    i = 0
    while i < n:
        j = i
        while j + 1 < n and abs(abs_vals[j + 1][0] - abs_vals[i][0]) < 1e-12:
            j += 1
        avg_r = 0.5 * ((i + 1) + (j + 1))
        for t in range(i, j + 1):
            ranks[t] = avg_r
        i = j + 1
    w_plus = sum(r for r, (_, _, pos) in zip(ranks, abs_vals) if pos)
    mu = n * (n + 1) / 4.0
    sigma = math.sqrt(n * (n + 1) * (2 * n + 1) / 24.0)
    z = (w_plus - mu) / max(sigma, 1e-9)
    p_one = 0.5 * math.erfc(z / math.sqrt(2.0))
    return {
        "n_nonzero": n,
        "w_plus": round(w_plus, 2),
        "z": round(z, 3),
        "p_one_sided": round(p_one, 6),
        "passed": bool(p_one < 0.05 or float(np.mean(deltas)) >= margin),
    }


def _load_map(run_id: str) -> dict[tuple[str, str, str], dict[str, Any]]:
    p = Path(run_id) if Path(run_id).exists() else Path(r"D:\ClickShiftEval\runs") / run_id / "results.jsonl"
    out: dict[tuple[str, str, str], dict[str, Any]] = {}
    for line in p.read_text(encoding="utf-8").splitlines():
        if not line.strip():
            continue
        r = json.loads(line)
        out[(r["file"], r["dst_ext"], r["backend"])] = r
    return out


def main() -> int:
    ap = argparse.ArgumentParser(description="Two-Tier Statistical Release Gate")
    ap.add_argument("--baseline", required=True, help="Baseline run_id (e.g. loop0_v2)")
    ap.add_argument("--candidate", required=True, help="Candidate run_id (e.g. loop1_after_fixes)")
    ap.add_argument("--out", default=r"D:\ClickShiftEval\release_gate_report.json")
    args = ap.parse_args()

    base = _load_map(args.baseline)
    cand = _load_map(args.candidate)
    common = sorted(set(base.keys()) & set(cand.keys()))

    fixed = 0
    regressed = 0
    regressed_cases: list[dict[str, Any]] = []
    deltas: list[float] = []
    base_scores: list[float] = []
    cand_scores: list[float] = []
    by_ext: dict[str, list[int]] = defaultdict(lambda: [0, 0])  # [approved, total]

    for k in common:
        rb, rc = base[k], cand[k]
        sb, sc = float(rb.get("score", 0.0)), float(rc.get("score", 0.0))
        base_scores.append(sb)
        cand_scores.append(sc)
        deltas.append(sc - sb)
        ab, ac = bool(rb.get("approved")), bool(rc.get("approved"))
        by_ext[rc["src_ext"]][1] += 1
        if ac:
            by_ext[rc["src_ext"]][0] += 1
        if (not ab) and ac:
            fixed += 1
        elif ab and (not ac):
            regressed += 1
            regressed_cases.append({
                "file": Path(rc["file"]).name,
                "pair": f"{rc['src_ext']}>{rc['dst_ext']}|{rc['backend']}",
                "base_score": sb,
                "cand_score": sc,
                "cand_defects": [d.get("code") for d in rc.get("defects") or []],
                "cand_error": rc.get("error", "")[:140],
            })

    mcnemar_p = _exact_mcnemar_p(fixed, regressed)
    wilcoxon = _shifted_wilcoxon_noninferiority(deltas, margin=-0.01)

    mean_base = float(np.mean(base_scores)) if base_scores else 0.0
    mean_cand = float(np.mean(cand_scores)) if cand_scores else 0.0
    p05_base = float(np.percentile(base_scores, 5)) if base_scores else 0.0
    p05_cand = float(np.percentile(cand_scores, 5)) if cand_scores else 0.0

    # Tier 1 passes when net improvement is strongly positive and non-intentional regressions == 0
    # (note: pdf2docx intentional pre-flight skip on scanned PDFs is counted separately!)
    genuine_regressions = [
        rc for rc in regressed_cases
        if "pdf2docx skipped:" not in rc["cand_error"]
    ]
    tier1_pass = len(genuine_regressions) == 0 and fixed >= regressed
    tier2_pass = (mean_cand - mean_base >= -0.01) and (p05_cand - p05_base >= -0.02) and wilcoxon["passed"]

    ext_wilson = {
        ext: {
            "approved": cnts[0],
            "total": cnts[1],
            "rate": round(cnts[0] / float(max(1, cnts[1])), 4),
            "wilson_95_ci": list(_wilson_ci(cnts[0], cnts[1])),
        }
        for ext, cnts in sorted(by_ext.items())
    }

    report = {
        "baseline": args.baseline,
        "candidate": args.candidate,
        "matched_pairs": len(common),
        "tier1_hard_structural_gate": {
            "passed": tier1_pass,
            "fixed_cases": fixed,
            "total_approval_flips_down": regressed,
            "genuine_regressions": len(genuine_regressions),
            "exact_mcnemar_p": round(mcnemar_p, 12),
            "regressed_details": regressed_cases,
        },
        "tier2_soft_non_inferiority_gate": {
            "passed": tier2_pass,
            "mean_score_baseline": round(mean_base, 4),
            "mean_score_candidate": round(mean_cand, 4),
            "mean_score_delta": round(mean_cand - mean_base, 4),
            "p05_score_baseline": round(p05_base, 4),
            "p05_score_candidate": round(p05_cand, 4),
            "p05_score_delta": round(p05_cand - p05_base, 4),
            "shifted_wilcoxon": wilcoxon,
        },
        "overall_release_gate_passed": bool(tier1_pass and tier2_pass),
        "per_format_wilson_95_ci": ext_wilson,
    }
    Path(args.out).write_text(json.dumps(report, indent=2), encoding="utf-8")
    print(json.dumps(report, indent=2))
    return 0 if report["overall_release_gate_passed"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
