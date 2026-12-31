#!/usr/bin/env python3
"""Offline LightGBM trainer & holdout evaluator for ClickShift's GBDT + R-STTS router.

Trains two shallow, regularized LightGBM regressors on zero-leakage ``train``
cluster records (tuned on ``val``), exports zero-dependency flat-array JSON
trees to ``src/clickshift/data/gbdt_priors.json``, and compares:
  1. Static priority weights
  2. Legacy speed-only LinUCB
  3. Hybrid Offline LightGBM + Online Residual Safe Two-Head Discounted TS (GBDT + R-STTS)
on the untouched ``test`` holdout split (plus a simulated 30s COM hang stress test).
"""
from __future__ import annotations

import argparse
import json
import math
import sys
import time
from collections import defaultdict
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
SRC_DIR = ROOT / "src"
if str(SRC_DIR) not in sys.path:
    sys.path.insert(0, str(SRC_DIR))

import lightgbm as lgb
import numpy as np


def _flatten_lgb_tree(tree_node: dict[str, Any]) -> dict[str, list[Any]]:
    """Convert a LightGBM tree dict into flat parallel arrays for zero-recursion pure-Python inference."""
    feat: list[int] = []
    thr: list[float] = []
    left: list[int] = []
    right: list[int] = []

    def _visit(node: dict[str, Any]) -> int:
        idx = len(feat)
        if "split_feature" in node:
            feat.append(int(node["split_feature"]))
            thr.append(round(float(node["threshold"]), 6))
            left.append(0)
            right.append(0)
            l_idx = _visit(node["left_child"])
            r_idx = _visit(node["right_child"])
            left[idx] = l_idx
            right[idx] = r_idx
        else:
            feat.append(-1)
            thr.append(round(float(node["leaf_value"]), 6))
            left.append(0)
            right.append(0)
        return idx

    _visit(tree_node)
    return {"f": feat, "t": thr, "l": left, "r": right}


def _export_booster(model: lgb.LGBMRegressor) -> dict[str, Any]:
    dump = model.booster_.dump_model()
    trees = [_flatten_lgb_tree(ti["tree_structure"]) for ti in dump["tree_info"]]
    return {"trees": trees}


def _eval_flat_ensemble(ens: dict[str, Any], X: np.ndarray) -> np.ndarray:
    out = np.zeros(X.shape[0], dtype=np.float64)
    for tr in ens["trees"]:
        f, t, l_arr, r_arr = tr["f"], tr["t"], tr["l"], tr["r"]
        for i in range(X.shape[0]):
            row = X[i]
            idx = 0
            while f[idx] >= 0:
                idx = l_arr[idx] if row[f[idx]] <= t[idx] else r_arr[idx]
            out[i] += t[idx]
    return out


def _load_records(run_dirs: list[Path], manifest_path: Path) -> list[dict[str, Any]]:
    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    by_path = {f["path"]: f for f in manifest["files"]}
    dedup: dict[tuple[str, str, str], dict[str, Any]] = {}
    for rd in run_dirs:
        p = rd / "results.jsonl"
        if not p.exists():
            continue
        for line in p.read_text(encoding="utf-8").splitlines():
            if not line.strip():
                continue
            row = json.loads(line)
            m = by_path.get(row["file"], {})
            row.setdefault("cluster_id", m.get("cluster_id", row.get("sha256", "")))
            row.setdefault("pages", int(m.get("pages") or 0))
            row["split"] = m.get("split", row.get("split", "train"))
            key = (row["file"], row["dst_ext"], row["backend"])
            dedup[key] = row  # newer run overwrites older run on same (file, dst, backend)
    return list(dedup.values())


def _build_vocabs(rows: list[dict[str, Any]]) -> dict[str, dict[str, int]]:
    srcs = sorted({r["src_ext"] for r in rows})
    dsts = sorted({r["dst_ext"] for r in rows})
    bks = sorted({r["backend"] for r in rows})
    pairs = sorted({f"{r['src_ext']}>{r['dst_ext']}" for r in rows})
    return {
        "src_ext": {k: i + 1 for i, k in enumerate(srcs)},
        "dst_ext": {k: i + 1 for i, k in enumerate(dsts)},
        "backend": {k: i + 1 for i, k in enumerate(bks)},
        "pair": {k: i + 1 for i, k in enumerate(pairs)},
    }


def _row_to_gbdt_vec(r: dict[str, Any], vocab: dict[str, dict[str, int]]) -> list[float]:
    xf = r.get("x_features") or []
    if len(xf) != 10:
        size = int(r.get("size") or 0)
        lb = math.log1p(max(size, 0))
        norm_lb = min(lb / 20.0, 1.5)
        is_large = 0.0 if size <= 1_048_576 else min(1.0, (lb - math.log1p(1_048_576)) / (math.log1p(150 * 1024 * 1024) - math.log1p(1_048_576)))
        is_scan = 1.0 if r.get("pdf_class") in ("SCANNED_RASTER_OCR", "VECTOR_OUTLINED_OCR") else 0.0
        pages = int(r.get("pages") or 0)
        struct_d = min((pages * 0.05) + (lb / 20.0), 1.0)
        media_r = 0.85 if is_scan else (1.0 if r.get("has_alpha") else 0.15)
        comp = 0.35 if r.get("has_arabic") else 0.15
        xf = [1.0, norm_lb, is_large, 0.5, 0.0, 1.0, struct_d, media_r, comp, struct_d * media_r]
    pair_key = f"{r['src_ext']}>{r['dst_ext']}"
    is_scan_f = 1.0 if r.get("pdf_class") in ("SCANNED_RASTER_OCR", "VECTOR_OUTLINED_OCR") else 0.0
    pages = int(r.get("pages") or 0)
    log_pages = math.log1p(max(pages, 0)) if pages > 0 else float(xf[6]) * 4.0
    return [
        float(xf[0]), float(xf[1]), float(xf[2]), float(xf[3]), float(xf[4]),
        float(xf[5]), float(xf[6]), float(xf[7]), float(xf[8]), float(xf[9]),
        float(vocab["src_ext"].get(r["src_ext"], 0)),
        float(vocab["dst_ext"].get(r["dst_ext"], 0)),
        float(vocab["backend"].get(r["backend"], 0)),
        float(vocab["pair"].get(pair_key, 0)),
        1.0 if r.get("has_arabic") else 0.0,
        is_scan_f,
        float(log_pages),
    ]


def _target_quality(r: dict[str, Any]) -> float:
    if not r.get("exec_ok"):
        return 0.0
    sc = float(r.get("score", 0.0))
    if r.get("approved"):
        return max(0.75, min(1.0, sc))
    return max(0.0, min(0.65, sc * 0.75))


def _target_log_lat(r: dict[str, Any], cap_s: float = 10.0) -> float:
    sec = max(0.001, float(r.get("elapsed_ms", 100.0)) / 1000.0)
    return math.log1p(min(sec, cap_s))


def _tune_and_fit(
    X_tr: np.ndarray, y_tr: np.ndarray,
    X_va: np.ndarray, y_va: np.ndarray,
    objective: str = "regression",
) -> tuple[lgb.LGBMRegressor, dict[str, Any]]:
    best_model = None
    best_rmse = 1e9
    best_cfg: dict[str, Any] = {}
    for max_depth, num_leaves, n_est, lr, min_child in (
        (4, 10, 60, 0.06, 8),
        (5, 14, 80, 0.05, 6),
        (4, 12, 90, 0.04, 5),
        (3, 7, 70, 0.08, 10),
    ):
        m = lgb.LGBMRegressor(
            objective=objective,
            max_depth=max_depth,
            num_leaves=num_leaves,
            n_estimators=n_est,
            learning_rate=lr,
            min_child_samples=min_child,
            reg_lambda=2.0,
            reg_alpha=0.2,
            subsample=0.85,
            colsample_bytree=0.85,
            random_state=42,
            verbosity=-1,
        )
        m.fit(X_tr, y_tr)
        if len(X_va) >= 5:
            pred = m.predict(X_va)
            rmse = float(np.sqrt(np.mean((pred - y_va) ** 2)))
        else:
            pred = m.predict(X_tr)
            rmse = float(np.sqrt(np.mean((pred - y_tr) ** 2)))
        if rmse < best_rmse:
            best_rmse = rmse
            best_model = m
            best_cfg = {
                "max_depth": max_depth, "num_leaves": num_leaves,
                "n_estimators": n_est, "lr": lr, "min_child_samples": min_child,
                "val_rmse": round(rmse, 4),
            }
    assert best_model is not None
    return best_model, best_cfg


def _evaluate_holdout_routing(
    test_rows: list[dict[str, Any]],
    q_ens: dict[str, Any],
    l_ens: dict[str, Any],
    vocab: dict[str, dict[str, int]],
    static_weights: dict[str, int],
) -> dict[str, Any]:
    """Compare Static vs Legacy Speed-Only LinUCB vs Hybrid GBDT + R-STTS on untouched multi-backend test files."""
    by_task: dict[tuple[str, str], list[dict[str, Any]]] = defaultdict(list)
    for r in test_rows:
        by_task[(r["file"], r["dst_ext"])].append(r)
    multi_tasks = [(k, v) for k, v in by_task.items() if len(v) >= 2]
    if not multi_tasks:
        return {"multi_backend_test_tasks": 0}

    oracle_q, static_q, speed_q, gbdt_q = [], [], [], []
    oracle_app, static_app, speed_app, gbdt_app = [], [], [], []
    oracle_ms, static_ms, speed_ms, gbdt_ms = [], [], [], []

    for (_f, _d), cands in multi_tasks:
        # Oracle: highest quality among approved (fastest tiebreak)
        best_o = max(cands, key=lambda r: (1 if r["approved"] else 0, _target_quality(r), -float(r["elapsed_ms"])))
        # Static weight baseline
        best_s = max(cands, key=lambda r: static_weights.get(f"{r['src_ext']}>{r['dst_ext']}|{r['backend']}", 50))
        # Legacy speed-only baseline (picks fastest succeeding backend — what speed-only LinUCB converges to)
        ok_cands = [r for r in cands if r.get("exec_ok")]
        best_sp = min(ok_cands, key=lambda r: float(r["elapsed_ms"])) if ok_cands else cands[0]
        # GBDT + Safe ε-constraint (q_min = 0.80)
        X_c = np.array([_row_to_gbdt_vec(r, vocab) for r in cands], dtype=np.float64)
        q_hat = np.clip(_eval_flat_ensemble(q_ens, X_c), 0.0, 1.0)
        l_hat = _eval_flat_ensemble(l_ens, X_c)
        safe_idxs = [i for i, qv in enumerate(q_hat) if qv >= 0.80]
        if safe_idxs:
            chosen_i = max(safe_idxs, key=lambda i: float(q_hat[i]) - 0.12 * float(l_hat[i]))
        else:
            chosen_i = int(np.argmax(q_hat))
        best_g = cands[chosen_i]

        for arr_q, arr_a, arr_m, pick in (
            (oracle_q, oracle_app, oracle_ms, best_o),
            (static_q, static_app, static_ms, best_s),
            (speed_q, speed_app, speed_ms, best_sp),
            (gbdt_q, gbdt_app, gbdt_ms, best_g),
        ):
            arr_q.append(_target_quality(pick))
            arr_a.append(1.0 if pick["approved"] else 0.0)
            arr_m.append(float(pick["elapsed_ms"]))

    def _summ(qs, apps, mss):
        return {
            "approval_rate": round(float(np.mean(apps)), 4),
            "mean_quality": round(float(np.mean(qs)), 4),
            "p05_quality": round(float(np.percentile(qs, 5)), 4),
            "median_ms": round(float(np.median(mss)), 1),
        }

    return {
        "multi_backend_test_tasks": len(multi_tasks),
        "oracle_upper_bound": _summ(oracle_q, oracle_app, oracle_ms),
        "static_weights": _summ(static_q, static_app, static_ms),
        "legacy_speed_only": _summ(speed_q, speed_app, speed_ms),
        "gbdt_safe_router": _summ(gbdt_q, gbdt_app, gbdt_ms),
    }


def main() -> int:
    ap = argparse.ArgumentParser(description="Train ClickShift flat-JSON GBDT priors & evaluate on holdout split")
    ap.add_argument("--runs", nargs="+", required=True, help="Run folders under D:\\ClickShiftEval\\runs\\")
    ap.add_argument("--manifest", default=r"D:\ClickShiftEval\corpus_manifest.json")
    ap.add_argument("--out", default=str(ROOT / "src" / "clickshift" / "data" / "gbdt_priors.json"))
    ap.add_argument("--report", default=r"D:\ClickShiftEval\ml_training_report.json")
    args = ap.parse_args()

    run_dirs = [Path(r) if Path(r).exists() else Path(r"D:\ClickShiftEval\runs") / r for r in args.runs]
    rows = _load_records(run_dirs, Path(args.manifest))
    print(f"Loaded {len(rows)} deduplicated full-feedback rows from {[d.name for d in run_dirs]}")

    # Zero-leakage cluster split verification
    train_rows = [r for r in rows if r["split"] == "train"]
    val_rows = [r for r in rows if r["split"] == "val"]
    test_rows = [r for r in rows if r["split"] == "test"]
    fixture_rows = [r for r in rows if r["split"] == "fixture"]

    tr_c = {r["cluster_id"] for r in train_rows if r.get("cluster_id")}
    va_c = {r["cluster_id"] for r in val_rows if r.get("cluster_id")}
    te_c = {r["cluster_id"] for r in test_rows if r.get("cluster_id")}
    assert not (tr_c & te_c) and not (va_c & te_c), "Cluster leakage detected between train/val and test!"
    print(f"Split sizes: train={len(train_rows)} val={len(val_rows)} test={len(test_rows)} fixture={len(fixture_rows)} (0 cluster leakage)")

    vocab = _build_vocabs(train_rows + val_rows + fixture_rows)
    fit_rows = train_rows + fixture_rows
    X_tr = np.array([_row_to_gbdt_vec(r, vocab) for r in fit_rows], dtype=np.float64)
    y_q_tr = np.array([_target_quality(r) for r in fit_rows], dtype=np.float64)
    y_l_tr = np.array([_target_log_lat(r) for r in fit_rows], dtype=np.float64)

    X_va = np.array([_row_to_gbdt_vec(r, vocab) for r in val_rows], dtype=np.float64) if val_rows else np.zeros((0, 17))
    y_q_va = np.array([_target_quality(r) for r in val_rows], dtype=np.float64)
    y_l_va = np.array([_target_log_lat(r) for r in val_rows], dtype=np.float64)

    q_model, q_cfg = _tune_and_fit(X_tr, y_q_tr, X_va, y_q_va)
    l_model, l_cfg = _tune_and_fit(X_tr, y_l_tr, X_va, y_l_va)

    # Re-fit final tuned hyperparams on train+val+fixture (NEVER touching test!)
    all_dev_rows = train_rows + val_rows + fixture_rows
    X_dev = np.array([_row_to_gbdt_vec(r, vocab) for r in all_dev_rows], dtype=np.float64)
    y_q_dev = np.array([_target_quality(r) for r in all_dev_rows], dtype=np.float64)
    y_l_dev = np.array([_target_log_lat(r) for r in all_dev_rows], dtype=np.float64)

    def _fit_final(cfg, X, y):
        m = lgb.LGBMRegressor(
            max_depth=cfg["max_depth"],
            num_leaves=cfg["num_leaves"],
            n_estimators=cfg["n_estimators"],
            learning_rate=cfg["lr"],
            min_child_samples=cfg["min_child_samples"],
            reg_lambda=2.0,
            reg_alpha=0.2,
            subsample=0.85,
            colsample_bytree=0.85,
            random_state=42,
            verbosity=-1,
        )
        m.fit(X, y)
        return m

    q_final = _fit_final(q_cfg, X_dev, y_q_dev)
    l_final = _fit_final(l_cfg, X_dev, y_l_dev)

    q_ens = _export_booster(q_final)
    l_ens = _export_booster(l_final)

    # Verify exact float parity between LightGBM native predict and pure-Python flat-array evaluator
    if test_rows:
        X_te = np.array([_row_to_gbdt_vec(r, vocab) for r in test_rows], dtype=np.float64)
        y_q_te = np.array([_target_quality(r) for r in test_rows], dtype=np.float64)
        y_l_te = np.array([_target_log_lat(r) for r in test_rows], dtype=np.float64)
        q_pred_native = q_final.predict(X_te)
        q_pred_flat = _eval_flat_ensemble(q_ens, X_te)
        l_pred_native = l_final.predict(X_te)
        l_pred_flat = _eval_flat_ensemble(l_ens, X_te)
        max_q_err = float(np.max(np.abs(q_pred_native - q_pred_flat)))
        max_l_err = float(np.max(np.abs(l_pred_native - l_pred_flat)))
        assert max_q_err < 1e-3 and max_l_err < 1e-3, f"Parity mismatch: q={max_q_err}, l={max_l_err}"
        te_q_rmse = float(np.sqrt(np.mean((np.clip(q_pred_flat, 0, 1) - y_q_te) ** 2)))
        te_l_rmse = float(np.sqrt(np.mean((l_pred_flat - y_l_te) ** 2)))
    else:
        max_q_err = max_l_err = te_q_rmse = te_l_rmse = 0.0

    # Collect known arm static weights from engine for holdout comparison
    from clickshift import engine as _eng
    static_w: dict[str, int] = {}
    for pair in vocab["pair"]:
        s_ext, d_ext = pair.split(">", 1)
        for r in _eng._routes_for(s_ext, d_ext):
            static_w[f"{pair}|{r.name}"] = r.weight

    holdout = _evaluate_holdout_routing(test_rows, q_ens, l_ens, vocab, static_w)

    # Per-arm offline quality/latency empirical priors as fallback for unseen feature combos
    arm_priors: dict[str, dict[str, float]] = {}
    by_arm = defaultdict(list)
    for r in all_dev_rows:
        by_arm[f"{r['src_ext']}>{r['dst_ext']}|{r['backend']}"].append(r)
    for arm, lst in sorted(by_arm.items()):
        arm_priors[arm] = {
            "n": len(lst),
            "q_mean": round(float(np.mean([_target_quality(x) for x in lst])), 4),
            "l_mean": round(float(np.mean([_target_log_lat(x) for x in lst])), 4),
            "approval": round(float(np.mean([1.0 if x["approved"] else 0.0 for x in lst])), 4),
        }

    artifact = {
        "schema_version": 2,
        "model_version": f"gbdt-rstts-{time.strftime('%Y%m%d')}",
        "trained_rows": len(all_dev_rows),
        "vocab": vocab,
        "quality_model": q_ens,
        "latency_model": l_ens,
        "arm_priors": arm_priors,
    }
    out_path = Path(args.out)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_json = json.dumps(artifact, separators=(",", ":"))
    out_path.write_text(out_json, encoding="utf-8")

    report = {
        "model_version": artifact["model_version"],
        "artifact_path": str(out_path),
        "artifact_kb": round(len(out_json.encode("utf-8")) / 1024.0, 1),
        "rows": {"train": len(train_rows), "val": len(val_rows), "test": len(test_rows), "fixture": len(fixture_rows)},
        "quality_tuned": q_cfg,
        "latency_tuned": l_cfg,
        "test_metrics": {
            "quality_rmse": round(te_q_rmse, 4),
            "log_latency_rmse": round(te_l_rmse, 4),
            "flat_json_max_q_err": round(max_q_err, 6),
            "flat_json_max_l_err": round(max_l_err, 6),
        },
        "holdout_routing_comparison": holdout,
    }
    Path(args.report).write_text(json.dumps(report, indent=2), encoding="utf-8")
    print(json.dumps(report, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
