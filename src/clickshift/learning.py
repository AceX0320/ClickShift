"""ClickShift next-generation adaptive ML router (GBDT + R-STTS).

Architecture
------------
Replaces legacy speed-only LinUCB with a **two-layer hybrid quality-safe router**
built for zero extra runtime dependencies (pure Python + NumPy + ~57 KB flat-JSON
trees, 0 MB ML libraries inside the frozen EXE):

  Layer 1 — Frozen Offline LightGBM Base Predictors (``data/gbdt_priors.json``):
      Trained offline on zero-leakage cluster-grouped real document & image
      conversions. Predicts baseline quality ``q_base(x, arm) in [0, 1]`` and
      baseline winsorized log-latency ``l_base(x, arm)`` in <0.1 ms via an
      iterative flat-array tree walker.

  Layer 2 — Online Residual Safe Two-Head Discounted Thompson Sampling (R-STTS):
      * Quality residual head (``self.bandit``, DIM=10, cloud-sync compatible):
            r_q = q_obs - q_base(x, arm)
      * Log-latency residual head (``self.lat_bandit``, DIM=10):
            r_l = log(1 + min(elapsed_s, 10.0)) - l_base(x, arm)
      * Huber outlier downweighting + prior-anchored forgetting (gamma = 0.985)
        so a single 30-second Office COM hang never poisons learned weights.
      * BALLAST-style operational circuit breaker (F = 2 consecutive failures ->
        temporary 3-conversion cooldown before automatic recovery probe).
      * Defect-avoidance memory keyed by ``(pair, backend, content_tag)`` so
        backends that caused Arabic/RTL, missing-image, or corruption defects
        on a file class are penalized automatically on future matching files.
      * Safe epsilon-constraint selection (``LCB_q(x, arm) >= q_min = 0.80``):
        optimizes speed strictly inside the quality-safe frontier; when no arm
        clears ``q_min``, maximizes predicted quality (never sacrificing fidelity
        for a fast broken fallback).

Cold start & safety: the selector only *re-orders* candidate backends and never
removes fallbacks. Set ``CLICKSHIFT_DISABLE_ML=1`` to disable ML routing.
"""
# pyright: reportMissingImports=false, reportMissingModuleSource=false
from __future__ import annotations

import hashlib
import importlib
import itertools
import json
import math
import os
import sys
import threading
import time
from contextlib import contextmanager
from pathlib import Path
from typing import Any, Iterator, Optional, Sequence

if __package__ in (None, ""):
    sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
    __package__ = "clickshift"


def _opt_import(name: str) -> Any:
    try:
        return importlib.import_module(name)
    except Exception:  # pragma: no cover
        return None


np: Any = _opt_import("numpy")
_HAVE_NUMPY = np is not None

from .formats import IMAGE_EXTS

DIM = 10  # [bias, norm_log_bytes, is_large, depth, sin_h, cos_h,
          #  structure_density, media_ratio, complexity_proxy, interaction]

_HEADER_READ_BYTES = 32_768
_ASCII_BYTES = bytes(range(128))
_IMAGE_FEATURE_EXTS = IMAGE_EXTS | {"wmf", "emf"}
_LOG_1MB = math.log1p(1_048_576)
_LOG_150MB = math.log1p(150 * 1024 * 1024)

# Safe R-STTS constants
LATENCY_CAP_S = 10.0           # winsorize heavy-tail timeouts before log1p
HUBER_DELTA_Q = 0.35           # Huber threshold for quality residuals
HUBER_DELTA_L = 0.60           # Huber threshold for log-latency residuals
QUALITY_FLOOR_QMIN = 0.80      # epsilon-constraint safe quality floor
SPEED_LAMBDA = 0.12            # latency trade-off strictly inside safe set S_t
BREAKER_FAIL_LIMIT = 2         # consecutive crashes/timeouts before cooldown
BREAKER_COOLDOWN_STEPS = 3     # conversions to cool down before re-probing


def _size_latency_scale(src_size: Optional[int]) -> float:
    """Sub-linear MB scaling factor (1.0 up to 1 MiB, ~42.9x at 150 MiB)."""
    if src_size is None or src_size <= 1_048_576:
        return 1.0
    return max(1.0, (float(src_size) / 1_048_576.0) ** 0.75)


def _probe_content_signals(src: Path, ext: str, size: int, lb: float) -> tuple[float, float, float, float, float, float]:
    """Fast (<0.5 ms) header+tail probe returning:
    ``(struct_density, media_ratio, complexity, has_arabic, is_scanned_pdf, log_pages_proxy)``.
    """
    struct_density = min(lb / 19.0, 1.0)
    media_ratio = 0.0
    complexity = 0.0
    has_arabic = 0.0
    is_scanned_pdf = 0.0
    log_pages_proxy = struct_density * 4.0
    if size <= 0:
        return struct_density, media_ratio, complexity, has_arabic, is_scanned_pdf, log_pages_proxy
    tail = b""
    try:
        with open(src, "rb") as fh:
            head = fh.read(_HEADER_READ_BYTES)
            if size > _HEADER_READ_BYTES:
                tail_off = max(_HEADER_READ_BYTES, size - _HEADER_READ_BYTES)
                fh.seek(tail_off)
                tail = fh.read(_HEADER_READ_BYTES)
    except OSError:
        return struct_density, media_ratio, complexity, has_arabic, is_scanned_pdf, log_pages_proxy

    if not head:
        return struct_density, media_ratio, complexity, has_arabic, is_scanned_pdf, log_pages_proxy
    sample = head if not tail else (head + b"\n" + tail)

    # Fast UTF-8 Arabic byte-pair probe (U+0600..U+06FF encodes as 0xD8..0xDB followed by 0x80..0xBF)
    if (sample.count(b"\xd8") + sample.count(b"\xd9")) >= 12:
        has_arabic = 1.0

    if ext == "pdf" or head.startswith(b"%PDF"):
        pages = sample.count(b"/Type /Page") + sample.count(b"/Type/Page")
        fonts = sample.count(b"/Font")
        images = sample.count(b"/Subtype /Image") + sample.count(b"/Subtype/Image") + sample.count(b"/Image")
        tables_or_forms = sample.count(b"/AcroForm") + sample.count(b"/StructTreeRoot")
        struct_density = min((pages * 0.15) + (lb / 20.0), 1.0)
        total_markers = max(fonts + images, 1)
        media_ratio = min(images / total_markers, 1.0) if images else 0.0
        complexity = min((fonts * 0.05) + (tables_or_forms * 0.25) + (0.3 if b"/Encrypt" in sample else 0.0), 1.0)
        if images > 0 and fonts == 0:
            is_scanned_pdf = 1.0
        log_pages_proxy = math.log1p(max(pages, 1)) if pages > 0 else struct_density * 4.0
    elif head.startswith(b"PK\x03\x04"):  # OOXML (.docx/.xlsx/.pptx/.odt) or .epub
        entries = head.count(b"PK\x03\x04") + tail.count(b"PK\x01\x02")
        media_hits = (
            sample.count(b"media/")
            + sample.count(b"Pictures/")
            + sample.count(b".png")
            + sample.count(b".jpg")
            + sample.count(b".jpeg")
        )
        xml_hits = sample.count(b".xml") + sample.count(b".xhtml")
        struct_density = min(entries / 40.0, 1.0)
        media_ratio = min(media_hits / max(entries, 1), 1.0)
        complexity = min((xml_hits / 30.0) + (0.25 if b"embeddings" in sample or b"charts" in sample else 0.0), 1.0)
        slides = sample.count(b"ppt/slides/slide")
        log_pages_proxy = math.log1p(slides) if slides > 0 else struct_density * 3.0
    elif ext in _IMAGE_FEATURE_EXTS:
        struct_density = min(lb / 19.0, 1.0)
        media_ratio = 1.0
        complexity = min(max(lb - 11.5, 0.0) / 7.4, 1.0)
        log_pages_proxy = 0.0
    else:
        lines = sample.count(b"\n")
        md_or_tags = sample.count(b"<table") + sample.count(b"```") + sample.count(b"|") + sample.count(b"# ")
        struct_density = min(lines / 500.0, 1.0)
        head4k = head[:4096]
        non_ascii = len(head4k.translate(None, _ASCII_BYTES))
        media_ratio = min(non_ascii / max(len(head4k), 1), 1.0)
        complexity = min(md_or_tags / 40.0, 1.0)
        log_pages_proxy = math.log1p(max(1, lines // 45))

    return (
        float(struct_density),
        float(media_ratio),
        float(complexity),
        float(has_arabic),
        float(is_scanned_pdf),
        float(log_pages_proxy),
    )


def _probe_content_features(src: Path, ext: str, size: int, lb: float) -> tuple[float, float, float]:
    sd, mr, cx, _, _, _ = _probe_content_signals(src, ext, size, lb)
    return sd, mr, cx


def _features_and_meta(src: Path, dst_ext: str, src_size: Optional[int] = None) -> tuple[list[float], dict[str, float]]:
    if src_size is None:
        try:
            size = src.stat().st_size
        except OSError:
            size = 0
    else:
        size = src_size
    lb = math.log1p(max(size, 0))
    norm_lb = min(lb / 20.0, 1.5)
    is_large = (
        0.0
        if size <= 1_048_576
        else min(1.0, (lb - _LOG_1MB) / (_LOG_150MB - _LOG_1MB))
    )
    depth = min(len(src.parts), 12) / 12.0
    lt = time.localtime()
    h = lt.tm_hour + lt.tm_min / 60.0
    sin_h, cos_h = math.sin(2 * math.pi * h / 24), math.cos(2 * math.pi * h / 24)
    s = src.suffix.lstrip(".").lower()
    struct_density, media_ratio, complexity, has_arabic, is_scanned_pdf, log_pages = _probe_content_signals(
        src, s, size, lb
    )
    interaction = struct_density * media_ratio
    vec = [
        1.0,
        norm_lb,
        is_large,
        depth,
        sin_h,
        cos_h,
        struct_density,
        media_ratio,
        complexity,
        interaction,
    ]
    meta = {
        "has_arabic": has_arabic,
        "is_scanned_pdf": is_scanned_pdf,
        "log_pages_proxy": log_pages,
    }
    return vec, meta


def _features(src: Path, dst_ext: str, src_size: Optional[int] = None) -> list[float]:
    vec, _ = _features_and_meta(src, dst_ext, src_size=src_size)
    return vec


# --------------------------------------------------------------------------- #
#  Layer 1: Zero-dependency Flat-JSON GBDT Prior Evaluator (<0.1 ms/call)
# --------------------------------------------------------------------------- #

class _FlatGbdtPriors:
    """Evaluates exported LightGBM flat-array JSON trees in pure Python (0 ML deps)."""

    def __init__(self, payload: Optional[dict[str, Any]] = None) -> None:
        self.loaded = False
        self.model_version = "none"
        self.vocab: dict[str, dict[str, int]] = {"src_ext": {}, "dst_ext": {}, "backend": {}, "pair": {}}
        self.q_trees: list[dict[str, list[Any]]] = []
        self.l_trees: list[dict[str, list[Any]]] = []
        self.arm_priors: dict[str, dict[str, float]] = {}
        if isinstance(payload, dict):
            self._init_from_dict(payload)

    def _init_from_dict(self, data: dict[str, Any]) -> None:
        try:
            self.model_version = str(data.get("model_version") or "gbdt-rstts")
            v = data.get("vocab") or {}
            for k in ("src_ext", "dst_ext", "backend", "pair"):
                self.vocab[k] = {str(kk): int(vv) for kk, vv in (v.get(k) or {}).items()}
            self.q_trees = list((data.get("quality_model") or {}).get("trees") or ())
            self.l_trees = list((data.get("latency_model") or {}).get("trees") or ())
            self.arm_priors = dict(data.get("arm_priors") or {})
            self.loaded = bool(self.q_trees and self.l_trees)
        except Exception:
            self.loaded = False

    @staticmethod
    def _eval_trees(trees: list[dict[str, list[Any]]], z: Sequence[float]) -> float:
        total = 0.0
        for tr in trees:
            f = tr["f"]
            t = tr["t"]
            l_arr = tr["l"]
            r_arr = tr["r"]
            idx = 0
            while f[idx] >= 0:
                idx = l_arr[idx] if z[f[idx]] <= t[idx] else r_arr[idx]
            total += t[idx]
        return total

    def has_arm(self, pair_key: str, backend: str) -> bool:
        return self.loaded and (f"{pair_key}|{backend}" in self.arm_priors)

    def predict(
        self,
        x10: Sequence[float],
        src_ext: str,
        dst_ext: str,
        backend: str,
        meta: Optional[dict[str, float]] = None,
        static_weight: int = 70,
    ) -> tuple[float, float]:
        """Return ``(q_base in [0, 1], l_base_log1p_sec)``."""
        pair_key = f"{src_ext}>{dst_ext}"
        arm = f"{pair_key}|{backend}"
        if not self.loaded or arm not in self.arm_priors:
            # Cold-start prior for unseen/test custom routes: neutral quality above q_min, static weight breaks ties
            q_cold = max(0.82, min(0.94, 0.82 + (float(static_weight) / 100.0) * 0.10))
            return q_cold, 0.45
        m = meta or {}
        z = (
            float(x10[0]), float(x10[1]), float(x10[2]), float(x10[3]), float(x10[4]),
            float(x10[5]), float(x10[6]), float(x10[7]), float(x10[8]), float(x10[9]),
            float(self.vocab["src_ext"].get(src_ext, 0)),
            float(self.vocab["dst_ext"].get(dst_ext, 0)),
            float(self.vocab["backend"].get(backend, 0)),
            float(self.vocab["pair"].get(pair_key, 0)),
            float(m.get("has_arabic", 0.0)),
            float(m.get("is_scanned_pdf", 0.0)),
            float(m.get("log_pages_proxy", float(x10[6]) * 4.0)),
        )
        q_raw = self._eval_trees(self.q_trees, z)
        l_raw = self._eval_trees(self.l_trees, z)
        return max(0.0, min(1.0, float(q_raw))), max(0.0, min(3.5, float(l_raw)))


_GBDT_PRIORS_CACHE: Optional[_FlatGbdtPriors] = None
_GBDT_PRIORS_LOCK = threading.Lock()


def load_gbdt_priors(custom_path: Optional[Path] = None) -> _FlatGbdtPriors:
    """Load bundled flat-JSON GBDT priors once (works in source tree and PyInstaller EXE)."""
    global _GBDT_PRIORS_CACHE
    if custom_path is not None:
        try:
            return _FlatGbdtPriors(json.loads(custom_path.read_text(encoding="utf-8")))
        except Exception:
            return _FlatGbdtPriors(None)
    with _GBDT_PRIORS_LOCK:
        if _GBDT_PRIORS_CACHE is not None:
            return _GBDT_PRIORS_CACHE
        candidates: list[Path] = [Path(__file__).resolve().parent / "data" / "gbdt_priors.json"]
        meipass = getattr(sys, "_MEIPASS", None)
        if meipass:
            candidates.insert(0, Path(meipass) / "clickshift" / "data" / "gbdt_priors.json")
        for cand in candidates:
            if cand.is_file():
                try:
                    _GBDT_PRIORS_CACHE = _FlatGbdtPriors(json.loads(cand.read_text(encoding="utf-8")))
                    return _GBDT_PRIORS_CACHE
                except Exception:
                    continue
        _GBDT_PRIORS_CACHE = _FlatGbdtPriors(None)
        return _GBDT_PRIORS_CACHE


# --------------------------------------------------------------------------- #
#  Layer 2: Bayesian Ridge Residual Head (Sherman-Morrison + Prior-Anchored Gamma)
# --------------------------------------------------------------------------- #

class _LinearBandit:
    """Per-arm Bayesian ridge regression head with O(d^2) Sherman-Morrison inverse,
    Huber-weighted updates, and prior-anchored exponential discounting.
    """

    def __init__(self, dim: int = DIM, alpha: float = 0.85, ridge: float = 8.0,
                 gamma: float = 0.985) -> None:
        self.dim = dim
        self.alpha = alpha
        self.ridge = ridge
        self.gamma = gamma
        self.A: dict[str, Any] = {}      # arm -> precision/covariance accumulator
        self.A_inv: dict[str, Any] = {}  # arm -> cached inverse of A
        self.b: dict[str, Any] = {}      # arm -> weighted target vector
        self.n: dict[str, int] = {}
        self._total_samples = 0
        self._ridge_I = np.eye(self.dim) * self.ridge
        self._inv_ridge_I = np.eye(self.dim) * (1.0 / self.ridge)
        self._mature_prior_I = (1.0 - self.gamma) * self._ridge_I
        self._lock = threading.Lock()

    def _ensure(self, arm: str) -> None:
        if arm not in self.A:
            self.A[arm] = self._ridge_I.copy()
            self.A_inv[arm] = self._inv_ridge_I.copy()
            self.b[arm] = np.zeros(self.dim)
            self.n[arm] = 0
        elif arm not in self.A_inv:
            self.A_inv[arm] = np.linalg.inv(self.A[arm])

    def _mean_and_std_unlocked(self, arm: str, x: Any) -> tuple[float, float]:
        self._ensure(arm)
        A_inv = self.A_inv[arm]
        theta = A_inv @ self.b[arm]
        mean = float(theta @ x)
        var = max(float(x @ A_inv @ x), 0.0)
        return mean, math.sqrt(var)

    def _score_unlocked(self, arm: str, x: Any) -> float:
        mean, std = self._mean_and_std_unlocked(arm, x)
        return mean + self.alpha * std

    def predict_mean_std(self, arm: str, x: Any) -> tuple[float, float, int]:
        with self._lock:
            n = self.n.get(arm, 0)
            if n == 0 and arm not in self.A:
                std0 = math.sqrt(max(float(x @ (self._inv_ridge_I @ x)), 0.0))
                return 0.0, std0, 0
            mean, std = self._mean_and_std_unlocked(arm, x)
            return mean, std, n

    def score(self, arm: str, x: Any) -> float:
        with self._lock:
            return self._score_unlocked(arm, x)

    def total_samples(self) -> int:
        with self._lock:
            return self._total_samples

    def rank_routes(self, pair_key: str, x: Any, routes: list, min_trust: int) -> tuple[list, dict[str, float], int]:
        scored = []
        scores: dict[str, float] = {}
        with self._lock:
            total = self._total_samples
            for pos, r in enumerate(routes):
                arm = f"{pair_key}|{r.name}"
                n = self.n.get(arm, 0)
                if n >= min_trust:
                    s = self._score_unlocked(arm, x)
                else:
                    s = (r.weight / 100.0) * 0.35 + (self._score_unlocked(arm, x) if n else 0.0)
                    s += 0.05 * (min_trust - n) / min_trust
                scores[r.name] = s
                scored.append((-s, -r.weight, pos, r))
        scored.sort(key=lambda t: (t[0], t[1], t[2]))
        return [t[3] for t in scored], scores, total

    def update(self, arm: str, x: Any, reward: float, weight: float = 1.0) -> None:
        w = max(0.05, min(1.0, float(weight)))
        with self._lock:
            self._ensure(arm)
            if self.n[arm] >= 50 and 0.9 < self.gamma < 1.0:
                g = self.gamma
                self.A[arm] = g * self.A[arm] + self._mature_prior_I + w * np.outer(x, x)
                self.b[arm] = g * self.b[arm] + (w * reward) * x
                self.A_inv[arm] = np.linalg.inv(self.A[arm])
            else:
                self.A[arm] += w * np.outer(x, x)
                self.b[arm] += (w * reward) * x
                # Sherman-Morrison rank-1 update: (A + w x x^T)^-1
                A_inv = self.A_inv[arm]
                Ax = A_inv @ x
                denom = 1.0 + w * float(x @ Ax)
                if denom > 1e-9:
                    self.A_inv[arm] = A_inv - (w * np.outer(Ax, Ax)) / denom
                else:
                    self.A_inv[arm] = np.linalg.inv(self.A[arm])
            self.n[arm] += 1
            self._total_samples += 1

    def export(self) -> dict:
        with self._lock:
            return {a: {"A": self.A[a].tolist(), "b": self.b[a].tolist(), "n": self.n[a]}
                    for a in self.A}

    MAX_SAMPLES_PER_ARM = 1_000_000   # hard cap: blocks "poison-by-count" attacks

    def import_state(self, state: dict) -> None:
        """Import remote arm state with strict validation (security boundary)."""
        if not isinstance(state, dict):
            return
        with self._lock:
            for a, s in itertools.islice(state.items(), 512):
                try:
                    if not isinstance(a, str) or len(a) > 128 or not isinstance(s, dict):
                        continue
                    A = np.array(s["A"], dtype=float)
                    b = np.array(s["b"], dtype=float)
                    n = int(s.get("n", 0))
                    d = self.dim
                    ok = (A.shape == (d, d) and b.shape == (d,)
                          and np.all(np.isfinite(A)) and np.all(np.isfinite(b))
                          and 0 <= n <= self.MAX_SAMPLES_PER_ARM
                          and np.allclose(A, A.T)
                          and np.linalg.eigvalsh(A).min() > -1e-6)
                    if not ok:
                        continue
                    self.A[a] = A
                    try:
                        self.A_inv[a] = np.linalg.inv(A)
                    except np.linalg.LinAlgError:
                        self.A_inv[a] = np.linalg.pinv(A)
                    self.b[a] = b
                    self.n[a] = min(n, self.MAX_SAMPLES_PER_ARM)
                except Exception:
                    continue
            self._total_samples = sum(self.n.values())


# --------------------------------------------------------------------------- #
#  Public Hybrid GBDT + R-STTS Selector used by the engine
# --------------------------------------------------------------------------- #

class BanditSelector:
    """Quality-safe hybrid GBDT + Residual Safe Two-Head Discounted TS router."""

    MIN_SAMPLES_TO_TRUST = 4
    supports_quality_feedback = True

    def __init__(self, history_file: Optional[Path] = None, priors_path: Optional[Path] = None) -> None:
        if not _HAVE_NUMPY:
            raise RuntimeError("numpy required for ML selector")
        self.data_dir = (history_file or Path.home() / ".clickshift" / "history.jsonl").parent
        self.data_dir.mkdir(parents=True, exist_ok=True)
        self.history_file = self.data_dir / "history.jsonl"
        self.state_file = self.data_dir / "bandit.json"
        self.priors: _FlatGbdtPriors = load_gbdt_priors(priors_path)
        self.median_ms: dict[str, float] = {}
        self.local_median_ms: dict[str, float] = {}
        # Quality residual head (cloud-synced, backward-compatible with v1 cloud pool)
        self.bandit = _LinearBandit(alpha=0.85, ridge=8.0, gamma=0.985)
        self.local_bandit = _LinearBandit(alpha=0.85, ridge=8.0, gamma=0.985)
        # Winsorized log-latency residual head (adapts to this PC's CPU & Office COM speed)
        self.lat_bandit = _LinearBandit(alpha=0.50, ridge=8.0, gamma=0.985)
        # BALLAST operational circuit breaker: arm -> {"fails": int, "cooldown": int}
        self.breaker: dict[str, dict[str, int]] = {}
        # Permanent defect-avoidance memory: "pair|backend|tag" -> decayed penalty count
        self.defect_memory: dict[str, float] = {}
        self.cloud: Any = None
        self._rng = np.random.default_rng()
        self._io_lock = threading.Lock()
        self._defer_save_depth = 0
        self._dirty = False
        self._last_meta_cache: dict[str, dict[str, float]] = {}
        self._last_propensity: dict[str, float] = {}
        self._load_state()

    @contextmanager
    def batch_persistence(self) -> Iterator[None]:
        """Coalesce bandit.json writes across a multi-file batch, flushing on exit."""
        with self._io_lock:
            self._defer_save_depth += 1
        try:
            yield
        finally:
            should_save = False
            with self._io_lock:
                self._defer_save_depth = max(0, self._defer_save_depth - 1)
                if self._defer_save_depth == 0 and self._dirty:
                    should_save = True
            if should_save:
                self._save_state()

    def attach_cloud(self, cloud: Any) -> None:
        self.cloud = cloud

    # -- persistence -------------------------------------------------------- #
    def _load_state(self) -> None:
        try:
            st = json.loads(self.state_file.read_text(encoding="utf-8"))
            self.bandit.import_state(st.get("bandit", {}))
            self.median_ms = st.get("median_ms", {})
            if isinstance(st.get("local_bandit"), dict):
                self.local_bandit.import_state(st["local_bandit"])
                self.local_median_ms = st.get("local_median_ms", {})
            else:
                self.local_bandit.import_state(st.get("bandit", {}))
                self.local_median_ms = dict(self.median_ms)
            if isinstance(st.get("lat_bandit"), dict):
                self.lat_bandit.import_state(st["lat_bandit"])
            if isinstance(st.get("breaker"), dict):
                for k, v in itertools.islice(st["breaker"].items(), 512):
                    if isinstance(k, str) and isinstance(v, dict):
                        self.breaker[k] = {
                            "fails": max(0, int(v.get("fails", 0))),
                            "cooldown": max(0, min(20, int(v.get("cooldown", 0)))),
                        }
            if isinstance(st.get("defect_memory"), dict):
                for k, v in itertools.islice(st["defect_memory"].items(), 1024):
                    if isinstance(k, str):
                        try:
                            fv = float(v)
                            if math.isfinite(fv) and 0.0 <= fv <= 100.0:
                                self.defect_memory[k] = fv
                        except (TypeError, ValueError):
                            pass
        except FileNotFoundError:
            pass
        except Exception:
            pass

    def _save_state(self) -> None:
        with self._io_lock:
            tmp = self.state_file.with_suffix(f".{threading.get_ident()}.tmp")
            try:
                tmp.write_text(
                    json.dumps({
                        "schema_version": 2,
                        "model_version": self.priors.model_version,
                        "bandit": self.bandit.export(),
                        "median_ms": dict(self.median_ms),
                        "local_bandit": self.local_bandit.export(),
                        "local_median_ms": dict(self.local_median_ms),
                        "lat_bandit": self.lat_bandit.export(),
                        "breaker": dict(self.breaker),
                        "defect_memory": dict(self.defect_memory),
                    }),
                    encoding="utf-8",
                )
                tmp.replace(self.state_file)
                self._dirty = False
            except Exception:
                try:
                    tmp.unlink(missing_ok=True)
                except Exception:
                    pass

    def export_local_payload(self) -> tuple[dict[str, Any], dict[str, float]]:
        return self.local_bandit.export(), dict(self.local_median_ms)

    def merge_remote_state(
        self,
        remote_bandit: dict[str, Any],
        remote_medians: Optional[dict[str, Any]] = None,
        max_prior_samples: int = 24,
    ) -> int:
        if not isinstance(remote_bandit, dict):
            return 0
        tmp = _LinearBandit(
            dim=self.bandit.dim,
            alpha=self.bandit.alpha,
            ridge=self.bandit.ridge,
            gamma=self.bandit.gamma,
        )
        tmp.import_state(remote_bandit)
        ridge_I = self.bandit._ridge_I
        combined: dict[str, Any] = {}
        with self.local_bandit._lock:
            loc_A = {k: v.copy() for k, v in self.local_bandit.A.items()}
            loc_b = {k: v.copy() for k, v in self.local_bandit.b.items()}
            loc_n = dict(self.local_bandit.n)
        for arm in set(tmp.A) | set(loc_A):
            has_rem = arm in tmp.A
            has_loc = arm in loc_A
            if has_rem:
                n_r = tmp.n[arm]
                if max_prior_samples > 0 and n_r > max_prior_samples:
                    scale = max_prior_samples / float(n_r)
                    A_r = (1.0 - scale) * ridge_I + scale * tmp.A[arm]
                    b_r = tmp.b[arm] * scale
                    eff_n_r = max_prior_samples
                else:
                    A_r = tmp.A[arm]
                    b_r = tmp.b[arm]
                    eff_n_r = n_r
            else:
                A_r = ridge_I
                b_r = np.zeros(self.bandit.dim)
                eff_n_r = 0
            if has_loc:
                dA_l = loc_A[arm] - ridge_I
                db_l = loc_b[arm]
                n_l = loc_n[arm]
            else:
                dA_l = np.zeros_like(ridge_I)
                db_l = np.zeros(self.bandit.dim)
                n_l = 0
            M = 0.5 * ((A_r + dA_l) + (A_r + dA_l).T)
            if np.linalg.eigvalsh(M).min() <= 1e-6:
                M = loc_A[arm] if has_loc else A_r
                b_vec = loc_b[arm] if has_loc else b_r
                n_tot = n_l if has_loc else eff_n_r
            else:
                b_vec = b_r + db_l
                n_tot = min(self.bandit.MAX_SAMPLES_PER_ARM, eff_n_r + n_l)
            combined[arm] = {"A": M.tolist(), "b": b_vec.tolist(), "n": n_tot}
        if combined:
            self.bandit.import_state(combined)
        if isinstance(remote_medians, dict):
            with self._io_lock:
                for pair, ms in itertools.islice(remote_medians.items(), 2048):
                    try:
                        ms_val = float(ms)
                    except (TypeError, ValueError):
                        continue
                    if not (0.0 < ms_val <= 3_600_000.0):
                        continue
                    cur = self.median_ms.get(pair)
                    if cur is None or ms_val < cur:
                        self.median_ms[pair] = ms_val
        self._save_state()
        return len(tmp.A)

    # -- Context helpers ----------------------------------------------------- #
    def _context_tag(self, meta: Optional[dict[str, float]]) -> str:
        if not meta:
            return "std"
        if meta.get("has_arabic", 0.0) >= 0.5:
            return "ar"
        if meta.get("is_scanned_pdf", 0.0) >= 0.5:
            return "scan"
        return "std"

    def extract_features(self, src: Path, dst_ext: str, src_size: Optional[int] = None) -> Any:
        vec, meta = _features_and_meta(src, dst_ext, src_size=src_size)
        cache_key = f"{src}|{dst_ext.lstrip('.').lower()}"
        if len(self._last_meta_cache) > 256:
            self._last_meta_cache.clear()
        self._last_meta_cache[cache_key] = meta
        return np.array(vec, dtype=float)

    def _get_meta(self, src: Path, dst_ext: str, src_size: Optional[int] = None) -> dict[str, float]:
        cache_key = f"{src}|{dst_ext.lstrip('.').lower()}"
        cached = self._last_meta_cache.get(cache_key)
        if cached is not None:
            return cached
        _, meta = _features_and_meta(src, dst_ext, src_size=src_size)
        return meta

    # -- Safe Two-Head Residual Thompson Sampling Ranking -------------------- #
    def rank(self, src: Path, dst_ext: str, routes: list,
             features: Optional[Any] = None, src_size: Optional[int] = None) -> list:
        ranked, _ = self.rank_debug(src, dst_ext, routes, features=features, src_size=src_size)
        return ranked

    def rank_debug(self, src: Path, dst_ext: str, routes: list,
                   features: Optional[Any] = None, src_size: Optional[int] = None) -> tuple[list, dict]:
        """Rank routes using Hybrid GBDT + Safe Two-Head Discounted TS (never drops fallbacks)."""
        if len(routes) <= 1:
            return routes, {
                "enabled": True,
                "model_version": self.priors.model_version,
                "scores": {},
                "order_after": [r.name for r in routes],
                "history_samples": self.bandit.total_samples(),
            }
        x = features if features is not None else self.extract_features(src, dst_ext, src_size=src_size)
        meta = self._get_meta(src, dst_ext, src_size=src_size)
        s_ext = src.suffix.lstrip(".").lower()
        d_ext = dst_ext.lstrip(".").lower()
        pair_key = f"{s_ext}>{d_ext}"
        ctx_tag = self._context_tag(meta)
        x_list = [float(v) for v in x]

        # Decrement active cooldown ticks on arms for this pair so tripped arms recover automatically
        cooled_arms: set[str] = set()
        with self._io_lock:
            for r in routes:
                arm = f"{pair_key}|{r.name}"
                br = self.breaker.get(arm)
                if br and br.get("cooldown", 0) > 0:
                    cooled_arms.add(r.name)
                    br["cooldown"] = max(0, br["cooldown"] - 1)

        # Evaluate each candidate arm across Layer 1 (GBDT) + Layer 2 (Residual TS + Defect Memory)
        arm_evals: list[dict[str, Any]] = []
        for pos, r in enumerate(routes):
            arm = f"{pair_key}|{r.name}"
            q_base, l_base = self.priors.predict(x_list, s_ext, d_ext, r.name, meta=meta, static_weight=r.weight)
            rq_mean, rq_std, n_q = self.bandit.predict_mean_std(arm, x)
            rl_mean, rl_std, n_l = self.lat_bandit.predict_mean_std(arm, x)

            # Defect-avoidance memory penalty for this exact (pair, backend, content_tag)
            def_pen = min(0.35, 0.12 * self.defect_memory.get(f"{arm}|{ctx_tag}", 0.0))

            # Posterior quality & log-latency means (shrink uncertainty smoothly as n grows)
            q_mean = max(0.0, min(1.0, q_base + rq_mean - def_pen))
            q_sigma = min(0.25, 0.22 * rq_std) if n_q > 0 else 0.06
            l_mean = max(0.0, l_base + rl_mean)
            l_sigma = min(0.50, 0.30 * rl_std) if n_l > 0 else 0.15

            # Conservative quality LCB for epsilon-constraint safe frontier S_t
            lcb_q = max(0.0, min(1.0, q_mean - 0.85 * q_sigma))

            # Thompson sample (small exploration jitter bounded so safe ordering stays stable)
            q_samp = max(0.0, min(1.0, float(q_mean + self._rng.normal(0.0, q_sigma * 0.35))))
            l_samp = max(0.0, float(l_mean + self._rng.normal(0.0, l_sigma * 0.25)))

            # Hard Layer-0 eligibility guard: strongly demote pdf2docx on Arabic or scanned PDFs
            elig_pen = 0.0
            if r.name == "pdf2docx" and s_ext == "pdf" and (meta.get("has_arabic", 0.0) >= 0.5 or meta.get("is_scanned_pdf", 0.0) >= 0.5):
                elig_pen = 0.60
                lcb_q = max(0.0, lcb_q - 0.60)
                q_samp = max(0.0, q_samp - 0.60)

            in_cooldown = r.name in cooled_arms
            is_safe = (not in_cooldown) and (lcb_q >= QUALITY_FLOOR_QMIN)
            arm_evals.append({
                "route": r,
                "pos": pos,
                "arm": arm,
                "q_base": q_base,
                "q_mean": q_mean,
                "lcb_q": lcb_q,
                "q_samp": q_samp,
                "l_mean": l_mean,
                "l_samp": l_samp,
                "is_safe": is_safe,
                "in_cooldown": in_cooldown,
                "elig_pen": elig_pen,
                "n": n_q,
            })

        # Safe epsilon-constraint objective:
        # 1. Non-cooldown arms clearing LCB_q >= q_min optimize (q_samp - SPEED_LAMBDA * l_samp)
        # 2. Unsafe non-cooldown arms fall below safe set and sort strictly by quality q_samp
        # 3. Cooldown arms sit last as emergency fallbacks
        scores_out: dict[str, float] = {}
        util_vals: list[float] = []
        for ev in arm_evals:
            r = ev["route"]
            if ev["in_cooldown"]:
                tier = 2
                util = ev["q_samp"] - 1.0
            elif ev["is_safe"]:
                tier = 0
                util = ev["q_samp"] - SPEED_LAMBDA * ev["l_samp"] + (r.weight / 100.0) * 0.02
            else:
                tier = 1
                util = ev["q_samp"] - 0.02 * ev["l_samp"]
            ev["tier"] = tier
            ev["util"] = util
            scores_out[r.name] = round(float(util), 4)
            util_vals.append(util)

        arm_evals.sort(key=lambda ev: (ev["tier"], -ev["util"], -ev["route"].weight, ev["pos"]))
        ranked = [ev["route"] for ev in arm_evals]

        # Estimate softmax selection propensity for off-policy evaluation logging
        max_u = max(util_vals)
        exps = [math.exp(max(-20.0, min(0.0, (ev["util"] - max_u) * 8.0))) for ev in arm_evals]
        prop_top = exps[0] / max(sum(exps), 1e-9)
        self._last_propensity[f"{pair_key}|{ranked[0].name}"] = round(float(prop_top), 4)

        info = {
            "enabled": True,
            "model_version": self.priors.model_version,
            "scores": scores_out,
            "safe_arms": [ev["route"].name for ev in arm_evals if ev["is_safe"]],
            "cooldown_arms": sorted(cooled_arms),
            "order_after": [r.name for r in ranked],
            "propensity": round(float(prop_top), 4),
            "history_samples": self.bandit.total_samples(),
        }
        return ranked, info

    def _compact_history_unlocked(self) -> None:
        tmp = self.history_file.with_suffix(f".hist.{threading.get_ident()}.tmp")
        try:
            with open(self.history_file, "rb") as fh:
                fh.seek(0, os.SEEK_END)
                end_pos = fh.tell()
                tail_bytes = min(end_pos, 600_000)
                fh.seek(end_pos - tail_bytes)
                raw = fh.read(tail_bytes)
            if end_pos > tail_bytes:
                nl = raw.find(b"\n")
                if nl != -1:
                    raw = raw[nl + 1:]
            lines = raw.decode("utf-8", errors="replace").splitlines()[-3000:]
            tmp.write_text("\n".join(lines) + ("\n" if lines else ""), encoding="utf-8")
            tmp.replace(self.history_file)
        except Exception:
            try:
                tmp.unlink(missing_ok=True)
            except Exception:
                pass

    def record(
        self,
        src: Path,
        dst_ext: str,
        backend: str,
        elapsed_ms: float,
        ok: bool,
        features: Optional[Any] = None,
        src_size: Optional[int] = None,
        quality_score: Optional[float] = None,
        defects: Optional[Sequence[str]] = None,
    ) -> None:
        s_ext = src.suffix.lstrip(".").lower()
        d_ext = dst_ext.lstrip(".").lower()
        pair_key = f"{s_ext}>{d_ext}"
        arm = f"{pair_key}|{backend}"
        if src_size is None:
            try:
                eff_size: Optional[int] = src.stat().st_size
            except OSError:
                eff_size = None
        else:
            eff_size = src_size
        x = features if features is not None else self.extract_features(src, dst_ext, src_size=eff_size)
        meta = self._get_meta(src, dst_ext, src_size=eff_size)
        ctx_tag = self._context_tag(meta)
        x_list = [float(v) for v in x]

        # 1. Layer-1 baseline prediction
        q_base, l_base = self.priors.predict(x_list, s_ext, d_ext, backend, meta=meta)

        # 2. Observed quality & winsorized log-latency (immune to 30s hang explosions!)
        if quality_score is not None:
            q_obs = max(0.0, min(1.0, float(quality_score)))
        else:
            q_obs = 1.0 if ok else 0.0
        norm_ms = max(elapsed_ms, 1.0) / _size_latency_scale(eff_size)
        sec_wins = min(max(norm_ms / 1000.0, 0.001), LATENCY_CAP_S)
        l_obs = math.log1p(sec_wins)

        # 3. Residuals + Huber outlier downweighting
        r_q = q_obs - q_base
        r_l = l_obs - l_base
        w_q = 1.0 if abs(r_q) <= HUBER_DELTA_Q else max(0.20, HUBER_DELTA_Q / abs(r_q))
        w_l = 1.0 if abs(r_l) <= HUBER_DELTA_L else max(0.20, HUBER_DELTA_L / abs(r_l))
        # Extra hang guard: a single transient timeout (>10s failure) gets low weight on quality head
        is_timeout_hang = (not ok) and (elapsed_ms >= 10_000.0)
        if is_timeout_hang:
            w_q = min(w_q, 0.25)

        self.bandit.update(arm, x, float(r_q), weight=w_q)
        self.local_bandit.update(arm, x, float(r_q), weight=w_q)
        if ok or is_timeout_hang:
            self.lat_bandit.update(arm, x, float(r_l), weight=w_l)

        # 4. BALLAST operational circuit breaker + defect-avoidance memory
        def_list = list(defects or ())
        with self._io_lock:
            br = self.breaker.setdefault(arm, {"fails": 0, "cooldown": 0})
            if ok:
                br["fails"] = 0
                br["cooldown"] = 0
                # Gentle recovery on defect memory when backend succeeds cleanly
                dm_key = f"{arm}|{ctx_tag}"
                if dm_key in self.defect_memory:
                    self.defect_memory[dm_key] = max(0.0, round(self.defect_memory[dm_key] * 0.85 - 0.1, 4))
                    if self.defect_memory[dm_key] <= 0.0:
                        self.defect_memory.pop(dm_key, None)
            else:
                br["fails"] = int(br.get("fails", 0)) + 1
                if br["fails"] >= BREAKER_FAIL_LIMIT:
                    br["cooldown"] = BREAKER_COOLDOWN_STEPS
                    br["fails"] = 0
                # Record quality defect in defect-avoidance memory (separate from transient hangs)
                if not is_timeout_hang and def_list:
                    dm_key = f"{arm}|{ctx_tag}"
                    inc = 1.5 if any(d in ("ARABIC_RTL_CORRUPT", "MOJIBAKE_CORRUPTION", "EMPTY_TEXT", "CORRUPT_CONTAINER", "NULL_BYTE_CORRUPTION") for d in def_list) else 0.75
                    self.defect_memory[dm_key] = min(10.0, round(self.defect_memory.get(dm_key, 0.0) + inc, 4))

            if ok:
                prev = self.median_ms.get(pair_key)
                self.median_ms[pair_key] = norm_ms if prev is None else prev * 0.7 + norm_ms * 0.3
                prev_loc = self.local_median_ms.get(pair_key)
                self.local_median_ms[pair_key] = (
                    norm_ms if prev_loc is None else prev_loc * 0.7 + norm_ms * 0.3
                )

        # Opportunistic async cloud sync (never blocks conversion)
        try:
            if self.cloud is not None and self.cloud.enabled():
                self.cloud._schedule_now()
        except Exception:
            pass

        file_tag = f"{hashlib.sha256(src.name.encode('utf-8', 'replace')).hexdigest()[:12]}{src.suffix.lower()}"
        entry = {
            "pair": pair_key,
            "arm": arm,
            "ms": round(elapsed_ms, 1),
            "ok": ok,
            "quality": round(q_obs, 4),
            "reward": round(r_q, 4),
            "defects": def_list[:6],
            "propensity": self._last_propensity.get(arm, 1.0),
            "model_ver": self.priors.model_version,
            "file": file_tag,
            "t": time.time(),
        }
        defer = False
        with self._io_lock:
            self._dirty = True
            defer = self._defer_save_depth > 0
            try:
                with open(self.history_file, "a", encoding="utf-8") as fh:
                    fh.write(json.dumps(entry) + "\n")
                if self.history_file.stat().st_size > 1_000_000:
                    self._compact_history_unlocked()
            except Exception:
                pass
        if not defer:
            self._save_state()

    # -- introspection ------------------------------------------------------- #
    def stats(self) -> dict[str, Any]:
        arms_info: dict[str, Any] = {}
        for arm, n in list(self.bandit.n.items()):
            self.bandit._ensure(arm)
            A_inv = self.bandit.A_inv[arm]
            theta = A_inv @ self.bandit.b[arm]
            prior_q = self.priors.arm_priors.get(arm, {}).get("q_mean")
            arms_info[arm] = {
                "samples": n,
                "mean_residual_at_bias_ctx": round(float(theta[0]), 3),
                "offline_q_prior": prior_q,
                "cooldown": int(self.breaker.get(arm, {}).get("cooldown", 0)),
            }
        return {
            "model_version": self.priors.model_version,
            "gbdt_loaded": self.priors.loaded,
            "arms": arms_info,
            "pairs_ms": dict(self.median_ms),
            "defect_memory": dict(self.defect_memory),
        }
