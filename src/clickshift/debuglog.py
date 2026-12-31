"""ClickShift optional conversion diagnostic logger.

Disabled by default (`debug_reports = "off"`). When explicitly enabled via
`ClickShift.exe config debug=onerror|always` or `CLICKSHIFT_DEBUG_REPORTS=always`,
human-readable `*.clickshift-debug.txt` diagnostics are written exclusively inside
the central data dir (`~/.clickshift/debug/`) — never next to converted user files.
"""
from __future__ import annotations

import heapq
import os
import sys
import threading
import time
from pathlib import Path
from typing import Optional

if __package__ in (None, ""):
    sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
    __package__ = "clickshift"

MODE_ALWAYS = "always"
MODE_ON_ERROR = "onerror"
MODE_OFF = "off"

_write_lock = threading.Lock()

# ---------------------------------------------------------------------------
# configuration
# ---------------------------------------------------------------------------

def _cfg_value(key: str, default):
    """Read a config value without hard-depending on monitor (test-safe)."""
    try:
        from . import monitor
        return monitor.load_config().get(key, default)
    except Exception:
        return default

def get_mode() -> str:
    m = os.environ.get("CLICKSHIFT_DEBUG_REPORTS") or _cfg_value("debug_reports", MODE_OFF)
    m = str(m).strip().lower()
    if m in ("1", "true", "yes", "on", MODE_ALWAYS):
        return MODE_ALWAYS
    if m in (MODE_ON_ERROR, "errors", "error"):
        return MODE_ON_ERROR
    if m in ("0", "false", "no", MODE_OFF):
        return MODE_OFF
    return MODE_OFF

def should_write(ok: bool) -> bool:
    mode = get_mode()
    if mode == MODE_OFF:
        return False
    if mode == MODE_ON_ERROR:
        return not ok
    return True

def keep_count() -> int:
    try:
        return max(10, int(_cfg_value("debug_keep", 200)))
    except Exception:
        return 200

# ---------------------------------------------------------------------------
# report writing
# ---------------------------------------------------------------------------

_PLATFORM_STR: Optional[str] = None


def _get_platform() -> str:
    global _PLATFORM_STR
    if _PLATFORM_STR is None:
        import platform

        _PLATFORM_STR = platform.platform()
    return _PLATFORM_STR


def _fmt_exc(exc: Optional[BaseException], max_chars: int = 16384) -> str:
    if exc is None:
        return ""
    import traceback

    txt = "".join(traceback.format_exception(type(exc), exc, exc.__traceback__))
    if max_chars > 0 and len(txt) > max_chars:
        return txt[:max_chars] + "\n... (traceback truncated)"
    return txt


def _redact_home_path(value: object, _home: Optional[tuple[str, str]] = None) -> str:
    """Redact user home directory prefixes so shared debug reports avoid leaking OS usernames."""
    s = str(value or "")
    if not s:
        return ""
    try:
        if _home is None:
            home_str = str(Path.home())
            home_low = home_str.lower()
        else:
            home_str, home_low = _home
        if home_str:
            hlen = len(home_str)
            if s == home_str:
                return "~"
            if len(s) > hlen and (s[hlen] == os.sep or s[hlen] == "/") and s[:hlen].lower() == home_low:
                return "~" + s[hlen:]
    except Exception:
        pass
    return s


def render_report(session: dict) -> str:
    """Render a session dict into the plain-text report."""
    L: list[str] = []
    bar = "=" * 78
    home_str = str(Path.home())
    home_pair = (home_str, home_str.lower())
    L.append(bar)
    L.append("ClickShift CONVERSION DEBUG REPORT")
    L.append(bar)
    L.append(f"Run id      : {session.get('run_id', '')}")
    L.append(f"Started     : {time.strftime('%Y-%m-%d %H:%M:%S', time.localtime(session.get('t_start', time.time())))}"
             f"   (pid {os.getpid()}, thread {threading.current_thread().name})")
    finished = session.get("t_end")
    if finished:
        L.append(f"Finished    : {time.strftime('%Y-%m-%d %H:%M:%S', time.localtime(finished))}")
    L.append("")
    L.append("[ENVIRONMENT]")
    L.append(f"  ClickShift version : {session.get('version', '?')}")
    L.append(f"  OS             : {_get_platform()}")
    L.append(f"  Python         : {sys.version.split()[0]} ({'frozen EXE' if getattr(sys, 'frozen', False) else 'source'})")
    L.append(f"  Data dir       : {_redact_home_path(session.get('data_dir', ''), home_pair)}")
    L.append("")
    src = Path(session.get("src", ""))
    L.append("[INPUT / OUTPUT]")
    L.append(f"  Source         : {_redact_home_path(src, home_pair)}")
    L.append(f"  Source size    : {session.get('bytes_in', 0):,} bytes")
    L.append(f"  Target ext     : {session.get('dst_ext', '')}")
    L.append(f"  Planned output : {_redact_home_path(session.get('planned_out', ''), home_pair)}")
    L.append(f"  Actual output  : {_redact_home_path(session.get('out_path', ''), home_pair)}")
    if session.get("bytes_out"):
        L.append(f"  Output size    : {session['bytes_out']:,} bytes")
    L.append("")
    L.append("[BACKEND AVAILABILITY]")
    backends = session.get("backends")
    if backends is None:
        backends = _backend_snapshot()
        session["backends"] = backends
    for k, v in (backends or {}).items():
        L.append(f"  {k:<14}: {v}")
    L.append("")
    ml = session.get("ml") or {}
    L.append("[ML BACKEND SELECTION]")
    L.append(f"  enabled        : {ml.get('enabled', False)}")
    if ml.get("history_samples") is not None:
        L.append(f"  history samples: {ml['history_samples']}")
    order = ml.get("order_after") or [r["name"] for r in session.get("routes", [])]
    L.append(f"  final order    : {' > '.join(order) if order else '(none)'}")
    if ml.get("scores"):
        L.append("  bandit scores (higher = tried first):")
        for arm, sc in sorted(ml["scores"].items(), key=lambda kv: -kv[1]):
            L.append(f"    {arm:<20}{sc:>10.3f}")
    L.append("")
    routes = session.get("routes", [])
    attempts = session.get("attempts", [])
    att_by_name: dict[str, list] = {}
    for a in attempts:
        att_by_name.setdefault(a["backend"], []).append(a)
    L.append("[CANDIDATE CHAIN & ATTEMPTS]")
    for i, r in enumerate(routes):
        mark = ">" if r["name"] in att_by_name else " "
        L.append(f"  {mark} [{i}] {r['name']} (static weight {r.get('weight', 0)})")
        for a in att_by_name.get(r["name"], []):
            if a["ok"]:
                L.append(f"      + SUCCESS in {a['ms']:.1f} ms")
            else:
                L.append(f"      x FAILED after {a['ms']:.1f} ms")
                err = a.get("error", "")
                L.append(f"        error: {err[:500]}")
                tb = a.get("traceback") or _fmt_exc(a.get("exc"))
                if tb:
                    if len(tb) > 16384:
                        tb = tb[:16384] + "\n... (traceback truncated)"
                    for line in tb.rstrip().splitlines():
                        L.append(f"        | {line}")
    L.append("")
    rev = session.get("review")
    heal_log = session.get("heal_events") or []
    if rev or heal_log:
        L.append("[QUALITY REVIEW & SELF-HEALING]")
        if heal_log:
            for ev in heal_log:
                L.append(f"  * {ev}")
        if isinstance(rev, dict):
            L.append(f"  Final review   : {'APPROVED' if rev.get('approved') else 'REJECTED'} (score={rev.get('score', 0.0):.3f})")
            for d in rev.get("defects") or []:
                L.append(f"    - [{d.get('severity', '?').upper()}] {d.get('code', '?')}: {d.get('detail', '')}")
        L.append("")
    total_ms = session.get("total_ms", 0.0)
    ok = session.get("ok", False)
    L.append("[RESULT]")
    L.append(f"  Outcome        : {'SUCCESS' if ok else 'FAILURE'}")
    L.append(f"  Backend used   : {session.get('winning_backend') or '-'}")
    L.append(f"  Total elapsed  : {total_ms:.1f} ms")
    nfail = sum(1 for a in attempts if not a["ok"])
    L.append(f"  Attempts       : {len(attempts)} ({nfail} failed)")
    if session.get("final_error"):
        L.append(f"  Final error    : {str(session['final_error'])[:2000]}")
    if ok:
        L.append("")
        L.append("  What went RIGHT:")
        L.append(f"    - conversion completed via '{session.get('winning_backend')}' producing a valid "
                 f"'{session.get('dst_ext')}' file at the planned location.")
        if nfail:
            L.append(f"    - fallback worked: {nfail} earlier backend(s) failed and the chain recovered.")
    else:
        # Always show "What went WRONG" on failure, even with 0 attempts
        L.append("")
        L.append("  What went WRONG:")
        if attempts:
            for a in attempts:
                if not a["ok"]:
                    L.append(f"    - backend '{a['backend']}': {a.get('error', '')[:300]}")
            L.append("    - no remaining backend could produce the output; see tracebacks above.")
        else:
            err = session.get("final_error") or "no conversion path or backend available"
            L.append(f"    - error: {err}")
    L.append(bar)
    L.append("End of report. (disable with `ClickShift.exe config debug=off`)")
    return "\n".join(L) + "\n"

def _prune(data_dir: Path, keep: int) -> None:
    try:
        entries: list[tuple[float, str]] = []
        with os.scandir(data_dir) as it:
            for entry in it:
                if entry.name.endswith(".clickshift-debug.txt") and entry.is_file(follow_symlinks=False):
                    try:
                        entries.append((entry.stat(follow_symlinks=False).st_mtime, entry.path))
                    except OSError:
                        pass
        excess = len(entries) - keep
        if excess <= 0:
            return
        for _mt, old_path in heapq.nsmallest(excess, entries, key=lambda item: item[0]):
            try:
                os.unlink(old_path)
            except OSError:
                pass
    except Exception:
        pass


def new_session(src, dst_ext: str) -> dict:
    """Create a fresh debug session record (called at convert() entry)."""
    data_dir = ""
    version = "?"
    try:
        from . import monitor
        data_dir = str(monitor.data_dir())
    except Exception:
        data_dir = str(Path.home() / ".clickshift")
    try:
        from . import __version__ as version  # type: ignore
    except Exception:
        pass
    return {
        "run_id": uuid_hex(),
        "t_start": time.time(),
        "src": str(src),
        "dst_ext": str(dst_ext or ""),
        "planned_out": "",
        "out_path": "",
        "bytes_in": 0,
        "bytes_out": 0,
        "version": version,
        "data_dir": data_dir,
        "backends": None,
        "ml": {"enabled": False},
        "routes_static": [],
        "routes": [],
        "attempts": [],
        "ok": False,
        "winning_backend": "",
        "final_error": "",
        "total_ms": 0.0,
    }

def uuid_hex() -> str:
    try:
        import uuid
        return uuid.uuid4().hex[:12]
    except Exception:
        return f"{time.time():.6f}"[-12:]

def _backend_snapshot() -> dict:
    try:
        from .engine import BACKENDS
        return BACKENDS.summary()
    except Exception:
        return {}

def finalize(sess: dict, result) -> None:
    """Close out a session and write its txt report. Never raises."""
    try:
        sess.setdefault("t_end", time.time())
        if not sess.get("ml"):
            sess["ml"] = {"enabled": False}
        write_report(sess)
    except Exception:
        pass

def write_report(session: dict) -> Optional[Path]:
    """Write the debug txt report inside ~/.clickshift/debug/ if enabled. Never raises."""
    try:
        if not should_write(bool(session.get("ok"))):
            return None
        text = render_report(session)

        # Store diagnostics strictly under ~/.clickshift/debug/ so converted user
        # folders stay completely free of *.clickshift-debug.txt files.
        try:
            from . import monitor
            data_dir = monitor.data_dir()
        except Exception:
            data_dir = Path.home() / ".clickshift"
        session["data_dir"] = str(data_dir)
        central: Optional[Path] = None
        try:
            dd = data_dir / "debug"
            dd.mkdir(parents=True, exist_ok=True)
            stamp = time.strftime("%Y%m%d-%H%M%S")
            src_name = session.get("src") or "file"
            stem = Path(src_name).stem[:60] if src_name else "file"
            status = "OK" if session.get("ok") else "FAIL"
            with _write_lock:
                central = dd / f"{stamp}-{stem}-{status}.clickshift-debug.txt"
                central.write_text(text, encoding="utf-8")
                _prune(dd, keep_count())
        except Exception:
            central = None
        session["report_path"] = str(central) if central else ""
        return central
    except Exception:
        # the debugging layer must never break conversions
        return None
