"""ClickShift command line interface.
This is what the Windows right-click menu invokes:
    ClickShift.exe convert "C:\\path\\file.pdf"              # -> newest generation (docx)
    ClickShift.exe convert "C:\\path\\file.pdf" -t docx      # explicit target
    ClickShift.exe convert file1 file2 file3 -t pdf          # batch, parallel
    ClickShift.exe run [--headless]                          # tray daemon + watcher
    ClickShift.exe install                                     # startup + context menu
    ClickShift.exe uninstall
    ClickShift.exe status | stats | config
"""
from __future__ import annotations

import argparse
import json
import os
import sys
import time
from pathlib import Path
from typing import Any, Optional

if __package__ in (None, ""):
    sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
    __package__ = "clickshift"

from . import __version__ as version
from .formats import IMAGE_EXTS, _norm_ext, newest_target_for
from . import monitor


_ERRSIGN_CACHE: Optional[str] = None


def _errsign() -> str:
    global _ERRSIGN_CACHE
    if _ERRSIGN_CACHE is None:
        try:
            "×".encode(sys.stdout.encoding or "utf-8")
            _ERRSIGN_CACHE = "×"
        except Exception:
            _ERRSIGN_CACHE = "x"
    return _ERRSIGN_CACHE


OK = "OK "


def _popup(title: str, text: str) -> None:
    """Small native notification when launched from Explorer right-click."""
    if monitor.IS_WINDOWS and os.environ.get("CLICKSHIFT_NO_POPUP") != "1":
        try:
            import ctypes
            MB_OK = 0x0
            MB_ICONINFORMATION = 0x40
            MB_ICONWARNING = 0x30
            flags = MB_OK | (MB_ICONWARNING if "fail" in title.lower() or "error" in title.lower()
                             else MB_ICONINFORMATION)
            ctypes.windll.user32.MessageBoxW(None, text, title, flags)
            return
        except Exception:
            pass
    print(f"{title}: {text}")


def _pick_target_popup(src: Path) -> Optional[str]:
    """Show a native Win32 popup menu at the mouse cursor with ALL conversion choices."""
    targets = monitor.menu_targets(src.suffix)
    if not targets:
        targets = newest_target_for(src.suffix) or ["pdf"]
    best = targets[0]
    if not monitor.IS_WINDOWS or os.environ.get("CLICKSHIFT_NO_POPUP") == "1":
        return best
    try:
        import ctypes
        from ctypes import wintypes

        user32 = ctypes.windll.user32
        kernel32 = ctypes.windll.kernel32

        MF_STRING = 0x0000
        MF_SEPARATOR = 0x0800
        TPM_RETURNCMD = 0x0100
        TPM_NONOTIFY = 0x0080
        TPM_RIGHTBUTTON = 0x0002
        WS_POPUP = 0x80000000
        WS_EX_TOOLWINDOW = 0x00000080
        WS_EX_TOPMOST = 0x00000008

        hmenu = user32.CreatePopupMenu()
        if not hmenu:
            return best

        # Header / Auto choice + all individual targets
        user32.AppendMenuW(hmenu, MF_STRING, 1, f"Auto -> {best.upper()} (Recommended)")
        user32.AppendMenuW(hmenu, MF_SEPARATOR, 0, None)
        for idx, t in enumerate(targets, start=2):
            user32.AppendMenuW(hmenu, MF_STRING, idx, f"Convert to {t.upper()}  (.{t})")

        pt = wintypes.POINT()
        user32.GetCursorPos(ctypes.byref(pt))

        hinst = kernel32.GetModuleHandleW(None)
        hwnd = user32.CreateWindowExW(
            WS_EX_TOOLWINDOW | WS_EX_TOPMOST,
            "Static",
            "ClickShiftMenuHost",
            WS_POPUP,
            pt.x, pt.y, 1, 1,
            None, None, hinst, None,
        )
        user32.ShowWindow(hwnd, 1)
        user32.SetForegroundWindow(hwnd)
        cmd_id = user32.TrackPopupMenu(
            hmenu,
            TPM_RETURNCMD | TPM_NONOTIFY | TPM_RIGHTBUTTON,
            pt.x, pt.y, 0, hwnd, None,
        )
        user32.DestroyMenu(hmenu)
        user32.DestroyWindow(hwnd)
        if cmd_id <= 0:
            return None  # user dismissed the menu
        if cmd_id == 1:
            return best
        chosen_idx = cmd_id - 2
        if 0 <= chosen_idx < len(targets):
            return targets[chosen_idx]
        return best
    except Exception:
        return best


# --------------------------------------------------------------------------- #
#  commands
# --------------------------------------------------------------------------- #

def _latest_report(res) -> str:
    """Path of the debug txt report produced for this conversion (if any)."""
    try:
        from . import debuglog as _dbg
        if _dbg.get_mode() == _dbg.MODE_OFF and res.ok:
            return ""
        dd = monitor.data_dir() / "debug"
        if dd.is_dir():
            stem = Path(res.source).stem[:60]
            status = "OK" if res.ok else "FAIL"
            best_path = ""
            best_mtime = -1.0
            prefix = f"-{stem}-{status}.clickshift-debug.txt"
            with os.scandir(dd) as it:
                for entry in it:
                    if entry.name.endswith(prefix) and entry.is_file():
                        mt = entry.stat().st_mtime
                        if mt >= best_mtime:
                            best_mtime = mt
                            best_path = entry.path
            return best_path
    except Exception:
        pass
    return ""


def _load_filelist(filelist_path: Path) -> list[Path]:
    """Read UTF-8 ordered file paths from a response file and remove staging temp lists."""
    paths: list[Path] = []
    try:
        raw = filelist_path.read_text(encoding="utf-8-sig", errors="ignore")
        for line in raw.splitlines():
            item = line.strip()
            if item:
                paths.append(Path(item))
    finally:
        try:
            name_low = filelist_path.name.lower()
            parent_low = str(filelist_path.parent).lower()
            if name_low.endswith(".filelist") and ("clickshift" in parent_low or name_low.startswith("batch_")):
                filelist_path.unlink(missing_ok=True)
        except Exception:
            pass
    return paths


def cmd_convert(args) -> int:
    files = [Path(f) for f in (args.files or [])]
    if getattr(args, "filelist", None):
        files.extend(_load_filelist(Path(args.filelist)))
    files = [f for f in files if f.exists()]
    if not files:
        print("No input files found.", file=sys.stderr)
        return 2
    chosen_target = args.target
    if getattr(args, "choose", False) and not chosen_target:
        chosen_target = _pick_target_popup(files[0])
        if chosen_target is None:
            return 0  # user cancelled popup menu
    jobs: list[tuple[str, str]] = []
    for f in files:
        t = chosen_target
        if not t:
            sugg = newest_target_for(f.suffix)
            t = sugg[0] if sugg else "pdf"
        jobs.append((str(f.resolve()), t))
    # (progress printed per file as conversions finish)
    results = []
    combine_target = (chosen_target or "").lower().lstrip(".")
    combine_mode = (
        len(files) > 1
        and combine_target in ("pdf", "docx", "pptx")
        and all(f.suffix.lstrip(".").lower() in IMAGE_EXTS for f in files)
    )

    conv_popup: Any = None
    try:
        from .updater import ConversionProgressPopup
        conv_popup = ConversionProgressPopup(
            jobs,
            combine_target=combine_target if combine_mode else None,
        ).start()
    except Exception:
        conv_popup = None

    def on_step(info: dict) -> None:
        if conv_popup is not None and isinstance(info, dict):
            conv_popup.on_step(
                file_path=str(info.get("file") or info.get("src") or ""),
                dst_ext=str(info.get("dst_ext") or ""),
                file_idx=info.get("file_idx"),
                total_files=info.get("total_files"),
                sub_frac=info.get("sub_frac"),
                detail=str(info.get("detail") or ""),
            )

    def on_done(res):
        results.append(res)
        if conv_popup is not None:
            conv_popup.on_file_done(res)
        mark = OK if res.ok else _errsign()
        ms = f"{res.elapsed_ms:.0f} ms"
        line = f"  {mark} {Path(res.source).name} -> {Path(res.target).name}" \
               f"  [{res.backend}, {ms}]"
        print(line)
        if not res.ok:
            print(f"      error: {res.error}", file=sys.stderr)
        # full debugging layer: point at the txt report for this conversion
        rep = _latest_report(res)
        if rep:
            print(f"      debug report: {rep}")

    t0 = time.perf_counter()
    try:
        if combine_mode:
            ordered = [str(f.resolve()) for f in files]
            try:
                ipc_res = monitor.try_daemon_combine(
                    ordered, combine_target, enable_ml=not args.no_ml, progress=on_done, step_progress=on_step
                )
            except TypeError:
                ipc_res = monitor.try_daemon_combine(
                    ordered, combine_target, enable_ml=not args.no_ml, progress=on_done
                )
            if ipc_res is None:
                from .engine import get_engine

                results.clear()
                engine = get_engine(enable_ml=not args.no_ml)
                try:
                    on_done(engine.combine_images(ordered, combine_target, step_progress=on_step))
                except TypeError:
                    on_done(engine.combine_images(ordered, combine_target))
        else:
            try:
                ipc_res = monitor.try_daemon_convert(
                    jobs, enable_ml=not args.no_ml, progress=on_done, step_progress=on_step
                )
            except TypeError:
                ipc_res = monitor.try_daemon_convert(jobs, enable_ml=not args.no_ml, progress=on_done)
            if ipc_res is None:
                from .engine import get_engine

                results.clear()
                engine = get_engine(enable_ml=not args.no_ml)
                try:
                    engine.convert_many(jobs, progress=on_done, step_progress=on_step)
                except TypeError:
                    engine.convert_many(jobs, progress=on_done)
        total_ms = (time.perf_counter() - t0) * 1000
        ok_n = sum(1 for r in results if r.ok)
        fail_n = len(results) - ok_n
        if conv_popup is not None:
            if fail_n == 0:
                conv_popup.complete(delay_s=0.45)
            else:
                conv_popup.error(f"{fail_n} conversion(s) failed", delay_s=1.2)
    except Exception as exc:
        if conv_popup is not None:
            conv_popup.error(str(exc), delay_s=1.2)
        raise
    print(f"\n{ok_n} converted, {fail_n} failed - total {total_ms:.0f} ms")
    # Visual feedback policy: successes stay SILENT (the converted file
    # appearing next to the original is the confirmation); only failures pop.
    if (getattr(sys, "frozen", False) or args.popup) and fail_n:
        errs = "\n".join(f"{Path(r.source).name}: {r.error}" for r in results if not r.ok)
        _popup("ClickShift - errors", f"{fail_n} conversion(s) failed:\n{errs[:900]}")
    return 0 if fail_n == 0 else 1


def cmd_run(args) -> int:
    return monitor.run_daemon(
        headless=args.headless,
        startup_mode=bool(getattr(args, "startup", False)),
    )


class _NullPopup:
    def update(self, *a, **kw) -> None:
        pass

    def complete(self, *a, **kw) -> None:
        pass

    def error(self, *a, **kw) -> None:
        pass


def cmd_install(args) -> int:
    print("ClickShift setup")
    quiet = bool(getattr(args, "quiet", False))
    show_popup = (
        monitor.IS_WINDOWS
        and not quiet
        and os.environ.get("CLICKSHIFT_NO_POPUP") != "1"
    )
    if show_popup:
        from .updater import InstallProgressPopup

        popup: Any = InstallProgressPopup(
            title="ClickShift Setup",
            heading=f"Installing ClickShift v{version}...",
            enabled=True,
        ).start()
    else:
        popup = _NullPopup()
    try:
        popup.update("Preparing ClickShift configuration...", progress=10, detail="Creating data and watch folders")
        monitor.DATA_DIR.mkdir(parents=True, exist_ok=True)
        cfg_init = monitor.load_config()
        try:
            from .cloud import _contributor_id, register_download_id
            register_download_id(_contributor_id(cfg_init), cfg=cfg_init)
        except Exception:
            pass
        monitor.save_config(cfg_init)
        Path(str(monitor.DEFAULT_CONFIG["watch_folder"])).mkdir(parents=True, exist_ok=True)

        if monitor.IS_WINDOWS:
            n = monitor.install_context_menu(
                progress_cb=lambda msg, pct: popup.update(
                    msg, progress=pct, detail="Updating Windows Explorer integration"
                )
            )
            print(f"  right-click menu entries installed : {n} extensions")

            popup.update("Adding ClickShift to Windows Startup apps...", progress=90, detail="Writing Startup entry")
            if monitor.register_startup():
                print("  added to Startup apps (Task Manager > Startup apps)")
            else:
                print("  WARNING: could not write the Run key")

            popup.update("Refreshing Windows Explorer...", progress=96, detail="Finalizing installation")
            monitor.refresh_explorer()
            print("\nDone. Sign out/in once so Explorer refreshes its menus.")
            popup.complete("ClickShift installed! Running in system tray.", delay_s=0.7)
        else:
            print("  non-Windows: only watch-folder daemon available (`clickshift run`)")
            popup.complete("ClickShift configured.", delay_s=0.3)
        return 0
    except Exception as exc:
        popup.error(f"Setup failed: {exc}", delay_s=2.0)
        raise


def cmd_uninstall(args) -> int:
    if monitor.IS_WINDOWS:
        monitor.remove_context_menu()
        monitor.unregister_startup()
        monitor.refresh_explorer()
    print("ClickShift removed from Startup apps and context menus.")
    return 0


def cmd_status(args) -> int:
    from . import debuglog as _dbg
    from .engine import BACKENDS

    cfg = monitor.load_config()
    info = {
        "version": version,
        "platform": sys.platform,
        "backends": BACKENDS.summary(),
        "startup_registered": monitor.is_startup_registered(),
        "watch_folder": cfg["watch_folder"],
        "auto_target": cfg["auto_target"],
        "ml_enabled": cfg["ml_enabled"],
        "debug_reports": _dbg.get_mode(),
        "data_dir": str(monitor.data_dir()),
        "log": str(monitor.LOG_FILE),
    }
    print(json.dumps(info, indent=2))
    return 0


def _tail_lines(path: Path, limit: int) -> list[str]:
    if limit <= 0:
        return []
    with open(path, "rb") as fh:
        fh.seek(0, os.SEEK_END)
        pos = fh.tell()
        chunks: list[bytes] = []
        nl_count = 0
        while pos > 0 and nl_count <= limit:
            step = min(65536, pos)
            pos -= step
            fh.seek(pos)
            buf = fh.read(step)
            nl_count += buf.count(b"\n")
            chunks.append(buf)
    return b"".join(reversed(chunks)).decode("utf-8", errors="replace").splitlines()[-limit:]


def cmd_stats(args) -> int:
    hist = monitor.data_dir() / "history.jsonl"
    if not hist.exists():
        print("No conversions recorded yet.")
        return 0
    lines = _tail_lines(hist, args.limit)
    rows = [json.loads(l) for l in lines if l.strip()]
    if not rows:
        print("(empty)")
        return 0
    pairs: dict[str, list] = {}
    for r in rows:
        pairs.setdefault(r["pair"], []).append(r)
    print(f"{'pair':<14}{'backend':<16}{'runs':>5}{'ok%':>6}{'avg ms':>9}")
    for pair, rs in sorted(pairs.items()):
        by_arm: dict[str, list] = {}
        for r in rs:
            by_arm.setdefault(r["arm"].split("|", 1)[1], []).append(r)
        for arm, items in sorted(by_arm.items(), key=lambda kv: -len(kv[1])):
            oks = sum(1 for i in items if i["ok"])
            avg = sum(i["ms"] for i in items) / max(len(items), 1)
            print(f"{pair:<14}{arm:<16}{len(items):>5}{100 * oks // len(items):>5}% "
                  f"{avg:>9.0f}")
    ml_on = bool(monitor.load_config().get("ml_enabled")) and os.environ.get("CLICKSHIFT_DISABLE_ML") != "1"
    print(f"\nML backend-selection: {'ENABLED' if ml_on else 'disabled'}  "
          f"(toggle with `clickshift config ml=off` or CLICKSHIFT_DISABLE_ML=1)")
    # cloud sync status
    try:
        from .cloud import CloudSync, DEFAULT_GIST_ID, _contributor_id, load_cloud_config
        cfg = load_cloud_config()
        sel_stub = _StubSelector()
        cs = CloudSync(sel_stub, cfg)
        cid = _contributor_id(cfg)
        auth_ok = cs.is_client_authorized(cid)
        gist_cfgured = (cfg.get("cloud_gist_id") or "") not in ("", DEFAULT_GIST_ID)
        print(f"Cloud learnings sync: {'ON' if cs.enabled() else 'off'}  "
              f"(mode={cs.mode}, endpoint={'set' if cs.enabled() else 'not configured'})")
        print(f"  download client ID: {cid}  (verified download: {'YES' if auth_ok else 'NO - blocked'})")
        if not cs.enabled() and not gist_cfgured and not cs.url:
            print("  -> share your ML improvements with other users:")
            print("     ClickShift.exe config cloud_url=https://<your-cloud-worker-url> cloud_sync=on")
            print("     (or Gist mode: cloud_gist=<id> + CLICKSHIFT_CLOUD_TOKEN + cloud_sync=on)")
        elif cs.cfg.get("cloud_last_pull"):
            print(f"  last pull: {time.strftime('%Y-%m-%d %H:%M', time.localtime(cs.cfg['cloud_last_pull']))} "
                  f" | last push: "
                  f"{time.strftime('%Y-%m-%d %H:%M', time.localtime(cs.cfg['cloud_last_push'])) if cs.cfg.get('cloud_last_push') else 'never'}")
        if cs.cfg.get("cloud_last_sha256"):
            print(f"  pooled state sha256: {cs.cfg['cloud_last_sha256']}")
        if cs.enabled():
            print("  security: HTTPS-only, aggregate numbers only (no file names/"
                  "paths/content), remote state fully validated before import.")
    except Exception as exc:  # pragma: no cover
        print(f"Cloud sync: unavailable ({exc})")
    return 0


class _StubSelector:
    """Minimal object so cmd_stats can read cloud status without a real bandit."""
    class _B:
        n: dict = {}
    bandit = _B()
    median_ms: dict = {}


def cmd_config(args) -> int:
    cfg = monitor.load_config()
    changed = False
    for assign in args.assignments:
        if "=" not in assign:
            print(f"ignoring '{assign}' (expected key=value)", file=sys.stderr)
            continue
        k, v = assign.split("=", 1)
        k = k.strip().lower()
        if k in ("watch_folder", "folder"):
            try:
                safe_folder = monitor.validate_watch_folder(Path(v))
            except ValueError as exc:
                print(f"error: {exc}", file=sys.stderr)
                return 1
            safe_folder.mkdir(parents=True, exist_ok=True)
            cfg["watch_folder"] = str(safe_folder)
        elif k in ("office_disable_macros", "disable_macros"):
            cfg["office_disable_macros"] = v.lower() in ("1", "on", "true", "yes")
        elif k == "auto_target":
            cfg["auto_target"] = _norm_ext(v).lstrip(".")
        elif k in ("ml", "ml_enabled"):
            cfg["ml_enabled"] = v.lower() in ("1", "on", "true", "yes")
        elif k in ("watch", "watch_enabled"):
            cfg["watch_enabled"] = v.lower() in ("1", "on", "true", "yes")
        elif k in ("win11_both_menus", "both_menus", "win11_menu"):
            on = v.lower() in ("1", "on", "true", "yes")
            cfg["win11_both_menus"] = on
            monitor._set_win11_both_menus(on)
            monitor.refresh_explorer()
        elif k in ("debug", "debug_reports"):
            vv = v.strip().lower()
            if vv not in ("always", "onerror", "off"):
                print("debug must be one of: always | onerror | off")
                return 1
            cfg["debug_reports"] = vv
        elif k == "debug_keep":
            cfg["debug_keep"] = max(10, int(float(v)))
        elif k in ("cloud_sync", "cloud", "cloud_enabled"):
            on = v.lower() in ("1", "on", "true", "yes")
            cfg["cloud_enabled"] = on
            cfg["cloud_opt_out"] = not on
            if on:
                from .cloud import DEFAULT_CLOUD_URL, DEFAULT_GIST_ID
                has_url = bool((cfg.get("cloud_url") or DEFAULT_CLOUD_URL).strip())
                has_gist = (cfg.get("cloud_gist_id") or "") not in ("", DEFAULT_GIST_ID)
                if not has_url and not has_gist:
                    print("note: cloud_sync=on saved, but no endpoint is set yet. "
                          "Run `ClickShift.exe config cloud_url=https://...` "
                          "or `cloud_gist=<id>` to activate syncing.")
        elif k == "cloud_gist":
            cfg["cloud_gist_id"] = v.strip()
            cfg["cloud_mode"] = "gist"
        elif k == "cloud_url":
            from .cloud import _check_url
            if not _check_url(v.strip()):
                print("error: cloud_url must be a valid https:// URL "
                      "(plaintext http is refused for security)")
                return 1
            cfg["cloud_url"] = v.strip()
            cfg["cloud_mode"] = "url"
        elif k == "cloud_token":
            from .cloud import save_token
            p = save_token(v)
            print(f"token saved to {p} (owner-only). Prefer setting CLICKSHIFT_CLOUD_TOKEN "
                  f"in your environment so tokens never sit in shell history.")
        elif k in ("cloud_interval", "cloud_interval_s"):
            cfg["cloud_interval_s"] = max(60, int(float(v)))
        elif k in ("cloud_require_registered", "require_registered"):
            cfg["cloud_require_registered"] = v.lower() in ("1", "on", "true", "yes")
        elif k in ("cloud_register", "register_download"):
            from .cloud import CloudSync, _contributor_id, register_download_id
            cid = _contributor_id(cfg)
            reg_info = register_download_id(cid, cfg=cfg)
            cs = CloudSync(_StubSelector(), cfg)
            cs.register_download()
            print(f"registered download client_id={cid} (proof={reg_info['download_proof']})")
        elif k in ("cloud_allow_id", "allow_client_id"):
            from .cloud import is_valid_client_id, register_download_id
            cid = v.strip().lower()
            if not is_valid_client_id(cid):
                print(f"error: invalid client_id '{v}' (expected 12-64 hex chars)", file=sys.stderr)
                return 1
            allowed = list(cfg.get("cloud_allowed_client_ids") or [])
            if cid not in allowed:
                allowed.append(cid)
            cfg["cloud_allowed_client_ids"] = allowed
            revoked = [x for x in (cfg.get("cloud_revoked_client_ids") or []) if str(x).lower() != cid]
            cfg["cloud_revoked_client_ids"] = revoked
            register_download_id(cid, cfg=cfg)
        elif k in ("cloud_allowed_ids", "allowed_client_ids"):
            from .cloud import is_valid_client_id, register_download_id
            raw_ids = [x.strip().lower() for x in v.split(",") if x.strip()]
            if any(not is_valid_client_id(x) for x in raw_ids):
                print("error: all client IDs in cloud_allowed_ids must be 12-64 hex chars", file=sys.stderr)
                return 1
            cfg["cloud_allowed_client_ids"] = raw_ids
            for x in raw_ids:
                register_download_id(x, cfg=cfg)
        elif k in ("cloud_revoke_id", "revoke_client_id"):
            from .cloud import revoke_download_id
            cid = v.strip().lower()
            revoke_download_id(cid, cfg=cfg)
            print(f"revoked client_id={cid} (its data will not be added to the cloud)")
        elif k in ("auto_update", "auto_update_check"):
            cfg["auto_update_check"] = v.lower() in ("1", "on", "true", "yes")
        elif k in ("update_interval", "update_check_interval_s"):
            cfg["update_check_interval_s"] = max(300, int(float(v)))
        else:
            print(f"unknown key '{k}'", file=sys.stderr)
            continue
        changed = True
    if changed:
        monitor.save_config(cfg)
        print("saved:", json.dumps(cfg, indent=2))
    else:
        print(json.dumps(cfg, indent=2))
    return 0


def cmd_targets(args) -> int:
    ext = args.ext
    print(", ".join(newest_target_for(ext)))
    return 0


def cmd_update(args) -> int:
    from .updater import check_for_update, run_interactive_update

    info = check_for_update(current_version=version)
    if info is None:
        print(f"ClickShift v{version} is up to date.")
        return 0
    print(f"Update available: {info.tag_name} (installed: v{version})")
    print(f"Release page: {info.html_url}")
    if getattr(args, "check", False):
        return 0
    res = run_interactive_update(info, current_version=version)
    print(f"Update status: {res}")
    return 0 if res != "error" else 1


# --------------------------------------------------------------------------- #
#  parser
# --------------------------------------------------------------------------- #

def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="ClickShift",
        description=f"ClickShift v{version} - ultra-fast local document converter "
                    "(right-click menu + watch folder + adaptive ML routing)",
    )
    sub = p.add_subparsers(dest="cmd", required=True)
    c = sub.add_parser("convert", help="convert one or more documents")
    c.add_argument("files", nargs="*", help="source file(s)")
    c.add_argument("--filelist", default=None, help="UTF-8 response file listing ordered source files")
    c.add_argument("-t", "--target", default=None,
                   help="target extension (default: latest generation for that type)")
    c.add_argument("--choose", action="store_true",
                   help="show native popup menu at cursor with all target choices")
    c.add_argument("--no-ml", action="store_true", help="disable adaptive backend learning")
    c.add_argument("--popup", action="store_true", help="show result popup even when not frozen")
    c.set_defaults(fn=cmd_convert)
    r = sub.add_parser("run", help="run the always-on daemon (tray + watch folder)")
    r.add_argument("--headless", action="store_true", help="no tray icon")
    r.add_argument("--startup", action="store_true",
                   help="low-impact Windows logon startup mode (deferred scans/updates, below-normal priority)")
    r.set_defaults(fn=cmd_run)
    i = sub.add_parser("install", help="add to Startup apps + install right-click menu")
    i.add_argument("--quiet", action="store_true", help="suppress setup progress popup")
    i.set_defaults(fn=cmd_install)
    u = sub.add_parser("uninstall", help="remove startup entry + context menu")
    u.set_defaults(fn=cmd_uninstall)
    up = sub.add_parser("update", help="check GitHub for a newer ClickShift release")
    up.add_argument("--check", action="store_true", help="only check and print status")
    up.set_defaults(fn=cmd_update)
    s = sub.add_parser("status", help="show detected backends & registration state")
    s.set_defaults(fn=cmd_status)
    st = sub.add_parser("stats", help="show learned conversion performance")
    st.add_argument("--limit", type=int, default=200)
    st.set_defaults(fn=cmd_stats)
    cf = sub.add_parser("config", help="show/set configuration (key=value ...)")
    cf.add_argument("assignments", nargs="*", help="e.g. ml=off auto_target=docx watch_folder=D:\\drop")
    cf.set_defaults(fn=cmd_config)
    tg = sub.add_parser("targets", help="list suggested newest targets for an extension")
    tg.add_argument("ext")
    tg.set_defaults(fn=cmd_targets)
    return p


def main(argv=None) -> int:
    argv = list(sys.argv[1:] if argv is None else argv)
    # Explorer may pass bare file paths without a subcommand (defensive)
    if argv and argv[0] not in {"convert", "run", "install", "uninstall", "update", "status",
                                "stats", "config", "targets", "-h", "--help"}:
        if all(Path(a).exists() or a.startswith("%") for a in argv):
            argv = ["convert"] + argv
    parser = build_parser()
    try:
        args = parser.parse_args(argv)
    except SystemExit as exc:
        return int(exc.code or 0)
    try:
        return args.fn(args)
    except KeyboardInterrupt:
        return 130


if __name__ == "__main__":
    raise SystemExit(main())
