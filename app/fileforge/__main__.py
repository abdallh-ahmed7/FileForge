"""Command line entry point: python -m fileforge [options]."""
from __future__ import annotations

import argparse
import os
import sys

from . import config, server


def _message(text: str) -> None:
    """Show a native dialog when there is no console (the frozen .exe is windowed)."""
    try:
        if sys.platform.startswith("win"):
            import ctypes

            ctypes.windll.user32.MessageBoxW(None, text, config.APP_TITLE, 0x10)
            return
    except Exception:
        pass
    try:
        print(text, file=sys.stderr)
    except Exception:
        pass


def main(argv=None) -> int:
    # Windows consoles default to a legacy code page; never let printing crash the app.
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass
    # A windowed build has no stdout/stderr at all; give them a sink so nothing raises.
    if sys.stdout is None:
        sys.stdout = open(os.devnull, "w", encoding="utf-8")
    if sys.stderr is None:
        sys.stderr = open(os.devnull, "w", encoding="utf-8")

    parser = argparse.ArgumentParser(
        prog="fileforge",
        description="FileForge - convert files between formats, locally.",
    )
    parser.add_argument("--host", default="127.0.0.1",
                        help="interface to bind (use 0.0.0.0 to open it on your LAN)")
    parser.add_argument("--port", type=int, default=8760, help="preferred port")
    parser.add_argument("--no-browser", action="store_true", help="do not open the browser")
    parser.add_argument("--version", action="store_true", help="print version and exit")
    parser.add_argument("--install-ffmpeg", action="store_true",
                        help="download FFmpeg into the app data folder, then exit (used by the installer)")
    args = parser.parse_args(argv)

    if args.version:
        print(f"{config.APP_NAME} {config.VERSION}")
        return 0

    if args.install_ffmpeg:
        config.ensure_dirs()
        server._install_ffmpeg()
        state = server._install_state
        if state.get("state") == "done":
            return 0
        _message("FFmpeg could not be installed:\n\n" + str(state.get("message") or "unknown error")
                 + "\n\nYou can still use FileForge; audio and video need FFmpeg.")
        return 1

    try:
        server.run(host=args.host, port=args.port, open_browser=not args.no_browser)
    except SystemExit as exc:
        if exc.code:
            _message(str(exc.code))
        return 1
    except Exception as exc:  # never die silently in a windowed build
        _message(f"{config.APP_NAME} could not start:\n\n{exc}")
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
