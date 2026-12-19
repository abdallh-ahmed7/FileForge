"""Command line entry point: python -m fileforge [options]."""
from __future__ import annotations

import argparse
import sys

from . import config, server


def main(argv=None) -> int:
    # Windows consoles default to a legacy code page; never let printing crash the app.
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

    parser = argparse.ArgumentParser(
        prog="fileforge",
        description="FileForge - convert files between formats, locally.",
    )
    parser.add_argument("--host", default="127.0.0.1",
                        help="interface to bind (use 0.0.0.0 to open it on your LAN)")
    parser.add_argument("--port", type=int, default=8760, help="preferred port")
    parser.add_argument("--no-browser", action="store_true", help="do not open the browser")
    parser.add_argument("--version", action="store_true", help="print version and exit")
    args = parser.parse_args(argv)

    if args.version:
        print(f"{config.APP_NAME} {config.VERSION}")
        return 0

    server.run(host=args.host, port=args.port, open_browser=not args.no_browser)
    return 0


if __name__ == "__main__":
    sys.exit(main())
