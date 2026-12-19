"""Frozen-app entry point (PyInstaller)."""
import sys
from pathlib import Path

# When running from a source checkout the package lives in ../app, which is not on
# sys.path. Add it so `python run/run.py` works from a clean clone. In a frozen build
# the package is bundled and this directory does not exist, so the check is skipped.
_APP_DIR = Path(__file__).resolve().parent.parent / "app"
if _APP_DIR.is_dir() and str(_APP_DIR) not in sys.path:
    sys.path.insert(0, str(_APP_DIR))

from fileforge.__main__ import main

if __name__ == "__main__":
    sys.exit(main())
