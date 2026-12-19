"""Global paths, engine discovery and app metadata for FileForge."""
from __future__ import annotations

import os
import shutil
import sys
from pathlib import Path

APP_NAME = "FileForge"
APP_TITLE = "FileForge - محوّل الملفات"
VERSION = "1.0.0"


def resource_dir() -> Path:
    """Directory holding bundled resources (works inside a PyInstaller bundle)."""
    base = getattr(sys, "_MEIPASS", None)
    if base:
        return Path(base)
    return Path(__file__).resolve().parent.parent


def web_dir() -> Path:
    return resource_dir() / "web"


def assets_dir() -> Path:
    return resource_dir() / "assets"


def data_dir() -> Path:
    override = os.environ.get("FILEFORGE_HOME")
    if override:
        return Path(override)
    return Path.home() / ".fileforge"


def work_dir() -> Path:
    return data_dir() / "work"


def ensure_dirs() -> None:
    for d in (data_dir(), work_dir(), work_dir() / "uploads", work_dir() / "jobs"):
        d.mkdir(parents=True, exist_ok=True)


# ---------------------------------------------------------------- engines ---

def _first_existing(paths):
    for p in paths:
        if not p:
            continue
        p = str(p)
        if os.path.isfile(p) and os.access(p, os.X_OK):
            return p
        # Windows: access(X_OK) can be unreliable
        if os.path.isfile(p):
            return p
    return None


def find_soffice() -> str | None:
    cands = [shutil.which("soffice"), shutil.which("libreoffice")]
    if sys.platform.startswith("win"):
        roots = [
            os.environ.get("ProgramFiles"),
            os.environ.get("ProgramFiles(x86)"),
            os.environ.get("LOCALAPPDATA"),
            r"C:\Program Files",
            r"C:\Program Files (x86)",
        ]
        for root in roots:
            if root:
                cands.append(os.path.join(root, "LibreOffice", "program", "soffice.exe"))
                cands.append(os.path.join(root, "LibreOffice 7", "program", "soffice.exe"))
    elif sys.platform == "darwin":
        cands.append("/Applications/LibreOffice.app/Contents/MacOS/soffice")
    else:
        cands += ["/usr/bin/soffice", "/usr/lib/libreoffice/program/soffice"]
    return _first_existing(cands)


def find_ffmpeg() -> str | None:
    exe = "ffmpeg.exe" if sys.platform.startswith("win") else "ffmpeg"
    cands = [shutil.which("ffmpeg"), str(assets_dir() / exe), str(data_dir() / "bin" / exe)]
    if sys.platform.startswith("win"):
        local = os.environ.get("LOCALAPPDATA")
        if local:
            cands.append(os.path.join(local, "ffmpeg", "bin", "ffmpeg.exe"))
    else:
        cands += ["/usr/bin/ffmpeg", "/usr/local/bin/ffmpeg", "/opt/homebrew/bin/ffmpeg"]
    return _first_existing(cands)


def has_ms_office() -> bool:
    """Only meaningful on Windows; COM automation of Word/Excel/PowerPoint."""
    if not sys.platform.startswith("win"):
        return False
    try:
        import win32com.client  # noqa: F401
    except Exception:
        return False
    try:
        import winreg

        for prog in ("Word.Application", "Excel.Application", "PowerPoint.Application"):
            try:
                import win32com.client as wc

                wc.Dispatch(prog)
                return True
            except Exception:
                continue
    except Exception:
        return False
    return False


def has_pandoc() -> bool:
    return shutil.which("pandoc") is not None


def engines() -> dict:
    lo = find_soffice()
    ff = find_ffmpeg()
    return {
        "libreoffice": {"available": bool(lo), "path": lo or ""},
        "ffmpeg": {"available": bool(ff), "path": ff or ""},
        "pandoc": {"available": has_pandoc(), "path": shutil.which("pandoc") or ""},
        "ms_office": {"available": has_ms_office(), "path": ""},
        "platform": sys.platform,
    }
