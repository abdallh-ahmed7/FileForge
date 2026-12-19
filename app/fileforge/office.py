"""Office document engine: LibreOffice headless first, MS Office COM on Windows second."""
from __future__ import annotations

import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from .config import find_soffice

FILTERS = {
    "pdf": "pdf",
    "docx": "docx:MS Word 2007 XML",
    "doc": "doc:MS Word 97",
    "odt": "odt",
    "rtf": "rtf",
    "pptx": "pptx:Impress MS PowerPoint 2007 XML",
    "ppt": "ppt:MS PowerPoint 97",
    "odp": "odp",
    "xlsx": "xlsx:Calc MS Excel 2007 XML",
    "ods": "ods",
    "html": "html:HTML (StarWriter)",
    "txt": "txt:Text (encoded):UTF8",
    "csv": "csv:Text - txt - csv (StarCalc):44,34,76,1",
}

WORD_FORMAT = {"docx": 16, "pdf": 17, "txt": 2, "rtf": 6, "odt": 23, "doc": 0, "html": 10}
PPT_FORMAT = {"pdf": 32, "pptx": 24, "ppt": 1, "odp": 36}
EXCEL_FORMAT = {"pdf": 0, "xlsx": 51, "csv": 6, "ods": 60, "txt": 6}


class OfficeError(RuntimeError):
    pass


def soffice_convert(src: Path, dst_ext: str, out_dir: Path, timeout: int = 300) -> Path:
    exe = find_soffice()
    if not exe:
        raise OfficeError(
            "LibreOffice غير مثبّت على الجهاز، وبالتالي تحويل ملفات Office يحتاج تثبيته."
        )
    profile = Path(tempfile.gettempdir()) / "fileforge-lo-profile"
    profile.mkdir(parents=True, exist_ok=True)
    filt = FILTERS.get(dst_ext, dst_ext)
    cmd = [
        exe,
        "--headless",
        "--norestore",
        "--nologo",
        "--nolockcheck",
        "--nodefault",
        f"-env:UserInstallation={profile.as_uri()}",
        "--convert-to",
        filt,
        "--outdir",
        str(out_dir),
        str(src),
    ]
    try:
        proc = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout,
                              env={**os.environ, "HOME": str(profile.parent)})
    except subprocess.TimeoutExpired:
        raise OfficeError("استغرق التحويل وقتًا أطول من المتوقع.")
    expected = out_dir / (src.stem + "." + dst_ext)
    if expected.exists() and expected.stat().st_size > 0:
        return expected
    # LibreOffice sometimes writes a different stem (e.g. dots in the name)
    for p in out_dir.glob("*." + dst_ext):
        if p.stat().st_size > 0:
            return p
    detail = (proc.stderr or proc.stdout or "").strip().splitlines()
    raise OfficeError("تعذّر تحويل المستند" + (f": {detail[-1]}" if detail else "."))


# ------------------------------------------------------------------- COM ----

def _com_app(kind: str):
    import win32com.client as wc

    if kind == "word":
        return wc.DispatchEx("Word.Application"), "word"
    if kind == "excel":
        return wc.DispatchEx("Excel.Application"), "excel" if False else "excel"
    return wc.DispatchEx("PowerPoint.Application"), "ppt"


def _com_kind(src_ext: str) -> str:
    if src_ext in ("docx", "doc", "rtf", "odt", "txt"):
        return "word"
    if src_ext in ("xlsx", "xls", "ods", "csv"):
        return "excel"
    return "ppt"


def com_convert(src: Path, dst_ext: str, out_dir: Path) -> Path:
    if not sys.platform.startswith("win"):
        raise OfficeError("Microsoft Office automation is only available on Windows.")
    try:
        import win32com.client as wc
    except Exception:
        raise OfficeError("Microsoft Office غير متاح.")
    kind = _com_kind(src.suffix.lower().lstrip("."))
    target = out_dir / (src.stem + "." + dst_ext)
    app = None
    doc = None
    try:
        if kind == "word":
            app = wc.DispatchEx("Word.Application")
            app.Visible = False
            app.DisplayAlerts = 0
            doc = app.Documents.Open(str(src), ReadOnly=True)
            fmt = WORD_FORMAT.get(dst_ext, 17)
            doc.SaveAs2(str(target), FileFormat=fmt)
        elif kind == "excel":
            app = wc.DispatchEx("Excel.Application")
            app.Visible = False
            app.DisplayAlerts = False
            doc = app.Workbooks.Open(str(src), ReadOnly=True)
            fmt = EXCEL_FORMAT.get(dst_ext, 0)
            doc.SaveAs(str(target), FileFormat=fmt)
        else:
            app = wc.DispatchEx("PowerPoint.Application")
            doc = app.Presentations.Open(str(src), WithWindow=False)
            fmt = PPT_FORMAT.get(dst_ext, 32)
            doc.SaveAs(str(target), fmt)
    except Exception as exc:  # pragma: no cover - windows only
        raise OfficeError(f"تعذّر التحويل عبر Office: {exc}")
    finally:
        try:
            if doc is not None:
                doc.Close(False)
        except Exception:
            pass
        try:
            if app is not None:
                app.Quit()
        except Exception:
            pass
    if target.exists() and target.stat().st_size > 0:
        return target
    raise OfficeError("لم يتم إنتاج الملف الناتج.")
