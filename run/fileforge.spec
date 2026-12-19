# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller spec: one-file FileForge.exe that serves the bundled web UI.

Build from the repository root (works from any working directory):
    pyinstaller --clean --noconfirm run/fileforge.spec

Result: dist/FileForge.exe (single file, no console window).
"""
import os

ROOT = os.path.abspath(os.path.join(globals().get("SPECPATH", os.getcwd()), ".."))
APP = os.path.join(ROOT, "app")
ICON = os.path.join(APP, "assets", "fileforge.ico")

hiddenimports = [
    'docx', 'pptx', 'openpyxl', 'img2pdf', 'reportlab', 'arabic_reshaper', 'bidi', 'yaml',
    'fitz', 'pymupdf', 'lxml.etree',
    # the app package itself (imported by run.py through the sys.path bootstrap)
    'fileforge', 'fileforge.__main__', 'fileforge.server', 'fileforge.jobs',
    'fileforge.convert', 'fileforge.kinds', 'fileforge.config', 'fileforge.office',
]

datas = [
    (os.path.join(APP, "web"), "web"),
    (os.path.join(APP, "assets"), "assets"),
]

a = Analysis(
    ['run.py'],
    pathex=[APP],
    binaries=[],
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    runtime_hooks=[],
    excludes=['tkinter', 'matplotlib', 'pandas', 'scipy', 'IPython', 'pytest'],
    noarchive=False,
)

pyz = PYZ(a.pure, a.zipped_data)

# One-file build: everything goes into the EXE, so there is no COLLECT step.
exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.zipfiles,
    a.datas,
    [],
    name='FileForge',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=ICON if os.path.exists(ICON) else None,
)
