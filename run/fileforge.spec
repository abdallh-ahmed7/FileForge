# -*- mode: python ; coding: utf-8 -*-
hiddenimports = [
    'docx', 'pptx', 'openpyxl', 'img2pdf', 'reportlab', 'arabic_reshaper', 'bidi', 'yaml',
    'fitz', 'pymupdf', 'lxml.etree',
]

datas = [('../app/web', 'web'), ('../app/assets', 'assets')]

a = Analysis(
    ['run.py'],
    pathex=['../app'],
    binaries=[],
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    runtime_hooks=[],
    excludes=['tkinter', 'matplotlib', 'pandas', 'scipy', 'IPython', 'pytest'],
    noarchive=False,
)
pyz = PYZ(a.pure, a.zipped_data)
exe = EXE(
    pyz, a.scripts, [],
    exclude_binaries=True,
    name='FileForge',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=True,
)
coll = COLLECT(
    exe,
    a.binaries,
    a.zipfiles,
    a.datas,
    strip=False,
    upx=False,
    upx_exclude=[],
    name='FileForge',
)
