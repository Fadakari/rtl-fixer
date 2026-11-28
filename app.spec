# -*- mode: python ; coding: utf-8 -*-
import sys

a = Analysis(
    ['app.py'],
    pathex=[],
    binaries=[],
    datas=[],
    hiddenimports=[
        'rtl_fixer',
        'rtl_fixer.cli',
        'rtl_fixer.docx_fixer',
        'rtl_fixer.pptx_fixer',
        'rtl_fixer.xlsx_fixer',
        'rtl_fixer.odf_fixer',
        'rtl_fixer.subtitle_fixer',
        'rtl_fixer.win_dnd',
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        'docx',
        'pptx',
        'openpyxl',
        'xlsxwriter',
        'django',
        'rest_framework',
        'corsheaders',
        'pymysql',
        'edge_tts',
        'aiohttp',
        'requests',
        'win32com',
        'pythoncom',
        'pywintypes',
        'jdatetime',
        'PIL',
        'numpy',
        'matplotlib',
        'pandas',
        'scipy',
    ],
    noarchive=False,
    optimize=1,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='app',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)

if sys.platform == 'darwin':
    app = BUNDLE(
        exe,
        name='RTL-Fixer.app',
        icon=None,
        bundle_identifier='com.rtlfixer.app',
    )
