# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.utils.hooks import collect_data_files, collect_submodules

docx_data = collect_data_files('docx')

a = Analysis(
    ['gongwen_gui.py'],
    pathex=[],
    binaries=[],
    datas=docx_data + [
        ('gongwen', 'gongwen'),
    ],
    hiddenimports=collect_submodules('docx') + [
        'pkg_resources',
        'pkg_resources.extern',
        'docx.oxml.ns',
        'docx.opc.parts.coreprops',
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        'tkinter',
        'matplotlib',
        'numpy',
        'scipy',
        'pandas',
        'IPython',
        'jupyter',
        'notebook',
    ],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name='公文格式修正工具',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    codesign_identity=None,
    entitlements_file=None,
)
coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=True,
    upx_exclude=[],
    name='公文格式修正工具',
)
