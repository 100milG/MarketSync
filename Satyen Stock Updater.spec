# -*- mode: python ; coding: utf-8 -*-


a = Analysis(
    ['StockUpdaterApp.py'],
    pathex=[],
    binaries=[],
    datas=[('data\\Satyen Share Prediction data updated 6th Juky 2026.xlsx', '.')],
    hiddenimports=[],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['torch', 'tensorflow', 'matplotlib', 'IPython', 'scipy', 'numba', 'llvmlite', 'pyarrow', 'sympy'],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name='Satyen Stock Updater',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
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
    name='Satyen Stock Updater',
)
