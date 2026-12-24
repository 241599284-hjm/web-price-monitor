# PyInstaller spec - single-file Windows .exe
# Build on Windows with:  py -m PyInstaller --clean --noconfirm price_monitor.spec
# (or just double-click build_exe.bat)
# -*- mode: python ; coding: utf-8 -*-

a = Analysis(
    ['price_monitor.py'],
    pathex=[],
    binaries=[],
    # Bundle the sample data so the .exe works out of the box on double-click.
    datas=[('sample_data', 'sample_data')],
    hiddenimports=[],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='WebPriceMonitor',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=True,  # keep the console so users see progress and errors
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
