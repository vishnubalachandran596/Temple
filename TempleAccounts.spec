# -*- mode: python ; coding: utf-8 -*-

from pathlib import Path

APP_VERSION = Path("VERSION").read_text(encoding="utf-8").strip() or "1.0.0"

a = Analysis(
    ['app.py'],
    pathex=[],
    binaries=[],
    datas=[('web', 'web'), ('config', 'config')],
    hiddenimports=['openpyxl.cell._writer'],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name='TempleAccounts',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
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
    upx=False,
    upx_exclude=[],
    name='TempleAccounts',
)
app = BUNDLE(
    coll,
    name='TempleAccounts.app',
    icon=None,
    bundle_identifier='com.templeaccounts.app',
    info_plist={
        'CFBundleShortVersionString': APP_VERSION,
        'CFBundleVersion': APP_VERSION,
        'NSHighResolutionCapable': True,
        'NSSupportsAutomaticTermination': False,
        'NSSupportsSuddenTermination': False,
    },
)
