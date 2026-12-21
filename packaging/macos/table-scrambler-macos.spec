# -*- mode: python ; coding: utf-8 -*-
import os
_ROOT = os.path.abspath(os.path.join(SPECPATH, '..', '..'))
a = Analysis(
    [os.path.join(_ROOT, 'gui.py')],
    pathex=[_ROOT],
    binaries=[],
    datas=[],
    hiddenimports=['openpyxl', 'regions', 'profiles.training_request', 'scrambler', 'PyQt5', 'PyQt5.sip'],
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
    [],
    exclude_binaries=True,
    name='TableScrambler',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=False,
)
coll = COLLECT(
    exe,
    a.binaries,
    a.zipfiles,
    a.datas,
    strip=False,
    upx=False,
    name='TableScrambler',
)
app = BUNDLE(
    coll,
    name='TableScrambler.app',
    icon=None,
    bundle_identifier='local.tablescrambler',
    info_plist={
        'CFBundleName': 'Table Scrambler',
        'CFBundleDisplayName': 'Объединение заявок',
        'NSHighResolutionCapable': True,
    },
)
