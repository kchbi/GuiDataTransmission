# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.utils.hooks import collect_all

import os
root_dir = os.path.abspath('..')

datas, binaries, hiddenimports = collect_all('customtkinter')
datas += [
    (os.path.join(root_dir, 'firmware'), 'firmware'),
    (os.path.join(root_dir, 'config.json'), '.'),
    (os.path.join(root_dir, 'OrbitandSkyline.jpg'), '.'),
    (os.path.join(root_dir, 'logo.ico'), '.'),
    (os.path.join(root_dir, 'logo_light.png'), '.'),
    (os.path.join(root_dir, 'logo_dark.png'), '.')
]

a = Analysis(
    ['main.py'],
    pathex=[],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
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
    a.binaries,
    a.datas,
    [],
    name='AssemblyCheckPro',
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
    icon=[os.path.join(root_dir, 'logo.ico')],
)
