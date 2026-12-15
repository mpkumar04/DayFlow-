# -*- mode: python ; coding: utf-8 -*-

a = Analysis(
    ['app.py'],
    pathex=[],
    binaries=[],
    datas=[
        ('assets\\icons\\DayFlow.ico', 'assets\\icons'),
        ('assets\\images\\DayFlow.png', 'assets\\images'),
        ('assets\\images\\DayFlow_16.png', 'assets\\images'),
        ('assets\\images\\DayFlow_24.png', 'assets\\images'),
        ('assets\\images\\DayFlow_32.png', 'assets\\images'),
        ('assets\\images\\DayFlow_48.png', 'assets\\images'),
        ('assets\\images\\DayFlow_64.png', 'assets\\images'),
        ('assets\\images\\DayFlow_128.png', 'assets\\images'),
    ],
    hiddenimports=[],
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
    name='DayFlow',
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
    icon='assets\\icons\\DayFlow.ico',
)
