# -*- mode: python ; coding: utf-8 -*-
#
# One-dir build: dist\BingWallpaper\BingWallpaper.exe + dist\BingWallpaper\_internal.
# A one-file build unpacks ~1000 files into %TEMP% on every launch, which takes
# minutes on machines where an antivirus scans each file as it is written.


def _drop_unused_tcl_data(datas):
    # Tcl's timezone database and message catalogs are ~740 small files the app
    # never reads (no Tcl "clock" usage); every file costs an antivirus scan.
    unused = ('_tcl_data/tzdata/', '_tcl_data/msgs/')
    return [d for d in datas if not d[0].replace('\\', '/').startswith(unused)]


a = Analysis(
    ['bing_daily_wallpaper.py'],
    pathex=[],
    binaries=[],
    datas=[('_version.py', '.')],
    hiddenimports=[],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    # Pillow imports numpy only if it happens to be installed on the build machine.
    excludes=['numpy'],
    noarchive=False,
    optimize=0,
)
a.datas = _drop_unused_tcl_data(a.datas)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name='BingWallpaper',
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
    version='file_version_info.txt',
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    upx_exclude=[],
    name='BingWallpaper',
)
