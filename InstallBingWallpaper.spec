# -*- mode: python ; coding: utf-8 -*-
#
# The installer stays a single downloadable exe (the in-app updater fetches it by
# name). The app itself travels inside it as one archive, dist\BingWallpaper.zip,
# which build_installer.ps1 creates from the one-dir app build.


def _drop_unused_tcl_data(datas):
    # See BingWallpaper.spec: fewer files to unpack means a faster start.
    unused = ('_tcl_data/tzdata/', '_tcl_data/msgs/')
    return [d for d in datas if not d[0].replace('\\', '/').startswith(unused)]


a = Analysis(
    ['installer.py'],
    pathex=[],
    binaries=[],
    datas=[('dist\\BingWallpaper.zip', '.'), ('_version.py', '.')],
    hiddenimports=[],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
    optimize=0,
)
a.datas = _drop_unused_tcl_data(a.datas)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='InstallBingWallpaper',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    version='file_version_info.txt',
)
