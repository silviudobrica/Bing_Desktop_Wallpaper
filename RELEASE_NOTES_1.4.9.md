# Bing Daily Wallpaper v1.4.9

## Release Title
Bing Daily Wallpaper v1.4.9 - Faster start on Windows, shortcut opens the running app, lower memory use

## Release Notes

### Changes

#### The app no longer unpacks itself on every start (Windows)
- Until now `BingWallpaper.exe` was a single file that unpacked about 1,000 files into `%TEMP%` each time it started. On PCs where an antivirus scans every file as it is written, that could take many minutes, during which the app looked like it was not starting at all.
- The app is now installed as `BingWallpaper.exe` plus an `_internal` folder next to it, unpacked once by the installer. Nothing is unpacked at launch.
- Shortcuts, `config.json` and logs stay where they were, so installing over an older version works as before.
- The installer is still a single `InstallBingWallpaper.exe`. Its own window can still take a while to appear on such PCs, because the installer itself is unpacked when it starts.

#### The shortcut opens the window of an already running app (Windows)
- Starting the app while it was already running (for example from the desktop shortcut) used to exit silently, with no window.
- It now asks the running app to open its Preview / Gallery window and bring it to the front.
- If the app is still starting, the request is kept and the window opens as soon as it is ready.
- A first start still goes to the tray without opening a window, as before.

#### Lower memory use with the window open (Windows)
- The Preview / Gallery window kept a full-size copy of every image it had shown. With 4K wallpapers that is about 25 MB per image, and it grew while scrolling the gallery.
- It now keeps copies no larger than they are drawn: screen size for the preview and a small size for each thumbnail.

#### Build
- The Windows build no longer uses UPX compression, leaves out Tcl time zone and message files the app never reads, and signs `BingWallpaper.exe` before it is packed into the installer.

#### Linux
- No changes.

### Versioning
- Centralized app version updated to `1.4.9`.
- EXE version resource regenerated via `generate_version_info.py`.
