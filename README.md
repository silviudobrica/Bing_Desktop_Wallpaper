# Bing Daily Wallpaper

A lightweight system tray application that automatically sets your desktop background to the daily Bing image. It runs on Windows (installer) and on Linux (Flatpak, KDE Plasma first; see [Linux](#linux-kde-plasma-gnome-as-a-flatpak)).

## Features
- **Daily Updates**: Automatically checks for and downloads the latest Bing wallpaper (default: every 12 hours).
- **In-App Updater**: Checks GitHub releases, downloads the latest installer, launches it, and exits the app cleanly for upgrade.
- **Standalone App**: Runs entirely offline after installation. No Python or external dependencies required for the end user.
- **User-Level Install**: Installs to your local profile (`%LOCALAPPDATA%`) without requiring Administrator privileges.
- **Windows Installed Apps Integration**: Appears in Windows Apps/Installed Apps with proper uninstall registration.
- **System Tray Icon**: Sits quietly in your taskbar. Right-click for Preview/Gallery, Settings, Check Now, Check for Updates, interval control, and Exit.
- **Settings + Status UI**: Configure interval/proxy/startup in-app and view live health status.
- **Preview Gallery**: View and re-apply past wallpapers easily.
- **Lock Screen (optional)**: Also apply the daily image to the Windows lock screen. Enabling it switches the lock screen from Windows Spotlight to Picture mode. Not available on PCs where an organization policy enforces the lock screen image.
- **Backfill and Fallback**: Downloads wallpapers you missed while the PC was off (up to 7 days) and falls back to 1920x1080 when Bing has no UHD version.
- **Retention**: Optionally delete wallpapers older than N days to keep the Pictures folder small.
- **Region**: Choose the Bing market (en-US, de-DE, fr-FR, ...) for the daily image.
- **Resilient Checks**: After a failed check the app retries with increasing backoff (2 min to 1 h) and stays quiet for the first few failures, so a slow network at login no longer produces error pop-ups.
- **Verified Updates**: Downloaded installers are checked against the SHA-256 digest GitHub publishes for the release asset before they run.
- **Windows Polish**: High-DPI awareness, keyboard shortcuts, and executable version metadata.
- **Smart Logging**: Auto-rotating logs keep your system clean.

## Linux (KDE Plasma, GNOME) as a Flatpak

The same app, with the same window, settings and tray menu, is available for Linux as a Flatpak built with PySide6 on the KDE runtime. It shares `bing_core.py` and `bing_service.py` with the Windows app; only the desktop integration differs (`platform_linux.py`).

- **Wallpaper**: KDE Plasma through the shell's scripting interface (silent); GNOME and other desktops through the XDG Wallpaper portal (the desktop may ask once).
- **Lock screen**: KDE through `kscreenlockerrc`; GNOME through gsettings or the portal.
- **Login screen (optional)**: Plasma Login Manager, the login screen of Plasma 6.6 and later. Turning the option on asks for the administrator password once; the daily images after that need none.
- **Proxies**: the system proxy is looked up before every request through the XDG ProxyResolver portal, then KDE's `kioslaverc`, GNOME's gsettings and the environment, so a changed proxy is used by the very next download. An explicit proxy in Settings still wins.
- **Autostart**: the XDG Background portal (Settings > Run at Startup).
- **Notifications**: the XDG Notification portal in the Flatpak (wallpaper changed, update available, repeated failures); the tray icon outside it.
- **Updates**: "Check for Updates" (daily in the background, or from the tray menu or Settings) downloads the new `BingWallpaper.flatpak` from the GitHub release, verifies its SHA-256, installs it through the host's `flatpak install` and restarts the app, like the Windows updater. A per-user install updates without a password; a system-wide install asks for the administrator password. Once the app is on Flathub, Discover / `flatpak update` do the same.

Install the bundle attached to a release (`BingWallpaper.flatpak`), or run from a checkout:

```
flatpak install --user BingWallpaper.flatpak
# or, without Flatpak:
python3 -m venv .venv && .venv/bin/pip install -r requirements-linux.txt && .venv/bin/python bing_qt_app.py
```

Install per-user (`--user`) so the app can update itself without a password. To install a bundle over a copy that is already installed, add `--reinstall`; Flatpak otherwise refuses with "already installed". Settings and downloaded wallpapers are kept across updates and reinstalls.

See [WALKTHROUGH.md](WALKTHROUGH.md#linux-flatpak) for details and the manifest in `flatpak/`.

## Keyboard Shortcuts
- **Esc**: Hide/close active app window.
- **Ctrl+R** or **F5**: Trigger immediate wallpaper check.
- **Ctrl+,**: Open Settings.

## Update Flow (Windows)
1. Run **Check for Updates** from tray menu or Settings.
2. If a newer version exists, choose **Download and install now**.
3. The app downloads the latest installer to `%TEMP%\BingWallpaper\updates`, launches it, and closes itself.
4. Complete upgrade in the installer UI.

## Requirements
* **End Users:** Windows 10 or 11 (No other software required), or Linux with Flatpak and the Flathub remote (for the KDE runtime).
* **Developers:** Python 3.10+ (Only if running from source or building the installer). Install tooling with `pip install -r requirements-dev.txt`; unit tests run with `python -m pytest`. CI on GitHub Actions runs the checks and builds the installer.

## Quick Start (Windows)
1. Download the latest installer (`InstallBingWallpaper.exe`).
2. Run it and click **Install**.
3. The app will launch automatically and appear in your system tray.

See [WALKTHROUGH.md](WALKTHROUGH.md) for detailed installation, building, and troubleshooting instructions.