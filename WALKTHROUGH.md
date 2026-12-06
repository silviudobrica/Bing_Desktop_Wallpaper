# Bing Daily Wallpaper - User Guide & Walkthrough

## Installation Guide

### Option 1: Using the Installer (Recommended for Users)
1. **Download/Build**: Obtain `InstallBingWallpaper.exe` from the `dist` folder.
2. **Run**: Double-click the installer.
   - **No Admin Rights Needed**: The app installs to your local user profile, so you do not need Administrator privileges.
   - **Offline Ready**: The installer includes all necessary files. You do not need an internet connection to install (though you need one to fetch wallpapers!).
3. **Finish**: Click **Install**. The app will start automatically, and a shortcut will be added to your Startup folder (if selected).

### Option 2: Building from Source (For Developers)

If you want to modify the code or rebuild the installer:

1. **Install Python**: Ensure Python 3.10+ is installed.
2. **Install Dependencies**:
   ```powershell
   pip install -r requirements-dev.txt
   ```
### Run the Build Script

PowerShell:
   ```powershell
   .\build_installer.ps1
   ```

Optional signing (if you have a PFX certificate):
   ```powershell
   $env:SIGN_CERT_PATH = "C:\path\to\codesign.pfx"
   $env:SIGN_CERT_PASSWORD = "your-password"
   .\build_installer.ps1
   ```

If signing variables are not set, the build still succeeds and skips signing.

Optional pre-commit check (recommended for contributors):
   ```powershell
   pip install pre-commit
   pre-commit install
   ```

This enables a local hook that verifies `_version.py` and `file_version_info.txt` stay in sync before each commit.
It also compiles the core Python files to catch syntax errors before commit.
Additionally, a lightweight smoke check validates packaging-critical wiring (spec metadata and build script version generation), and the unit tests run.

### Tests and CI

Pure logic (version comparison, Bing API parsing, proxy parsing, retry backoff, retention, installer asset and checksum selection) lives in `bing_core.py` with no GUI or network dependencies. Run the unit tests with:

   ```powershell
   python -m pytest -q
   ```

GitHub Actions (`.github/workflows/ci.yml`) runs the compile step, version sync check, smoke check and unit tests on every push and pull request, then builds the installer on `windows-latest` and uploads `InstallBingWallpaper.exe` plus its `.sha256` file as a workflow artifact.

### Publishing a release

Releases are published by CI when a version tag is pushed. The tag must match `_version.py`:

1. Bump `__version__` in `_version.py` and the fallback `VERSION` constants in `bing_daily_wallpaper.py`, `bing_qt_app.py` and `installer.py`, run `python generate_version_info.py`, add a `<release>` entry to `flatpak/io.github.silviudobrica.BingWallpaper.metainfo.xml`, and write `RELEASE_NOTES_<version>.md`.
2. Commit, then tag and push:

   ```powershell
   git tag v1.4.7
   git push origin main v1.4.7
   ```

3. The `release` job waits for the tests and the build, verifies that the tag matches `_version.py`, creates the GitHub release named `Bing Daily Wallpaper v<version>` with `RELEASE_NOTES_<version>.md` as its body (GitHub-generated notes if the file is missing), and attaches the CI-built `InstallBingWallpaper.exe` and `BingWallpaper.flatpak`, each with its `.sha256`. Tags containing a `-` (for example `v1.4.0-beta1`) are marked as pre-releases.

The in-app updater picks up the new release from the GitHub API and verifies the download against the digest GitHub computes for the attached asset.

### Release checksums

`build_installer.ps1` writes `dist\InstallBingWallpaper.exe.sha256`. The in-app updater verifies the downloaded installer against the SHA-256 digest GitHub publishes for release assets; if a release has no digest, it looks for a 64-character hash next to the asset name in the release notes. A mismatch discards the download and reports an error.

This script will:

*   **Compile** bing\_daily\_wallpaper.py into a standalone EXE.
    
*   **Bundle** that EXE inside installer.py.
    
*   **Output** the final installer to the dist folder.
    

Usage Guide
-----------

### System Tray

The app runs in the background. Look for the Bing icon in your system tray (near the clock).

**Right-Click Menu:**

*   **Preview / Gallery:** Opens the visual gallery of downloaded wallpapers.
*   **Settings:** Opens full app settings (interval, proxy, startup, update check, quick folder actions).
    
*   **Check Now:** Forces an immediate update check.

*   **Check for Updates:** Checks GitHub for a newer app version and offers direct install.
    
*   **Interval:** Set how often to check (15 mins to 24 hours).
    
*   **Exit:** Quits the app completely.

### Keyboard Shortcuts

*   **Esc:** Hide/close active app window.
*   **Ctrl+R** or **F5:** Trigger immediate wallpaper check.
*   **Ctrl+,**: Open Settings.
    

Configuration & Data Locations
------------------------------

The application follows standard Windows practices for file storage:

*   **Wallpapers:** %USERPROFILE%\\Pictures\\Bing_(Your downloaded images are kept here so you can easily find them.)_
    
*   **Configuration:** %LOCALAPPDATA%\\Programs\\BingWallpaper\\config.json_(Stores your proxy settings and update interval preference.)_

Wallpaper options (Settings > Wallpaper)
---------------------------------------

*   **Bing market:** Region of the daily image, e.g. `en-US`, `de-DE`, `fr-FR`. Default `en-US`.
*   **Keep images for (days):** Wallpapers older than this are deleted after each check. `0` keeps everything (default). The image currently in use is never deleted.
*   **Backfill missed days:** Downloads up to 7 recent images you missed while the PC was off, within the retention window. Default `7`, `0` disables.
*   **Also set the Windows lock screen image:** Off by default. Uses the Windows lock screen API as the current user (no admin rights). Enabling it switches the lock screen from Windows Spotlight (or a slideshow) to Picture mode, because Windows ignores the picture while Spotlight is active; to go back to Spotlight, untick the option and pick Windows Spotlight again in Settings > Personalization > Lock screen. The change is visible the next time you lock the PC. If your organization enforces a lock screen image by policy, the app detects this and reports it in the status panel instead of silently failing.

The corresponding `config.json` keys are `market`, `keep_images_days`, `backfill_days` and `set_lock_screen`.

If Bing does not offer a UHD version of an image, the app falls back to 1920x1080 automatically. After a failed check the app retries after 2, 5, 15, 30 and then 60 minutes instead of waiting a full interval, and only shows an error notification from the third consecutive failure on.
    
*   **Logs:** %LOCALAPPDATA%\\Programs\\BingWallpaper\\logs\\_(Technical logs for troubleshooting.)_
    

Troubleshooting
---------------

### "I don't see the icon!"

*   Click the ^ (Show hidden icons) arrow in the taskbar.
    
*   Check if the process BingWallpaper.exe is running in Task Manager.
    

### Images aren't downloading

*   **Check Internet:** Ensure you can visit bing.com in your browser.
    
*   **Check Logs:** Open the log folder (see path above) and view bing\_wallpaper.log. Look for "ConnectionError" or "Proxy" errors.
    
*   **Proxy Settings:** If you are on a corporate network:
    
    *   The app attempts to auto-detect proxies.
        
    *   You can manually edit config.json to add your proxy URL and Port if auto-detection fails.
        

### App doesn't start on login

*   Run the installer again and ensure "Run at Startup" is checked.
    
*   Alternatively, press Win+R, type shell:startup, and ensure a shortcut to **Bing Wallpaper** exists there.

### Upgrade / Update behavior

*   From tray or Settings, choose **Check for Updates**.
*   If a new version is available and you choose install, the app downloads installer to `%TEMP%\BingWallpaper\updates`.
*   The app launches the installer and exits itself to avoid file lock issues during upgrade.

### Uninstall behavior

*   The app registers in Windows Installed Apps for normal uninstall flow.
*   Uninstall removes app files, startup/start menu/desktop shortcuts, and installed-apps registry entry.
*   If a file is briefly locked, delayed cleanup is scheduled automatically.

Phase 4 Verification Checklist
-----------------------------

After building and installing, verify the following:

*   **DPI / UI:** Open Settings and Preview on high DPI scaling (125%/150%+). Windows should be crisp and usable.
*   **Keyboard:** In Preview window, test: `Esc` (hide), `Ctrl+R` or `F5` (Check Now), `Ctrl+,` (open Settings).
*   **Updater:** Use **Check for Updates** from tray or Settings. If a newer release exists, choose automatic download/install.
*   **Metadata:** In Explorer, open EXE Properties -> Details and confirm Product/File version fields are populated.
*   **Signing (if configured):** In EXE Properties -> Digital Signatures, verify signature and timestamp are present.

Linux (Flatpak)
---------------

The Linux app (`bing_qt_app.py`, PySide6) is the same application on a different desktop layer:

| Layer | Windows | Linux |
| --- | --- | --- |
| Shared logic | `bing_core.py`, `bing_service.py` | same files |
| Desktop integration | `platform_windows.py` | `platform_linux.py` |
| UI | Tk + pystray (`bing_daily_wallpaper.py`) | PySide6 (`bing_qt_app.py`) |
| Packaging | PyInstaller + installer | Flatpak (`flatpak/`) |

*   **Files:** config in `~/.var/app/io.github.silviudobrica.BingWallpaper/config/bing-wallpaper/config.json` (or `~/.config/bing-wallpaper/` outside Flatpak), logs under the matching `data/bing-wallpaper/logs/`, wallpapers in `~/Pictures/Bing` (the XDG Pictures folder).
*   **Wallpaper and lock screen:** KDE Plasma gets the wallpaper through `org.kde.plasmashell` scripting and the lock screen through `kscreenlockerrc`. GNOME uses gsettings outside Flatpak and the XDG Wallpaper portal inside it (one portal call sets both background and lock screen). Other desktops use the portal; if it has no wallpaper backend the status panel reports it.
*   **Login screen:** Settings > *Also set the login screen image* covers Plasma Login Manager (the option is greyed out when it is not installed; SDDM is not supported). The login manager keeps its wallpaper in the root-owned `/etc/plasmalogin.conf` and runs as its own account, `plasmalogin`, which cannot read a private home folder. So the app keeps one fixed copy of the current image, `~/Pictures/Bing/.login-screen/wallpaper.jpg`, and:
    *   when the option is turned on, asks KDE's own settings helper (the one behind System Settings > Login Screen) to point the image wallpaper at that file. This is the only step that needs the administrator password. Every other setting in `plasmalogin.conf` is kept.
    *   on every wallpaper change, replaces the copy and makes sure the `plasmalogin` account may pass through `~`, `~/Pictures` and `~/Pictures/Bing` (`setfacl -m u:plasmalogin:x`: it can reach the image, but not list or read anything else).

    The new image shows the next time the login screen starts (log out or reboot). Choosing a wallpaper in System Settings > Login Screen takes the login manager away from the app's file again; the status panel then says so, and unticking and ticking the option points it back. Turning the option off leaves the last image in place until you choose another one there.
*   **Proxy:** before every request the app asks the XDG ProxyResolver portal for the proxy of that URL, then falls back to `~/.config/kioslaverc` (manual, PAC and environment-variable modes), GNOME's `org.gnome.system.proxy`, and finally `http_proxy`/`https_proxy`. Nothing is cached, so changing the system proxy takes effect immediately. The Settings proxy fields override all of this.
*   **Startup:** Settings > Run at Startup asks the Background portal for autostart (`bing-wallpaper --hidden`); outside Flatpak it writes `~/.config/autostart/io.github.silviudobrica.BingWallpaper.desktop`.
*   **Tray:** StatusNotifier, shown by Plasma out of the box. On GNOME without a tray extension the window stays visible and closing it quits the app.
*   **Notifications:** in the Flatpak they go through the XDG Notification portal with normal priority; the sandbox cannot reach `org.freedesktop.Notifications`, which is what the tray icon would use. Outside Flatpak the tray icon shows them, with the portal and `notify-send` as fallbacks. A notification that cannot be delivered is written to the log.
*   **Updates:** "Check for Updates" (tray menu or Settings, and once a day in the background) compares with the latest GitHub release. In the Flatpak it then offers to download the release's `BingWallpaper.flatpak`, verifies it against the SHA-256 GitHub publishes for the asset, installs it with `flatpak install --user` through the host (for a system-wide install: `pkexec flatpak install --system`, which shows the desktop's password prompt), and restarts. This needs the `org.freedesktop.Flatpak` permission in the manifest, which a Flathub submission would drop in favour of store updates. Running from a plain checkout, the dialog opens the release page instead. The bundle is downloaded to the app's data directory under `updates/` and deleted after a successful install.

### Installing and updating the Flatpak

Download `BingWallpaper.flatpak` from the release page and install it for your user:

```
flatpak install --user BingWallpaper.flatpak
```

*   **Per-user or system-wide:** a per-user install (`--user`) lives in your home directory and updates itself without a password; this is the recommended way. A system-wide install (`--system`) needs the administrator password for every update, and the in-app updater shows the desktop's password prompt. The two are separate installs: installing per-user next to a system-wide copy gives two copies, so remove one first.
*   **Installing over an existing copy:** `flatpak install` refuses a bundle when the app is already installed, even for a newer version. Add `--reinstall` (`flatpak install --user --reinstall BingWallpaper.flatpak`); the in-app updater does this itself.
*   **Versions 1.4.1 to 1.4.4 on a system-wide install** cannot update themselves ("Flatpak system operation InstallBundle not allowed for user"). Install 1.4.5 or later by hand once with `flatpak install --system --reinstall BingWallpaper.flatpak`, or switch to a per-user install as below.
*   **Switching from system-wide to per-user:** quit the app from the tray menu first (Exit), then `flatpak uninstall --system io.github.silviudobrica.BingWallpaper` and `flatpak install --user BingWallpaper.flatpak`. The KDE runtime that is already installed system-wide is reused.
*   **Settings are kept:** updates, reinstalls and a plain uninstall leave `~/.var/app/io.github.silviudobrica.BingWallpaper/` and `~/Pictures/Bing` alone. Only `flatpak uninstall --delete-data` removes the settings.

### Linux troubleshooting

*   **No notifications:** update to 1.4.2 or later, and check that notifications for Bing Wallpaper are not disabled in the desktop's notification settings.
*   **"Directory not empty" when uninstalling or reinstalling a system-wide copy:** the same version was reinstalled more than once while the app was running, so Flatpak could not set the old copy aside a second time. Stop the app with `flatpak kill io.github.silviudobrica.BingWallpaper`, then remove what is left: `sudo rm -rf /var/lib/flatpak/app/io.github.silviudobrica.BingWallpaper`, `sudo rm -f /var/lib/flatpak/exports/share/applications/io.github.silviudobrica.BingWallpaper.desktop` and `sudo flatpak repair --system`.
*   **Logs:** the main window's Open Logs button, or `~/.var/app/io.github.silviudobrica.BingWallpaper/data/bing-wallpaper/logs/bing_wallpaper.log`.

### Building the Flatpak

Build locally (needs `flatpak-builder` and the Flathub remote for `org.kde.Sdk//6.11` and `io.qt.PySide.BaseApp//6.11`):

```
flatpak-builder --user --install --force-clean build-dir flatpak/io.github.silviudobrica.BingWallpaper.yml
flatpak run io.github.silviudobrica.BingWallpaper
```

CI builds `BingWallpaper.flatpak` on every push (artifact) and attaches it to the GitHub release on a `v*` tag, next to the Windows installer. After changing `flatpak/requirements-flatpak.txt`, regenerate `flatpak/python3-requirements.json` with `flatpak-pip-generator`.
