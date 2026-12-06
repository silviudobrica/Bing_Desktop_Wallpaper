# Bing Daily Wallpaper v1.4.7

## Release Title
Bing Daily Wallpaper v1.4.7 - Login screen image on Plasma, and title, copyright and quiz under the preview

## Release Notes

### New

#### Login screen image (Linux, Plasma Login Manager)
- New option in Settings: **Also set the login screen image**. It covers Plasma Login Manager, the login screen of Plasma 6.6 and later. The option is greyed out when Plasma Login Manager is not installed; SDDM is not supported.
- Turning the option on asks for the administrator password once. The app uses KDE's own settings helper (the one behind System Settings > Login Screen) to point the login screen wallpaper at one fixed file, `~/Pictures/Bing/.login-screen/wallpaper.jpg`. All other login manager settings are kept.
- After that, every new wallpaper only replaces that file, with no password prompt. The new image shows the next time the login screen starts (log out or reboot).
- The login screen runs as its own account, `plasmalogin`, which cannot enter a private home folder. The app therefore lets that account pass through `~`, `~/Pictures`, `~/Pictures/Bing` and the `.login-screen` folder (`setfacl -m u:plasmalogin:x`). It can reach the image, but cannot list those folders or read anything else in them.
- Choosing a wallpaper in System Settings > Login Screen takes the login screen away from the app's file. The status panel then says so; untick and tick the option to point it back. Turning the option off leaves the last image in place.
- The Flatpak has one new permission for this: `--system-talk-name=org.kde.kcontrol.kcmplasmalogin`.

#### Title, copyright and quiz under the preview (Windows and Linux)
- Under the preview, below the file name, there are three new texts taken from Bing's description of the image:
  - **Copyright**: hover to read the caption and photo credit; click to open Bing's page about the subject.
  - **The title** of the image, for example "Storybook panorama".
  - **Quiz**: click to open the Bing homepage quiz for that day (hover text: "Bing homepage quiz").
- The app saves this description for each image (`image_info.json`, next to `config.json`), so it also shows right after startup and for older images picked from the gallery. It is removed when the image is deleted.
- Images downloaded by earlier versions have no saved description and show no such row. The next check adds it for today's image and for the previous days Bing still lists.
- Links open in the default browser, and only if they are web (`http`/`https`) links.

### Documentation
- README and walkthrough describe the login screen option, what it changes on the system and how to undo it.

### Maintenance
- New tests for the login screen setup, the saved image descriptions and the preview texts. 128 tests in total.

### Versioning
- Centralized app version updated to `1.4.7`.
- EXE version resource regenerated via `generate_version_info.py`.
