"""Pure-function tests for the Linux platform (no D-Bus, no desktop)."""
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import platform_linux as pl  # noqa: E402


@pytest.fixture(autouse=True)
def isolated_home(tmp_path, monkeypatch):
    """No test may touch the real home: Flatpak paths resolve via HOME."""
    home = tmp_path / "home"
    home.mkdir()
    monkeypatch.setenv("HOME", str(home))
    monkeypatch.setenv("XDG_CONFIG_HOME", str(home / ".config"))
    monkeypatch.setenv("XDG_DATA_HOME", str(home / ".local" / "share"))
    return home

# Linux desktop integration: path conventions (HOME, XDG) are POSIX-only.
pytestmark = pytest.mark.skipif(sys.platform != "linux", reason="Linux platform tests")


# ---------------------------------------------------------------- environment
def test_detect_desktop():
    assert pl.detect_desktop({"XDG_CURRENT_DESKTOP": "KDE"}) == "kde"
    assert pl.detect_desktop({"XDG_CURRENT_DESKTOP": "ubuntu:GNOME"}) == "gnome"
    assert pl.detect_desktop({"DESKTOP_SESSION": "plasmawayland"}) == "kde"
    assert pl.detect_desktop({"XDG_CURRENT_DESKTOP": "sway"}) == "other"
    assert pl.detect_desktop({}) == "other"


def test_in_flatpak_from_env():
    assert pl.in_flatpak({"FLATPAK_ID": "x"}) is True


def test_linux_paths_follow_xdg(tmp_path, monkeypatch):
    monkeypatch.setenv("XDG_CONFIG_HOME", str(tmp_path / "cfg"))
    monkeypatch.setenv("XDG_DATA_HOME", str(tmp_path / "data"))
    monkeypatch.setenv("HOME", str(tmp_path))
    (tmp_path / "cfg").mkdir()
    (tmp_path / "cfg" / "user-dirs.dirs").write_text('XDG_PICTURES_DIR="$HOME/Bilder"\n')
    paths = pl.linux_paths()
    assert paths.config_file == tmp_path / "cfg" / "bing-wallpaper" / "config.json"
    assert paths.log_dir == tmp_path / "data" / "bing-wallpaper" / "logs"
    assert paths.image_dir == tmp_path / "Bilder" / "Bing"


def test_pictures_dir_falls_back_to_home(tmp_path, monkeypatch):
    monkeypatch.setenv("XDG_CONFIG_HOME", str(tmp_path / "nothing"))
    monkeypatch.setenv("HOME", str(tmp_path))
    assert pl.xdg_pictures_dir() == tmp_path / "Pictures"


# ---------------------------------------------------------------- proxies
def test_proxies_from_portal_result():
    assert pl.proxies_from_portal_result(["direct://"]) == {}
    assert pl.proxies_from_portal_result(["http://proxy.corp:3128", "direct://"]) == {
        "http": "http://proxy.corp:3128", "https": "http://proxy.corp:3128"}
    assert pl.proxies_from_portal_result(["socks://h:1080"]) == {"http": "socks5h://h:1080", "https": "socks5h://h:1080"}
    assert pl.proxies_from_portal_result([]) == {}


def test_proxies_from_environment_prefers_scheme_specific():
    env = {"http_proxy": "http://a:1", "HTTPS_PROXY": "http://b:2", "all_proxy": "http://c:3"}
    assert pl.proxies_from_environment(env) == {"http": "http://a:1", "https": "http://b:2"}
    assert pl.proxies_from_environment({"ALL_PROXY": "http://c:3"}) == {"http": "http://c:3", "https": "http://c:3"}
    assert pl.proxies_from_environment({}) == {}


KIO_MANUAL = """[Proxy Settings]
ProxyType=1
httpProxy=http://proxy.corp 8080
httpsProxy=https-proxy.corp:8443
NoProxyFor=localhost
"""


def test_kioslaverc_manual():
    assert pl.proxies_from_kioslaverc(KIO_MANUAL) == {"http": "http://proxy.corp:8080", "https": "http://https-proxy.corp:8443"}


def test_kioslaverc_manual_http_only_covers_https():
    text = "[Proxy Settings]\nProxyType=1\nhttpProxy=http://p:1\n"
    assert pl.proxies_from_kioslaverc(text) == {"http": "http://p:1", "https": "http://p:1"}


def test_kioslaverc_none_and_wpad_and_missing():
    assert pl.proxies_from_kioslaverc("[Proxy Settings]\nProxyType=0\nhttpProxy=http://p:1\n") == {}
    assert pl.proxies_from_kioslaverc("[Proxy Settings]\nProxyType=3\n") == {}
    assert pl.proxies_from_kioslaverc("[Other]\nx=1\n") == {}
    assert pl.proxies_from_kioslaverc("not an ini [[[") == {}


def test_kioslaverc_env_variable_names():
    text = "[Proxy Settings]\nProxyType=4\nhttpProxy=HTTP_PROXY\nhttpsProxy=HTTPS_PROXY\n"
    env = {"HTTP_PROXY": "http://e:1", "HTTPS_PROXY": "e2:2"}
    assert pl.proxies_from_kioslaverc(text, env) == {"http": "http://e:1", "https": "http://e2:2"}
    assert pl.proxies_from_kioslaverc(text, {}) == {}


def test_kioslaverc_pac_script_is_fetched_fresh():
    text = "[Proxy Settings]\nProxyType=2\nProxy Config Script=http://corp/proxy.pac\n"
    fetched = []

    def fetch(url):
        fetched.append(url)
        return 'function FindProxyForURL(u, h) { return "PROXY pac.corp:3128; DIRECT"; }'

    assert pl.proxies_from_kioslaverc(text, {}, fetch) == {"http": "http://pac.corp:3128", "https": "http://pac.corp:3128"}
    assert fetched == ["http://corp/proxy.pac"]
    assert pl.proxies_from_kioslaverc(text, {}, None) == {}


def test_proxies_from_gsettings():
    values = {("org.gnome.system.proxy", "mode"): "'manual'",
              ("org.gnome.system.proxy.http", "host"): "'gp'", ("org.gnome.system.proxy.http", "port"): "3128",
              ("org.gnome.system.proxy.https", "host"): "''", ("org.gnome.system.proxy.https", "port"): "0"}
    assert pl.proxies_from_gsettings(lambda s, k: values[(s, k)]) == {"http": "http://gp:3128", "https": "http://gp:3128"}
    values[("org.gnome.system.proxy", "mode")] = "'none'"
    assert pl.proxies_from_gsettings(lambda s, k: values[(s, k)]) == {}


def test_proxy_host_port():
    assert pl.proxy_host_port({"https": "http://proxy.corp:3128"}) == ("proxy.corp", "3128")
    assert pl.proxy_host_port({"http": "proxy.corp:80"}) == ("proxy.corp", "80")
    assert pl.proxy_host_port({}) == ("", "")


class FakeDBus:
    def __init__(self, lookup=None, fail=False):
        self.lookup = lookup
        self.fail = fail
        self.calls = []

    def call(self, bus_name, path, interface, method, signature="", args=(), timeout=30):
        self.calls.append((interface, method, args))
        if self.fail:
            raise RuntimeError("no portal")
        if method == "Lookup":
            return (self.lookup,)
        return ()

    def portal_request(self, interface, method, signature, build_args, timeout=180):
        self.calls.append((interface, method, build_args("tok")))
        return 0, {}


def make_platform(tmp_path, desktop="kde", flatpak=True, dbus=None, environ=None):
    env = {"XDG_CURRENT_DESKTOP": {"kde": "KDE", "gnome": "GNOME", "other": "sway"}[desktop]}
    if flatpak:
        env["FLATPAK_ID"] = pl.APP_ID
    env.update(environ or {})
    paths = pl.LinuxPaths(tmp_path / "data", tmp_path / "cfg" / "config.json", tmp_path / "logs", tmp_path / "pics")
    return pl.LinuxPlatform(paths, launch_command=["bing-wallpaper", "--hidden"], dbus=dbus or FakeDBus(), environ=env)


def test_system_proxies_asks_the_portal_every_time(tmp_path):
    dbus = FakeDBus(lookup=["http://live.corp:3128"])
    p = make_platform(tmp_path, dbus=dbus)
    assert p.system_proxies("https://www.bing.com/") == {"http": "http://live.corp:3128", "https": "http://live.corp:3128"}
    dbus.lookup = ["direct://"]
    assert p.system_proxies("https://www.bing.com/") == {}
    assert len([c for c in dbus.calls if c[1] == "Lookup"]) == 2
    assert p.detect_proxy_values() == ("", "")


def test_system_proxies_falls_back_to_environment_without_portal(tmp_path):
    p = make_platform(tmp_path, desktop="other", flatpak=False, dbus=FakeDBus(fail=True),
                      environ={"https_proxy": "http://env:9"})
    assert p.system_proxies() == {"https": "http://env:9"}


# ---------------------------------------------------------------- wallpaper
def test_kde_wallpaper_goes_through_plasma_shell(tmp_path):
    dbus = FakeDBus()
    p = make_platform(tmp_path, dbus=dbus)
    img = tmp_path / "bing_20261119.jpg"
    img.write_bytes(b"x")
    p.set_wallpaper(img)
    interface, method, args = dbus.calls[-1]
    assert (interface, method) == ("org.kde.PlasmaShell", "evaluateScript")
    assert 'wallpaperPlugin = "org.kde.image"' in args[0] and img.resolve().as_uri() in args[0]


def test_portal_wallpaper_sets_both_when_lock_screen_enabled(tmp_path):
    dbus = FakeDBus()
    p = make_platform(tmp_path, desktop="other", dbus=dbus)

    class Svc:
        config = {"set_lock_screen": True}
    p.bind(Svc())
    img = tmp_path / "bing_20261119.jpg"
    img.write_bytes(b"x")
    p.set_wallpaper(img)
    interface, method, args = dbus.calls[-1]
    assert (interface, method) == ("org.freedesktop.portal.Wallpaper", "SetWallpaperURI")
    assert args[2]["set-on"] == ("s", "both") and args[2]["show-preview"] == ("b", False)
    # the lock screen is then reported as done without a second prompt
    assert p.set_lock_screen(img)[0] is True
    assert len(dbus.calls) == 1


# ---------------------------------------------------------------- lock screen
def test_kde_lock_screen_config_preserves_other_groups():
    text = "[Daemon]\nAutolock=true\n\n[Greeter]\nWallpaperPlugin=org.kde.slideshow\n\n[Greeter][Wallpaper][org.kde.slideshow][General]\nSlidePaths=/x\n"
    out = pl.kde_lock_screen_config(text, "file:///p/bing_20261119.jpg")
    assert "[Daemon]\nAutolock=true" in out
    assert "[Greeter]\nWallpaperPlugin=org.kde.image" in out
    assert "[Greeter][Wallpaper][org.kde.image][General]\nImage=file:///p/bing_20261119.jpg" in out
    assert "SlidePaths=/x" in out
    assert pl.kde_lock_screen_config("", "file:///a.jpg").count("\nImage=file:///a.jpg") == 1


def test_kde_lock_screen_written_atomically(tmp_path, monkeypatch):
    monkeypatch.setenv("XDG_CONFIG_HOME", str(tmp_path / "cfg"))
    p = make_platform(tmp_path, flatpak=False)
    img = tmp_path / "bing_20261119.jpg"
    img.write_bytes(b"x")
    ok, detail = p.set_lock_screen(img)
    assert ok and detail == "kscreenlockerrc"
    rc = (tmp_path / "cfg" / "kscreenlockerrc").read_text()
    assert f"Image={img.resolve().as_uri()}" in rc
    assert not (tmp_path / "cfg" / "kscreenlockerrc.tmp").exists()


# ---------------------------------------------------------------- login screen
PLASMA_LOGIN_CONF = "[Autologin]\n# Username for autologin session\n#User=\nSession=plasma\n\n[General]\n#Namespaces=\n\n"


def test_kconfig_set_keeps_everything_else():
    out = pl.kconfig_set(PLASMA_LOGIN_CONF, ("Autologin",), "User", "silviu")
    assert out == PLASMA_LOGIN_CONF.replace("Session=plasma\n", "Session=plasma\nUser=silviu\n").rstrip("\n") + "\n\n"
    assert pl.kconfig_get(out, ("Autologin",), "User") == "silviu"  # the commented-out #User= is not a value
    out = pl.kconfig_set(out, ("Autologin",), "Session", "kde")
    assert "Session=kde\n" in out and "Session=plasma" not in out and "# Username for autologin session\n#User=\n" in out
    assert pl.kconfig_get(out, ("General",), "Session") is None
    assert pl.kconfig_set("", ("A", "B"), "k", "v") == "[A][B]\nk=v\n"


def test_plasma_login_config_points_the_image_wallpaper_at_the_uri():
    uri = "file:///home/u/Pictures/Bing/.login-screen/wallpaper.jpg"
    assert not pl.plasma_login_points_at(PLASMA_LOGIN_CONF, uri)
    out = pl.plasma_login_config(PLASMA_LOGIN_CONF, uri)
    assert out.startswith(PLASMA_LOGIN_CONF.rstrip("\n"))
    assert "[Greeter]\nWallpaperPluginId=org.kde.image\n" in out
    assert f"[Greeter][Wallpaper][org.kde.image][General]\nImage={uri}\n" in out
    assert pl.plasma_login_points_at(out, uri)
    assert pl.plasma_login_config(out, uri) == out
    # what System Settings writes after copying a picked image: no longer ours
    theirs = out.replace(uri, "file:///var/lib/plasmalogin/wallpapers/wallpaper.jpg")
    assert not pl.plasma_login_points_at(theirs, uri)
    assert pl.plasma_login_config(theirs, uri) == out
    assert not pl.plasma_login_points_at(out.replace("org.kde.image\n", "org.kde.color\n", 1), uri)
    # the image plugin is the default when no plugin is named
    assert pl.plasma_login_points_at(f"[Greeter][Wallpaper][org.kde.image][General]\nImage={uri}\n", uri)


def test_greeter_access_dirs_stop_at_home(tmp_path):
    home = tmp_path / "home"
    folder = home / "Pictures" / "Bing" / ".login-screen"
    assert pl.greeter_access_dirs(folder, home) == [folder, home / "Pictures" / "Bing", home / "Pictures", home]
    assert pl.greeter_access_dirs(tmp_path / "data" / "pics", home) == [tmp_path / "data" / "pics"]


def test_qt_string_map_and_kauth_reply_match_qdatastream():
    core = pytest.importorskip("PySide6.QtCore")
    blob = core.QByteArray()
    stream = core.QDataStream(blob, core.QIODevice.WriteOnly)
    stream.writeQVariant({"config": "[Greeter]\nImage=file:///é.jpg\n", "a": ""})
    # QVariant(QVariantMap) = type id 8, null flag, then the map itself
    assert bytes(blob)[5:] == pl.qt_string_map({"config": "[Greeter]\nImage=file:///é.jpg\n", "a": ""})

    def reply(code, kind, description):
        blob = core.QByteArray()
        stream = core.QDataStream(blob, core.QIODevice.WriteOnly)
        stream.writeUInt32(0)  # empty QVariantMap
        stream.writeInt32(code)
        stream.writeUInt32(kind)
        stream.writeQString(description)
        return bytes(blob)

    assert pl.parse_kauth_reply(reply(0, 2, "")) == (True, "saved")
    ok, detail = pl.parse_kauth_reply(reply(4, 0, ""))
    assert ok is False and "password was not given" in detail
    assert pl.parse_kauth_reply(reply(-1, 1, ""))[1].startswith("the Plasma Login Manager settings helper could not save")
    assert pl.parse_kauth_reply(reply(8, 0, "DBus Backend error"))== (False, "DBus Backend error")
    assert pl.parse_kauth_reply(b"\x00")[0] is False


class LoginDBus(FakeDBus):
    def __init__(self, reply=b"\x00\x00\x00\x00" + b"\x00\x00\x00\x00" + b"\x00\x00\x00\x02" + b"\x00\x00\x00\x00"):
        super().__init__()
        self.reply = reply
        self.kauth = []

    def kauth_action(self, helper_id, action, arguments, timeout=300):
        self.kauth.append((helper_id, action, arguments))
        return self.reply


def login_platform(tmp_path, monkeypatch, config=PLASMA_LOGIN_CONF, flatpak=False, dbus=None):
    """Platform whose login manager config is a temp file and whose system
    commands are recorded instead of run."""
    conf = tmp_path / "plasmalogin.conf"
    if config is not None:
        conf.write_text(config)
    monkeypatch.setattr(pl, "PLASMA_LOGIN_CONFIG", str(conf))
    p = make_platform(tmp_path, flatpak=flatpak, dbus=dbus or LoginDBus())
    p.commands = []

    def run(cmd, timeout):
        p.commands.append(list(cmd))
        if cmd[0] == "test":
            return (0 if conf.exists() else 1), ""
        if cmd[0] == "cat":
            return 0, conf.read_text()
        return 0, ""

    monkeypatch.setattr(p, "_run_system_command", run)
    return p, conf


def test_login_screen_first_setup_asks_once_then_only_replaces_the_copy(tmp_path, monkeypatch, isolated_home):
    pics = isolated_home / "Pictures" / "Bing"
    p, conf = login_platform(tmp_path, monkeypatch)
    p.paths.image_dir = pics
    img = tmp_path / "bing_20261206.jpg"
    img.write_bytes(b"first")
    target = pics / ".login-screen" / "wallpaper.jpg"
    assert p.supports_login_screen and p.login_screen_image_path() == target

    # the daily (background) path never asks for a password
    ok, detail = p.set_login_screen(img)
    assert ok is False and "Settings" in detail and p.dbus.kauth == []
    assert target.read_bytes() == b"first"  # the copy is in place all the same
    assert target.stat().st_mode & 0o777 == 0o644 and target.parent.stat().st_mode & 0o777 == 0o755
    assert p.commands == [["setfacl", "-m", "u:plasmalogin:x", str(target.parent), str(pics), str(pics.parent), str(isolated_home)]]

    # ticking the option in Settings does: one call to KDE's helper with the whole config
    assert p.set_login_screen(img, allow_prompt=True) == (True, "Plasma Login Manager (now set to the app's image)")
    (helper, action, arguments), = p.dbus.kauth
    assert (helper, action) == ("org.kde.kcontrol.kcmplasmalogin", "org.kde.kcontrol.kcmplasmalogin.save")
    wanted = pl.plasma_login_config(PLASMA_LOGIN_CONF, target.as_uri())
    assert arguments == pl.qt_string_map({"config": wanted}) and "Session=plasma" in wanted

    # once the helper has written it, later images need nothing but the copy
    conf.write_text(wanted)
    img.write_bytes(b"second")
    assert p.set_login_screen(img) == (True, "Plasma Login Manager")
    assert target.read_bytes() == b"second" and len(p.dbus.kauth) == 1
    assert not target.with_name("wallpaper.jpg.tmp").exists()


def test_login_screen_reports_cancelled_password_and_failed_acl(tmp_path, monkeypatch, isolated_home):
    denied = b"\x00\x00\x00\x00" + b"\x00\x00\x00\x04" + b"\x00\x00\x00\x00" + b"\x00\x00\x00\x00"
    p, _ = login_platform(tmp_path, monkeypatch, dbus=LoginDBus(denied))
    p.paths.image_dir = isolated_home / "Pictures" / "Bing"
    img = tmp_path / "bing_20261206.jpg"
    img.write_bytes(b"x")
    ok, detail = p.set_login_screen(img, allow_prompt=True)
    assert ok is False and "password was not given" in detail

    monkeypatch.setattr(p, "_run_system_command", lambda cmd, timeout: (1, "setfacl: Option -m: Invalid argument near character 3\n"))
    ok, detail = p.set_login_screen(img, allow_prompt=True)
    assert ok is False and "Invalid argument" in detail and len(p.dbus.kauth) == 1


def test_login_screen_unsupported_without_plasma_login_manager(tmp_path, monkeypatch):
    p, _ = login_platform(tmp_path, monkeypatch, config=None)
    assert p.supports_login_screen is False
    img = tmp_path / "bing_20261206.jpg"
    img.write_bytes(b"x")
    assert p.set_login_screen(img, allow_prompt=True) == (False, "Plasma Login Manager was not found on this system")
    assert not p.login_screen_image_path().exists()


def test_login_screen_from_flatpak_reads_the_config_through_the_host(tmp_path, monkeypatch, isolated_home):
    p, conf = login_platform(tmp_path, monkeypatch, flatpak=True)
    p.paths.image_dir = isolated_home / "Pictures" / "Bing"
    conf.write_text(pl.plasma_login_config(PLASMA_LOGIN_CONF, p.login_screen_image_path().as_uri()))
    img = tmp_path / "bing_20261206.jpg"
    img.write_bytes(b"x")
    assert p.supports_login_screen is True
    assert p.set_login_screen(img) == (True, "Plasma Login Manager")
    assert [c[0] for c in p.commands] == ["test", "setfacl", "cat"]


# ---------------------------------------------------------------- autostart
def test_autostart_native_writes_desktop_entry(tmp_path, monkeypatch):
    monkeypatch.setenv("XDG_CONFIG_HOME", str(tmp_path / "cfg"))
    p = make_platform(tmp_path, flatpak=False)
    assert p.is_startup_enabled() is False
    p.set_startup_enabled(True)
    entry = (tmp_path / "cfg" / "autostart" / f"{pl.APP_ID}.desktop").read_text()
    assert "Exec=bing-wallpaper --hidden" in entry and "Type=Application" in entry
    assert p.is_startup_enabled() is True
    p.set_startup_enabled(False)
    assert p.is_startup_enabled() is False


def test_autostart_flatpak_uses_background_portal(tmp_path):
    dbus = FakeDBus()
    p = make_platform(tmp_path, dbus=dbus)
    p.set_startup_enabled(True)
    interface, method, args = dbus.calls[-1]
    assert (interface, method) == ("org.freedesktop.portal.Background", "RequestBackground")
    assert args[1]["autostart"] == ("b", True) and args[1]["commandline"] == ("as", ["bing-wallpaper", "--hidden"])
    assert p.is_startup_enabled() is True
    p.set_startup_enabled(False)
    assert p.is_startup_enabled() is False


def test_describe(tmp_path):
    assert make_platform(tmp_path).describe() == "KDE Plasma (Flatpak)"
    assert make_platform(tmp_path, desktop="gnome", flatpak=False).describe() == "GNOME (native)"


def test_flatpak_lock_screen_targets_host_config_and_writes_in_place(tmp_path, monkeypatch):
    # Inside the sandbox XDG_CONFIG_HOME is private; Plasma reads ~/.config.
    monkeypatch.setenv("HOME", str(tmp_path))
    monkeypatch.setenv("XDG_CONFIG_HOME", str(tmp_path / ".var" / "app" / "x" / "config"))
    rc = tmp_path / ".config" / "kscreenlockerrc"
    rc.parent.mkdir(parents=True)
    rc.write_text("[Greeter]\nWallpaperPlugin=org.kde.image\n")
    inode = rc.stat().st_ino
    p = make_platform(tmp_path, flatpak=True)
    assert p.kscreenlockerrc_path() == rc
    img = tmp_path / "bing_20261119.jpg"
    img.write_bytes(b"x")
    assert p.set_lock_screen(img) == (True, "kscreenlockerrc")
    assert rc.stat().st_ino == inode  # rewritten in place, no rename
    assert f"Image={img.resolve().as_uri()}" in rc.read_text()
    assert "FillMode=2" in rc.read_text()
    assert not (tmp_path / ".var").exists()


def test_flatpak_lock_screen_needs_existing_file(tmp_path, monkeypatch):
    monkeypatch.setenv("HOME", str(tmp_path))
    p = make_platform(tmp_path, flatpak=True)
    img = tmp_path / "bing_20261119.jpg"
    img.write_bytes(b"x")
    ok, detail = p.set_lock_screen(img)
    assert ok is False and "System Settings" in detail


def test_native_config_dir_follows_xdg(tmp_path, monkeypatch):
    monkeypatch.setenv("XDG_CONFIG_HOME", str(tmp_path / "cfg"))
    assert make_platform(tmp_path, flatpak=False).host_config_dir() == tmp_path / "cfg"


# ---------------------------------------------------------------- self-update
def test_flatpak_installation_from_info():
    home = Path("/home/u")
    assert pl.flatpak_installation_from_info("[Instance]\napp-path=/home/u/.local/share/flatpak/app/x/current/active/files\n", home) == "user"
    assert pl.flatpak_installation_from_info("[Instance]\napp-path=/var/lib/flatpak/app/x/current/active/files\n", home) == "system"
    assert pl.flatpak_installation_from_info("garbage [[[", home) == "system"


def test_install_update_bundle_runs_flatpak_on_the_host(tmp_path, monkeypatch):
    p = make_platform(tmp_path, flatpak=True)
    monkeypatch.setattr(p, "flatpak_installation", lambda: "user")
    calls = []

    def runner(cmd, timeout):
        calls.append((cmd, timeout))
        return 0, "Installing...\nInstallation complete.\n"

    ok, detail = p.install_update_bundle(tmp_path / "BingWallpaper.flatpak", runner=runner)
    assert ok and detail.endswith("Installation complete.")
    assert calls[0][0] == ["flatpak", "install", "--user", "-y", "--noninteractive", "--reinstall", str(tmp_path / "BingWallpaper.flatpak")]
    ok, detail = p.install_update_bundle(tmp_path / "b.flatpak", runner=lambda c, t: (1, "error: no remote\n"))
    assert ok is False and "no remote" in detail
    assert make_platform(tmp_path, flatpak=False).supports_self_update is False


def test_install_update_bundle_system_wide_asks_through_pkexec(tmp_path, monkeypatch):
    # Without a terminal flatpak never lets polkit ask for the password and
    # fails with "InstallBundle not allowed for user"; pkexec asks instead.
    p = make_platform(tmp_path, flatpak=True)
    monkeypatch.setattr(p, "flatpak_installation", lambda: "system")
    calls = []
    ok, _ = p.install_update_bundle(tmp_path / "b.flatpak", runner=lambda c, t: (calls.append(c), (0, "ok"))[1])
    assert ok and calls[0] == ["pkexec", "flatpak", "install", "--system", "-y", "--noninteractive", "--reinstall",
                               str(tmp_path / "b.flatpak")]
    ok, detail = p.install_update_bundle(tmp_path / "b.flatpak", runner=lambda c, t: (126, "Error executing command as another user: Request dismissed\n"))
    assert ok is False and detail == "The password prompt was cancelled."


# ---------------------------------------------------------------- notifications
def test_notify_uses_portal_with_normal_priority(tmp_path):
    dbus = FakeDBus()
    p = make_platform(tmp_path, dbus=dbus)
    assert p.notify("Bing Wallpaper", "Wallpaper updated") is True
    interface, method, args = dbus.calls[-1]
    assert (interface, method) == ("org.freedesktop.portal.Notification", "AddNotification")
    # Plasma shows no popup for low-priority notifications by default.
    assert args[1] == {"title": ("s", "Bing Wallpaper"), "body": ("s", "Wallpaper updated"),
                       "priority": ("s", "normal")}


def test_notify_reports_failure_without_portal_or_notify_send(tmp_path, monkeypatch):
    monkeypatch.setattr(pl.shutil, "which", lambda name: None)
    p = make_platform(tmp_path, dbus=FakeDBus(fail=True))
    assert p.notify("Bing Wallpaper", "hello") is False
