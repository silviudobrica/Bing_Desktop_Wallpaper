# Bing Daily Wallpaper v1.5.0

## Release Title
Bing Daily Wallpaper v1.5.0 - A CA bundle no longer breaks sites the proxy does not re-sign

## Release Notes

### Changes

#### The CA bundle is now added to the built-in certificates (Windows and Linux)
- Setting **CA Bundle (PEM, optional)** in Settings used to replace the built-in public certificates. A bundle that holds only a corporate proxy's own certificates then rejected every site the proxy passes through untouched.
- On such a network the wallpaper check failed with "No image info returned from Bing API" as soon as the bundle was set, while without the bundle the in-app update download failed with an SSL verification error.
- The app now trusts both: the built-in certificates and the ones in your bundle. Wallpaper checks, update checks and the update download work with the same setting.
- The combined list is written to `ca_bundle_combined.pem` next to `config.json` and rebuilt when your bundle file changes. Your own bundle file is not modified.
- If you worked around this by building a combined file yourself, it keeps working; you can also point the setting back at the proxy-only bundle.

### Versioning
- Centralized app version updated to `1.5.0`.
- EXE version resource regenerated via `generate_version_info.py`.
