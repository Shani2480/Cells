# Releasing Cells

One tag builds every installer (`.github/workflows/release.yml`):

| Platform | File                            | Built on                                            | Notes                                                                                        |
| -------- | ------------------------------- | --------------------------------------------------- | -------------------------------------------------------------------------------------------- |
| Linux    | `Cells_<v>_amd64.deb`           | Ubuntu 22.04, so it runs on older distributions too | Registers the file types and `cells://`                                                      |
| Linux    | `Cells_<v>_amd64.AppImage`      | Ubuntu 22.04                                        | Registers `cells://` the first time it runs; file types only through the desktop's Open With |
| Linux    | `Cells_<v>_x86_64.flatpak`      | GNOME 50 runtime, from the `.deb`                   | `packaging/flatpak/`; shares `~/.config/inkspire` and `~/.cache/inkspire` with Inkspire      |
| Windows  | `Cells_<v>_x64-setup.exe`       | NSIS, installs for the current user                 | Registers the file types and `cells://`                                                      |
| macOS    | `Cells_<v>_universal.dmg`       | Apple Silicon and Intel in one app                  | Signed ad hoc, not notarized: the first open needs right-click › Open                        |
| Android  | `Cells_<v>_android.apk`, `.aab` | arm64 and x86_64, from `main`                       | Uploaded only when signed (below); id `app.cells`                                            |

## Updates

Installed copies update themselves from the GitHub releases; Cells is in no store (decided 2026-12-01: not Google
Play). The release job writes two files next to the installers, and copies read them from the newest release
(`releases/latest/download/…`), so only a published release reaches anyone.

| Install                                 | How it updates                                                                  |
| --------------------------------------- | ------------------------------------------------------------------------------- |
| Windows setup, macOS app, AppImage      | Itself (`src-tauri/src/updates.rs`, Tauri's updater, `latest.json`)             |
| Android                                 | Itself (`AndroidUpdater.kt`, `latest-android.json`, Android's PackageInstaller) |
| `.deb`                                  | The system's package manager; Cells only says a newer version is out            |
| Flatpak                                 | Its software centre; Cells only says a newer version is out                     |
| Development build (`npm run tauri dev`) | Never                                                                           |

- **When:** 15 s after Cells starts and then every 12 hours (not again within 12 hours of the last check), from the
  window Cells started with, while File › Account › Update Options › Enable Updates is on (default; the setting is
  `apps.cells.autoUpdate` in the shared settings file). A newer version is downloaded straight away; Android waits
  for Wi-Fi (Account offers Download on mobile data). Update Now checks at once.
- **Installing:** a message bar says the update is ready. Restart now asks about unsaved work as closing does, then
  installs and starts the new version (with other Cells windows open it asks to close them first). On Linux and
  macOS an update not installed by then goes in when Cells quits. Windows runs the setup in passive mode. Android hands
  the `.apk` to its installer, which asks to allow installs from Cells the first time; Cells closes while it installs
  and is opened again by hand. After the update What's New opens once, as after any update.
- **Trust:** the desktop installers are signed with the updater key (minisign) and checked against the public key in
  `tauri.conf.json` before anything is installed. The `.apk` is checked against the SHA-256 in `latest-android.json`,
  must be `app.cells` with a higher version code, and Android installs it only if it is signed with the same key as
  the copy installed (so a debug build can't be updated by a release, and the other way round).

**The updater key.** Its private half is kept outside the repository (`~/.tauri/cells-updater.key`, with its password
in `cells-updater.key.password`); the release job reads it from the secrets `TAURI_SIGNING_PRIVATE_KEY` (the key
file's text) and `TAURI_SIGNING_PRIVATE_KEY_PASSWORD`. Without them the installers are built unsigned for updates and
the release gets no `latest.json` (a warning says so), so installed copies stay on their version. Losing the key means
copies can no longer update themselves: a new key needs a release that is installed by hand. Back the key up.

`scripts/updater-flag.sh` turns on the signed update files (`bundle.createUpdaterArtifacts`) only when the key is
there, so local builds need no key. `scripts/update-manifests.mjs` writes the two files (tested with
`node --test scripts/*.test.mjs`). The first version with the updater has to be installed by hand; every later one arrives by
itself.

To try it in the browser dev build: `?updates=demo` fakes a newer version (`app/src/platform/demo-updates.ts`).

## Android signing

Every Android update must be signed with the same key as the version already installed. Cells reuses Inkspire's
key (decided 2026-11-16): the release job reads the secrets `ANDROID_KEY_BASE64` (the `.jks` file, base64) and
`ANDROID_KEY_PASSWORD`, with the key alias `inkspire`, as Inkspire's workflow does. Both are set in this repository
(2026-12-01, from Inkspire's key file); without them the job builds unsigned, warns, and uploads nothing. Debug builds (`npm run tauri android build -- --debug`) use the local debug key.

The version code comes from the version (`0.6.0` → 6000), so it rises with every release.

## Building for Android here

`ANDROID_HOME=~/Android/Sdk NDK_HOME=~/Android/Sdk/ndk/<version> npm run tauri android build -- --debug --target
x86_64 --apk` makes an emulator build; `src-tauri/gen/android` is the generated project, kept in git with Cells'
changes (`MainActivity.kt`: system bar and keyboard insets, no page zoom; signing in `app/build.gradle.kts`; Cells'
launcher icons; no Android TV launcher).

## Steps

1. Raise the version in `package.json`, `src-tauri/tauri.conf.json` and `src-tauri/Cargo.toml`.
2. Add the version's notes at the top of `app/src/about/release-notes.ts`, and the same version and date at the top of
   `<releases>` in `packaging/flatpak/app.cells.desktop.metainfo.xml`. `release-notes.test.ts` fails until all of
   these agree.
3. Commit, then tag `v<version>` and push the tag. The workflow checks the tag against `package.json`, drafts the
   release with the notes (`node scripts/release-notes.mjs <version>`), builds each platform, uploads the files and
   publishes the release when all of them are there.

## File types

`bundle.fileAssociations` in `tauri.conf.json`: `.xlsx`, `.xlsm`, `.xltx` and `.xltm` as Cells' own, `.csv` and
`.tsv` as an alternative (on macOS ranked Alternate, so the Finder keeps another app as their default; on Linux
and Windows the desktop decides which app is the default). Opened files reach the app as
launch arguments on Linux and Windows, handed to the running Cells when there is one, and as an "opened" event on
macOS (`RunEvent::Opened` in `src-tauri/src/lib.rs`).

## Checked so far

- 2026-11-16: the `.deb`, AppImage and Flatpak built locally. The desktop entry (`src-tauri/cells.desktop`, so `Exec`
  takes `%U`) passes `desktop-file-validate` and lists the file types and `cells://`; the metainfo passes
  `appstreamcli validate`. The release build on Xvfb opened files handed to it by a second launch (a path and a
  `file://` URL) and a `cells://` link with a range. The Windows and macOS builds run only in the workflow, which
  hasn't run yet (`verify-list.md`).

## Android smoke test

`scripts/android-smoke.sh <emulator serial> <phone|tablet> [screenshot folder]` runs on an emulator only (it clears
Cells' data and puts the status bar in demo mode): it installs the debug build, skips the setup, opens
`packages/io/test/fixtures/excel/budget.xlsx` as "Open with" does, types into D1 with hardware keys, saves with
Ctrl+S and pulls the file back to check the entry is in it. It then swipes the sheet while
`scripts/android-frames.mjs` records frame times inside the web view (through its DevTools, which debug builds
allow), checks that Back closes the File view and then puts Cells in the background still running, and takes light
and dark screenshots (`docs/images/android-*.png` come from it).

The emulators used: `cells_phone` (Pixel 7, 1080 × 2400) and a Pixel Tablet (2560 × 1600), both Android 15 (API 35).

Measured on 2026-11-16, five quick swipes, frame times inside the web view:

| Where                                       | Median  | 99th percentile | Dropped (over 25 ms)    |
| ------------------------------------------- | ------- | --------------- | ----------------------- |
| Phone emulator, host GPU (`-gpu host`)      | 16.7 ms | 16.8 ms         | 0%                      |
| Phone emulator, software GPU                | 16.7 ms | 67 ms           | 21%                     |
| Tablet emulator, host GPU                   | 16.7 ms | 67 ms           | 26%                     |
| Real tablet (more pixels than the emulator) | 16.7 ms | 16.8 ms         | 0.7%                    |
| Real phone (120 Hz screen)                  | 8.3 ms  | 8.5 ms          | 0.1–0.2% (over 12.5 ms) |

The emulators' drops come from the emulator: the real tablet, with more pixels, keeps 60 frames a second, and the
Pixel keeps its screen's 120 a second while scrolling and while typing into a cell (0.7% late). `android-frames.mjs`
takes the median as the screen's frame time and counts a frame late past one and a half of it.
