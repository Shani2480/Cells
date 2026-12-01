<p align="center"><img src="design/app-icon.svg" width="96" alt="Cells icon"></p>

# Cells

A local-only spreadsheet with Excel's interface, keyboard and formula behaviour. It never talks to a cloud service.
It runs on Linux, Windows and macOS, and on Android tablets (with the full ribbon) and phones (with a layout of their
own), all on the same engine.

| Light                                               | Dark                                              |
| --------------------------------------------------- | ------------------------------------------------- |
| ![Cells in light mode](docs/images/cells-light.png) | ![Cells in dark mode](docs/images/cells-dark.png) |

| Android phone                                                     | Commands on a phone                                                      | Phone, dark                                                          |
| ----------------------------------------------------------------- | ------------------------------------------------------------------------ | -------------------------------------------------------------------- |
| ![Cells on an Android phone](docs/images/android-phone-light.png) | ![The command palette on a phone](docs/images/android-phone-palette.png) | ![Cells on a phone in dark mode](docs/images/android-phone-dark.png) |

![Cells on an Android tablet](docs/images/android-tablet-light.png)

_Screenshots show made-up demo data. The Android ones come from emulators._

## Status

Version 0.13.3. Phases 1 to 13 are done (see [PLAN.md](PLAN.md) and [docs/changes.md](docs/changes.md)).

## Download and updates

Get Cells from the [Releases page](https://github.com/Shani2480/Cells/releases/latest):

| Platform | File                                                      |
| -------- | --------------------------------------------------------- |
| Windows  | `Cells_<version>_x64-setup.exe`                           |
| macOS    | `Cells_<version>_universal.dmg` (Apple silicon and Intel) |
| Linux    | `Cells_<version>_amd64.AppImage`, `.deb` or `.flatpak`    |
| Android  | `Cells_<version>_android.apk` (phones and tablets)        |

From 0.11.0 on, Cells keeps itself up to date: it looks for a new release a little after it starts and twice a day,
downloads it in the background, and offers to restart into it. File › Account › Update Options (and, on a Mac,
Cells › Check for Updates…) looks at once. A `.deb` or Flatpak install is updated by the system instead. A copy older
than 0.11.0 has to be updated by hand once.

## Releases

Newest first. Each release's full notes are on its GitHub page and in the app (File › Account › What's New).

| Version                                                           | Date       | Highlights                                                                                                              |
| ----------------------------------------------------------------- | ---------- | ----------------------------------------------------------------------------------------------------------------------- |
| [0.13.3](https://github.com/Shani2480/Cells/releases/tag/v0.13.3) | 2026-12-01 | Android 17: Cells asks for the local network permission, so Ollama on your network works                                |
| 0.13.2                                                            | 2026-12-01 | Ollama on a server on your network works (it was refused as "limited to this computer")                                 |
| [0.13.1](https://github.com/Shani2480/Cells/releases/tag/v0.13.1) | 2026-12-01 | Mac fixes: Check for Updates in the menu bar, the setup's AI step fits, Ollama on another computer named by its address |
| [0.13.0](https://github.com/Shani2480/Cells/releases/tag/v0.13.0) | 2026-12-01 | Icon colours, chart gradients, shadows and glows, crop by numbers, Spelling in charts, .xls data tables                 |
| [0.12.0](https://github.com/Shani2480/Cells/releases/tag/v0.12.0) | 2026-12-01 | The built-in AI model on Windows and macOS                                                                              |
| [0.11.0](https://github.com/Shani2480/Cells/releases/tag/v0.11.0) | 2026-12-01 | Automatic updates, the built-in AI model on Linux, conditional formatting rules of your own                             |
| 0.10.0                                                            | 2026-11-30 | Ink Equation, equations typed as in Excel and in LaTeX, more of .xlsb and .ods                                          |
| 0.9.0                                                             | 2026-11-26 | Several workbooks at once, custom themes, Spelling in 14 more languages, AutoCorrect                                    |
| 0.8.1                                                             | 2026-11-26 | Chart sheets and the Chart Format tab, searchable PDFs, Data from Picture, Flash Fill as you type                       |
| [0.8.0](https://github.com/Shani2480/Cells/releases/tag/v0.8.0)   | 2026-11-21 | Get Data and Power Query, 244 more functions, LAMBDA, the Draw tab                                                      |
| 0.7.1                                                             | 2026-11-21 | Feature hints and the Help pane                                                                                         |
| 0.7.0                                                             | 2026-11-17 | Shapes, pictures, PivotTables, slicers, sparklines, .xls files, Page Layout view and much more                          |
| [0.6.0](https://github.com/Shani2480/Cells/releases/tag/v0.6.0)   | 2026-11-16 | Installers for Linux, Windows and macOS; Android tablets and phones; the macOS menu bar                                 |
| 0.5.0                                                             | 2026-11-16 | First-run setup, settings shared with Inkspire, optional AI tools                                                       |
| 0.4.0                                                             | 2026-11-15 | Open and save Excel files, sort, filter, tables, charts, printing and PDF                                               |
| 0.3.0                                                             | 2026-11-14 | The ribbon, cell formatting, number formats, conditional formatting                                                     |
| 0.2.0                                                             | 2026-11-14 | Formulas: 262 functions and dynamic arrays                                                                              |
| 0.1.0                                                             | 2026-11-14 | The first version: the grid and Excel's keyboard                                                                        |

## Development

```sh
npm install
npm run dev            # the app in a browser at http://localhost:1430 (try ?demo=100k)
npm run tauri dev      # the desktop app
npm test               # Vitest: core and app
npm run bench          # core benchmarks on a 100,000 × 20 sheet
npm run lint           # ESLint, Prettier and the package-boundary check
npm run typecheck
npm run tauri build    # .deb and AppImage
npm run tauri android build -- --debug --target x86_64 --apk   # an Android build for the emulator
scripts/android-smoke.sh emulator-5554 phone                    # open, edit, save, scroll and Back on an emulator
```

Linux needs WebKitGTK 4.1 and GTK 3 development packages for the desktop build.

## Layout

| Path                | What                                                                                      |
| ------------------- | ----------------------------------------------------------------------------------------- |
| `packages/core`     | The workbook model, operations, undo, navigation, fill, formatting. Pure TypeScript only. |
| `packages/platform` | Interfaces the shells implement (clipboard, window).                                      |
| `app/`              | The React shell: canvas grid, formula bar, status bar, dialogs.                           |
| `src-tauri/`        | The Tauri 2 desktop shell.                                                                |
| `design/`           | The app icon's master SVG.                                                                |
| `docs/`             | `changes.md`, `next-todo.md`, `verify-list.md`.                                           |

## License

MIT
