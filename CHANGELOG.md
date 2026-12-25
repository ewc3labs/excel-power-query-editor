# Excel Power Query Editor

A modern, reliable VS Code extension for editing Power Query M code directly from Excel files.

---

# Changelog

All notable changes to the "excel-power-query-editor" extension will be documented in this file.

---

## [0.7.5] - Unreleased

### Fixed

- **An interrupted sync no longer leaves a half-written workbook (`PQ-05`).** The workbook used to be
  written in place, so a crash or a dropped network drive partway through broke it, and only the
  backup could save you. The new version is now finished and checked beside the old one, then swapped
  in. The workbook's permissions and its "downloaded from the internet" mark are kept.
- **A workbook saved by something else during a sync is not overwritten.** The sync stops and says so.
- **Synced workbooks are no longer several times bigger.** Syncing to a closed workbook saved it
  uncompressed until Excel next saved it: 3.3 times the size, on a typical workbook of ours.
- **A backup that could not be finished is never offered as something to restore**, and a full disk or
  a locked file is no longer reported as "the DataMashup format may have changed".

### Tested

- **`.xlsb` and `.xlsm` survive a sync (`PQ-06`).** Everything except the queries is identical, byte for
  byte, and Excel opens the result and runs the edited query.


## [0.7.4] - 2026-12-24

### Changed

- **BREAKING if you used a 0.7.x pre-release: live sync now deletes queries your `.m` file does not
  contain (`PQ-37`).** The `.m` file is the queries in the workbook, whether Excel has it open or
  not. Syncing to a closed workbook has always worked this way; live sync used to leave such queries
  alone, so the same command gave different results depending on whether the file was open.

  **If you add a query by hand in Excel, re-extract before you sync.** Every removal is named in the
  log and in the message you see. If the query was loaded to a sheet, its table stays behind
  with the last data it held; delete that in Excel too.

### Fixed

- **Adding or removing a query while the workbook is closed now works (`PQ-40`).** After a removal,
  Excel showed every query in the workbook with a blank name and formula; after an addition, the new
  query did not appear. The M code in the file was correct, but the workbook's own list of queries was
  never updated. **If you have a workbook like this, sync it again to repair it.** The message now
  names removed queries on this path too.
- **Live sync finds workbooks in a personal OneDrive (`PQ-38`, [#11][issue-11]).** Excel registers
  them under an address that includes your account ID, and we looked them up without it. Thanks to
  [@RalfH100][ralfh100], whose report included the cause.
- **A damaged `.m` file can no longer empty a workbook (`PQ-37`).** A file with no queries, or with an
  unclosed quote or comment, is refused with the line number, open workbook or closed. So is stray text
  or a duplicate name, which left every query in a closed workbook blank. Live sync deletes nothing if
  any query failed to write.
- **Live sync says so when Excel is busy.** While you were typing in a cell or had a dialog open, it
  could report unsaved changes that were not there. It now retries, then asks you to finish and sync
  again.
- **A sync that is refused no longer takes a backup.** Under watch, each one could push a good backup
  out of the retention limit.
- **Live sync reads query names with letters such as `ä` or `é` when they are not quoted.** It used
  to skip those queries.
- **Unsaved changes in Excel are protected even with `watch.checkExcelWriteable` turned off.** That
  setting used to skip the check.
- **The Power Query error on every VS Code reload (`FIX-2`).** Versions before 0.7.0 added an
  `excel-pq-symbols` folder to `powerquery.client.additionalSymbolsDirectories`. If you deleted that
  folder, Power Query reported it missing on every reload. The notice now offers **Remove the
  Setting**, which cleans every settings file that names it and keeps your other entries.
- **README links on the extension's Details page keep working (`PQ-39`, [#10][issue-10]).** They now
  point at the version you installed, so renaming a document later cannot break them. Thanks to
  [@icaptnbob][icaptnbob].

[icaptnbob]: https://github.com/icaptnbob
[issue-10]: https://github.com/ewc3labs/excel-power-query-editor/issues/10
[issue-11]: https://github.com/ewc3labs/excel-power-query-editor/issues/11
[ralfh100]: https://github.com/RalfH100

---

## [0.7.3] - 2026-09-20

### Fixed

- **`PQ-35` — live sync now works on mapped network drives.** A workbook opened from `P:\` could not
  be reached, and the message blamed elevation while nothing was elevated. Excel registers a network
  workbook in the Running Object Table under its **UNC path** — `\\server\share\...` — even when you
  opened it through the drive letter, so the extension was looking up a name that was never there.
  It now asks Windows what the drive is mapped to and tries that exact name as well. This is the
  same mapping Excel itself resolved, not a guess: nothing is matched by similarity.

  Proven on a real mapped drive over a week of daily use, which no CI runner can reproduce.

- **`PQ-36` — saving a `.m` file on a network drive triggers a sync again.** Watching reported
  success and then never fired: there is no SMB equivalent of the local change notification
  `fs.watch` needs, so the watcher errored two milliseconds after saying it was ready, and every
  later save went unnoticed. It now falls back to polling when native watching fails, and says so
  plainly in the log if polling fails too, instead of claiming to watch a file it cannot.

- **Diagnostics say what was measured instead of what is usually true.** When a workbook cannot be
  reached, the extension now reports which workbooks Excel *could* see, and picks its explanation
  from that: seeing other workbooks rules an elevation mismatch out, seeing none while Excel runs is
  evidence for one, and a Running Object Table that could not be read is reported as no evidence
  rather than as an empty one. A successful live sync also records **how** the workbook was found,
  so `exact-unc` in the log is what proves the mapped-drive path.

---

## [0.7.2] - 2026-09-01

### Fixed

- **`FIX-3` — non-ASCII characters no longer corrupt when syncing to an open workbook.** An em-dash
  in an M comment came back as `ΓÇö`: Node sends the payload to the live-sync helper as UTF-8, but
  the helper read it with `[Console]::In`, which decodes using the console codepage. The extension
  spawns PowerShell with no console attached, so that fell back to the OEM codepage — CP437 on a US
  machine, where the em-dash's three UTF-8 bytes are exactly those characters. Both directions are
  now pinned to UTF-8 explicitly.

  This affected **every** non-ASCII character — accented names, smart quotes, `°`, `≥` — not just
  em-dashes, and only under live sync. It never appeared in manual testing because an interactive
  shell is normally already at codepage 65001; the bug existed solely under the spawn conditions the
  extension itself uses.


- **`FIX-5` — the message you get when a workbook is locked now says what is actually wrong.**
  Reported by [@dondumitru](https://github.com/ewc3labs/excel-power-query-editor/discussions/7).
  Live sync is off by default, so the most common reason it does not run is simply that — but the
  message blamed Excel and VS Code running at different privilege levels, which sent people looking
  at elevation and UAC for a setting they had not turned on.

  It now distinguishes the cases: the setting being off says so and offers an **Enable live sync**
  button; a non-Windows machine is told live sync needs Windows and Excel; and when the setting *is*
  on and the workbook still cannot be reached, it points at the debug log rather than guessing. The
  elevation explanation is kept for the one case where it remains a fair guess.

  Their log showed `owner lock file present: true` — meaning Excel had the workbook open from disk
  as that same user — so the evidence to rule elevation out was already in hand and printed one line
  above the message contradicting it.

### Internal

- **`FIX-4` — a failed test run no longer overwrites the recorded test count.** There are two test
  hosts. When one died, the other still finished and printed a valid mocha summary, so summing what
  survived wrote `{"total": 5}` over a file that said `136`. The exit status was preserved, so CI
  would have caught it — but the file was already wrong, and a passing re-run on another machine
  would have committed that 5 as truth. A non-zero exit now leaves the file untouched, `--check`
  included, since comparing against a partial count sends you chasing a number instead of the
  failure above it.

## [0.7.1] - 2026-08-21

Presentation and plumbing. No change to how live sync or extraction behave.

### Fixed

- **The README header rendered squashed on the Marketplace.** The logos are 128×128 square files
  that were arriving as 85×128, because the markup pinned both `width` and `height` while the
  renderer clamps width to the table cell and leaves height alone. Specifying only the width lets
  the browser derive the height, so they stay square at any column width.
- **`FIX-1` — symbol registration no longer delays activation.** Registering Excel symbols calls
  `activate()` on the Power Query extension, and awaiting it made our activation wait on theirs for
  a result used only to write one log line.

### Added

- **`FIX-2` — leftovers from the old file-based symbols version are now reported.** Before `0.7.0`
  this extension wrote `excel-pq-symbols/excel-pq-symbols.json` to disk and added that folder to
  `powerquery.client.additionalSymbolsDirectories`. Upgrading never removed either, so a stale copy
  could still be loading beside the symbols now supplied through the API. The extension says so
  once and **deletes nothing** — the folder may have been edited or moved, and that decision is
  yours. See [Excel Symbols](docs/Excel_Symbols.md).
- **Published to [Open VSX](https://open-vsx.org/extension/ewc3labs/excel-power-query-editor)**, so
  Cursor, Windsurf, and VSCodium can install it. Same package as the Marketplace build.

### Internal

- The Open VSX release job now reports `published` or `skipped` rather than reporting success for
  both. It had silently skipped every run for want of a token, with a green pipeline either way.
- Every place the code depends on `addLibrarySymbols` — an API described in
  [vscode-powerquery#206](https://github.com/microsoft/vscode-powerquery/issues/206) rather than
  published — is now greppable as `vscode-powerquery#206`. A rename upstream compiles fine and
  presents as "your Power Query extension is too old", which is the wrong sentence for the right
  failure.

## [0.7.0] - 2026-08-15

> **Numbered 0.7.0, not 0.6.0.** This work was developed and tested as `0.6.0` — the
> `v0.6.0-rc.*` tags are that history — but `0.6.0` was never published anywhere. The Marketplace
> pre-release channel requires an **odd** minor version, so this ships there as `0.7.0`, and the
> first general release will be `0.8.0`.

### Added

- **Live sync: write to a workbook Excel already has open.** Editing a `.m` file and syncing no
  longer requires closing the workbook. When Excel has it open, the change is made through Excel
  itself, the file on disk is untouched, and the workbook is left with unsaved changes for you to
  review and save. Off by default — set `excel-power-query-editor.sync.liveWhenOpen` to `true`.

  Requested in [discussion #3](https://github.com/ewc3labs/excel-power-query-editor/discussions/3).

  **Live sync declines when the workbook has unsaved changes**, because the backup taken before a
  sync copies the file on disk and cannot contain edits that exist only in Excel. Governed by
  `excel-power-query-editor.sync.requireSavedWorkbook`, on by default. Turn it off for rapid
  iteration on scratch workbooks, accepting that a backup then holds the last state you saved rather
  than the state you were working in.

  **AutoSave changes what a live write means, and this has now been measured.** Cloud workbooks
  usually have AutoSave on; Excel then commits the change within about two seconds and closing
  without saving does **not** undo it. There is no review step for those workbooks — version history
  in OneDrive or SharePoint is the undo path, and the completion message says so instead of
  promising a review that will not happen. A local workbook, where AutoSave is off, behaves as
  described above. See [PQ-33](docs/project/slices/PQ-33_AutoSave_And_Live_Sync.md).


  **This is beta, and Excel is a big place.** It works by talking to Excel through COM, and Excel
  varies enormously between versions, update channels and managed environments. What was measured
  to work: several Excel instances at once (workbooks are found through the Running Object Table,
  so it does not matter which instance has yours), OneDrive and SharePoint (a synced workbook is
  registered under its cloud URL rather than the path you see), and Excel being busy (modal
  dialogs and recalculation fail COM calls, and are retried).

  What has **not** been tried: Protected View, workbooks opened from a web link, co-authored files
  with AutoSave, `excel.exe /x`, and environments where group policy restricts automation.

  If it declines to work, that is worth reporting. Set `log.level` to `debug`, reproduce, and send
  the line beginning `Excel file is locked; live sync ...` from the output channel — it says which
  branch was taken and why.

- **Excel symbols now register through the Power Query extension's API** rather than being written
  into your workspace. Nothing is added to `.vscode/`, no other extension's settings are edited,
  and it works with no folder open. They are re-registered automatically if the Power Query
  extension is installed or updated after this one.

### Changed

- **Settings are namespaced** — `watchAlways` → `watch.always`, `logLevel` → `log.level`, and so
  on. **Your existing settings are migrated automatically** on first run. The old names remain
  declared and deprecated for at least one release, so a user skipping a version still migrates.
- Logging uses a VS Code `LogOutputChannel`, so verbosity follows **Developer: Set Log Level…** and
  the log is persisted by VS Code with its own.
- One README, used by both the repository and the Marketplace listing.
- **The documentation was reorganized**, following [Klipper][klipper]'s model: flat files, one
  document per feature, and references that enumerate everything. New: `Overview`, `Installation`,
  `FAQ`, `Commands`, `Live_Sync`, `Watch_Mode`, `Backups`, `Excel_Symbols`, `Config_Reference` and
  `Config_Changes`. `USER_GUIDE.md` is now `User_Guide.md`; `CONFIGURATION.md` was replaced by the
  generated `Config_Reference.md`, with renamed settings moved to `Config_Changes.md`; the release
  summary was retired in favor of this file. **A bookmark to an old filename will not resolve** —
  start at [docs/Overview.md](docs/Overview.md).
- `Config_Reference.md` is now generated from `package.json`, and CI fails if the two disagree, so a
  setting cannot be added without appearing in the reference.

### Internal

- Documentation is checked in CI by [@ewc3labs/docs-tools][docs-tools], a small public toolkit split
  out of this repository: prose wrapped to render width, links verified (including their **case**,
  which Windows and macOS resolve happily and GitHub does not), and computed numbers refreshed from
  what they count. `npm run docs:fix` does the work; `npm run docs:check` is what CI runs. See
  [CONTRIBUTING](docs/CONTRIBUTING.md).
- The release pipeline is triggered by the tag rather than by CI completing. The previous one used
  `workflow_run`, which executes in the default branch context, so its `refs/tags/v*` conditions were
  unreachable and it silently released nothing after 2025-07-21.

### Fixed

- **`migrateLegacySettings` deleted settings rather than migrating them.** The previous
  implementation set every key in scope to `undefined` in both User and Workspace scope, preserving
  nothing, and re-ran on every version bump. It never shipped. If you ran a development build
  between 0.5.0 and now and lost your configuration, this was why.
- Extraction no longer fails when no folder is open.
- The release pipeline builds again. It had not succeeded since July 2025, which is why 0.5.1 and
  0.5.2 were never published.

## [0.5.0] - 2025-07-20

### 🎯 Marketplace Release - Professional Logging, Auto-Watch Enhancements, Symbols, and Legacy Settings Migration

#### Added
- **Excel Power Query Symbols System**
  - Complete Excel-specific IntelliSense support (Excel.CurrentWorkbook, Excel.Workbook, etc.)
  - Auto-installation with Power Query Language Server integration
  - Configurable installation scope (workspace/folder/user/off)
- **Professional Logging System**
  - Emoji-enhanced logging with visual level indicators (🪲🔍ℹ️✅⚠️❌)
  - Six configurable log levels: none, error, warn, info, verbose, debug
  - Automatic emoji support detection for VS Code environments
  - Context-aware logging with function-specific prefixes
  - Environment detection and settings dump for debugging
- **Intelligent Auto-Watch System**
  - Configurable auto-watch file limits (`watchAlways.maxFiles`: 1-100, default 25)
  - Prevents performance issues in large workspaces with many .m files
  - Smart file discovery with Excel file matching validation
  - Detailed logging of skipped files and initialization progress
- **Enhanced Excel Symbols Integration**
  - Three-step Power Query settings update for immediate effect
  - Delete/pause/reset sequence forces Language Server reload
  - Ensures new symbols take effect without VS Code restart
  - Cross-platform directory path handling
- **Legacy Settings Migration**
  - Automatic migration of deprecated settings (`debugMode`, `verboseMode`) to new `logLevel` with user notification
- **New Commands**
  - `Apply Recommended Defaults`: Sets optimal configuration for new users
  - `Cleanup Old Backups`: Manual backup management

#### Fixed & Improved
- **Auto-Save Performance**
  - Resolved VS Code auto-save + file watcher causing keystroke-level sync with large files
  - Intelligent debouncing based on Excel file size (not .m file size)
  - Large file handling: 3000ms → 8000ms debounce for files >10MB
- **Test Infrastructure**
  - 74 comprehensive tests with 100% pass rate, including legacy settings migration
  - Eliminated test hangs from file dialogs and background processes
  - Auto-compilation for VS Code Test Explorer
  - Robust parameter validation and error handling
- **Configuration System**
  - Fixed `watchAlwaysMaxFiles` setting validation (was incorrectly named `watchAlways.maxFiles`)
  - VS Code settings now properly accept numeric input for auto-watch file limits
  - Resolved "Value must be a number" error in extension settings
  - v0.4.x settings (`debugMode`, `verboseMode`) are now automatically migrated to the new `logLevel` system
- **Logging System Consistency**
  - Fixed context naming inconsistencies (ExtractFromExcel → extractFromExcel)
  - Replaced generic contexts with specific function names
  - Optimized log levels for better user experience
  - Eliminated double logging patterns
- **Auto-Watch Performance**
  - Intelligent file limit enforcement prevents extension overwhelm
  - Better handling of workspaces with many test fixtures
  - Improved startup time with configurable limits
- **Settings System**
  - Centralized VS Code API mocking for reliable test environment
  - All commands properly registered and available in test environment
  - Improved debouncing prevents unnecessary sync operations
  - Automatic v0.4.x settings migration to v0.5.0 structure

#### Changed & Technical
- **VS Code Marketplace Ready**
  - Professional user experience with polished logging
  - Enhanced settings documentation
  - Optimal default configurations for production use
- **Test Coverage**
  - 74 comprehensive tests with 100% pass rate, including legacy settings migration
- **CI/CD Pipeline**
  - Cross-platform GitHub Actions with Ubuntu, Windows, macOS validation
- **Development Environment**
  - Complete DevContainer setup with pre-configured dependencies
- **Documentation**
  - Comprehensive USER_GUIDE.md, CONFIGURATION.md, and CONTRIBUTING.md
- **Quality Gates**
  - ESLint, TypeScript, and test validation in CI/CD
- **Cross-Platform**
  - Ubuntu 22.04, Windows Server 2022, macOS 14 compatibility verified
- **Artifact Management**
  - VSIX packaging with 30-day retention

---

## [0.4.3] - 2025-06-20

### Added

- **VS Code Marketplace**: Published extension to VS Code Marketplace (ewc3labs.excel-power-query-editor)
- **Installation Instructions**: Updated README and USER_GUIDE with marketplace installation steps
- **Quick Start**: Added Quick Start section to README for immediate user value

### Improved

- **Extension Icon**: Optimized extension logo for better marketplace presentation
- **Documentation**: Updated installation instructions to prioritize marketplace over VSIX files
- **Repository Cleanup**: Removed test folder and test files from public repository

## [0.4.2] - 2025-06-20

### Added

- **Support Links**: Added "Buy Me a Coffee" support links in README, USER_GUIDE, and dedicated SUPPORT.md
- **Extension Pack**: Automatically installs Microsoft Power Query / M Language extension (`powerquery.vscode-powerquery`)
- **Better Categories**: Changed from "Other" to "Programming Languages", "Data Science", "Formatters"
- **Keywords**: Added searchable keywords ("excel", "power query", "m language", "data analysis", "etl") for better marketplace discoverability
- **Documentation Links**: Prominently featured links to USER_GUIDE.md and CONFIGURATION.md in README
- **Package.json Metadata**: Added bugs, homepage, and sponsor URLs for better extension page experience

### Improved

- **README**: Added required extension warning, complete documentation links, and professional support section
- **USER_GUIDE**: Updated to mention required Power Query extension for proper M language support
- **Extension Recommendations**: Clear guidance on required vs optional companion extensions
- **SUPPORT.md**: Dedicated support file following GitHub conventions

## [0.4.1] - 2025-06-20

### Added

- **Auto-watch initialization**: Scans for .m files on extension activation when `watchAlways` is enabled
- **Hybrid activation**: Always activate on startup but only auto-watch if setting is enabled
- **Performance limits**: Auto-watch limited to 20 files to prevent performance issues

### Fixed

- **Activation events**: Added `"onStartupFinished"` for proper startup behavior
- **Auto-watch reliability**: Improved restoration of watch state after VS Code reload

## [0.4.0] - 2025-06-19

### Added

- **Backup management**: Configurable max backups with auto-cleanup
- **Cleanup command**: Manual "Cleanup Old Backups" command for Excel files
- **Custom backup locations**: Support for same folder, temp folder, or custom paths
- **Backup retention**: Automatically delete old backups when limit exceeded

### Improved

- **Settings organization**: Comprehensive settings for backup management
- **User experience**: Better feedback for backup and cleanup operations

## [Initial Release] - 2025-06-13

### Added

- **Core functionality**: Extract Power Query from Excel files to .m files
- **File format support**: Works with .xlsx, .xlsm, and .xlsb files
- **Sync capability**: Sync modified .m files back to Excel
- **File watching**: Auto-sync .m files to Excel when changes detected
- **Cross-platform**: No COM dependencies, works on Windows, macOS, Linux
- **Backup system**: Automatic backups before sync operations

[docs-tools]: https://github.com/ewc3labs/ewc3-docs-tools
[klipper]: https://github.com/Klipper3d/klipper
