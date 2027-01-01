# Changelog

All notable changes to **QuanLyInAnTHPT** (Quản Lý In Ấn THPT) are documented in this file.

The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

---

## [3.1.4] - 2027-01-01

### Fixed
- **Comprehensive Stability, Concurrency & Data Integrity Audit (`QuanLyInAn.Win`):**
  - Prevented print/save buttons from locking permanently by wrapping `ProcessJobAsync` in `try / catch (OperationCanceledException) / catch (Exception) / finally { IsBusy = false; }` and `ExecuteBatchPrintAllAsync` in `try / finally { IsBatchPrinting = false; }`, plus added busy guards across `ExecuteCurrentPrintAsync`, `ExecuteSaveOnlyAsync`, `ExecuteWindowsNativePrintAsync`, and `ExecuteBatchPrintAllAsync`.
  - Fixed `ExecuteBatchPrintAllAsync` to remove only `succeededItems` instead of filtering by `!failed.Contains(r.Title)` (prevents losing failed/cancelled/duplicate-title queue items).
  - Eliminated UI freezes in `PrintConfigWindow` caused by calling `UpdateDevModeBytes` on every keystroke/selection change via `UpdateSummaryLabel()`; added `CollectConfigFromUi(bool syncDevMode = true)` and restored `Orientation` when resetting driver defaults.
  - Fixed `WinDriverService.ParseDevModeBytes` so `dmDuplex == 0` (unspecified or simplex-only printers such as `Microsoft Print to PDF`) maps to `0` (1-sided) instead of `1` (2-sided long-edge).
  - Fixed `ReprintHistoryJobAsync` to map booklet `duplex = 3` back to `2` (short-edge), restore `PageRange` (clearing `"Toàn bộ"` / `"Tất cả"`), and fall back to `_repo.GetRequesterById` when the requester filter hides the original requester.
  - Prevented pipe deadlocks & orphan processes by draining stdout/stderr asynchronously and killing entire process trees on LibreOffice (`DocumentConverterService`) and SumatraPDF (`Win32PrintService`) timeouts.
  - Hardened `OfficeComPool` and `DocumentConverterService` Word/Excel COM `Open(...)` calls (`ConfirmConversions: false`, `UpdateLinks: 0`, `IgnoreReadOnlyRecommended: true`) to prevent hidden modal hangs, and released `PrintOptions` COM object in `PrintPowerPointDirect`.
  - Hardened `DeltaSyncService`: recorded `applied_sync_events` **before** moving `.tmp` event files into place to avoid self-echo races, added `_watcher.Error` recovery, and locked `_debounceTimer` against concurrent `FileSystemWatcher` callbacks.
  - Added `SqliteConnection.ClearAllPools()` before and after restore in `BackupService`.
  - Fixed `Repository`: excluded `'error'` jobs in `GetRecentRequesters`, upserted existing price rules in `UpdatePriceRule` instead of duplicating rows when `Id == 0`, and applied `LIMIT` **after** accent-insensitive search filtering in `GetPrintJobs`.
  - Added negative-amount clamps (`OverrideAmount`, `EditPriceValue`, `NewPriceVal`), deterministic `SyncUuid` when adding price rules, and debt confirmation/zero-debt checks in `MarkSelectedRequesterPaid`.
  - Hardened `TextHelper.SanitizeFilename` against ASCII control chars, trailing dots/spaces, and Windows reserved device names (`CON`, `PRN`, `AUX`, `NUL`, `COM1`–`COM9`, `LPT1`–`LPT9`).
  - Added double-click guard and `try/catch` to `PrinterTestWindow.BtnSendTestPrint_Click`, added `*.rtf;*.gif;*.tif;*.tiff` to `MainWindow.BtnAddFiles_Click`, fixed double-dispose of `SKBitmap` in `PdfProcessingService.RenderPageToBgr24`, and clamped negative imported student counts in `ExcelSyncService`.
- Added unit tests for `UpdatePriceRule` upsert, `GetPrintJobs` search-beyond-limit, `TextHelper.SanitizeFilename` edge cases, and simplex-only `DEVMODE` duplex parsing (**44/44 .NET tests** & **31/31 Python tests** passing).

---

## [3.1.3] - 2027-01-01

### Fixed
- **Deep Print Configuration, PrintTicket Stapling & Windows Preferences Sync (`QuanLyInAn.Win`):**
  - Migrated legacy `'sumatra'` `print_engine` settings once to `'gdi'` (`migrated_gdi_engine_v313`) so existing installations honor full Windows Driver `DEVMODE`, Finisher, Stapling, and Preferences; removed silent SumatraPDF fallbacks that stripped all user print settings.
  - Integrated `System.Printing.Interop.PrintTicketConverter` in `WinDriverService` to read and apply real hardware **Staple** settings (`None`, `StapleTopLeft`, `StapleDualLeft`, `SaddleStitch`) and keep **V4 drivers** (e.g., `Microsoft IPP Class Driver`) synchronized with the app's UI.
  - Updated `GetDefaultDevModeBytes` to prioritize the user's saved Windows Printing Preferences (`UserPrintTicket` / `PRINTER_INFO_2.pDevMode`) and automatically sync main-screen controls (paper, tray, media type, DPI, color, duplex, collate, staple) on startup and printer switch.
  - Prevented `DEVMODE` / finisher leakage when switching from a custom-driver preset to a preset without `devmode_b64` by resetting back to printer defaults.
  - Fixed `SaveCurrentAsPreset` to sync current UI settings into `devmode_b64`, added `PageRange` & `Copies` & `ScalePercent` persistence to `SavedConfig`, added inline custom scale `%` input in `MainWindow.xaml`, and restored `MediaType`, `CoverTrayCode`, and `CoverDuplex` when reprinting from history.
  - Fixed `ResolveTrayCode` hardcoded `tray2 -> 2` bug (which selected Tray 3 on Ricoh MP 7503) with Vietnamese alias matching (`khay`, `khaytay`/`manual`/`bypass`).
  - Fixed cover+body multi-copy printing with `Collate = true` to send complete `[Front -> Body -> Back]` sets per copy instead of stacking all covers separately from bodies.
  - Fixed `PdfProcessingService.GetPageSizePoints` to respect `/Rotate` 90°/270° PDF metadata so rotated/scanned PDFs keep accurate orientation, scaling, and duplex flip edge.
  - Forced `dmScale = 100` in GDI mode to prevent driver double-scaling, fixed uncollated software copy order (`[1,1,2,2]`), and displayed the verified applied driver settings in the post-print status bar.
  - Added real `RICOH MP 7503 PCL 6` staple round-trip and legacy DB migration unit tests (**32/32 .NET tests passing**).

---

## [3.1.2] - 2026-12-28

### Fixed
- **Print Configuration & GDI/DEVMODE Alignment (`QuanLyInAn.Win`):**
  - Fixed WPF `SelectedValue` bindings in `MainWindow.xaml` by typing integer `ComboBoxItem.Tag` values as `<sys:Int32>` so color, duplex, staple, cover position/duplex, and pricing rules stay synchronized with the ViewModel.
  - Cleared conflicting `DM_PAPERLENGTH`, `DM_PAPERWIDTH`, and `DM_FORMNAME` flags before applying `DM_PAPERSIZE` in `WinDriverService.UpdateDevModeBytes` so printer drivers honor the chosen paper size (e.g., A4 ↔ A3).
  - Aligned sheet orientation (`portrait` / `landscape`) automatically for Booklet, 2-Up, and `auto` orientation jobs so duplex flipping matches the document edges.
  - Removed duplicate PDF pre-scaling on the GDI path and properly centered `fit`/`shrink` inside the printable area and `actual`/`custom` against the physical sheet center.
  - Added `ConvertBgr24ToGrayscaleInPlace` so monochrome prints always output true grayscale even when color printer drivers ignore `dmColor`.
  - Verified accepted `dmCopies` after `DocumentProperties` and automatically fell back to software copy loops when drivers clamp or ignore hardware copies.
  - Persisted `SavedConfig` immediately after editing Windows Driver Preferences, native Ctrl+P dialog, or `PrintConfigWindow` settings/presets.
- Added unit tests for `ConvertBgr24ToGrayscaleInPlace` and `UpdateDevModeBytes` paper/orientation overrides.

---

## [3.1.1] - 2026-12-19

### Added
- **Windows 10 & Windows 11 Optimization (`app.manifest` & `WindowsPlatformHelper.cs`):**
  - Added Per-Monitor V2 DPI awareness (`PerMonitorV2, PerMonitor`) and `longPathAware` (>260-char paths) manifest targeting Windows 10 (1809+) and Windows 11.
  - Added adaptive native DWM window chrome: forces clean light title bar even under OS Dark Mode on Win 10/11, and applies rounded corners, white caption, slate text, and subtle border on Windows 11 (`Build >= 22000`).
  - Added automatic `WorkArea`-aware window sizing & centering across `MainWindow`, `PrintConfigWindow`, and `PrinterTestWindow` (auto-maximizing on compact 1366×768 Win 10 / 150%-scaled Win 11 screens so buttons never hide behind the taskbar).
  - Added single-instance `Mutex` guard (focuses existing window on relaunch) and crash-safe unhandled exception logging to `%LOCALAPPDATA%\QuanLyInAn\app_crash.log`.

### Changed
- Enabled **ReadyToRun** AOT pre-compilation, **Tiered PGO**, `SatelliteResourceLanguages=en;vi`, and stripped `createdump.exe` & `*.pdb` symbols in `publish.ps1` for faster cold startup on Windows 10 HDDs and smaller release packages.
- Hardened `installer_csharp.iss` with `MinVersion=10.0.17763`, `ArchitecturesAllowed=x64compatible`, standard-user writable `[Dirs]` permissions, Vietnamese wizard messages, and Start Menu uninstall shortcut.

---

## [3.1.0] - 2026-12-19

### Added
- **A3 / Regular A4 / Cover A4 Paper Breakdown (Both .NET 8 WPF & Python PySide6):**
  - Added pure paper classification helpers (`PaperBreakdownHelper.cs` and `app/services/paper_stats.py`) splitting every job into `sheets_a3`, `sheets_a4_regular`, and `sheets_a4_cover` based on paper size, layout mode (Standard / 2-Up / Booklet), cover mode (none, front, back, front & back, all cover), cover duplex, and media type keywords (`Thick Paper`, `Cover`, `Giấy bìa`, ...).
  - Added `sheets_a3`, `sheets_a4_regular`, and `sheets_a4_cover` columns to `print_jobs` with automatic idempotent migration and legacy record backfill.
  - Updated **Print History** with dedicated `Tờ A3`, `A4 thường`, `A4 bìa`, and `Tổng tờ` columns plus a live filtered summary banner (accurate across all matching valid jobs, not capped to the UI page size) and paper-size search.
  - Updated **Reports & Billing** dashboard card, period summary banner, and requester summary table with dedicated `Tờ A3`, `A4 thường`, and `A4 bìa` columns.
  - Upgraded **Excel Report Export** to 4 worksheets: `Nhật ký in` (28 columns), `Tổng hợp Giáo viên` (`SUMIFS` + `TỔNG CỘNG`), `Tổng hợp 42 Lớp` (exact class-name `SUMPRODUCT` + `TỔNG CỘNG`), and a new **`Tổng hợp theo loại giấy`** sheet (sheet counts, percentages, estimated 500-sheet reams, and group breakdown).
  - Upgraded **PDF Payment Receipts** (QuestPDF & PyMuPDF) to a 10-column table showing `A3`, `A4 thường`, `A4 bìa`, `Tổng tờ`, and a paper breakdown summary line above the amount-in-words line.
  - Updated **Delta Cloud Sync** and legacy JSON cloud sync to preserve and backfill paper breakdown fields for events from older versions.
  - Added comprehensive automated test suites (`PaperBreakdownTests.cs` and `tests/test_paper_breakdown.py`).
- **Repository Professionalism & CI:**
  - Added GitHub Actions CI workflow (`.github/workflows/ci.yml`) running both .NET 8 xUnit tests and Python PySide6 offscreen tests on Windows.
  - Added MIT `LICENSE`, `CONTRIBUTING.md`, Issue templates, and Pull Request template.
  - Refreshed `README.md` with badges, architecture overview, and developer quick-start guide.

### Changed
- Aligned Python `printer.py` cover printing (`cover_mode == 2`) to print front and back covers single-sided so physical sheet counts match the A4 cover breakdown.
- Hardened `.gitignore` and `.gitattributes` to stop tracking runtime SQLite databases, generated PDFs, and release installers inside Git.
- Updated Windows Inno Setup metadata (`installer_csharp.iss`) with GitHub repository URLs, lowest-privilege install mode, and `x64compatible` flag.

---

## [3.0.0] - 2026-12-16

### Added
- Rewrote the primary Windows desktop application in **C# (.NET 8 + WPF)** (`QuanLyInAn.Win/`) with CommunityToolkit.Mvvm and WPF-UI.
- Added direct Office COM printing pool for Word, Excel, and PowerPoint with automatic PDF conversion fallback for 2-Up, Booklet, and split-cover jobs.
- Added event-based **Delta Cloud Sync** (`DeltaSyncService`) for conflict-free multi-PC sync over Google Drive or OneDrive.
- Added deep Windows Driver `DEVMODE` customization (`WinDriverService`), native Printing Preferences synchronization, and dynamic quick-preset creation/deletion with persistent deletion.
- Preserved 100% SQLite backward compatibility with existing v1.x/v2.x databases.

---

## [2.0.0] - 2026-12-15

### Added
- Deep Windows printer driver customization (`win_driver.py`) via Win32 `DeviceCapabilitiesW` and `DocumentPropertiesW` preserving full vendor `dmDriverExtra`.
- Native Windows GDI PDF print engine (`print_pdf_via_gdi`) enforcing Finisher/Stapler/Trays/Media/DPI/Copies.
- Multi-page Unicode PDF receipts, live driver status strip, orientation/scale/collate controls, and batch print cancellation.

### Fixed
- Fixed settings save crash, lazy-tab attribute errors, stale requester cache, SumatraPDF `nocollate` typo, exact class matching in Excel `SUMPRODUCT`, and cloud sync requester mapping.

---

## [1.3.0] - 2026-11-29

### Added
- 5-tab Print Configuration Dialog (`PrintConfigDialog`), SQLite preset management with quick chips, 3-tier silent print fallback, and physical printer auto-priority.
- Lazy UI tab construction and lazy imports for ~2x faster startup.

---

## [1.2.0] - 2026-11-27

### Added
- Windows Setup Installer (`installer.iss`), PyInstaller build scripts, and automatic `%LOCALAPPDATA%\QuanLyInAn` migration when installed in protected directories.

---

## [1.1.0] - 2026-11-23

### Added
- Dual print modes, Fusion Light Theme enforcement, Batch Print worker, PDF payment receipts, 1-click SQLite backup/restore, and preview thumbnail caching.

---

## [1.0.0] - 2026-11-23

### Added
- Initial release of **School Print Manager (`QuanLyInAnTHPT`)** with drag-and-drop queue, Office/Image-to-PDF conversion, SQLite storage, 42 classes & teacher management, organized archival, Excel summary sync, and cloud sync.
