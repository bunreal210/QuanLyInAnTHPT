# Changelog

All notable changes to **QuanLyInAnTHPT** (Quản lý in ấn - Trường THPT Bắc Đông Quan) are documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

---

## [2.0.0] - 2026-12-15

### Added
- **Deep Windows Printer Driver Customization (`win_driver.py`):**
  - Real-time hardware & driver capability discovery via Win32 `DeviceCapabilitiesW` and `GetPrinter` per installed printer (real Paper Sizes + codes, Paper Trays/Bins + codes, Media Types, DPI Resolutions, Duplex/Color/Staple/Collate/MaxCopies, live status).
  - Full binary `DEVMODEW` management preserving 100% of vendor `dmDriverExtra` private data (Ricoh, Konica Minolta, Canon, HP, etc.) across UI overrides and SQLite presets (`devmode_b64`).
  - 1-click native Windows **Printing Preferences** modal (`DocumentPropertiesW`) directly from the main screen and `PrintConfigDialog`, automatically syncing selected options back to UI & cost calculation.
  - **Native Windows GDI PDF Print Engine (`print_pdf_via_gdi`):** Prints directly via `CreateDCW` + `StartDocW` + `StretchDIBits` with full validated `DEVMODE`, enforcing Finisher/Stapler/Punch/Fold/Trays/Media/DPI/Hardware-Copies, plus optional native Windows `PrintDlgW` (`Ctrl+P`) workflow and SumatraPDF fallback.
- **UI & Operational Enhancements:**
  - Live Driver Status strip, Media Type, Driver DPI, Orientation, Scale Mode (`fit`/`shrink`/`actual`/`custom`), Collate, Cancel Batch Print button, Browse buttons & Print Engine settings in Tab 6, Delete Teacher action, `"Toàn bộ"` filter in Reports, and multi-page Unicode PDF receipts.

### Fixed
- Fixed `save_general_settings()` `AttributeError` (`cb_cfg_unit`), lazy-tab `AttributeError` in `cancel_history_job()` / `mark_selected_requester_paid()`, stale requester cache on class student count updates, `on_recent_clicked()` missing entries, and `reprint_history_job()` missing config restoration.
- Fixed `build_sumatra_print_settings()` `"nocolla"` typo -> `"nocollate"`, Ricoh/Konica tray bincode resolution, `parse_page_ranges_strict()` validation, EXIF-aware image-to-PDF conversion, Vietnamese `number_to_vietnamese_words()` formatting & Unicode TTF receipt pagination, Excel `SUMPRODUCT` exact class matching & `cancelled`/`error` exclusion, Cloud Sync natural-key requester mapping & status sync, and thread-safe Excel export locking.

---

## [1.3.0] - 2026-11-29

### Added
- **5-Tab Print Configuration Dialog (`PrintConfigDialog`):** Dedicated settings modal mirroring Windows Printing Preferences without spawning any native Windows pop-up dialogs:
  1. **Paper Size & Scaling:** Auto-detect source PDF size (A4, A3, A5, Letter) + target paper selection + vector Fit-to-Paper scaling.
  2. **Color & Duplex:** Full Color vs. Monochrome; Single-sided, Duplex Long-edge, and Duplex Short-edge.
  3. **Layout & Booklet:** Standard, 2-Up (2 pages per sheet with cut guide), and Booklet imposition.
  4. **Stapling Finisher:** None, 1-Staple (Top-Left), 2-Staple (Left-Edge), and Saddle Stitch.
  5. **Paper Trays & Tray 2 Cover:** Dynamic driver bincode detection (`DeviceCapabilities`) + automatic cover/body PDF splitting to print covers from Tray 2 and body from main tray.
- **Preset Management & Quick Chips:** Full CRUD for saving, updating, deleting, and 1-click applying print configuration presets in SQLite (`presets` table), plus quick-preset chips directly on the main screen.
- **3-Tier Silent Print Fallback:** Automatic fallback from full SumatraPDF `-print-settings` -> minimal SumatraPDF `-print-to` -> Windows `ShellExecute` (`printto`) to guarantee job delivery.
- **Physical Printer Auto-Priority:** Automatically prioritizes physical photocopiers/printers (RICOH, KONICA MINOLTA, Canon, HP, Brother, Epson) over virtual PDF printers like `Microsoft Print to PDF` at startup.
- **`CHANGELOG.md` & SemVer Versioning:** Standardized release versioning (`1.3.0`) across `version_info.txt`, `installer.iss`, `README.md`, and the About section.

### Changed
- **Startup & UI Performance Optimization (~2x faster startup):**
  - Implemented lazy UI building for secondary tabs (`Lịch sử in`, `Báo cáo & Thu tiền`, `Cấu hình Bảng giá`, `Đồng bộ 2 máy`, `Cài đặt & Danh mục`) so only Tab 0 is constructed on launch.
  - Lazy-loaded heavy modules (`openpyxl`, `cloud_sync`, `receipt`, `backup`) on demand and removed unused `fitz` / `QtPrintSupport` top-level imports.
  - Applied `apply_config_to_all` per-item configuration persistence for queue batch printing.

### Removed
- Removed all Windows native print dialog buttons and calls (`btn_print_windows`, `execute_windows_dialog_print`, `open_printer_preferences_dialog` triggers).

### Fixed
- Fixed `ValueError: document closed` in `scale_pdf_to_target_paper()` caused by reading `len(src_doc)` after closing `src_doc`.
- Fixed `NameError: name 'logger' is not defined` in `MainWindow._process_job()` and missing top-level `find_or_extract_sumatra` import in `execute_batch_print_all()`.

---

## [1.2.0] - 2026-11-27

### Added
- **Windows Setup Installer (`QuanLyInAn_Setup`):** Added Inno Setup script (`installer.iss`), `version_info.txt`, `scripts/build_exe.py`, and `scripts/build_installer.py` with LZMA2 Ultra compression, Desktop/Start Menu shortcuts, and author metadata.
- **Windows Print Dialog Property Sync:** Added automatic synchronization of print settings from the Windows print dialog back to the app for cost calculation and Excel logging.

### Fixed
- Fixed Windows `Program Files` write-permission errors by migrating runtime database, logs, and backups to `%LOCALAPPDATA%\QuanLyInAn` when installed in protected directories.
- Fixed Windows print dialog button accidentally triggering silent print instead of opening the dialog, and brought the dialog window to foreground.
- Fixed timestamp formatting and actual settings extraction for cost calculation.

---

## [1.1.0] - 2026-11-23

### Added
- **Dual Print Modes & Office Direct Printing:** Added Windows Print Dialog mode supporting direct Office COM & SumatraPDF dialog, alongside silent printing.
- **Performance, UI & Operations Upgrade:**
  - Enforced consistent **Fusion Light Theme** regardless of Windows Dark Mode, with improved table heights and spacing.
  - Added **Batch Print** (`BatchPrintWorker`) for printing all queued files sequentially.
  - Added **PDF Payment Receipt Generator** (`receipt.py`) and **1-Click Database Backup/Restore** (`backup.py`).
  - Added **Preview Thumbnail Caching** and lazy data loading for history/reports tabs.

### Fixed
- Hardened `SumatraPDF.exe` path resolution with PyInstaller `_internal` lookup and automatic cleanup of stale `_MEI` temp paths in settings.
- Restored missing `update_print_job_status()` in `app/db/models.py`.

---

## [1.0.0] - 2026-11-23

### Added
- Initial release of **School Print Manager (`QuanLyInAnTHPT`)**:
  - Drag-and-drop file queue with automatic Word/Excel/Image-to-PDF conversion and page counting.
  - SQLite database schema for requesters (teachers & 42 classes), printers, price rules, presets, and print job history.
  - Organized file archival (`DeDaIn/<Type>/<Name>/<Date>/`) and `SUMIFS`-powered Excel summary export (`excel_sync.py`).
  - Two-way Cloud Sync (`cloud_sync.py`) for multi-machine school print rooms.
