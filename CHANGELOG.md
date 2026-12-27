# Changelog

All notable changes to `cmore-ea9-programmer-mcp` are documented in this file.

## [2.1.0] - 2026-12-27

### Fixed
- **100% Zero-Touch Live Verification Hardening Across All `74 / 74` Tools (`EA-PGM.exe` `v6.81.0.0` & `EA-Run.exe`)**:
  - **Atomic Screen Deletion (`cmore_manage_screen(action="delete")`)**: Automates `Delete Screen` (`40219`) `SysListView32` (`aid=104`) target row selection, `Delete` (`aid=1`) click, `#32770` `Yes` confirmation, and `Close` (`aid=2`) dismissal with zero residual modal dialogs.
  - **Atomic Screen Rename & Background Swatch (`cmore_configure_screen`)**: Populates both `To -> Screen Number` (`Edit 1320`, matching `From 1317` / target screen) and `To -> Screen Name` (`Edit 1322`) and clicks `Rename` (`Button 1`) in `Rename Screen` (`40218`), preventing `Error GUI-015`, and ensures `Screen Option` (`40223`) closes reliably.
  - **`Static Text` / Single-Text Dialog Editing (`cmore_modify_screen_object(action="edit")`)**: Accepts `text` alongside `label` in `configure_ea9_object_dialog` and `modify_screen_object` so `Static Text` and single-caption objects update cleanly during existing-object edits.
  - **Cross-Process `WM_GETTEXT` & Auto-Refresh Diagnostics (`cmore_get_project_diagnostics`)**: Upgraded `_enum_hwnd_controls` from `GetWindowTextW` to cross-process `WM_GETTEXT` (`_get_hwnd_text`) so `Project Information` (`40419`) fields (`1437`, `1332`, `1334`, `1339`, `1340`, `1314`) read and update reliably (with case-insensitive `Author`/`Comments` aliases), plus automatic `Refresh` (`cid=4053`) and `{ESC}` dismissal on modeless `Tag Cross Reference` (`40395`).
  - **Productivity Series Tag Bridge Type Mapping (`cmore_convert_plc_tags`)**: Added explicit Productivity shorthand data types & System ID prefixes (`BO`/`C-` -> `Discrete`, `F32`/`F32-` -> `Floating_PT_32`, `S32` -> `Signed_int_32`, `U32` -> `Unsigned_int_32`, `STR` -> `ASCII_String`).
  - **FTP & Mail Address Book `.XLS` Field Aliases (`cmore_generate_address_book_xls`)**: Non-numeric `id` values (e.g. `"cmoreftp"`) map directly to EA9's `ID` (FTP username) column while auto-numbering `FTPAddrID`, alongside `name`, `ip_address`, and `address` aliases.
- **Single-File Windows 11 Self-Extracting Installer (`V2.1`)**: `dist/C-more-6.8-EA9-MCP-InstallerV2.1.cmd` and `dist/C-more-6.8-EA9-MCP-InstallerV2.1-Revision-Notes--And-SHA256-Hashes.txt`.

## [2.0.0] - 2026-12-27

### Added
- **Expanded MCP Toolset (`41` -> `74` tools, 100% backwards-compatible)** verified live against `EA-PGM.exe` `v6.81.0.0` and `EA-Run.exe`:
  - **Tier 1 (P0):**
    - Native BIFF8 `.XLS` (`xlwt`/`xlrd`) offline engines and live two-step Import/Export automation for **Event Manager Database** (`cmore_generate_event_xls`, `cmore_parse_event_xls`, `cmore_import_event_manager`, `cmore_export_event_manager` across both `Simple(Alarm)` and 11-action `All` formats) and **Message Database** (`cmore_generate_message_xls`, `cmore_parse_message_xls`, `cmore_import_message_database`, `cmore_export_message_database`).
    - Atomic **Project Creation** (`cmore_create_project` automating `Start a Project` `40290` with `[All]` Brand Filter + PLC Protocol) and **Panel Manager Configuration** (`cmore_configure_panel_manager` `40404` for panel model, start screen, screensaver, and `DEV001` PLC protocol/IP/port).
    - **Screen Inventory & Existing-Object CRUD** (`cmore_list_screens`, `cmore_manage_screen`, `cmore_list_screen_objects` via docked `Property List` `aid=661` object dropdown, and `cmore_modify_screen_object` for 1px resize/move, dialog property editing, delete, duplicate, lock/unlock, hide/show, and z-order).
    - **Interactive `EA-Run.exe` Simulator Control** (`cmore_simulator_control`: `status`, `get_tags`, `set_tag`, `switch_screen`, `tap`, `stop`).
  - **Tier 2 (P1):**
    - **Multi-Tab Complex Object Configuration** inside `cmore_place_objects_batch`: `Multi-State Text Indicator` (`Message` tab states/colors), `Line Trend Graph` (`Pen` tab pens `1..16` + axis scaling), `Call Recipe` / `Recipe` (`recipe_sheet` & `write_event_tag`), `Alarm List` (`Display` confirm buttons), `Popup Window Frame` (`popup_screen` + `title_text`), `QR` (`qr_text` + `error_level`), universal `Option`-tab `visibility_tag`, and `Password`-tab `password_groups`.
    - **Unicode UTF-16LE Recipe Sheet Engine & Live Sync** (`cmore_generate_recipe_csv`, `cmore_parse_recipe_csv`, `cmore_import_recipe_sheet`, `cmore_export_recipe_sheet`).
    - **Expanded PLC Tag Bridges**: Full **Do-more Symbolic (`2511`/`2501`)** Heap/Struct nickname support (`OvenPID.SP`, `CycleTimer.ACC`) in `cmore_convert_domore_tags` plus **CLICK / Productivity Series / Modbus** Tag CSV bridge (`cmore_convert_plc_tags`).
    - **Batch Export Screen Images** (`cmore_export_screen_images` `40296`).
  - **Tier 3 (P2 Secondary / Project Polish):**
    - **Panel Network Configuration** (`cmore_configure_panel_network` `40409`: `Panel Name`, `Ethernet Port` IP/DHCP, `Web Server`, `FTP Service`, `Email Client` SMTP, `Remote Access`).
    - **Multi-Language & Address Book `.XLS` Engines + Live Sync** (`cmore_export_language_edit`, `cmore_parse_language_xls`, `cmore_update_language_xls`, `cmore_import_language_edit`, `cmore_generate_address_book_xls`, `cmore_parse_address_book_xls`, `cmore_import_address_book`, `cmore_export_address_book`).
    - **Project Reuse & Diagnostics Readback** (`cmore_import_project_data` `40297`, `cmore_get_project_diagnostics` reading `Project Information` `40419` + `Tag Cross Reference` `40395` + `Runtime Memory` `40552`, and `cmore_inspect_data_logging`).

## [1.0.0] - 2026-12-26

### Added
- **Production Windows 11 MCP Server (`41` tools, `4` resources, `3` prompts)** for **AutomationDirect C-more Programming Software Ver 6.8** (`C-more_EA9_V6\EA-PGM.exe` `v6.81.0.0` & `EA-Run.exe` Project Simulator) across all **11 C-more EA9 Series HMI Panels** (`EA9-T6CL-R`, `EA9-T6CL`, `EA9-T7CL-R`, `EA9-T7CL`, `EA9-T8CL`, `EA9-T10CL`, `EA9-T10WCL`, `EA9-T12CL`, `EA9-T15CL-R`, `EA9-T15CL`, and `EA9-RHMI`).
- **All V1.0–V5.1 Lessons Learned from C-more 2.78 SP2 (EA7) Built In From Day 1:**
  - **Direct Win32 Object Creation (`50001..50255`)**: Eliminates owner-drawn `Object List` (`40450`) scroll/drag-drop misses by posting native Win32 object creation `WM_COMMAND`s directly to `EA-PGM.exe` and clicking onto the 4K HiDPI-scaled Workspace canvas.
  - **Native `.NET WinForms` `ManagedPPG_EA*.dll` Dialog Engine**: Non-blocking button clicks (eliminating 60-second `UIAWrapper.invoke()` modal COM deadlocks), scoped `automation_id` indexing that excludes `groupBox_General_Label` descendants, 128-swatch `16x8` color pickers, multiline `\n` captions, `Font Format Setting` (`bold` + `font_size`), `leading_zeros` / `zero_fill`, `Dynamic Text` dual-tag (`trigger_tag` + `string_tag`), `uiDisplayFrameEx` (`None`/`Default`), `Simulate=OFF`, automatic `Tag Name - Add` (`<INTERNAL>`), and fail-fast `<1 ms` pre-GUI validation.
  - **Sub-Second (`<1 s`) 1-Pixel Geometry via Docked `Property List` `DataGridView`**: Anchors directly to the inner WinForms grid HWND (immune to UIA's `+97px` header offset bug at 250% DPI), enables `Edit Mode = ON` once, and sets `Left`, `Top`, `Width`, `Height` via `{F2}{HOME}+{END}<val>{ENTER}`.
  - **Verified EA9 Tag CSV & Two-Step Import/Export**: 9-column Tag Name Database CSV generator/parser/validator, Do-more Designer Element Doc -> C-more EA9 Tag CSV bridge (`2510` Do-more Ethernet, `2511` Symbolic Ethernet, `2500` Serial, `212` Productivity, `211` Modbus TCP), WinForms `Export Tag Name Database` (`40371`), and EA9's two-step `Import Tag Name Database` (`40366`: `#32770` `Open` dialog first -> WinForms `Import` dialog).
  - **Clean Coexistence with EA7 & Do-more Designer**: Installs into `%LOCALAPPDATA%\C-more-EA9-Programmer-MCP` under MCP client key `cmore-ea9-programmer` (HTTP bridge port `8767`) without disturbing `cmore-programmer` (EA7 v2.78) or `domore-designer-brx`.
- **Single-File Windows 11 Self-Extracting Installer**: `dist/C-more-6.8-EA9-MCP-InstallerV1.0.cmd` (pure ASCII + CRLF, SHA-256 verified embedded payload) and `dist/C-more-6.8-EA9-MCP-InstallerV1.0-Revision-Notes--And-SHA256-Hashes.txt`.
