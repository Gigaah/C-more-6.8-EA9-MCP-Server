# C-more 6.8 EA9 MCP Server

Production Windows 11 **Model Context Protocol (MCP)** server (`v2.5.0` — **91 tools, 4 resources, 3 prompts**) for automating **AutomationDirect C-more Programming Software Ver 6.8** (`C-more_EA9_V6\EA-PGM.exe` `v6.81.0.0` & `EA-Run.exe` Project Simulator) across **C-more EA9 Series Touch Panels & Headless HDMI HMIs** (`EA9-T6CL-R`, `EA9-T6CL`, `EA9-T7CL-R`, `EA9-T7CL`, `EA9-T8CL`, `EA9-T10CL`, `EA9-T10WCL`, `EA9-T12CL`, `EA9-T15CL-R`, `EA9-T15CL`, `EA9-RHMI`) in **Google Antigravity**, Claude Desktop, and Cursor.

Built on top of the battle-tested **C-more v2.78 (EA7) V5.1 MCP Server** and every live lesson learned across 6 dense-screen HMI test passes — upgraded for C-more 6.8's `.eap9` projects, direct Win32 object creation commands (`50001..50255`), `.NET WinForms` (`ManagedPPG_EA*.dll`) property dialogs, and docked `DataGridView` `Property List`.

Coexists cleanly alongside **`cmore-programmer`** (EA7 v2.78) and **`domore-designer-brx`** using dedicated install directory `%LOCALAPPDATA%\C-more-EA9-Programmer-MCP`, MCP server key `cmore-ea9-programmer`, and HTTP bridge port `8767`.

---

## One-Click Windows 11 Installation (`V2.5`)

Double-click the single-file self-extracting installer in [`dist/`](dist/) (runs as a standard Windows user — **zero UAC elevation required**):

- **Installer:** [`dist/C-more-6.8-EA9-MCP-InstallerV2.5.cmd`](dist/C-more-6.8-EA9-MCP-InstallerV2.5.cmd)
- **Revision & Checksum History:** [`dist/C-more-6.8-EA9-MCP-InstallerV2.5-Revision-Notes--And-SHA256-Hashes.txt`](dist/C-more-6.8-EA9-MCP-InstallerV2.5-Revision-Notes--And-SHA256-Hashes.txt)

Verify integrity in Windows PowerShell:
```powershell
Get-FileHash .\dist\C-more-6.8-EA9-MCP-InstallerV2.5.cmd -Algorithm SHA256
```

The 6-stage `SmartInstaller.ps1` wizard automatically:
1. Verifies Windows 11 (64-bit, Build 22000+) and connectivity / offline wheels.
2. Detects `C-more_EA9_V6\EA-PGM.exe` (`v6.81.0.0`), `EA-Run.exe` (Simulator), `EA9-Recovery.exe`, `HMIType.ini`, `Driver\DEVICE.INI`, UAC `VirtualStore` projects, and UIPI `RUNASADMIN` state.
3. Acquires missing Visual C++ Runtime and Python 3.12 prerequisites (with explicit permission).
4. Builds an isolated `.venv` virtual environment (`mcp`, `pydantic`, `pillow`, `xlrd`, `xlwt`, `pywinauto`, `pywin32`, `comtypes`).
5. Safely merges `cmore-ea9-programmer` into your **Antigravity** (`mcp_config.json`), Claude Desktop, or Cursor config (UTF-8 without BOM, timestamped backup, preserving sibling servers such as `cmore-programmer` and `domore-designer-brx`).
6. Executes a live MCP stdio JSON-RPC handshake self-test (`cmore-ea9-mcp-verify`) across all **91 tools, 4 resources, and 3 prompts**.

---

## Core Capabilities (V2.5 — 91 Tools, 100% Zero-Touch Verified)

### 1. Hybrid CSV + BIFF8 `.XLS` + UTF-16 Recipe Engines, Live Tag CRUD & Expanded PLC Tag Bridges
- **Verified 9-Column C-more EA9 v6.8 Tag CSV Engine & Live Tag DB CRUD** (`cmore_generate_tag_csv`, `cmore_parse_tag_csv`, `cmore_validate_tags`, `cmore_import_tag_database`, `cmore_export_tag_database`, `cmore_manage_tags`):
  `"ProtocolID","DeviceName","TagName","DataType","DataCount","Retentive","Address","ArrayStart","ArrayEnd"` — plus direct in-place `list`/`add`/`edit`/`rename` (auto-propagating tag renames across all bound HMI widgets!)/`delete`/`delete_unused` in `Tag Name Database` (`40396`).
- **Native BIFF8 `.XLS` Database Engines & Live Import/Export**:
  - **Event Manager Database** (`cmore_generate_event_xls`, `cmore_parse_event_xls`, `cmore_import_event_manager`, `cmore_export_event_manager`) supporting both `Simple(Alarm)` (31 columns) and full `All` multi-action events (26 columns across all 11 EA9 action types).
  - **Message Database** (`cmore_generate_message_xls`, `cmore_parse_message_xls`, `cmore_import_message_database`, `cmore_export_message_database` across Languages 1..9).
  - **Multi-Language & Address Book `.XLS`** (`cmore_export_language_edit`, `cmore_update_language_xls`, `cmore_import_language_edit`, `cmore_generate_address_book_xls`, `cmore_import_address_book`, `cmore_export_address_book`).
- **Unicode UTF-16LE Recipe Sheet Engine** (`cmore_generate_recipe_csv`, `cmore_parse_recipe_csv`, `cmore_import_recipe_sheet`, `cmore_export_recipe_sheet`).
- **Expanded PLC-to-HMI Tag Bridges**:
  - **Allen-Bradley / Rockwell Studio 5000 & Micro800 -> C-more EA9** (`cmore_convert_l5k_tags`): Converts `.L5K`, `.L5X` XML, RSLogix 5000 Tag CSV, and CCW Micro800 CSV exports into EA9 Tag CSVs for Protocols `409` (Control/CompactLogix EtherNet/IP), `415` (Micro800 EtherNet/IP), and `413` (Micro800 Serial), expanding custom `DATATYPE` UDTs, custom `StringFamily` strings, `TIMER`/`COUNTER`/`CONTROL`/`PID`, 1D arrays, `ALIAS` targets, and `Program:<Prog>.<Tag>` tags.
  - **Do-more Designer -> C-more EA9** (`cmore_convert_domore_tags`): Supports both built-in memory (`2510`) and **Do-more Symbolic Addressing (`2511`/`2501`)** for Heap/Struct nicknames (`OvenPID.SP`, `CycleTimer.ACC`, `CycleTimer.Done`).
  - **CLICK / Productivity Series / Modbus -> C-more EA9** (`cmore_convert_plc_tags`).
- **Atomic Project, Protected OEM Copy, Panel Manager & Dual-NIC Panel Network Setup**: `cmore_create_project` (`40290`), `cmore_save_protected_project` (`40292`), `cmore_configure_panel_manager` (`40404`), and `cmore_configure_panel_network` (`40409`: Ethernet Port 1 & Port 2 `EA-ECOM` IP/DHCP, Web Server, FTP, Email SMTP, Remote Access).

### 2. Direct Win32 + `.NET WinForms` Multi-Tab Object Placement, Property Readback & Screen/Object CRUD
- **Per-Monitor V2 DPI Awareness & Unoccluded Screenshots**: Computes monitor-to-window virtualization scale (`240 / 96 = 2.5x` on 4K 250% displays) plus cropped `PrintWindow(PW_RENDERFULLCONTENT)` PNG capture (`cmore_screenshot`) and batch screen image export (`cmore_export_screen_images`).
- **Zero-Drag Direct Object Creation & Extended Multi-Tab Widgets (`cmore_place_objects_batch`)**:
  - Dispatches native Win32 creation `WM_COMMAND`s (`50001..50255`) and configures `.NET WinForms` (`ManagedPPG_EA*.dll`) dialogs across `General`, `Message`, `Pen`, `Display`, `Move`, `Rotation`, `Option`, and `Password` tabs — including `Multi-State Text Indicator`, `Line Trend Graph` (`pens` 1..16 + axis scale + `log_data`), `Analog Meter` (`scale_min`/`scale_max` + `Alarm Band`), `Bar/Circle Meter`, `Slider`, `Numeric Entry` (`entry_min`/`entry_max`, `prefix`, `suffix`, `header_label`), `Radio Button`, `Step Switch`, `Tri-State Switch`, `Thumbwheel`, `Screen Selector`, `Key Button`, `Multi-State Bitmap`, `Animation Bitmap`, `Call Recipe`, `Alarm List`, `Popup Window Frame`, `QR`, `Set Language`, universal `visibility_tag`, and `password_groups`.
  - **Sub-Second (`<1 s`) 1-Pixel Geometry, Deep Property Readback & Existing-Object CRUD**: `cmore_list_screens`, `cmore_manage_screen` (`new`/`duplicate`/`delete`/`copy`/`paste`), `cmore_list_screen_objects`, `cmore_inspect_object_properties` (non-mutating dialog readback of bound PLC tags, mode, target/popup screen, captions, spinners, and tabs), `cmore_modify_screen_object`, and `cmore_configure_custom_keypad` (`#11000..#11005` & `#11400..#11405` virtual keypads).
- **Per-Tag Cross-Reference, Navigation Flow Graph, Project Reuse & Diagnostics**: `cmore_inspect_cross_reference_and_flow` (`TagName -> [{screen_number, object_name, object_type, property}]` + directed screen navigation graph & BFS `orphan_screens`), `cmore_import_project_data` (`40297`), `cmore_get_project_diagnostics`, and `cmore_inspect_data_logging`.

### 3. Interactive `EA-Run.exe` Simulator Control & Industrial Safety Interlocks
- **Interactive Simulator Automation** (`cmore_launch_simulator` + `cmore_simulator_control`): Read and write simulated tag values (`get_tags`, `set_tag`), switch screens (`switch_screen`), unlock password-protected screens (`enter_password`), acknowledge active alarms (`ack_alarm`), tap logical `(x, y)` coordinates on the `EA9-Run` touch canvas (`tap`), and cleanly stop `EA-Run.exe` (`stop`).
- All live physical EA9 panel commands (`cmore_transfer_to_panel`, `cmore_read_from_panel`, `cmore_panel_command`) require explicit `confirm_live_panel=True`.
- Automatic timestamped backups before project/CSV writes and JSONL audit logging (`~/.cmore-ea9-programmer-mcp/audit.jsonl`).

---

## Repository Structure

```text
├── dist/
│   ├── C-more-6.8-EA9-MCP-InstallerV2.5.cmd
│   └── C-more-6.8-EA9-MCP-InstallerV2.5-Revision-Notes--And-SHA256-Hashes.txt
├── src/cmore_ea9_programmer_mcp/
│   ├── server.py             # FastMCP server (91 tools, 4 resources, 3 prompts, HTTP port 8767)
│   ├── cmore_controller.py   # High-level EA-PGM.exe v6.8 & EA-Run.exe orchestration
│   ├── win_uia.py            # Win11 4K HiDPI Win32 + .NET WinForms + Simulator automation engine
│   ├── cmore_csv.py          # 9-col Tag CSV, Do-more Symbolic bridge & EA9 layout planner
│   ├── cmore_xls_recipe.py   # BIFF8 .XLS, UTF-16 Recipe, Rockwell L5K/L5X & CLICK/Productivity bridges
│   ├── knowledge.py          # 11 EA9 models, 21 protocols, 53 HMI objects (cmd_id 50001..50255), 128 colors
│   ├── safety.py             # Live-panel confirmation interlocks, backups & JSONL audit log
│   ├── config.py             # C-more_EA9_V6 discovery, PE version reader & UAC VirtualStore lookup
│   ├── doctor.py             # CLI diagnostics (`cmore-ea9-mcp-doctor`)
│   └── installer_verify.py   # Live stdio self-test & UTF-8 no-BOM config merger (`cmore-ea9-mcp-verify`)
├── scripts/
│   ├── SmartInstaller.ps1    # 6-stage Windows 11 PowerShell 5.1/7+ interactive installer
│   └── build_installer_bundle.py  # Deterministic single-file .cmd builder & SHA-256 verifier
├── configs/                  # Example Antigravity (stdio & HTTP bridge) and Claude configs
├── tests/                    # Comprehensive pytest unit & bundle-integrity tests
├── INSTALL.bat               # Local folder installer entry point
├── START_HERE.txt            # Windows 11 quick-start guide
├── CHANGELOG.md              # Release history
└── LICENSE                   # MIT License
```

---

## Developer Quick Start

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -e ".[dev]"
.\.venv\Scripts\python.exe -m pytest -v
.\.venv\Scripts\python.exe -m cmore_ea9_programmer_mcp.installer_verify
```

To rebuild the single-file self-extracting `.cmd` installer after making changes:
```powershell
.\.venv\Scripts\python.exe scripts\build_installer_bundle.py
```

---

## Revision History (`V1.0` -> `V2.5`)

- **`V2.5` (`v2.5.0` — 2026-12-27) — 100% Zero-Touch `91 / 91` Live Verification Hardening & 3x Faster WinForms Dialog/XRef Engine:**
  - Live-verified all `91 / 91` MCP tools and `4 / 4` resources end-to-end against `EA-PGM.exe` `v6.81.0.0` and `EA-Run.exe` `v6.81.0.0` on Windows 11 4K `250%` HiDPI (`dpi_scale = 2.5`) across a 4-screen, 41-object bilingual `EA9-T10WCL` (`1024x600`) industrial HMI project and resolved all 4 zero-touch edge cases.
  - **3x Faster Full-Project Cross-Reference & WinForms Property Readback (`cmore_inspect_cross_reference_and_flow`, `cmore_inspect_object_properties`)**: Replaced cross-process UIA COM tree walks in `read_ea9_object_dialog` with direct `.NET WinForms` `WM_GETCONTROLNAME` HWND scanning (`~100 ms`/tab vs `~1.4 s`/tab) + direct `button_Cancel` HWND dismissal + deterministic `TabPage` readiness polling, skipped pure static non-tag/non-navigation shapes during cross-reference scans, and wired `export_event_manager`'s `exported_path` into `event_count_scanned` — cutting 40+ object full-project scans from `>180 s` down to `<60 s`.
  - **Scroll- & Occlusion-Proof Subset Multi-Select (`cmore_arrange_screen_objects`)**: Multi-selects named `object_names` directly inside EA9's `Object Layer List` (`SysListView32` `cid=40464` with `LVM_ENSUREVISIBLE` + HiDPI `ListItem` row coordinates offset past Eye/Lock columns) so objects scrolled below the canvas viewport or behind docked panes align accurately in `<0.4 s`.
  - **`Radio Button` (`50012`) Word & Discrete Tag Binding (`cmore_place_objects_batch`, `cmore_modify_screen_object`)**: Bound `uiTagControl1..16` (no underscore) across both `radioButton_TagAssign_Word` (`tag_name`) and `radioButton_TagAssign_Discrete` (`step_tags`), with `primary_tag` readback support.
  - **Custom-Named `QR` Widget `Language Edit` `.XLS` Auto-Sanitization (`cmore_update_language_xls`, `cmore_import_language_edit`)**: Detects all `QR` widgets regardless of custom `object_name` (via `Key3='LabelText'`, `Language1='QR'`), auto-sanitizes EA9 v6.81's 46-char factory URL in `Language2..9` across all 256 `Text` + `EmbeddedDataArray` rows (including raw `cmore_import_language_edit` staging), and silences `xlrd` OLE2 stdout warnings for MCP stdio safety.
- **`V2.4` (`v2.4.0` — 2026-12-27) — 6 New Section 4 Zero-Touch Tools (`85` -> `91` Tools), Rockwell `.L5K`/`.L5X` Bridge & Extended Subsystems:**
  - Added **6 new tools**: `cmore_inspect_object_properties` (non-mutating multi-tab dialog & 1px geometry readback), `cmore_manage_tags` (direct `Tag Name Database` `40396` `list`/`add`/`edit`/`rename` with automatic bound-widget propagation/`delete`/`delete_unused`), `cmore_inspect_cross_reference_and_flow` (`TagName -> [{screen_number, object_name, object_type, property}]` across screens + Event Manager `.XLS` and BFS `orphan_screens` navigation graph), `cmore_save_protected_project` (`40292` read-only OEM deployment copy), `cmore_configure_custom_keypad` (`40403` `#11000..#11005` & `#11400..#11405` virtual keypads), and `cmore_convert_l5k_tags` (Allen-Bradley Studio 5000 `.L5K`/`.L5X`/Tag CSV & Micro800 CCW CSV converter for Protocols `409`, `415`, `413`).
  - Extended `cmore_place_objects_batch` & `cmore_modify_screen_object` (+36 `HmiObjectPlacementInput` schema fields covering `Analog Meter` scale/Alarm Band, `Bar/Circle Meter`, `Slider`, `Numeric Entry` entry limits/prefix/suffix/header, `Radio Button`, `Step Switch`, `Tri-State Switch`, `Thumbwheel`, `Screen Selector`, `Key Button`, `Multi-State Bitmap`, `Animation Bitmap`, `Frame`, and `Set Language`), added Dual-Ethernet Port 2 (`EA-ECOM`) support to `cmore_configure_panel_network`, and added `enter_password` + `ack_alarm` to `cmore_simulator_control`.
  - Hardened digits-only `uiNumericTextBox_Static` PIN entry in `cmore_configure_passwords`, pure `WM_SETTEXT` + `EN_CHANGE` scrolled `TextBox` updates, crash-safe `Screen Selector` pruning, and sub-2s Win32 `Tag Name Database` button lookup — verified 100% zero-touch against live `EA-PGM.exe` `v6.81.0.0` & `EA-Run.exe`.
- **`V2.3` (`v2.3.0` — 2026-12-27) — 100% Zero-Touch `85 / 85` Live Verification Hardening:**
  - Live-tested all `85 / 85` tools and `4 / 4` resources end-to-end against `EA-PGM.exe` `v6.81.0.0` and `EA-Run.exe` `v6.81.0.0` on Windows 11 4K `250%` HiDPI and resolved all 12 zero-touch edge cases.
  - Hardened `cmore_launch_simulator` & `cmore_simulator_control` (waits for `Simulation` control window before 4K side-by-side non-overlapping tiling, targets `SysListView32` 4th `Value` subitem cell with verified readback across Discrete/Numeric/ASCII tags, and uses cross-process UIA `ListItem` double-clicks for `switch_screen`).
  - Added selective & full item checking (`select_all`, `screen_numbers`, `databases` via Win32 `LB_SETSEL`) in `cmore_import_project_data`, automatic `"Confirm Save As"` overwrite confirmation in `cmore_save_project`, in-place `SysTreeView32` PLC device rename + `<= 8`-char validation in `cmore_manage_plc_devices`, regional locale normalization + guaranteed `try...except` modal cleanup in `cmore_configure_languages` / `cmore_configure_passwords`, WinForms `"Import Library"` (`40370`) + raw `.wav`/`.bmp`/`.olb9` import & scoped `Screen Library` (`cid=1715`) listing in `cmore_manage_libraries`, `Option`-tab `checkBox_SaveLogData` (`log_data`), `Set Language` `language_number`, and `Frame` colors in `cmore_place_objects_batch` / `cmore_modify_screen_object`, parent-class WinForms `"Close"` screen-click activation in `cmore_ui_action`, safe non-save dialog cancellation in `cmore_close_project`, deterministic STA `gc.collect()` COM pointer cleanup, `'Beep'`/`'PopupMessage'`/`'Backlight Off'` Event XLS aliases, and full `45+`-field `HmiObjectPlacementInput` MCP JSON Schema exposure.
- **`V2.2` (`v2.2.0` — 2026-12-27) — Multi-Agent Audit Hardening & 11 New Subsystems (`74` -> `85` Tools):**
  - Reconciled and live-verified every finding across independent Helium, Neon, and Carbon High-Reasoning verification audits on `EA-PGM.exe` `v6.81.0.0` & `EA-Run.exe`.
  - Fixed MFC `CMFCToolBar` `View` Toolbar (`cid=269`) grid/snap toggles (`cmore_set_grid_options`), project-wide `Tag Name Database` (`40396`) tag inventory in `cmore_get_project_diagnostics` + `with_unused=True` default in `cmore_export_tag_database`, mixed `<INTERNAL>` + PLC Tag CSV import (`radioButton_Device_All`), native CLICK (`113`/`107`) vs 1-origin Modbus (`211`/`200`) address translation, Do-more `2511` nickname preservation (`"TimerAcc"`), case-insensitive DataType & Event Action normalization, literal `\\n` unescaping, `Rectangle` `FillOff` swatch, `Multi-State Text Indicator` state `0` & `BlankMessage` default, `Calendar` (`50231` Date mode), `Static Bitmap` `image_path`, all multi-tag objects, explicit `screen_number` creation & `Define Keypad` (`#11000+`) recovery, partial `x`/`y`/`width`/`height` moves, auto-tiled `EA-Run.exe` Simulator screenshots, rich Pydantic MCP item schemas, and all 11 live panel safety interlocks.
  - Added **11 new tools**: `cmore_configure_passwords`, `cmore_manage_plc_devices`, `cmore_configure_languages`, `cmore_configure_clock_and_protection`, `cmore_configure_data_logging`, `cmore_manage_recipe_sheets`, `cmore_inspect_screen_objects`, `cmore_arrange_screen_objects`, `cmore_manage_libraries`, `cmore_audit_project`, and `cmore_close_project`.
- **`V2.1` (`v2.1.0` — 2026-12-27) — 100% Zero-Touch `74 / 74` Live Verification Hardening:**
  - Live-tested every single tool (`74 / 74` tools, `4 / 4` resources) against live `EA-PGM.exe` `v6.81.0.0` & `EA-Run.exe` on Windows 11 4K HiDPI (`250%`).
  - Hardened atomic `Delete Screen` (`40219` `SysListView32` row selection + confirmation + clean close) in `cmore_manage_screen(action="delete")` and `Rename Screen` (`Edit 1320` + `Edit 1322` + `Rename`) + `Screen Option` close in `cmore_configure_screen`.
  - Added `text` alias support for `Static Text` / single-caption live edits in `cmore_modify_screen_object(action="edit")`.
  - Upgraded `_enum_hwnd_controls` to cross-process `WM_GETTEXT` (`_get_hwnd_text`) so `cmore_get_project_diagnostics` reads and updates all `Project Information` (`40419`) fields reliably (with `Author`/`Comments` aliases) and auto-refreshes (`cid=4053`) + `{ESC}`-closes modeless `Tag Cross Reference` (`40395`).
  - Added explicit Productivity Series shorthand data types (`BO` -> `Discrete`, `F32` -> `Floating_PT_32`, `S32` -> `Signed_int_32`, `U32` -> `Unsigned_int_32`, `STR` -> `ASCII_String`) in `cmore_convert_plc_tags` and FTP/Mail Address Book `id`/`ip_address`/`name` field aliases in `cmore_generate_address_book_xls`.
- **`V2.0` (`v2.0.0` — 2026-12-27) — Complete Tier 1, Tier 2 & Tier 3 EA9 Automation Suite (`41` -> `74` Tools):**
  - Native BIFF8 `.XLS` offline engines + live two-step Import/Export for **Event Manager** (`Simple(Alarm)` & 11-action `All`), **Message Database** (Languages `1..9`), **Address Book** (`MailAddrBook` & `FTPAddrBook`), and **Language Edit** (`Lang`), plus UTF-16LE `!Tag:Type` **Recipe Sheet** engine & live sync.
  - Atomic **Project Creation** (`cmore_create_project`), **Panel Manager** (`cmore_configure_panel_manager`), and **Panel Network** (`cmore_configure_panel_network`: IP/DHCP, Web, FTP, SMTP, Remote Access).
  - Multi-tab complex HMI object placement (`Multi-State Text Indicator`, `Line Trend Graph` pens `1..16`, `Call Recipe`, `Popup Window Frame`, `QR`, `visibility_tag`, `password_groups`), Screen/Object inventory & 1px CRUD (`cmore_list_screens`, `cmore_manage_screen`, `cmore_list_screen_objects`, `cmore_modify_screen_object`), Do-more Symbolic (`2511`) & CLICK/Productivity/Modbus tag bridges, batch screen image export, project data reuse, diagnostics, and interactive **`EA-Run.exe` Simulator Control** (`cmore_simulator_control`).
- **`V1.0` (`v1.0.0` — 2026-12-26) — Initial Production Release (`41` Tools):**
  - Direct Win32 object creation (`50001..50255`), `.NET WinForms` (`ManagedPPG_EA*.dll`) non-blocking dialog engine, sub-second 1px `Property List` `DataGridView` geometry, 9-column EA9 Tag CSV two-step Import/Export, hardware safety interlocks, and single-file Windows 11 self-extracting `.cmd` installer.

Full release notes & SHA-256 checksum history: [`CHANGELOG.md`](CHANGELOG.md) and [`dist/C-more-6.8-EA9-MCP-InstallerV2.5-Revision-Notes--And-SHA256-Hashes.txt`](dist/C-more-6.8-EA9-MCP-InstallerV2.5-Revision-Notes--And-SHA256-Hashes.txt).

## License

MIT — see [`LICENSE`](LICENSE).
