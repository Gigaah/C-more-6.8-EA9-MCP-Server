# C-more 6.8 EA9 MCP Server

Production Windows 11 **Model Context Protocol (MCP)** server (`v1.0.0` — **41 tools, 4 resources, 3 prompts**) for automating **AutomationDirect C-more Programming Software Ver 6.8** (`C-more_EA9_V6\EA-PGM.exe` `v6.81.0.0` & `EA-Run.exe` Project Simulator) across **C-more EA9 Series Touch Panels & Headless HDMI HMIs** (`EA9-T6CL-R`, `EA9-T6CL`, `EA9-T7CL-R`, `EA9-T7CL`, `EA9-T8CL`, `EA9-T10CL`, `EA9-T10WCL`, `EA9-T12CL`, `EA9-T15CL-R`, `EA9-T15CL`, `EA9-RHMI`) in **Google Antigravity**, Claude Desktop, and Cursor.

Built on top of the battle-tested **C-more v2.78 (EA7) V5.1 MCP Server** and every live lesson learned across 6 dense-screen HMI test passes — upgraded for C-more 6.8's `.eap9` projects, direct Win32 object creation commands (`50001..50255`), `.NET WinForms` (`ManagedPPG_EA*.dll`) property dialogs, and docked `DataGridView` `Property List`.

Coexists cleanly alongside **`cmore-programmer`** (EA7 v2.78) and **`domore-designer-brx`** using dedicated install directory `%LOCALAPPDATA%\C-more-EA9-Programmer-MCP`, MCP server key `cmore-ea9-programmer`, and HTTP bridge port `8767`.

---

## One-Click Windows 11 Installation (`V1.0`)

Double-click the single-file self-extracting installer in [`dist/`](dist/) (runs as a standard Windows user — **zero UAC elevation required**):

- **Installer:** [`dist/C-more-6.8-EA9-MCP-InstallerV1.0.cmd`](dist/C-more-6.8-EA9-MCP-InstallerV1.0.cmd)
- **Revision & Checksum History:** [`dist/C-more-6.8-EA9-MCP-InstallerV1.0-Revision-Notes--And-SHA256-Hashes.txt`](dist/C-more-6.8-EA9-MCP-InstallerV1.0-Revision-Notes--And-SHA256-Hashes.txt)

Verify integrity in Windows PowerShell:
```powershell
Get-FileHash .\dist\C-more-6.8-EA9-MCP-InstallerV1.0.cmd -Algorithm SHA256
```

The 6-stage `SmartInstaller.ps1` wizard automatically:
1. Verifies Windows 11 (64-bit, Build 22000+) and connectivity / offline wheels.
2. Detects `C-more_EA9_V6\EA-PGM.exe` (`v6.81.0.0`), `EA-Run.exe` (Simulator), `EA9-Recovery.exe`, `HMIType.ini`, `Driver\DEVICE.INI`, UAC `VirtualStore` projects, and UIPI `RUNASADMIN` state.
3. Acquires missing Visual C++ Runtime and Python 3.12 prerequisites (with explicit permission).
4. Builds an isolated `.venv` virtual environment (`mcp`, `pydantic`, `pillow`, `pywinauto`, `pywin32`, `comtypes`).
5. Safely merges `cmore-ea9-programmer` into your **Antigravity** (`mcp_config.json`), Claude Desktop, or Cursor config (UTF-8 without BOM, timestamped backup, preserving sibling servers such as `cmore-programmer` and `domore-designer-brx`).
6. Executes a live MCP stdio JSON-RPC handshake self-test (`cmore-ea9-mcp-verify`) across all **41 tools, 4 resources, and 3 prompts**.

---

## Core Capabilities

### 1. Hybrid CSV-First Tag/Message/Event Engine & Do-more PLC Bridge
- **Verified 9-Column C-more EA9 v6.8 Tag CSV Engine** (`cmore_generate_tag_csv`, `cmore_parse_tag_csv`, `cmore_validate_tags`, `cmore_import_tag_database`, `cmore_export_tag_database`):
  `"ProtocolID","DeviceName","TagName","DataType","DataCount","Retentive","Address","ArrayStart","ArrayEnd"`
- **Do-more Designer -> C-more EA9 Tag Bridge** (`cmore_convert_domore_tags`): Converts Do-more Designer Element Documentation CSVs directly into C-more EA9 Tag CSVs for **Do-more Ethernet (`2510`)**, **Do-more Symbolic Ethernet (`2511`)**, **Do-more Serial (`2500`/`2501`)**, **Productivity Ethernet (`212`)**, or **Modbus TCP/IP (`211`)**.
- **Message & Event Manager Databases** (`cmore_generate_message_csv`, `cmore_parse_message_csv`, `cmore_generate_event_csv`) and **EA9 Screen Layout Blueprint Planner** (`cmore_plan_screen_layout`, `320x240` through `1280x720`, Landscape & Portrait).

### 2. Direct Win32 + `.NET WinForms` 1-Pixel Visual Fidelity Engine (4K @ 250% HiDPI Verified)
- **Per-Monitor V2 DPI Awareness & Unoccluded Screenshots**: Computes monitor-to-window virtualization scale (`240 / 96 = 2.5x` on 4K 250% displays) for DPI-unaware 32-bit `EA-PGM.exe`, plus cropped `PrintWindow(PW_RENDERFULLCONTENT)` PNG capture (`cmore_screenshot`).
- **Zero-Drag Direct Object Creation & WinForms Styling (`cmore_place_objects_batch`)**:
  - Disables `Snap Objects to Grid` (`40194`) via `WM_INITMENUPOPUP` + `GetMenuState(MF_CHECKED)` (`cmore_set_grid_options`).
  - Dispatches each object's native EA9 Win32 creation `WM_COMMAND` (`50001..50255`) and clicks directly onto the Workspace canvas — **zero `Object List` scrolling and zero drag-drop misses**.
  - Configures EA9's `.NET WinForms` (`ManagedPPG_EA*.dll`) dialogs without COM-blocking `Invoke()`, explicitly excluding `groupBox_General_Label` descendants.
  - **Sub-Second (`<1 s`) 1-Pixel Geometry**: Anchors directly to the inner WinForms `DataGridView` HWND in docked `Property List` (`aid=661`), toggles `Edit Mode: ON` once, and writes exact `Left`, `Top`, `Width`, `Height` via `{F2}{HOME}+{END}<val>{ENTER}`.
  - **Full 128-Swatch Palette, Typography & Numeric Formatting**: Supports swatch indices `0..127`, named industrial colors (`dos_blue`=`34`, `navy`=`54`, `red`=`112`, `button_grey`=`10`, `green`=`31`, `yellow`=`127`, `tan`=`111`, `silver`=`12`, `off_white`=`14`, `white`=`15`, `black`=`0`, `dark_grey`=`7`), `#RRGGBB` hex, multiline `\n` captions, `bold: true` via `Font Format Setting`, `font_size`, 3×3 alignment, `leading_zeros` / `zero_fill`, `Simulate=OFF`, and fail-fast `<1 ms` pre-GUI validation.
- **Screen Management**: `cmore_switch_screen` (`Navigation` `aid=102`), `cmore_new_screen`, `cmore_clear_screen`, `cmore_configure_screen` (rename, 128-swatch `background_color`, and `View` tab `background_screen`), and `cmore_configure_plc_to_panel` (WinForms `PLC <-> Panel`).

### 3. Industrial Safety Interlocks
- Safe offline validation in **C-more EA9 Project Simulator** (`EA-Run.exe` via `cmore_launch_simulator`, `WM_COMMAND 40325`).
- All live physical EA9 panel commands (`cmore_transfer_to_panel`, `cmore_read_from_panel`, `cmore_panel_command`) require explicit `confirm_live_panel=True`.
- Automatic timestamped backups before project/CSV writes and JSONL audit logging (`~/.cmore-ea9-programmer-mcp/audit.jsonl`).

---

## Repository Structure

```text
├── dist/
│   ├── C-more-6.8-EA9-MCP-InstallerV1.0.cmd
│   └── C-more-6.8-EA9-MCP-InstallerV1.0-Revision-Notes--And-SHA256-Hashes.txt
├── src/cmore_ea9_programmer_mcp/
│   ├── server.py             # FastMCP server (41 tools, 4 resources, 3 prompts, HTTP port 8767)
│   ├── cmore_controller.py   # High-level EA-PGM.exe v6.8 & EA-Run.exe orchestration
│   ├── win_uia.py            # Win11 4K HiDPI Win32 + .NET WinForms automation engine
│   ├── cmore_csv.py          # 9-col Tag CSV, Do-more bridge, Message/Event CSVs & EA9 layout planner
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

## License

MIT — see [`LICENSE`](LICENSE).
