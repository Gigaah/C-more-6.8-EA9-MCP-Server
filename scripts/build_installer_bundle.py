"""Build self-contained Windows 11 V2.5 single-file installer and revision/SHA-256 history into dist/.

Matches Do-more Designer MCP V4.3 & C-more 2.78 SP2 MCP V5.1 packaging conventions:
  1. dist/C-more-6.8-EA9-MCP-InstallerV2.5.cmd
     Single-file self-extracting Windows 11 installer (pure ASCII + CRLF,
     SHA-256 verified embedded payload, launches scripts/SmartInstaller.ps1 directly).
  2. dist/C-more-6.8-EA9-MCP-InstallerV2.5-Revision-Notes--And-SHA256-Hashes.txt
     Complete revision notes history and SHA-256 hashes (pure ASCII + CRLF).
"""

from __future__ import annotations

import argparse
import base64
import hashlib
import io
import json
import textwrap
import zipfile
from pathlib import Path

RELEASE_VERSION = "V2.5"
PACKAGE_VERSION = "2.5.0"
PAYLOAD_BEGIN = ":::CMORE_EA9_PAYLOAD_ZIP_BEGIN:::"
PAYLOAD_END = ":::CMORE_EA9_PAYLOAD_ZIP_END:::"

SINGLE_FILE_FILENAME = f"C-more-6.8-EA9-MCP-Installer{RELEASE_VERSION}.cmd"
REVISION_NOTES_FILENAME = (
    f"C-more-6.8-EA9-MCP-Installer{RELEASE_VERSION}-Revision-Notes--And-SHA256-Hashes.txt"
)

LEGACY_DIST_FILENAMES: set[str] = {
    "C-more-6.8-EA9-MCP-InstallerV1.0.cmd",
    "C-more-6.8-EA9-MCP-InstallerV1.0-Revision-Notes--And-SHA256-Hashes.txt",
    "C-more-6.8-EA9-MCP-InstallerV2.0.cmd",
    "C-more-6.8-EA9-MCP-InstallerV2.0-Revision-Notes--And-SHA256-Hashes.txt",
    "C-more-6.8-EA9-MCP-InstallerV2.1.cmd",
    "C-more-6.8-EA9-MCP-InstallerV2.1-Revision-Notes--And-SHA256-Hashes.txt",
    "C-more-6.8-EA9-MCP-InstallerV2.2.cmd",
    "C-more-6.8-EA9-MCP-InstallerV2.2-Revision-Notes--And-SHA256-Hashes.txt",
    "C-more-6.8-EA9-MCP-InstallerV2.3.cmd",
    "C-more-6.8-EA9-MCP-InstallerV2.3-Revision-Notes--And-SHA256-Hashes.txt",
    "C-more-6.8-EA9-MCP-InstallerV2.4.cmd",
    "C-more-6.8-EA9-MCP-InstallerV2.4-Revision-Notes--And-SHA256-Hashes.txt",
}

# Files that MUST have Windows CRLF (\r\n) line endings inside the bundle
CRLF_SUFFIXES = {".bat", ".cmd", ".ps1", ".txt"}

INCLUDE_FILES = [
    "INSTALL.bat",
    "START_HERE.txt",
    "README.md",
    "CHANGELOG.md",
    "LICENSE",
    "pyproject.toml",
    "install_windows.ps1",
    "start_server.bat",
    "start_http_bridge.ps1",
]
INCLUDE_DIRS = [
    "src",
    "configs",
    "scripts",
    "tests",
]

EXCLUDED_NAMES = {
    "__pycache__",
    ".pytest_cache",
    ".ruff_cache",
    ".venv",
    "dist",
    "build",
}


def _should_exclude(path: Path) -> bool:
    for part in path.parts:
        if part in EXCLUDED_NAMES or part.endswith(".egg-info"):
            return True
    if path.suffix in {".pyc", ".pyo"}:
        return True
    return False


def _normalize_bytes(path: Path) -> bytes:
    raw = path.read_bytes()
    if path.suffix.lower() in CRLF_SUFFIXES:
        text = raw.decode("utf-8")
        text = text.replace("\r\n", "\n").replace("\r", "\n").replace("\n", "\r\n")
        return text.encode("utf-8")
    return raw


def _collect_release_files(repo_root: Path, wheels_dir: Path | None = None) -> list[tuple[Path, str]]:
    files: list[tuple[Path, str]] = []
    for rel in INCLUDE_FILES:
        p = repo_root / rel
        if not p.is_file():
            raise FileNotFoundError(f"Required release file missing: {p}")
        files.append((p, rel))

    for dname in INCLUDE_DIRS:
        dpath = repo_root / dname
        if not dpath.is_dir():
            continue
        for child in sorted(dpath.rglob("*")):
            if child.is_file() and not _should_exclude(child.relative_to(repo_root)):
                arcname = child.relative_to(repo_root).as_posix()
                files.append((child, arcname))

    if wheels_dir and wheels_dir.is_dir():
        for whl in sorted(wheels_dir.glob("*.whl")):
            files.append((whl, f"wheels/{whl.name}"))

    return files


def build_zip_payload_bytes(
    repo_root: Path,
    *,
    wheels_dir: Path | None = None,
) -> tuple[bytes, str, list[str]]:
    """Build deterministic in-memory ZIP payload (no standalone .zip written to disk)."""
    entries = _collect_release_files(repo_root, wheels_dir=wheels_dir)
    archived_names: list[str] = []
    buf = io.BytesIO()

    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=9) as zf:
        for src_path, arcname in entries:
            data = _normalize_bytes(src_path)
            zi = zipfile.ZipInfo(arcname, date_time=(2026, 12, 27, 0, 0, 0))
            zi.compress_type = zipfile.ZIP_DEFLATED
            zi.external_attr = 0o644 << 16
            zf.writestr(zi, data)
            archived_names.append(arcname)

    zip_bytes = buf.getvalue()
    sha256_hex = hashlib.sha256(zip_bytes).hexdigest()
    return zip_bytes, sha256_hex, archived_names


def build_single_file_cmd_from_bytes(
    zip_bytes: bytes,
    zip_sha256: str,
    output_cmd: Path,
) -> tuple[Path, str]:
    """Generate a single-file self-extracting Windows 11 .cmd installer embedding zip_bytes."""
    actual_sha = hashlib.sha256(zip_bytes).hexdigest()
    if actual_sha != zip_sha256:
        raise ValueError(f"Payload SHA-256 mismatch: {actual_sha} != {zip_sha256}")

    b64_payload = base64.b64encode(zip_bytes).decode("ascii")
    wrapped_b64 = "\r\n".join(textwrap.wrap(b64_payload, 76))

    # Split marker strings inside PS command so exact markers appear ONLY once at the payload section
    ps_begin_expr = f"'{PAYLOAD_BEGIN[:16]}' + '{PAYLOAD_BEGIN[16:]}'"
    ps_end_expr = f"'{PAYLOAD_END[:16]}' + '{PAYLOAD_END[16:]}'"

    # Inline PowerShell 5.1 & 7+ extractor: zero double quotes, zero '%', zero pipes, pure ASCII.
    ps_extract_cmd = (
        "$ErrorActionPreference='Stop';"
        "Add-Type -AssemblyName System.IO.Compression.FileSystem;"
        "$self=$env:CMORE_EA9_SELF_FILE;"
        "$exp=$env:CMORE_EA9_EXPECTED_SHA256;"
        "$stage=Join-Path $env:TEMP ('CmoreEA9MCP_Stage_' + $PID);"
        "[void](New-Item -ItemType Directory -Force -Path $stage);"
        "try{"
        f"Write-Host 'Extracting C-more Ver 6.8 (EA9) MCP Installer ({RELEASE_VERSION})...' -ForegroundColor Cyan;"
        "$lines=[System.IO.File]::ReadAllLines($self);"
        "$in=$false;"
        "$sb=New-Object System.Text.StringBuilder;"
        f"$mBegin={ps_begin_expr};"
        f"$mEnd={ps_end_expr};"
        "foreach($l in $lines){"
        "if($l -eq $mBegin){$in=$true;continue}"
        "if($l -eq $mEnd){break}"
        "if($in){[void]$sb.Append($l)}"
        "}"
        "$bytes=[System.Convert]::FromBase64String($sb.ToString());"
        "$sha=[System.Security.Cryptography.SHA256]::Create();"
        "$hash=([System.BitConverter]::ToString($sha.ComputeHash($bytes))).Replace('-','').ToLower();"
        "$sha.Dispose();"
        "if($hash -ne $exp){throw ('Installer integrity check failed! Expected ' + $exp + ', got ' + $hash)}"
        "$zipPath=Join-Path $stage 'payload.zip';"
        "$srcDir=Join-Path $stage 'bundle';"
        "[System.IO.File]::WriteAllBytes($zipPath,$bytes);"
        "[System.IO.Compression.ZipFile]::ExtractToDirectory($zipPath,$srcDir);"
        "$installer=Join-Path $srcDir 'scripts\\SmartInstaller.ps1';"
        "try{Unblock-File -Path $installer -ErrorAction SilentlyContinue}catch{};"
        "& $installer -SourceRoot $srcDir;"
        "exit $LASTEXITCODE"
        "}finally{"
        "Remove-Item -Path $stage -Recurse -Force -ErrorAction SilentlyContinue"
        "}"
    )

    header_lines = [
        "@echo off",
        f"title C-more Programming Software Ver 6.8 (EA9) MCP Server - Installer {RELEASE_VERSION}",
        "setlocal EnableExtensions",
        'set "CMORE_EA9_SELF_FILE=%~f0"',
        f'set "CMORE_EA9_EXPECTED_SHA256={zip_sha256}"',
        "echo.",
        f"echo C-more Programming Software Ver 6.8 (EA9) MCP Server - Installer {RELEASE_VERSION}",
        "echo Verifying package integrity and starting installer...",
        "echo.",
        f'powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "{ps_extract_cmd}"',
        'set "CMORE_EA9_EXIT=%ERRORLEVEL%"',
        "echo.",
        'if "%CMORE_EA9_EXIT%"=="0" (',
        "    echo Installation finished. Press any key to close this window...",
        ") else (",
        "    echo Installer exited with code %CMORE_EA9_EXIT%. Review messages above, then press any key to close...",
        ")",
        "pause >nul",
        "exit /b %CMORE_EA9_EXIT%",
        "",
        PAYLOAD_BEGIN,
    ]

    full_text = "\r\n".join(header_lines) + "\r\n" + wrapped_b64 + "\r\n" + PAYLOAD_END + "\r\n"
    full_bytes = full_text.encode("ascii")
    output_cmd.parent.mkdir(parents=True, exist_ok=True)
    output_cmd.write_bytes(full_bytes)
    cmd_sha = hashlib.sha256(full_bytes).hexdigest()
    return output_cmd, cmd_sha


def format_revision_notes_and_hashes(
    *,
    cmd_sha256: str,
    cmd_size_bytes: int,
    payload_sha256: str,
    payload_size_bytes: int,
    bundled_file_count: int,
) -> str:
    """Build pure-ASCII CRLF revision notes & SHA-256 hash history matching Do-more V4.3 & C-more EA7 V5.1 style."""
    lines = [
        "================================================================================",
        "C-MORE PROGRAMMING SOFTWARE VER 6.8 (EA9 SERIES) MCP SERVER (WINDOWS 11)",
        f"INSTALLER {RELEASE_VERSION} -- REVISION NOTES HISTORY & SHA-256 HASHES",
        "================================================================================",
        "Release Date      : 2026-12-27",
        f"Current Version   : {RELEASE_VERSION} (Package v{PACKAGE_VERSION} -- 91 Tools, 4 Resources, 3 Prompts)",
        f"Installer File    : {SINGLE_FILE_FILENAME}",
        "Privilege Model   : Standard User (Medium Integrity / Zero UAC Elevation Required)",
        "Target Platform   : Windows 11 (64-bit) + AutomationDirect C-more Ver 6.8 (EA9)",
        "Coexistence       : Installs to %LOCALAPPDATA%\\C-more-EA9-Programmer-MCP as",
        "                    'cmore-ea9-programmer' (HTTP port 8767) alongside EA7 & BRX",
        "================================================================================",
        "",
        f"CURRENT RELEASE ({RELEASE_VERSION}) SHA-256 CHECKSUMS",
        "----------------------------------------",
        f"{cmd_sha256}  {SINGLE_FILE_FILENAME}",
        f"  File Size                  : {cmd_size_bytes:,} bytes",
        f"  Embedded Payload SHA-256   : {payload_sha256}",
        f"  Embedded Payload Size      : {payload_size_bytes:,} bytes ({bundled_file_count} bundled files)",
        "",
        "Windows PowerShell Verification Command:",
        f"  Get-FileHash .\\{SINGLE_FILE_FILENAME} -Algorithm SHA256",
        "",
        "Packaging Note (V1.0+):",
        "  No separate .zip archive is generated because the single-file self-extracting",
        f"  installer ({SINGLE_FILE_FILENAME}) already embeds and SHA-256",
        "  verifies the complete archive automatically before launching SmartInstaller.ps1.",
        "",
        "================================================================================",
        f"COMPLETE REVISION HISTORY (V1.0 -> {RELEASE_VERSION})",
        "================================================================================",
        "",
        "--------------------------------------------------------------------------------",
        "VERSION 2.5 (2026-12-27) -- 100% Zero-Touch 91/91 Live Verification Hardening",
        "--------------------------------------------------------------------------------",
        "File Names & SHA-256 Hashes:",
        f"  * {SINGLE_FILE_FILENAME} ({cmd_size_bytes:,} bytes)",
        f"      SHA-256          : {cmd_sha256}",
        f"      Embedded Payload : {payload_sha256}",
        f"  * {REVISION_NOTES_FILENAME}",
        "  * Standalone .zip    : Not generated (single-file .cmd only)",
        "",
        "Zero-Touch Fixes & Performance Hardening in V2.5 (91/91 Tools Verified Live):",
        "  1. 3x Faster WinForms Dialog Readback & Full-Project Cross-Reference:",
        "     - Replaced recursive pywinauto UIA COM tree walks in read_ea9_object_dialog",
        "       with direct Win32 WM_GETCONTROLNAME child-HWND scanning (~100 ms/tab vs",
        "       ~1.4 s/tab), direct button_Cancel HWND dismissal, and deterministic",
        "       TabPage readiness polling (ensuring 16-pen Line Trend Graph 'Pen' tabs",
        "       finish creating ~400 controls before readback).",
        "     - Skipped pure static non-tag/non-navigation shapes and 'Password' tab",
        "       switches during cmore_inspect_cross_reference_and_flow (cutting 40+",
        "       object multi-screen scans from >180 s down to <60 s) and wired",
        "       export_event_manager's exported_path into event_count_scanned.",
        "     - Added automatic Property List focus commit + single 40179 retry in",
        "       cmore_inspect_object_properties right after inline cell edits.",
        "  2. Scroll- & Occlusion-Proof Subset Multi-Select (cmore_arrange_screen_objects):",
        "     - Multi-selects named object_names directly inside EA9's docked Object",
        "       Layer List (SysListView32 cid=40464 with LVM_ENSUREVISIBLE + 250% HiDPI",
        "       ListItem row clicks offset past Eye/Hide and Lock icon columns) so",
        "       widgets below the visible canvas viewport align accurately in <0.4 s.",
        "  3. Radio Button (50012) Word & Discrete Tag Binding:",
        "     - Wired uiTagControl1..uiTagControl16 (no underscore) in EARadioButton.dll",
        "       across both radioButton_TagAssign_Word (tag_name) and",
        "       radioButton_TagAssign_Discrete (step_tags), broadened dynamic tag",
        "       container matching to uiTagControl*, and added primary_tag readback.",
        "  4. Custom-Named QR Widget Language Edit .XLS Auto-Sanitization & Stdio Safety:",
        "     - Detects all QR widgets regardless of custom object_name (Key3='LabelText'",
        "       & Language1='QR'), replaces EA9 v6.81's 46-char factory URL in",
        "       Language2..Language9 across all 256 Text + EmbeddedDataArray rows, auto-",
        "       stages raw .XLS imports in cmore_import_language_edit, and silences xlrd",
        "       OLE2 stdout warnings for strict MCP stdio JSON-RPC safety.",
        "",
        "--------------------------------------------------------------------------------",
        "VERSION 2.4 (2026-12-27) -- 6 New Zero-Touch Tools (91 Total) & L5K/L5X Bridge",
        "--------------------------------------------------------------------------------",
        "File Names & SHA-256 Hashes:",
        "  * C-more-6.8-EA9-MCP-InstallerV2.4.cmd (341,708 bytes)",
        "      SHA-256          : 6a9cf32f0274d40312e8e1a073f46fc0c95d0412839cdb67de414621c2d3bf40",
        "      Embedded Payload : a7d551867ae4c235223fe79120766074051f5a1652422721147f2e7f1f330ec8",
        "  * C-more-6.8-EA9-MCP-InstallerV2.4-Revision-Notes--And-SHA256-Hashes.txt",
        "  * Standalone .zip    : Not generated (single-file .cmd only)",
        "",
        "New Tools, Enhancements & Zero-Touch Hardening in V2.4 (91 Tools Verified Live):",
        "  1. 6 New Zero-Touch Tools (85 -> 91 Tools):",
        "     - cmore_inspect_object_properties: Non-mutating readback of any existing",
        "       HMI object's dialog (40179) across General/Pen/Screen/Move/Rotation/",
        "       Option/Password tabs (bound PLC tag dict, action mode, target/popup",
        "       screen, selectable_screens, trend_pens, captions, spinners, checkboxes,",
        "       radios, password_groups, and 1px geometry) with clean Cancel dismissal.",
        "     - cmore_manage_tags: Live Tag Name Database (40396) CRUD (list, add, edit,",
        "       rename -- auto-propagating renames across all bound HMI objects! --",
        "       delete, and delete_unused) with <2s Win32 child-HWND button dispatch.",
        "     - cmore_inspect_cross_reference_and_flow: Per-tag cross-reference map",
        "       (TagName -> [{source, screen_number, object_name, object_type, property}]",
        "       across screen objects + Event Manager XLS) and directed screen",
        "       navigation graph with BFS reachable_screens & orphan_screens detection.",
        "     - cmore_save_protected_project: Automates File -> Save Project As",
        "       Protected Copy... (40292) warning confirmation + Save Copy As +",
        "       Confirm Save As overwrite handling with automatic safety backup.",
        "     - cmore_configure_custom_keypad: Automates Database -> Define Keypad",
        "       (40403) to list, select, inspect, or customize EA9's 12 virtual keypads",
        "       (#11000..#11005 EA9 System Default & #11400..#11405 Classic Default)",
        "       and return cleanly to standard HMI screen navigation mode.",
        "     - cmore_convert_l5k_tags: Offline Rockwell Studio 5000 / RSLogix 5000",
        "       (.L5K, .L5X XML, Tag CSV) & Micro800 CCW CSV converter bridge for",
        "       Protocols 409 (Control/CompactLogix), 415 (Micro800 Ethernet), and",
        "       413 (Micro800 Serial), expanding custom DATATYPE UDTs, StringFamily",
        "       strings, TIMER/COUNTER/CONTROL/PID, 1D arrays, ALIAS, and Program tags.",
        "  2. Extended Widget Dialogs, Dual-Ethernet Port 2 & Simulator Keypad/Alarm:",
        "     - Extended cmore_place_objects_batch & cmore_modify_screen_object (+36",
        "       HmiObjectPlacementInput fields) for Analog Meter (scale + Alarm Band),",
        "       Bar/Circle Meter (bar_color), Slider, Numeric Entry (entry_min/max,",
        "       prefix, suffix/units, header_label), Radio Button, Step Switch,",
        "       Tri-State Switch, Thumbwheel (digits, rollover), Screen Selector",
        "       (screens, select_all_screens, selector_type), Key Button, Multi-State",
        "       Bitmap, Animation Bitmap (x_tag/y_tag/rotation_tag), Frame, and Set",
        "       Language (language_slot).",
        "     - Added Dual-Ethernet Port 2 (EA-ECOM) IP/Subnet/DHCP automation to",
        "       cmore_configure_panel_network (ethernet_port=2, port2_use_dhcp,",
        "       port2_ip_address, port2_subnet_mask) for EA9-T10WCL/T12CL/T15CL.",
        "     - Added action='enter_password' (relative touch keypad PIN entry on",
        "       EA-Run.exe 'Enter Security Code') & action='ack_alarm' to",
        "       cmore_simulator_control.",
        "  3. HiDPI & WinForms Zero-Touch Dialog Fixes:",
        "     - Fixed digits-only uiNumericTextBox_Static PIN entry ({HOME}+{END}<pin>",
        "       {TAB}) in cmore_configure_passwords so trailing PIN digits are preserved.",
        "     - Replaced click+{SPACE} on HWND-backed TextBoxes with pure WM_SETTEXT +",
        "       EN_CHANGE (0x0300) and replaced Screen Selector button_DeleteAll with",
        "       crash-safe one-by-one button_Delete pruning.",
        "",
        "--------------------------------------------------------------------------------",
        "VERSION 2.3 (2026-12-27) -- 100% Zero-Touch 85/85 Live Verification Hardening",
        "--------------------------------------------------------------------------------",
        "File Names & SHA-256 Hashes:",
        "  * C-more-6.8-EA9-MCP-InstallerV2.3.cmd (293,118 bytes)",
        "      SHA-256          : cfb6ee3d71f056e25826bcf2c5a23d6df407c0c06a7b0e6c9d55f0347bec8b5a",
        "      Embedded Payload : 82c0246d5aed81306e87c8838b32f577ddca76d7b3e51a622a60eecbc4a6a309",
        "  * C-more-6.8-EA9-MCP-InstallerV2.3-Revision-Notes--And-SHA256-Hashes.txt",
        "  * Standalone .zip    : Not generated (single-file .cmd only)",
        "",
        "Zero-Touch Fixes & Hardening in V2.3 (85/85 Tools Verified Live on EA9 v6.81):",
        "  1. Simulator 4K Non-Overlapping Tiling, Value-Cell Writes & Screen Switching:",
        "     - cmore_launch_simulator waits for the secondary #32770 Simulation control",
        "       window before tiling and repositions EA9-Run + Simulation side-by-side",
        "       without overlap on 4K 250% displays (window_layout.tiled=True).",
        "     - cmore_simulator_control(action='set_tag') targets the 4th Value subitem",
        "       cell inside SysListView32 (cid=1005) left of the vertical scrollbar,",
        "       handles Discrete double-click toggling idempotently alongside Numeric/",
        "       ASCII Edit (cid=1007) entry, and verifies after.value readback.",
        "     - cmore_simulator_control(action='switch_screen') uses cross-process UIA",
        "       ListItem double-clicks on Screen List (cid=1008) with selected readback.",
        "  2. Selective Project Data Import, Save-As Overwrite & Safe Close/UI Clicks:",
        "     - cmore_import_project_data adds select_all, screen_numbers, and databases",
        "       selection via Screen Data (cid=1444), Win32 multi-select LB_SETSEL on",
        "       ListBox (cid=1308), and Database checkboxes (1708..1714, 1291, 1445).",
        "     - cmore_save_project(target_path=...) automatically confirms #32770",
        "       'Confirm Save As' (Yes) when overwriting an existing .eap9 file.",
        "     - cmore_ui_action checks parent HWND class for WindowsForms10 so WinForms",
        "       'Close' buttons always use screen-click activation; cmore_close_project",
        "       cancels unrelated pre-existing modals (e.g. 'Communication Config')",
        "       via Cancel/Close/WM_CLOSE instead of looping OK.",
        "  3. PLC Device Rename, Language Locale Cleanup, Libraries & Complex Objects:",
        "     - cmore_manage_plc_devices automates SysTreeView32 right-click -> Rename",
        "       ('r') -> in-place Edit (cid=0) commit, validates EA9's <= 8-char device",
        "       name limit upfront, and verifies tree_nodes readback.",
        "     - cmore_configure_languages normalizes regional locale strings ('English",
        "       (United States)' -> 'English') and wraps WinForms modal sessions in",
        "       try/except dialog cleanup alongside cmore_configure_passwords.",
        "     - cmore_manage_libraries automates WinForms 'Import Library' (40370) with",
        "       User Sound/Graphic/Object raw asset fallback (.wav/.bmp/.olb9) and",
        "       scopes Screen Library listing strictly to template SysListView32 (1715).",
        "     - Wired Option-tab checkBox_SaveLogData (log_data top-level or per-pen),",
        "       Set Language language_number (comboBox_PanelLanguage), Frame colors,",
        "       deterministic STA gc.collect() COM cleanup, 'Beep'/'PopupMessage'/",
        "       'Backlight Off' Event XLS aliases, and 45+ HmiObjectPlacementInput",
        "       properties in MCP JSON Schema.",
        "",
        "--------------------------------------------------------------------------------",
        "VERSION 2.2 (2026-12-27) -- Multi-Agent Audit Patches & 11 New Subsystems (85 Tools)",
        "--------------------------------------------------------------------------------",
        "File Names & SHA-256 Hashes:",
        "  * C-more-6.8-EA9-MCP-InstallerV2.2.cmd (275,712 bytes)",
        "      SHA-256          : 7fadd1cff352a2bb6786b911cc363dc911bea26cd9b340ce0a1c2ebf76ab67c9",
        "      Embedded Payload : 2a28d2e99ec4e65423f1dbbc103f4b32c136e972426b7f07692e77ca1d93959d",
        "  * C-more-6.8-EA9-MCP-InstallerV2.2-Revision-Notes--And-SHA256-Hashes.txt",
        "  * Standalone .zip    : Not generated (single-file .cmd only)",
        "",
        "Patched Findings & New Subsystems in V2.2 (74 -> 85 Tools, Live-Verified on EA9 v6.81):",
        "  1. Fixed View Toolbar Grid Toggles & Project-Wide Tag Inventory:",
        "     - cmore_set_grid_options reads live View Toolbar (cid=269) Office2007",
        "       checked-button pixel state (Display Grid 40193 & Snap to Grid 40194) so",
        "       toggle calls are 100% deterministic despite MFC CMFCToolBar GetMenu()==0.",
        "     - cmore_get_project_diagnostics reads project-wide Tag Name Database (40396)",
        "       inventory alongside active-screen Tag Cross Reference (40395), and",
        "       cmore_export_tag_database now defaults to with_unused=True.",
        "  2. Fixed Mixed <INTERNAL>/PLC Tag Import, CLICK/Do-more Bridges & XLS Validation:",
        "     - cmore_import_tag_database uses radioButton_Device_All for mixed <INTERNAL>",
        "       + PLC CSVs (with automatic staging remap when device_name overrides CSV).",
        "     - Added native CLICK protocols 113 (Ethernet) & 107 (Serial) while",
        "       translating CLICK addresses to 6-digit 1-origin Modbus (100001/400001)",
        "       for Modbus 211/200; fixed Do-more 2511 nickname preservation ('TimerAcc')",
        "       and case-insensitive DataType aliases (FLOAT_PT_32/REAL/BOOL/DINT/INT).",
        "     - Added case-insensitive Event XLS mode='all' action types + ValueError on",
        "       unknown actions, FTP/Mail Address Book ip/folder aliases + non-empty",
        "       validation, and Recipe CSV positional row lists & case-insensitive dicts.",
        "  3. Fixed Screen Management, Keypad Mode Recovery, Multi-Tag/Bitmap Objects & Sim:",
        "     - cmore_manage_screen(action='new') sets explicit screen_number (Edit 1311/",
        "       Spin 1313) & description (Edit 1314); cmore_switch_screen auto-exits",
        "       Define Keypad mode (#11000+) and verifies exact screen activation.",
        "     - Fixed literal '\\\\n' multiline caption unescaping, Rectangle FillOff",
        "       swatch, Multi-State Text Indicator state 0 & BlankMessage default,",
        "       Calendar (50231 Date mode), Screen Selector tagless validation, Static/",
        "       Dynamic Bitmap image_path, all dual/multi-tag objects, partial x/y/w/h",
        "       modify_screen_object moves, auto-tiled EA-Run.exe Simulator screenshots,",
        "       rich Pydantic MCP item schemas, and all 11 live panel safety interlocks.",
        "  4. Added 11 New Zero-Touch Tools (85 Total):",
        "     - cmore_configure_passwords (40406), cmore_manage_plc_devices (DEV002+/",
        "       Serial), cmore_configure_languages (40407), cmore_configure_clock_and_",
        "       protection (40248/40408/40551), cmore_configure_data_logging (40404/",
        "       40635), cmore_manage_recipe_sheets (40401), cmore_inspect_screen_objects",
        "       (1px geometry + overlap check), cmore_arrange_screen_objects (align/",
        "       distribute/group/copy_to_screen), cmore_manage_libraries (sound/graphic/",
        "       object/screen), cmore_audit_project, and cmore_close_project.",
        "",
        "--------------------------------------------------------------------------------",
        "VERSION 2.1 (2026-12-27) -- 100% Zero-Touch 74/74 Live Verification Hardening",
        "--------------------------------------------------------------------------------",
        "File Names & SHA-256 Hashes:",
        "  * C-more-6.8-EA9-MCP-InstallerV2.1.cmd (223,970 bytes)",
        "      SHA-256          : 1cbe0805f8e59a56a5064dc58b41ceeb9f25ec6115fc19dd5b60f55e6dd9948a",
        "      Embedded Payload : 26a1b562de9c65e2b10c25265740087bfa3aad28197e82513339422eb5a6f9e6",
        "  * C-more-6.8-EA9-MCP-InstallerV2.1-Revision-Notes--And-SHA256-Hashes.txt",
        "  * Standalone .zip    : Not generated (single-file .cmd only)",
        "",
        "Fixes & Hardening in V2.1 (74/74 Tools Verified 100% Zero-Touch on EA-PGM.exe v6.81):",
        "  1. Atomic Screen Deletion & Rename/Option Dialog Hardening:",
        "     - cmore_manage_screen(action='delete') now selects the target screen row",
        "       inside Delete Screen (40219) SysListView32 (aid=104), clicks Delete",
        "       (aid=1), confirms #32770 Yes (aid=6), and closes Delete Screen (aid=2)",
        "       with zero residual modal dialogs.",
        "     - cmore_configure_screen populates both To -> Screen Number (Edit 1320)",
        "       and To -> Screen Name (Edit 1322) and clicks Rename (Button 1) in",
        "       Rename Screen (40218), preventing Error GUI-015, and ensures Screen",
        "       Option (40223) closes cleanly after swatch selection.",
        "  2. Existing-Object Text Editing & Cross-Process Diagnostics Readback:",
        "     - cmore_modify_screen_object(action='edit') and configure_ea9_object_dialog",
        "       now accept 'text' alongside 'label' so Static Text and single-caption",
        "       objects update seamlessly during live edits.",
        "     - _enum_hwnd_controls upgraded from GetWindowTextW to cross-process",
        "       WM_GETTEXT (_get_hwnd_text) so cmore_get_project_diagnostics reads and",
        "       updates all Project Information (40419) fields (1437, 1332, 1334, 1339,",
        "       1340, 1314) reliably with case-insensitive Author/Comments aliases, plus",
        "       auto-Refresh (cid=4053) and {ESC} dismissal on modeless Tag Cross",
        "       Reference (40395).",
        "  3. Productivity Series Tag Types & FTP/Mail Address Book Field Aliases:",
        "     - cmore_convert_plc_tags(plc_family='productivity') maps Productivity",
        "       shorthand types & System ID prefixes accurately (BO/C- -> Discrete,",
        "       F32/F32- -> Floating_PT_32, S32 -> Signed_int_32, U32 -> Unsigned_int_32,",
        "       STR -> ASCII_String).",
        "     - cmore_generate_address_book_xls(book_type='ftp') maps non-numeric 'id'",
        "       values directly to EA9's FTP username ('ID') column while auto-numbering",
        "       FTPAddrID, and supports name/ip_address/address field aliases.",
        "",
        "--------------------------------------------------------------------------------",
        "VERSION 2.0 (2026-12-27) -- Complete Tier 1, Tier 2 & Tier 3 EA9 Automation Suite",
        "--------------------------------------------------------------------------------",
        "File Names & SHA-256 Hashes:",
        "  * C-more-6.8-EA9-MCP-InstallerV2.0.cmd (219,894 bytes)",
        "      SHA-256          : 63db7e8e06984c7bdbaf05ce189d48be2f13a2ea9fa16f6271715163d7fc6663",
        "      Embedded Payload : 4871606893c925930e4c798938afacc525601de0168e67f4dd61341a74c81a33",
        "  * C-more-6.8-EA9-MCP-InstallerV2.0-Revision-Notes--And-SHA256-Hashes.txt",
        "  * Standalone .zip    : Not generated (single-file .cmd only)",
        "",
        "New in V2.0 (74 Tools -- Live-Verified Against EA-PGM.exe v6.81.0.0 & EA-Run.exe):",
        "  1. Tier 1 -- Native BIFF8 .XLS Databases, Project/Panel Setup, Object CRUD & Simulator:",
        "     - Native BIFF8 .XLS (OLE2 xlwt/xlrd) generator, parser, and live two-step",
        "       Import/Export for Event Manager Database (40439/40442, supporting both",
        "       31-column Simple(Alarm) and 26-column All 11-action formats) and Message",
        "       Database (40372/40298, 19-column sheet='Message', Languages 1..9).",
        "     - Atomic Project Creation (cmore_create_project automating 40290 Start a",
        "       Project: Panel Type, Orientation, [All] Brand Filter + PLC Protocol) and",
        "       Panel Manager Configuration (cmore_configure_panel_manager automating",
        "       40404 for panel model, start screen, screensaver, and DEV001 PLC IP/port).",
        "     - Screen Inventory & Existing-Object CRUD (cmore_list_screens,",
        "       cmore_manage_screen for new/duplicate/delete/copy/paste,",
        "       cmore_list_screen_objects via docked Property List ComboBox, and",
        "       cmore_modify_screen_object for 1px resize/move, dialog edit, delete,",
        "       duplicate, lock/unlock, hide/show, and z-order).",
        "     - Interactive EA-Run.exe Simulator Control (cmore_simulator_control:",
        "       status, get_tags, set_tag via Tag List cid=1005 + Edit cid=1007,",
        "       switch_screen via Screen List cid=1008, HiDPI-scaled touch tap on",
        "       EA9-Run canvas, and clean stop).",
        "  2. Tier 2 -- Multi-Tab Complex Objects, UTF-16 Recipes, PLC Bridges & Screen Images:",
        "     - Multi-tab complex object support in cmore_place_objects_batch: Multi-State",
        "       Text Indicator (Message tab states/colors), Line Trend Graph (Pen tab",
        "       pens 1..16 + axis scale), Call Recipe / Recipe (recipe_sheet binding &",
        "       write_event_tag), Alarm List (Display confirm buttons), Popup Window",
        "       Frame (popup_screen + title_text), QR (qr_text + error_level), universal",
        "       Option-tab visibility_tag, and Password-tab password_groups.",
        "     - Unicode UTF-16LE tab-delimited Recipe Sheet (!Tag:Type) generator, parser,",
        "       and live Recipe Database (40401) importer/exporter.",
        "     - Expanded PLC Tag Bridges: Do-more Symbolic Addressing (2511/2501) support",
        "       for Heap/Struct nicknames (OvenPID.SP, CycleTimer.ACC/.Done) plus CLICK,",
        "       Productivity Series, and Modbus Tag CSV bridge (cmore_convert_plc_tags).",
        "     - Batch Export Screen Images (cmore_export_screen_images automating 40296).",
        "  3. Tier 3 -- Panel Network, Multi-Language/Address Book XLS & Project Diagnostics:",
        "     - Panel Network Configuration (cmore_configure_panel_network automating",
        "       40409 across Panel Name, Ethernet IP/DHCP, Web Server, FTP, Email SMTP,",
        "       and Remote Access).",
        "     - Multi-Language Language Edit .XLS (40376/40369) & Mail/FTP Address Book",
        "       .XLS (40374/40367) offline generators/updaters and live Import/Export.",
        "     - Project Reuse & Diagnostics Readback: cmore_import_project_data (40297),",
        "       cmore_get_project_diagnostics (Project Info 40419, Tag Cross Reference",
        "       counts 40395, Runtime Memory usage 40552), and cmore_inspect_data_logging.",
        "",
        "--------------------------------------------------------------------------------",
        "VERSION 1.0 (2026-12-26) -- Production C-more 6.8 (EA9) MCP Server (Built on EA7 V5.1)",
        "--------------------------------------------------------------------------------",
        "File Names & SHA-256 Hashes:",
        "  * C-more-6.8-EA9-MCP-InstallerV1.0.cmd (154,456 bytes)",
        "      SHA-256          : 8e51c82f5ab8fb1f86d2d52df9a88cd75202ee9f5224c839f32a38c0a6afd5f5",
        "      Embedded Payload : ae2ab877db3dba4d9c5e8be77f9acb56898c89c89615e18d936edee90ac7defa",
        "  * C-more-6.8-EA9-MCP-InstallerV1.0-Revision-Notes--And-SHA256-Hashes.txt",
        "  * Standalone .zip    : Not generated (single-file .cmd only)",
        "",
        "Architecture & All EA7 V1.0-V5.1 Lessons Learned Applied to C-more 6.8 (EA9):",
        "  1. Full C-more EA9 Series Hardware, Protocol & Menu Knowledge Base:",
        "     - All 11 EA9 panel models verified from HMIType.ini & EA_.ini: EA9-T6CL-R,",
        "       EA9-T6CL (320x240), EA9-T7CL-R, EA9-T7CL (800x480), EA9-T8CL, EA9-T10CL,",
        "       EA9-T12CL (800x600), EA9-T10WCL (1024x600), EA9-T15CL-R, EA9-T15CL",
        "       (1024x768), and EA9-RHMI headless HDMI (1280x720), supporting Landscape",
        "       and Portrait layout planning.",
        "     - 21 verified EA9 PLC protocols from Driver\\DEVICE.INI including Do-more",
        "       Ethernet (2510), Do-more Symbolic Ethernet (2511), Do-more Serial (2500/",
        "       2501), Productivity Ethernet (212), Modbus TCP (211), and EtherNet/IP",
        "       (409/415).",
        "     - Exact EA9 v6.8 PE RT_MENU command IDs (file.simulation=40325,",
        "       tool.tag_cross_reference=40395, database.tag_name=40396,",
        "       database.message=40397, database.event_manager=40398,",
        "       database.log_manager=40635, tool.runtime_memory=40552).",
        "  2. Direct Win32 Object Creation (50001..50255) -- Zero Drag-Drop Misses:",
        "     - EA9's Object List SysListView32 (40450) is owner-drawn with empty item",
        "       strings; instead of fragile scrolling/dragging, cmore_place_objects_batch",
        "       dispatches each object's native Win32 creation WM_COMMAND (50001..50255)",
        "       and clicks directly onto the 4K HiDPI-scaled Workspace canvas.",
        "  3. Native .NET WinForms ManagedPPG_EA*.dll Dialog Engine (Zero COM Deadlocks):",
        "     - Non-blocking WinForms button clicks (physical click_screen / BM_CLICK)",
        "       eliminating UIA Invoke() 60-second modal COM deadlocks.",
        "     - Scoped General-tab automation_id indexing that explicitly excludes",
        "       groupBox_General_Label descendants so object text, font, color, and",
        "       alignment never target disabled Label controls.",
        "     - Automated 128-swatch 16x8 color pickers, multiline '\\n' captions, Font",
        "       Format Setting (bold + font_size), Numeric Total/Fractional Digits +",
        "       Leading Zeros (zero_fill), Dynamic Text dual-tag (trigger_tag +",
        "       string_tag), Frame Type ('None'/'Default'), Simulate=OFF, and automatic",
        "       'Tag Name - Add' (<INTERNAL>) handling.",
        "  4. Sub-Second (<1s) 1-Pixel Geometry via EA9 Docked Property List DataGridView:",
        "     - Anchors directly to the inner WinForms grid HWND (immune to UIA's +97px",
        "       DataGridView header offset bug on 250% DPI), enables Edit Mode=ON once,",
        "       and writes Left, Top, Width, Height via {F2}{HOME}+{END}<val>{ENTER}.",
        "  5. EA9 Two-Step Tag CSV Import/Export, Screen Option & Clean Coexistence:",
        "     - Verified 9-column EA9 Tag CSV schema, WinForms Export Tag Name Database",
        "       (40371), and EA9's two-step Import (#32770 Open FIRST -> WinForms Import).",
        "     - Double-click Screen Option background swatch (cid=1316) -> 128-swatch",
        "       Background Color picker, untitled startup #32770 filter, and isolated",
        "       'cmore-ea9-programmer' installation alongside EA7 & Do-more Designer.",
        "",
    ]
    return "\r\n".join(lines)


def build_all(
    repo_root: Path,
    dist_dir: Path | None = None,
    *,
    wheels_dir: Path | None = None,
) -> dict[str, object]:
    """Build single-file .cmd self-extracting installer and revision-notes + SHA-256 .txt."""
    out_dir = dist_dir or (repo_root / "dist")
    out_dir.mkdir(parents=True, exist_ok=True)

    for legacy_name in LEGACY_DIST_FILENAMES:
        legacy_path = out_dir / legacy_name
        if legacy_path.is_file():
            legacy_path.unlink()
    for stale_zip in out_dir.glob("*.zip"):
        stale_zip.unlink()

    zip_bytes, payload_sha, entries = build_zip_payload_bytes(
        repo_root, wheels_dir=wheels_dir
    )
    cmd_path, cmd_sha = build_single_file_cmd_from_bytes(
        zip_bytes, payload_sha, out_dir / SINGLE_FILE_FILENAME
    )

    notes_path = out_dir / REVISION_NOTES_FILENAME
    notes_text = format_revision_notes_and_hashes(
        cmd_sha256=cmd_sha,
        cmd_size_bytes=cmd_path.stat().st_size,
        payload_sha256=payload_sha,
        payload_size_bytes=len(zip_bytes),
        bundled_file_count=len(entries),
    )
    notes_path.write_bytes(notes_text.encode("ascii"))

    return {
        "version": RELEASE_VERSION,
        "dist_dir": str(out_dir),
        "single_file_installer": {
            "path": str(cmd_path),
            "size_bytes": cmd_path.stat().st_size,
            "sha256": cmd_sha,
            "embedded_payload_sha256": payload_sha,
            "embedded_payload_size_bytes": len(zip_bytes),
            "file_count": len(entries),
        },
        "revision_notes_and_hashes_file": str(notes_path),
    }


def main(argv: list[str] | None = None) -> None:
    parser = argparse.ArgumentParser(
        description="Build Windows 11 single-file V2.5 installer and revision/SHA-256 history for C-more Ver 6.8 (EA9) MCP."
    )
    parser.add_argument(
        "--repo-root",
        default=str(Path(__file__).resolve().parent.parent),
        help="Path to cmore-ea9-programmer-mcp repository root.",
    )
    parser.add_argument("--dist-dir", default=None, help="Output directory (default: <repo>/dist).")
    parser.add_argument("--wheels-dir", default=None, help="Optional offline wheels directory.")
    args = parser.parse_args(argv)

    result = build_all(
        Path(args.repo_root),
        Path(args.dist_dir) if args.dist_dir else None,
        wheels_dir=Path(args.wheels_dir) if args.wheels_dir else None,
    )
    print(json.dumps(result, indent=2))


if __name__ == "__main__":
    main()
