"""Build self-contained Windows 11 V1.0 single-file installer and revision/SHA-256 history into dist/.

Matches Do-more Designer MCP V4.3 & C-more 2.78 SP2 MCP V5.1 packaging conventions:
  1. dist/C-more-6.8-EA9-MCP-InstallerV1.0.cmd
     Single-file self-extracting Windows 11 installer (pure ASCII + CRLF,
     SHA-256 verified embedded payload, launches scripts/SmartInstaller.ps1 directly).
  2. dist/C-more-6.8-EA9-MCP-InstallerV1.0-Revision-Notes--And-SHA256-Hashes.txt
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

RELEASE_VERSION = "V1.0"
PACKAGE_VERSION = "1.0.0"
PAYLOAD_BEGIN = ":::CMORE_EA9_PAYLOAD_ZIP_BEGIN:::"
PAYLOAD_END = ":::CMORE_EA9_PAYLOAD_ZIP_END:::"

SINGLE_FILE_FILENAME = f"C-more-6.8-EA9-MCP-Installer{RELEASE_VERSION}.cmd"
REVISION_NOTES_FILENAME = (
    f"C-more-6.8-EA9-MCP-Installer{RELEASE_VERSION}-Revision-Notes--And-SHA256-Hashes.txt"
)

LEGACY_DIST_FILENAMES: set[str] = set()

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
            zi = zipfile.ZipInfo(arcname, date_time=(2026, 12, 26, 0, 0, 0))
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
        "Release Date      : 2026-12-26",
        f"Current Version   : {RELEASE_VERSION} (Package v{PACKAGE_VERSION} -- 41 Tools, 4 Resources, 3 Prompts)",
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
        f"COMPLETE REVISION HISTORY ({RELEASE_VERSION})",
        "================================================================================",
        "",
        "--------------------------------------------------------------------------------",
        "VERSION 1.0 (2026-12-26) -- Production C-more 6.8 (EA9) MCP Server (Built on EA7 V5.1)",
        "--------------------------------------------------------------------------------",
        "File Names & SHA-256 Hashes:",
        f"  * {SINGLE_FILE_FILENAME} ({cmd_size_bytes:,} bytes)",
        f"      SHA-256          : {cmd_sha256}",
        f"      Embedded Payload : {payload_sha256}",
        f"  * {REVISION_NOTES_FILENAME}",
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
        description="Build Windows 11 single-file V1.0 installer and revision/SHA-256 history for C-more Ver 6.8 (EA9) MCP."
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
