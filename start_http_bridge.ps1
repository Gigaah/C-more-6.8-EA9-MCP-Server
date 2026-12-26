<#
.SYNOPSIS
    Launch the C-more Ver 6.8 (EA9) MCP Server as a local Streamable HTTP bridge on Windows 11.
.DESCRIPTION
    Use this script (Run as Administrator) if EA-PGM.exe runs elevated on your PC.
    Windows 11 UIPI blocks an unelevated MCP stdio server from controlling an elevated EA-PGM.exe.
    Running this bridge elevated on http://127.0.0.1:8767/mcp allows an unelevated AI client
    to safely drive C-more Programming Software Ver 6.8 (EA9) over localhost Streamable HTTP.
#>
param(
    [string]$HostAddr = "127.0.0.1",
    [int]$Port = 8767
)

$ErrorActionPreference = "Stop"
$RepoRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$VenvPython = Join-Path $RepoRoot ".venv\Scripts\python.exe"

if (-not (Test-Path $VenvPython)) {
    throw "Virtual environment not found at $VenvPython. Run .\INSTALL.bat first."
}

$IsAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole(
    [Security.Principal.WindowsBuiltInRole]::Administrator
)
if ($IsAdmin) {
    Write-Host "[OK] Running ELEVATED (Administrator) - full UIPI access to elevated EA-PGM.exe." -ForegroundColor Green
} else {
    Write-Warning "Not running as Administrator. If EA-PGM.exe runs elevated, relaunch this script As Administrator."
}

Write-Host "[*] Starting C-more EA9 Streamable HTTP MCP endpoint at http://${HostAddr}:${Port}/mcp" -ForegroundColor Cyan
& $VenvPython -m cmore_ea9_programmer_mcp.server --transport streamable-http --host $HostAddr --port "$Port"
