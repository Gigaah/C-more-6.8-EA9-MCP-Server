# Changelog

All notable changes to `cmore-ea9-programmer-mcp` are documented in this file.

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
