"""Windows 11 MCP Server for AutomationDirect C-more Programming Software Ver 6.8 (EA9 Series Panels)."""

from __future__ import annotations

import argparse
import json
import logging
import sys
from typing import Any

from mcp.server.fastmcp import FastMCP, Image

from .cmore_controller import CmoreController
from .cmore_csv import (
    convert_domore_doc_csv_to_cmore_tags,
    generate_event_csv,
    generate_message_csv,
    generate_screen_layout_plan,
    generate_tag_csv,
    parse_message_csv,
    parse_tag_csv,
    validate_tags,
)
from .cmore_xls_recipe import (
    convert_plc_tags_to_cmore,
    generate_address_book_xls,
    generate_event_xls,
    generate_message_xls,
    generate_recipe_csv,
    parse_address_book_xls,
    parse_event_xls,
    parse_language_xls,
    parse_message_xls,
    parse_recipe_csv,
    update_language_xls,
)
from .config import ServerConfig, discover_cmore_installation, list_cmore_projects
from .knowledge import (
    CMORE_DATA_TYPES,
    CMORE_HMI_OBJECTS,
    CMORE_MENU_COMMANDS,
    CMORE_PANEL_MODELS,
    CMORE_PROTOCOLS,
    CMORE_SHORTCUTS,
    parse_device_ini,
    search_hmi_objects,
)
from .safety import SafetyManager
from .win_uia import UIABackend

# CRITICAL for MCP stdio transport: all logs MUST go to stderr, never stdout!
logging.basicConfig(
    level=logging.INFO,
    stream=sys.stderr,
    format="%(asctime)s [%(levelname)s] %(name)s: %(message)s",
)
logger = logging.getLogger("cmore_ea9_programmer_mcp")

SERVER_INSTRUCTIONS = """
You are connected to the C-more Programming Software Ver 6.8 (EA9 Series Panels) MCP Server V2.1 on Windows 11.

Core Workflows & Architecture (Verified on C-more_EA9_V6 / EA-PGM.exe Ver 6.81.0.0 & EA-Run.exe):
1. INSPECT & CREATE PROJECTS ATOMICALLY:
   - Call `cmore_discover_environment` and `cmore_get_state` first.
   - Use `cmore_create_project` to create a brand-new `.eap9` project from scratch (panel model, orientation, PLC protocol, and PLC IP/port), `cmore_configure_panel_manager` for DEV001/panel settings, and `cmore_configure_panel_network` for Ethernet IP/Web/FTP/SMTP/Remote Access.
2. HYBRID CSV + BIFF8 `.XLS` + UTF-16 RECIPE WORKFLOW:
   - Tag Name Database uses 9-column CSV (`cmore_generate_tag_csv`, `cmore_validate_tags`, `cmore_import_tag_database`, `cmore_export_tag_database`).
   - Event Manager, Message Database, Address Book, and Language Edit in EA9 v6.8 require binary BIFF8 `.XLS` workbooks! Use `cmore_generate_event_xls` + `cmore_import_event_manager` (`simple` or `all` multi-action), `cmore_generate_message_xls` + `cmore_import_message_database`, `cmore_generate_address_book_xls` + `cmore_import_address_book`, and `cmore_export_language_edit` + `cmore_update_language_xls` + `cmore_import_language_edit`.
   - Recipe Sheets use UTF-16LE tab-delimited `!Tag:Type` `.csv` files (`cmore_generate_recipe_csv`, `cmore_import_recipe_sheet`, `cmore_export_recipe_sheet`).
   - PLC-TO-HMI BRIDGES: Use `cmore_convert_domore_tags` (supports Do-more Ethernet 2510 AND Symbolic 2511 Heap/Struct tags like `myTimer.ACC`, `OvenPID.SP`) or `cmore_convert_plc_tags` (CLICK, Productivity Series, Modbus).
3. SCREEN INVENTORY, MULTI-TAB COMPLEX OBJECTS & EXISTING-OBJECT CRUD:
   - Use `cmore_list_screens`, `cmore_manage_screen` (`new`/`duplicate`/`delete`/`copy`/`paste`), `cmore_list_screen_objects`, and `cmore_modify_screen_object` (select by name -> resize/move 1px, edit properties, delete, lock/unlock, hide/show, reorder).
   - `cmore_place_objects_batch` supports all 53 EA9 HMI objects including multi-tab complex configurations: `Multi-State Text Indicator` (`states` on `Message` tab), `Line Trend Graph` (`pens` on `Pen` tab), `Call Recipe` (`recipe_sheet`), `Popup Window Frame` (`popup_screen`, `title_text`), `QR` (`qr_text`, `error_level`), universal `Option`-tab `visibility_tag`, and `Password`-tab `password_groups`.
4. INTERACTIVE `EA-Run.exe` SIMULATOR, DIAGNOSTICS & LIVE PANEL SAFETY:
   - Launch `EA-Run.exe` with `cmore_launch_simulator`, then inspect/drive tags, screens, and touch taps interactively via `cmore_simulator_control` (`status`, `get_tags`, `set_tag`, `switch_screen`, `tap`, `stop`).
   - Check memory/tag health with `cmore_get_project_diagnostics`, `cmore_inspect_data_logging`, and `cmore_export_screen_images`.
   - Live physical panel actions (`cmore_transfer_to_panel`, `cmore_read_from_panel`, `cmore_panel_command`) require `confirm_live_panel=True`.
""".strip()


def create_server(
    config: ServerConfig | None = None,
    *,
    uia_backend: UIABackend | None = None,
    host: str = "127.0.0.1",
    port: int = 8767,
) -> FastMCP:
    """Create and wire the C-more Programming Software Ver 6.8 (EA9) FastMCP server."""
    cfg = config or ServerConfig.from_env()
    safety = SafetyManager(cfg)
    controller = CmoreController(cfg, safety, backend=uia_backend)

    mcp = FastMCP(
        name="C-more Programming Software Ver 6.8 (EA9)",
        instructions=SERVER_INSTRUCTIONS,
        host=host,
        port=port,
        streamable_http_path="/mcp",
    )

    # =========================================================================
    # GROUP A: Environment, Workspace & Safety
    # =========================================================================

    @mcp.tool()
    def cmore_discover_environment() -> dict[str, Any]:
        """Discover C-more EA9 Ver 6.8 paths (EA-PGM.exe, EA-Run.exe, EA9-Recovery.exe, HMIType.ini, Driver INIs, VirtualStore) and safety status."""
        inst = discover_cmore_installation(cfg)
        return {
            "installation": inst.model_dump(),
            "safety": safety.get_status(),
            "config": {
                "target_version": cfg.target_version,
                "default_panel_ip": cfg.default_panel_ip,
                "default_plc_ip": cfg.default_plc_ip,
            },
        }

    @mcp.tool()
    def cmore_list_projects(
        extra_dirs: list[str] | None = None,
        include_ea7_legacy: bool = True,
    ) -> dict[str, Any]:
        """List C-more EA9 (.eap9) and convertible legacy EA7 (.eap) projects across Program Files, UAC VirtualStore, Documents, and optional extra_dirs."""
        projects = list_cmore_projects(cfg, extra_dirs=extra_dirs, include_ea7_legacy=include_ea7_legacy)
        return {"count": len(projects), "projects": projects}

    @mcp.tool()
    def cmore_get_safety_status() -> dict[str, Any]:
        """Get current industrial safety settings (read-only mode, live panel confirmation, backup/audit paths)."""
        return safety.get_status()

    @mcp.tool()
    def cmore_configure_safety(
        read_only_mode: bool | None = None,
        require_live_panel_confirmation: bool | None = None,
        auto_backup_before_write: bool | None = None,
    ) -> dict[str, Any]:
        """Update runtime safety guardrails for the C-more EA9 MCP server."""
        if read_only_mode is not None:
            safety.read_only_mode = read_only_mode
        if require_live_panel_confirmation is not None:
            safety.require_live_panel_confirmation = require_live_panel_confirmation
        if auto_backup_before_write is not None:
            safety.auto_backup_before_write = auto_backup_before_write
        safety.record_audit("cmore_configure_safety", details=safety.get_status())
        return safety.get_status()

    # =========================================================================
    # GROUP B: Offline Knowledge, CSV Tag/Message/Event Engines & Do-more Bridge
    # =========================================================================

    @mcp.tool()
    def cmore_lookup_panel_models(model: str = "") -> dict[str, Any]:
        """Look up C-more EA9 panel models (EA9-T6CL .. EA9-T15CL, EA9-T10WCL, EA9-RHMI), pixel resolutions, HDMI/audio/Ethernet specs."""
        if model:
            key = model.strip().upper()
            if key in CMORE_PANEL_MODELS:
                return {"model": key, **CMORE_PANEL_MODELS[key]}
            matches = {k: v for k, v in CMORE_PANEL_MODELS.items() if key in k}
            return {"query": model, "matches": matches}
        return {"count": len(CMORE_PANEL_MODELS), "models": CMORE_PANEL_MODELS}

    @mcp.tool()
    def cmore_lookup_protocols(include_device_ini: bool = False) -> dict[str, Any]:
        """List C-more EA9 v6.8 PLC protocols (Do-more Ethernet 2510, Do-more Symbolic 2511, Productivity 212, Modbus TCP 211, EtherNet/IP 409/415, etc.)."""
        out: dict[str, Any] = {"builtin_protocols": CMORE_PROTOCOLS}
        if include_device_ini:
            inst = discover_cmore_installation(cfg)
            if inst.device_ini:
                out["device_ini_path"] = inst.device_ini
                out["device_ini_protocols"] = parse_device_ini(inst.device_ini)
        return out

    @mcp.tool()
    def cmore_lookup_hmi_objects(query: str = "", category: str = "") -> dict[str, Any]:
        """Search the 53 C-more EA9 v6.8 HMI object types (Pushbutton, Numeric Entry, Bar/Circle Meter, Alarm List, QR, etc.) and their direct cmd_id."""
        matches = search_hmi_objects(query=query, category=category)
        return {"count": len(matches), "objects": matches}

    @mcp.tool()
    def cmore_parse_tag_csv(csv_text_or_path: str) -> dict[str, Any]:
        """Parse a C-more EA9 v6.8 Tag Name Database CSV (file path or raw CSV text) into structured records."""
        tags = parse_tag_csv(csv_text_or_path)
        return {"count": len(tags), "tags": [t.to_dict() for t in tags]}

    @mcp.tool()
    def cmore_generate_tag_csv(
        tags: list[dict[str, Any]],
        output_path: str | None = None,
    ) -> dict[str, Any]:
        """Generate a validated C-more EA9 v6.8 Tag Name Database CSV (exact 9-column schema)."""
        val = validate_tags(tags)
        if output_path:
            safety.check_write_allowed("cmore_generate_tag_csv", target=output_path, is_live_panel_action=False)
            safety.backup_file(output_path, reason="pre_tag_csv")
        csv_text = generate_tag_csv(tags, output_path=output_path)
        return {
            "ok": val.valid,
            "output_path": output_path,
            "validation": val.to_dict(),
            "csv_text": csv_text if len(csv_text) <= 8000 else csv_text[:8000] + "\n...<truncated>",
        }

    @mcp.tool()
    def cmore_validate_tags(tags: list[dict[str, Any]]) -> dict[str, Any]:
        """Validate C-more EA9 Tag Name Database records (types, duplicates, protocol IDs, addresses, string lengths)."""
        return validate_tags(tags).to_dict()

    @mcp.tool()
    def cmore_convert_domore_tags(
        domore_csv_text_or_path: str,
        device_name: str = "DEV001",
        protocol_id: int = 2510,
        include_unnamed: bool = False,
        output_csv_path: str | None = None,
    ) -> dict[str, Any]:
        """PLC-to-HMI Bridge: Convert Do-more Designer Element Documentation CSV into a C-more EA9 v6.8 Tag CSV."""
        if output_csv_path:
            safety.check_write_allowed("cmore_convert_domore_tags", target=output_csv_path, is_live_panel_action=False)
            safety.backup_file(output_csv_path, reason="pre_domore_tag_bridge")
        return convert_domore_doc_csv_to_cmore_tags(
            domore_csv_text_or_path,
            device_name=device_name,
            protocol_id=protocol_id,
            include_unnamed=include_unnamed,
            output_csv_path=output_csv_path,
        )

    @mcp.tool()
    def cmore_generate_message_csv(
        messages: list[dict[str, Any]],
        output_path: str | None = None,
    ) -> dict[str, Any]:
        """Generate a C-more EA9 Message Database CSV. Accepts 'message_text'/'MessageText'/'text' and 'message_number'/'number'/'id' keys."""
        if output_path:
            safety.check_write_allowed("cmore_generate_message_csv", target=output_path, is_live_panel_action=False)
            safety.backup_file(output_path, reason="pre_message_csv")
        warnings: list[str] = []
        csv_text = generate_message_csv(messages, output_path=output_path, warnings_out=warnings)
        return {
            "ok": True,
            "count": len(messages),
            "output_path": output_path,
            "warnings": warnings,
            "csv_text": csv_text,
        }

    @mcp.tool()
    def cmore_parse_message_csv(csv_text_or_path: str) -> dict[str, Any]:
        """Parse a C-more EA9 Message Database CSV into structured records."""
        records = parse_message_csv(csv_text_or_path)
        return {"count": len(records), "messages": [r.to_dict() for r in records]}

    @mcp.tool()
    def cmore_generate_event_csv(
        events: list[dict[str, Any]],
        output_path: str | None = None,
    ) -> dict[str, Any]:
        """Generate a C-more EA9 Event Manager Database CSV (Alarms, Tag triggers, Screen changes, Sounds)."""
        if output_path:
            safety.check_write_allowed("cmore_generate_event_csv", target=output_path, is_live_panel_action=False)
            safety.backup_file(output_path, reason="pre_event_csv")
        csv_text = generate_event_csv(events, output_path=output_path)
        return {"ok": True, "count": len(events), "output_path": output_path, "csv_text": csv_text}

    @mcp.tool()
    def cmore_plan_screen_layout(
        panel_model: str,
        screen_name: str,
        objects: list[dict[str, Any]],
        portrait: bool = False,
        header_height: int = 44,
        footer_height: int = 52,
        margin: int = 12,
        gap: int = 10,
        grid_snap: int = 4,
    ) -> dict[str, Any]:
        """Compute a clean, grid-aligned, non-overlapping HMI screen layout plan for any C-more EA9 panel (Landscape or Portrait)."""
        return generate_screen_layout_plan(
            panel_model=panel_model,
            screen_name=screen_name,
            objects=objects,
            portrait=portrait,
            header_height=header_height,
            footer_height=footer_height,
            margin=margin,
            gap=gap,
            grid_snap=grid_snap,
        )

    # =========================================================================
    # GROUP C: C-more EA9 IDE Lifecycle, Project & Database Automation
    # =========================================================================

    @mcp.tool()
    def cmore_get_state() -> dict[str, Any]:
        """Get live state of EA-PGM.exe Ver 6.8 (running, .eap9 project name, active screen, active modal dialog, Simulator)."""
        return controller.get_state()

    @mcp.tool()
    def cmore_launch(
        project_path: str | None = None,
        wait_seconds: float = 4.0,
        maximize: bool = True,
    ) -> dict[str, Any]:
        """Launch C-more Programming Software Ver 6.8 (EA-PGM.exe), maximizing by default on 4K HiDPI displays."""
        return controller.launch(project_path=project_path, wait_seconds=wait_seconds, maximize=maximize)

    @mcp.tool()
    def cmore_new_project() -> dict[str, Any]:
        """Open File -> Start a Project wizard in EA-PGM.exe Ver 6.8 (WM_COMMAND 40290)."""
        return controller.new_project()

    @mcp.tool()
    def cmore_open_project(project_path: str) -> dict[str, Any]:
        """Open an existing .eap9 (or convertible .eap) project file in the running EA-PGM.exe Ver 6.8 instance."""
        return controller.open_project(project_path)

    @mcp.tool()
    def cmore_save_project(target_path: str | None = None) -> dict[str, Any]:
        """Save the active C-more EA9 project (.eap9), or Save Project As when target_path is provided."""
        return controller.save_project(target_path=target_path)

    @mcp.tool()
    def cmore_export_tag_database(
        output_csv_path: str,
        with_internal: bool = True,
        with_unused: bool = False,
    ) -> dict[str, Any]:
        """Export the active C-more EA9 project's Tag Name Database to CSV (automates WinForms Export Tag Name Database)."""
        return controller.export_tag_database(
            output_csv_path=output_csv_path,
            with_internal=with_internal,
            with_unused=with_unused,
        )

    @mcp.tool()
    def cmore_import_tag_database(
        csv_path: str,
        device_name: str | None = None,
        validate_first: bool = True,
        auto_complete: bool = True,
    ) -> dict[str, Any]:
        """Validate a Tag CSV and atomically import it into C-more EA9 (#32770 Open -> WinForms Import Tag Name Database)."""
        return controller.import_tag_database(
            csv_path=csv_path,
            device_name=device_name,
            validate_first=validate_first,
            auto_complete=auto_complete,
        )

    @mcp.tool()
    def cmore_new_screen() -> dict[str, Any]:
        """Open Screen -> New Screen dialog (WM_COMMAND 40173)."""
        return controller.run_menu_command("screen.new")

    @mcp.tool()
    def cmore_switch_screen(screen_number: int) -> dict[str, Any]:
        """Switch the active screen in EA-PGM.exe Ver 6.8 to screen_number (1..999)."""
        return controller.switch_screen(screen_number)

    @mcp.tool()
    def cmore_configure_screen(
        screen_number: int | None = None,
        name: str | None = None,
        background_screen: int | None = None,
        background_color: int | str | None = None,
    ) -> dict[str, Any]:
        """Configure EA9 screen name, background_color (128-swatch 0..127, hex, or 'dos_blue'/'black'), and background_screen ('View' tab)."""
        return controller.configure_screen(
            screen_number=screen_number,
            name=name,
            background_screen=background_screen,
            background_color=background_color,
        )

    @mcp.tool()
    def cmore_clear_screen(screen_number: int | None = None) -> dict[str, Any]:
        """Delete all objects on an EA9 screen cleanly (Select All + Delete) so the screen can be rebuilt from scratch."""
        return controller.clear_screen(screen_number=screen_number)

    @mcp.tool()
    def cmore_set_grid_options(
        snap_to_grid: bool | None = None,
        display_grid: bool | None = None,
    ) -> dict[str, Any]:
        """Idempotently set View -> Snap Objects to Grid (40194) and Display Grid (40193) ON or OFF."""
        return controller.set_grid_options(snap_to_grid=snap_to_grid, display_grid=display_grid)

    @mcp.tool()
    def cmore_configure_plc_to_panel(
        current_screen_tag: str | None = None,
        switch_screen_tag: str | None = None,
        backlight_tag: str | None = None,
        buzzer_tag: str | None = None,
    ) -> dict[str, Any]:
        """Automate Setup -> PLC <-> Panel (WM_COMMAND 40320 WinForms dialog) across Panel-to-PLC and PLC-to-Panel tabs."""
        return controller.configure_plc_to_panel(
            current_screen_tag=current_screen_tag,
            switch_screen_tag=switch_screen_tag,
            backlight_tag=backlight_tag,
            buzzer_tag=buzzer_tag,
        )

    @mcp.tool()
    def cmore_place_objects_batch(
        objects: list[dict[str, Any]],
        screen_number: int | None = None,
        dry_run: bool = False,
        disable_snap_to_grid: bool = True,
        display_grid: bool | None = None,
    ) -> dict[str, Any]:
        """Place, style (128-color swatches, multiline '\\n', font_size, bold via Font Format Setting, leading_zeros/zero_fill, line_width, alignment, Simulate=OFF), and 1px position/size EA9 HMI objects via direct WM_COMMAND 50001..50255 + docked Property List (accepts type/tag/w/h aliases and fails fast pre-GUI)."""
        return controller.place_objects_batch(
            objects=objects,
            screen_number=screen_number,
            dry_run=dry_run,
            disable_snap_to_grid=disable_snap_to_grid,
            display_grid=display_grid,
        )

    @mcp.tool()
    def cmore_open_database(database: str = "tag_name") -> dict[str, Any]:
        """Open a C-more EA9 Database dialog: tag_name, message, event_manager, log_manager, address_book, recipe, define_keypad."""
        key = f"database.{database.strip().lower()}"
        return controller.run_menu_command(key)

    @mcp.tool()
    def cmore_open_setup(dialog: str = "panel_manager") -> dict[str, Any]:
        """Open a C-more EA9 Setup dialog: panel_manager, plc_to_panel, touch_panel_network, configure_password, language, clock_source."""
        key = f"setup.{dialog.strip().lower()}"
        return controller.run_menu_command(key)

    @mcp.tool()
    def cmore_open_tool(tool: str = "tag_cross_reference") -> dict[str, Any]:
        """Open a C-more EA9 Tool dialog: tag_cross_reference, runtime_memory, project_memory, screen_library, object_library, graphic_library, sound_library."""
        key = f"tool.{tool.strip().lower()}"
        return controller.run_menu_command(key)

    @mcp.tool()
    def cmore_run_menu_command(
        command: str,
        confirm_live_panel: bool = False,
        target: str | None = None,
    ) -> dict[str, Any]:
        """Execute any verified C-more EA9 v6.8 Win32 menu command by canonical name (see cmore://knowledge/menu-commands)."""
        return controller.run_menu_command(
            command,
            confirm_live_panel=confirm_live_panel,
            target=target,
        )

    @mcp.tool()
    def cmore_list_menu_commands(prefix: str = "") -> dict[str, Any]:
        """List all verified EA-PGM.exe Ver 6.8 (EA9) Win32 WM_COMMAND names and IDs."""
        p = prefix.strip().lower()
        cmds = {k: v for k, v in CMORE_MENU_COMMANDS.items() if not p or k.startswith(p)}
        return {"count": len(cmds), "commands": cmds}

    # =========================================================================
    # GROUP D: Simulator, Live Panel (Safety-Gated) & Generic UIA/Screenshots
    # =========================================================================

    @mcp.tool()
    def cmore_launch_simulator(project_path: str | None = None) -> dict[str, Any]:
        """Launch C-more EA9 Project Simulator (EA-Run.exe, WM_COMMAND 40325) to test HMI screens safely before touching hardware."""
        return controller.launch_simulator(project_path=project_path)

    @mcp.tool()
    def cmore_transfer_to_panel(
        panel_ip: str | None = None,
        confirm_live_panel: bool = False,
    ) -> dict[str, Any]:
        """Open File -> Project Transfer (Send Project to EA9 Panel). Requires confirm_live_panel=True."""
        return controller.run_menu_command(
            "file.project_transfer",
            confirm_live_panel=confirm_live_panel,
            target=panel_ip or cfg.default_panel_ip or "live_panel",
        )

    @mcp.tool()
    def cmore_read_from_panel(
        panel_ip: str | None = None,
        confirm_live_panel: bool = False,
    ) -> dict[str, Any]:
        """Open File -> Read From EA9 Panel. Requires confirm_live_panel=True."""
        return controller.run_menu_command(
            "file.read_from_panel",
            confirm_live_panel=confirm_live_panel,
            target=panel_ip or cfg.default_panel_ip or "live_panel",
        )

    @mcp.tool()
    def cmore_panel_command(
        action: str,
        panel_ip: str | None = None,
        confirm_live_panel: bool = False,
    ) -> dict[str, Any]:
        """Execute a live EA9 Panel menu command (information, display_screen, reboot, adjust_clock, memory_clear, data_maintenance, update_firmware)."""
        key = f"panel.{action.strip().lower()}"
        return controller.run_menu_command(
            key,
            confirm_live_panel=confirm_live_panel,
            target=panel_ip or cfg.default_panel_ip or "live_panel",
        )

    @mcp.tool()
    def cmore_inspect_ui(
        target: str = "auto",
        max_depth: int = 4,
        max_controls: int = 120,
        control_type: str | None = None,
    ) -> dict[str, Any]:
        """Inspect UIA controls of the active C-more EA9 modal dialog or main EA-PGM.exe window (returns physical screen and relative coords)."""
        return controller.inspect_ui(
            target=target,
            max_depth=max_depth,
            max_controls=max_controls,
            control_type=control_type,
        )

    @mcp.tool()
    def cmore_ui_action(
        action: str,
        target: str = "auto",
        name: str | None = None,
        name_regex: str | None = None,
        automation_id: str | None = None,
        control_type: str | None = None,
        class_name: str | None = None,
        found_index: int = 0,
        text: str | None = None,
        index: int | None = None,
        keys: str | None = None,
        x: int | None = None,
        y: int | None = None,
        x2: int | None = None,
        y2: int | None = None,
    ) -> dict[str, Any]:
        """Perform a UI action on C-more EA9 (click, set_text, select_combo, set_tag_combo, send_keys, click_xy, double_click_xy, right_click_xy, drag_drop)."""
        return controller.ui_action(
            action=action,
            target=target,
            name=name,
            name_regex=name_regex,
            automation_id=automation_id,
            control_type=control_type,
            class_name=class_name,
            found_index=found_index,
            text=text,
            index=index,
            keys=keys,
            x=x,
            y=y,
            x2=x2,
            y2=y2,
        )

    @mcp.tool()
    def cmore_screenshot(target: str = "main", output_path: str | None = None) -> Image:
        """Capture an unoccluded PNG screenshot of EA-PGM.exe ('main'), active modal ('dialog'), 'simulator', or 'screen'."""
        png = controller.screenshot(target=target, output_path=output_path)
        return Image(data=png, format="png")

    # =========================================================================
    # GROUP E (V2.0): Offline BIFF8 .XLS, UTF-16 Recipe & PLC Tag Bridge Tools
    # =========================================================================

    @mcp.tool()
    def cmore_convert_plc_tags(
        plc_csv_text_or_path: str,
        plc_family: str = "auto",
        device_name: str = "DEV001",
        protocol_id: int | None = None,
        include_unnamed: bool = False,
        output_csv_path: str | None = None,
    ) -> dict[str, Any]:
        """PLC-to-HMI Bridge: Convert CLICK, Productivity Series, or Modbus Tag CSV exports into a C-more EA9 v6.8 Tag CSV."""
        if output_csv_path:
            safety.check_write_allowed("cmore_convert_plc_tags", target=output_csv_path, is_live_panel_action=False)
            safety.backup_file(output_csv_path, reason="pre_plc_tag_bridge")
        return convert_plc_tags_to_cmore(
            plc_csv_text_or_path,
            plc_family=plc_family,
            device_name=device_name,
            protocol_id=protocol_id,
            include_unnamed=include_unnamed,
            output_csv_path=output_csv_path,
        )

    @mcp.tool()
    def cmore_generate_event_xls(
        events: list[dict[str, Any]],
        output_path: str,
        mode: str = "simple",
    ) -> dict[str, Any]:
        """Generate a native C-more EA9 v6.8 BIFF8 `.XLS` Event Manager Database (`mode='simple'` alarm rows or `mode='all'` multi-action events)."""
        safety.check_write_allowed("cmore_generate_event_xls", target=output_path, is_live_panel_action=False)
        safety.backup_file(output_path, reason="pre_event_xls")
        return generate_event_xls(events, output_path=output_path, mode=mode)

    @mcp.tool()
    def cmore_parse_event_xls(xls_path: str) -> dict[str, Any]:
        """Parse a C-more EA9 v6.8 Event Manager `.XLS` file (auto-detecting `Simple(Alarm)` vs `All` multi-action format)."""
        return parse_event_xls(xls_path)

    @mcp.tool()
    def cmore_generate_message_xls(
        messages: list[dict[str, Any]],
        output_path: str,
    ) -> dict[str, Any]:
        """Generate a native C-more EA9 v6.8 BIFF8 `.XLS` Message Database (`sheet='Message'`, 19 columns, Languages 1..9)."""
        safety.check_write_allowed("cmore_generate_message_xls", target=output_path, is_live_panel_action=False)
        safety.backup_file(output_path, reason="pre_message_xls")
        return generate_message_xls(messages, output_path=output_path)

    @mcp.tool()
    def cmore_parse_message_xls(xls_path: str) -> dict[str, Any]:
        """Parse a C-more EA9 v6.8 Message Database `.XLS` file (`sheet='Message'`)."""
        return parse_message_xls(xls_path)

    @mcp.tool()
    def cmore_generate_address_book_xls(
        entries: list[dict[str, Any]],
        output_path: str,
        book_type: str = "mail",
    ) -> dict[str, Any]:
        """Generate a C-more EA9 Address Book `.XLS` (`book_type='mail'` -> `MailAddrBook` or `'ftp'` -> `FTPAddrBook`)."""
        safety.check_write_allowed("cmore_generate_address_book_xls", target=output_path, is_live_panel_action=False)
        safety.backup_file(output_path, reason="pre_addr_xls")
        return generate_address_book_xls(entries, output_path=output_path, book_type=book_type)

    @mcp.tool()
    def cmore_parse_address_book_xls(xls_path: str) -> dict[str, Any]:
        """Parse a C-more EA9 MailAddrBook or FTPAddrBook `.XLS` file."""
        return parse_address_book_xls(xls_path)

    @mcp.tool()
    def cmore_parse_language_xls(xls_path: str) -> dict[str, Any]:
        """Parse an exported C-more EA9 `Language Edit` `.XLS` file (`sheet='Lang'`, `Key1..Key4`, `Language1..Language9`)."""
        return parse_language_xls(xls_path)

    @mcp.tool()
    def cmore_update_language_xls(
        source_xls_path: str,
        translations: list[dict[str, Any]],
        output_xls_path: str | None = None,
    ) -> dict[str, Any]:
        """Update `Language1..Language9` translations in an exported EA9 `Language Edit` `.XLS` while preserving `Key1..Key4`."""
        target = output_xls_path or source_xls_path
        safety.check_write_allowed("cmore_update_language_xls", target=target, is_live_panel_action=False)
        safety.backup_file(target, reason="pre_lang_xls")
        return update_language_xls(source_xls_path, translations=translations, output_xls_path=output_xls_path)

    @mcp.tool()
    def cmore_generate_recipe_csv(
        columns: list[dict[str, Any] | str],
        rows: list[dict[str, Any]],
        output_path: str | None = None,
    ) -> dict[str, Any]:
        """Generate a native C-more EA9 v6.8 UTF-16LE tab-delimited Recipe Sheet `.csv` (`!Tag:Type` headers + `'String` rows)."""
        if output_path:
            safety.check_write_allowed("cmore_generate_recipe_csv", target=output_path, is_live_panel_action=False)
            safety.backup_file(output_path, reason="pre_recipe_csv")
        return generate_recipe_csv(columns=columns, rows=rows, output_path=output_path)

    @mcp.tool()
    def cmore_parse_recipe_csv(csv_path_or_text: str) -> dict[str, Any]:
        """Parse a C-more EA9 v6.8 UTF-16 tab-delimited Recipe Sheet `.csv` into structured columns and rows."""
        return parse_recipe_csv(csv_path_or_text)

    # =========================================================================
    # GROUP F (V2.0): Live Project/Panel Setup, DB XLS/Recipe Sync, Screen/Object CRUD & Simulator Control
    # =========================================================================

    @mcp.tool()
    def cmore_create_project(
        project_name: str,
        save_dir: str,
        panel_model: str = "EA9-T10CL",
        orientation: str = "Landscape (Default)",
        plc_protocol: str = "Do-more Ethernet (Built-in memory only)",
        plc_ip: str | None = None,
        plc_port: int | None = None,
    ) -> dict[str, Any]:
        """Atomically create and save a brand-new `.eap9` project via Start a Project (40290) + optional Panel Manager PLC IP/port setup."""
        return controller.create_project(
            project_name=project_name,
            save_dir=save_dir,
            panel_model=panel_model,
            orientation=orientation,
            plc_protocol=plc_protocol,
            plc_ip=plc_ip,
            plc_port=plc_port,
        )

    @mcp.tool()
    def cmore_configure_panel_manager(
        panel_model: str | None = None,
        start_screen: int | None = None,
        screen_saver_minutes: int | None = None,
        default_language: int | None = None,
        device_name: str = "DEV001",
        plc_protocol: str | None = None,
        plc_ip: str | None = None,
        plc_port: int | None = None,
        poll_time_ms: int | None = None,
    ) -> dict[str, Any]:
        """Automate Setup -> Panel Manager (40404) for EA9 panel model/startup/screensaver/language and DEV001 PLC protocol/IP/port."""
        return controller.configure_panel_manager(
            panel_model=panel_model,
            start_screen=start_screen,
            screen_saver_minutes=screen_saver_minutes,
            default_language=default_language,
            device_name=device_name,
            plc_protocol=plc_protocol,
            plc_ip=plc_ip,
            plc_port=plc_port,
            poll_time_ms=poll_time_ms,
        )

    @mcp.tool()
    def cmore_configure_panel_network(
        panel_name: str | None = None,
        use_dhcp: bool | None = None,
        ip_address: str | None = None,
        subnet_mask: str | None = None,
        gateway: str | None = None,
        dns_preferred: str | None = None,
        web_server_enabled: bool | None = None,
        web_port: int | None = None,
        web_https: bool | None = None,
        ftp_enabled: bool | None = None,
        ftp_port: int | None = None,
        smtp_server: str | None = None,
        smtp_port: int | None = None,
        email_from: str | None = None,
        remote_access_enabled: bool | None = None,
    ) -> dict[str, Any]:
        """Automate Setup -> Panel Network (40409) across Panel Name, Ethernet IP/DHCP, Web Server, FTP, Email SMTP, and Remote Access."""
        return controller.configure_panel_network(
            panel_name=panel_name,
            use_dhcp=use_dhcp,
            ip_address=ip_address,
            subnet_mask=subnet_mask,
            gateway=gateway,
            dns_preferred=dns_preferred,
            web_server_enabled=web_server_enabled,
            web_port=web_port,
            web_https=web_https,
            ftp_enabled=ftp_enabled,
            ftp_port=ftp_port,
            smtp_server=smtp_server,
            smtp_port=smtp_port,
            email_from=email_from,
            remote_access_enabled=remote_access_enabled,
        )

    @mcp.tool()
    def cmore_export_event_manager(output_xls_path: str, mode: str = "simple") -> dict[str, Any]:
        """Export Event Manager Database from live EA-PGM.exe to `.XLS` (`mode='simple'` or `mode='all'`) and parse events."""
        return controller.export_event_manager(output_xls_path=output_xls_path, mode=mode)

    @mcp.tool()
    def cmore_import_event_manager(
        xls_path: str,
        mode: str = "simple",
        overwrite: bool = True,
    ) -> dict[str, Any]:
        """Import a binary `.XLS` Event Manager Database (`mode='simple'` or `mode='all'`) into the active EA9 project (40442)."""
        return controller.import_event_manager(xls_path=xls_path, mode=mode, overwrite=overwrite)

    @mcp.tool()
    def cmore_export_message_database(output_xls_path: str) -> dict[str, Any]:
        """Export Message Database from live EA-PGM.exe to `.XLS` (`sheet='Message'`) and return parsed messages."""
        return controller.export_message_database(output_xls_path=output_xls_path)

    @mcp.tool()
    def cmore_import_message_database(
        xls_path: str,
        contain_header_row: bool = True,
        overwrite: bool = True,
    ) -> dict[str, Any]:
        """Import a binary `.XLS` Message Database into the active EA9 project (40298)."""
        return controller.import_message_database(
            xls_path=xls_path,
            contain_header_row=contain_header_row,
            overwrite=overwrite,
        )

    @mcp.tool()
    def cmore_export_recipe_sheet(sheet_name: str, output_csv_path: str) -> dict[str, Any]:
        """Export a named Recipe Sheet from EA9's Recipe Database (40401) to a UTF-16 `.csv` file."""
        return controller.export_recipe_sheet(sheet_name=sheet_name, output_csv_path=output_csv_path)

    @mcp.tool()
    def cmore_import_recipe_sheet(csv_path: str, sheet_name: str | None = None) -> dict[str, Any]:
        """Import a UTF-16 Recipe Sheet `.csv` into EA9's Recipe Database (40401 -> Import)."""
        return controller.import_recipe_sheet(csv_path=csv_path, sheet_name=sheet_name)

    @mcp.tool()
    def cmore_export_address_book(output_xls_path: str) -> dict[str, Any]:
        """Export E-mail (`(Mail)<stem>.XLS`) and FTP (`(FTP)<stem>.XLS`) Address Books from live EA-PGM.exe (40374)."""
        return controller.export_address_book(output_xls_path=output_xls_path)

    @mcp.tool()
    def cmore_import_address_book(xls_path: str, contain_header_row: bool = True) -> dict[str, Any]:
        """Import a MailAddrBook or FTPAddrBook `.XLS` into the active EA9 project (40367)."""
        return controller.import_address_book(xls_path=xls_path, contain_header_row=contain_header_row)

    @mcp.tool()
    def cmore_export_language_edit(output_xls_path: str) -> dict[str, Any]:
        """Export Multi-Language `Language Edit` `.XLS` (`sheet='Lang'`, `Language1..Language9`) from live EA-PGM.exe (40376)."""
        return controller.export_language_edit(output_xls_path=output_xls_path)

    @mcp.tool()
    def cmore_import_language_edit(xls_path: str, contain_header_row: bool = True) -> dict[str, Any]:
        """Import an updated `Language Edit` `.XLS` (`sheet='Lang'`) into the active EA9 project (40369). Note: EA9 v6.81 enforces <=50 chars on QR Text rows during Language Edit import."""
        return controller.import_language_edit(xls_path=xls_path, contain_header_row=contain_header_row)

    @mcp.tool()
    def cmore_list_screens() -> dict[str, Any]:
        """List all HMI screens in the active EA9 project (`screen_number`, `name`) from Navigation `SysListView32`."""
        return controller.list_screens()

    @mcp.tool()
    def cmore_manage_screen(
        action: str,
        screen_number: int | None = None,
        name: str | None = None,
    ) -> dict[str, Any]:
        """Atomically create (`new`), `duplicate`, `delete`, `copy`, or `paste` an HMI screen."""
        return controller.manage_screen(action=action, screen_number=screen_number, name=name)

    @mcp.tool()
    def cmore_list_screen_objects(screen_number: int | None = None) -> dict[str, Any]:
        """List all existing HMI objects (`name`, `object_type`, `selected`) on a screen via EA9's docked `Property List`."""
        return controller.list_screen_objects(screen_number=screen_number)

    @mcp.tool()
    def cmore_modify_screen_object(
        object_name: str,
        screen_number: int | None = None,
        action: str = "select",
        x: int | None = None,
        y: int | None = None,
        width: int | None = None,
        height: int | None = None,
        properties: dict[str, Any] | None = None,
    ) -> dict[str, Any]:
        """Select an existing object by name (`PushButton1`, etc.) and `resize`/`move` (1px), `edit` properties, `delete`, `duplicate`, `lock`/`unlock`, `hide`/`show`, or reorder (`bring_to_front`/`send_to_back`)."""
        return controller.modify_screen_object(
            object_name=object_name,
            screen_number=screen_number,
            action=action,
            x=x,
            y=y,
            width=width,
            height=height,
            properties=properties,
        )

    @mcp.tool()
    def cmore_export_screen_images(
        output_dir: str,
        folder_name: str = "ScreenImages",
        all_screens: bool = True,
        with_object_names: bool = False,
    ) -> dict[str, Any]:
        """Batch export screen PNG/BMP images for documentation or visual verification (File -> Export -> Screen Image 40296)."""
        return controller.export_screen_images(
            output_dir=output_dir,
            folder_name=folder_name,
            all_screens=all_screens,
            with_object_names=with_object_names,
        )

    @mcp.tool()
    def cmore_get_project_diagnostics(
        project_info: bool = True,
        tag_counts: bool = True,
        runtime_memory: bool = True,
        update_project_info: dict[str, str] | None = None,
    ) -> dict[str, Any]:
        """Read (and optionally update) Project Information (40419), Tag Cross Reference counts (40395), and Runtime Memory usage (40552)."""
        return controller.get_project_diagnostics(
            project_info=project_info,
            tag_counts=tag_counts,
            runtime_memory=runtime_memory,
            update_project_info=update_project_info,
        )

    @mcp.tool()
    def cmore_inspect_data_logging(close_after: bool = True) -> dict[str, Any]:
        """Inspect Data Logging readiness (`Log Manager` 40635 / `Log List` 40636), returning clear guidance when no pens/events log yet."""
        return controller.inspect_data_logging(close_after=close_after)

    @mcp.tool()
    def cmore_import_project_data(
        source_project_path: str,
        auto_complete: bool = True,
    ) -> dict[str, Any]:
        """Import reusable screens and databases from another `.eap9` project via File -> Import -> Project Data (40297)."""
        return controller.import_project_data(
            source_project_path=source_project_path,
            auto_complete=auto_complete,
        )

    @mcp.tool()
    def cmore_simulator_control(
        action: str = "status",
        tag_name: str | None = None,
        value: str | int | float | None = None,
        screen_number: int | None = None,
        x: int | None = None,
        y: int | None = None,
    ) -> dict[str, Any]:
        """Interactively control live `EA-Run.exe` C-more EA9 Simulator (`status`, `get_tags`, `set_tag`, `switch_screen`, `tap`, `stop`)."""
        return controller.simulator_control(
            action=action,
            tag_name=tag_name,
            value=value,
            screen_number=screen_number,
            x=x,
            y=y,
        )

    # =========================================================================
    # MCP Resources
    # =========================================================================

    @mcp.resource("cmore://knowledge/panels")
    def resource_panels() -> str:
        """11 C-more EA9 panel models and resolutions."""
        return json.dumps(CMORE_PANEL_MODELS, indent=2)

    @mcp.resource("cmore://knowledge/protocols")
    def resource_protocols() -> str:
        """C-more EA9 v6.8 PLC protocols and data types."""
        return json.dumps(
            {"protocols": CMORE_PROTOCOLS, "data_types": CMORE_DATA_TYPES},
            indent=2,
        )

    @mcp.resource("cmore://knowledge/objects")
    def resource_objects() -> str:
        """53 C-more EA9 v6.8 HMI object types with direct Win32 creation cmd_ids."""
        return json.dumps(CMORE_HMI_OBJECTS, indent=2)

    @mcp.resource("cmore://knowledge/menu-commands")
    def resource_menu_commands() -> str:
        """Verified Win32 WM_COMMAND IDs and keyboard shortcuts for EA-PGM.exe Ver 6.8 (EA9)."""
        return json.dumps(
            {"commands": CMORE_MENU_COMMANDS, "shortcuts": CMORE_SHORTCUTS},
            indent=2,
        )

    # =========================================================================
    # MCP Prompts
    # =========================================================================

    @mcp.prompt()
    def create_hmi_from_domore(
        panel_model: str = "EA9-T10CL",
        plc_ip: str = "192.168.1.100",
        domore_doc_csv: str = "",
    ) -> str:
        """Guided workflow to bridge a Do-more BRX PLC project into a C-more EA9 Ver 6.8 (.eap9) HMI project."""
        return (
            f"Build a C-more Ver 6.8 (EA9) HMI project for panel {panel_model} connected to a Do-more/BRX PLC at {plc_ip}:\n"
            "1. Call `cmore_discover_environment` and `cmore_get_state`.\n"
            f"2. Convert the Do-more Element Documentation CSV ({domore_doc_csv or '<provide path>'}) using "
            "`cmore_convert_domore_tags` with protocol_id=2510 (Do-more Ethernet) and device_name='DEV001'.\n"
            "3. Launch EA-PGM.exe (`cmore_launch`), configure Panel Manager (`cmore_open_setup('panel_manager')`) "
            f"for Do-more Ethernet at {plc_ip}, and import the generated Tag CSV (`cmore_import_tag_database`).\n"
            f"4. Plan screens with `cmore_plan_screen_layout(panel_model='{panel_model}', ...)`, place objects via "
            "`cmore_place_objects_batch`, and test in `cmore_launch_simulator`."
        )

    @mcp.prompt()
    def setup_alarms_and_events(alarm_tags: str = "Alarm_EStop, Alarm_OverTemp") -> str:
        """Guided workflow to generate Message & Event Manager CSVs for C-more EA9 alarms."""
        return (
            f"Configure C-more Ver 6.8 (EA9) alarms for tags: {alarm_tags}.\n"
            "1. Generate numbered alarm messages with `cmore_generate_message_csv`.\n"
            "2. Generate Event Manager alarm triggers with `cmore_generate_event_csv`.\n"
            "3. Open Event Manager (`cmore_open_database('event_manager')`) or import via `cmore_run_menu_command('file.import.event_manager')`.\n"
            "4. Place an `Alarm List` or `Call Alarm Screen` object via `cmore_place_objects_batch` and verify in `cmore_launch_simulator`."
        )

    @mcp.prompt()
    def build_hmi_screen_layout(panel_model: str = "EA9-T8CL", screen_name: str = "Main Overview") -> str:
        """Guided workflow to design a grid-aligned C-more EA9 HMI screen."""
        return (
            f"Design C-more EA9 HMI screen '{screen_name}' for {panel_model}:\n"
            f"1. Call `cmore_lookup_panel_models('{panel_model}')` and `cmore_lookup_hmi_objects()`.\n"
            "2. Call `cmore_plan_screen_layout` to calculate clean, non-overlapping object placements.\n"
            "3. Create/configure the screen (`cmore_new_screen`, `cmore_configure_screen`), place objects (`cmore_place_objects_batch`), and verify visually with `cmore_screenshot`."
        )

    return mcp


def main(argv: list[str] | None = None) -> int:
    """CLI entrypoint for cmore-ea9-programmer-mcp."""
    parser = argparse.ArgumentParser(
        description="C-more Programming Software Ver 6.8 (EA9 Series) MCP Server"
    )
    parser.add_argument(
        "--transport",
        choices=["stdio", "streamable-http", "sse"],
        default="stdio",
        help="MCP transport protocol (default: stdio)",
    )
    parser.add_argument("--host", default="127.0.0.1", help="HTTP bind host")
    parser.add_argument("--port", type=int, default=8767, help="HTTP bind port (default: 8767)")
    args = parser.parse_args(argv)

    server = create_server(host=args.host, port=args.port)
    logger.info("Starting C-more Programming Software Ver 6.8 (EA9) MCP Server (%s)", args.transport)
    server.run(transport=args.transport)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
