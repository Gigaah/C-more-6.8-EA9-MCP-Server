"""Comprehensive unit tests for C-more Programming Software Ver 6.8 (EA9 Series) MCP Server."""

from __future__ import annotations

from pathlib import Path

import pytest

from cmore_ea9_programmer_mcp.cmore_controller import CmoreController, parse_cmore_window_title
from cmore_ea9_programmer_mcp.cmore_csv import (
    CmoreTagRecord,
    convert_domore_doc_csv_to_cmore_tags,
    generate_event_csv,
    generate_message_csv,
    generate_screen_layout_plan,
    generate_tag_csv,
    parse_message_csv,
    parse_tag_csv,
    validate_tags,
)
from cmore_ea9_programmer_mcp.cmore_xls_recipe import (
    convert_l5k_tags_to_cmore,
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
from cmore_ea9_programmer_mcp.config import ServerConfig, discover_cmore_installation
from cmore_ea9_programmer_mcp.knowledge import (
    CMORE_HMI_OBJECTS,
    CMORE_MENU_COMMANDS,
    CMORE_PANEL_MODELS,
    CMORE_PROTOCOLS,
    resolve_cmore_color_index,
    resolve_hmi_object_type,
    search_hmi_objects,
)
from cmore_ea9_programmer_mcp.safety import SafetyManager, SafetyViolationError
from cmore_ea9_programmer_mcp.server import create_server
from cmore_ea9_programmer_mcp.win_uia import MockUIABackend, WindowInfo, escape_pywinauto_keys


def test_parse_cmore_ea9_window_title() -> None:
    parsed = parse_cmore_window_title(
        "C-more Programming Software (Ver6.81) - [sencorp_3033_ea9.eap9 - #1 Main Overview]"
    )
    assert parsed["version"] == "Ver6.81"
    assert parsed["project_name"] == "sencorp_3033_ea9.eap9"
    assert parsed["screen_number"] == 1
    assert parsed["screen_name"] == "Main Overview"


def test_tag_csv_roundtrip_and_validation(tmp_path: Path) -> None:
    tags = [
        CmoreTagRecord(0, "<INTERNAL>", "HMI_Start", "Discrete", 1, 0, "", 0, 0),
        CmoreTagRecord(2510, "DEV001", "Motor_Speed", "Floating_PT_32", 1, 0, "R10", 0, 0),
        CmoreTagRecord(2511, "BRX_SYM", "Batch_Name", "ASCII_String", 32, 1, "SS0", 0, 0),
    ]
    val = validate_tags(tags)
    assert val.valid is True
    assert val.tag_count == 3

    out_csv = tmp_path / "tags.csv"
    text = generate_tag_csv(tags, output_path=out_csv)
    assert text.startswith(
        '"ProtocolID","DeviceName","TagName","DataType","DataCount","Retentive","Address","ArrayStart","ArrayEnd"'
    )
    parsed = parse_tag_csv(out_csv)
    assert len(parsed) == 3
    assert parsed[1].protocol_id == 2510
    assert parsed[2].protocol_id == 2511
    assert parsed[2].data_count == 32


def test_tag_validation_catches_errors() -> None:
    bad = [
        {"protocol_id": 2510, "device_name": "<INTERNAL>", "tag_name": "BadTag", "data_type": "Discrete", "address": ""},
        {"protocol_id": 0, "device_name": "<INTERNAL>", "tag_name": "BadTag", "data_type": "InvalidType"},
    ]
    val = validate_tags(bad)
    assert val.valid is False
    assert any("Duplicate TagName" in e for e in val.errors)
    assert any("Unknown DataType" in e for e in val.errors)
    assert any("requires a PLC DeviceName" in e for e in val.errors)


def test_domore_to_cmore_ea9_tag_bridge_and_schema_skip(tmp_path: Path) -> None:
    domore_csv = (
        "// SCHEMA-NAME,number-of-public-fields\n"
        "TIMER,2\n"
        "ACC,SD\n"
        "DONE,BIT\n"
        "// NICKNAMES\n"
        "X0,EStop_OK,,Emergency Stop Input\n"
        "Y0,Pump_Run,,Main Pump Contactor\n"
        "C10,Auto_Mode,,Automatic Mode Bit\n"
        "V100,Step_Number,,Sequence Step\n"
        "D0,Total_Count,,Production Counter\n"
        "R5,Tank_Temp_F,,Tank Temperature\n"
        "T0.Done,Warmup_Done,,Warmup Timer Done\n"
        "SS0,Recipe_Title,,Active Recipe Name\n"
    )
    out = tmp_path / "cmore_ea9_from_domore.csv"
    res = convert_domore_doc_csv_to_cmore_tags(
        domore_csv, device_name="BRX_PLC", protocol_id=2510, output_csv_path=out
    )
    assert res["ok"] is True
    assert res["converted_count"] == 8
    assert out.is_file()
    by_name = {t["tag_name"]: t for t in res["tags"]}
    assert by_name["EStop_OK"]["data_type"] == "Discrete"
    assert by_name["Step_Number"]["data_type"] == "Unsigned_int_16"
    assert by_name["Total_Count"]["data_type"] == "Signed_int_32"
    assert by_name["Tank_Temp_F"]["data_type"] == "Floating_PT_32"
    assert by_name["Warmup_Done"]["data_type"] == "Discrete"
    assert by_name["Recipe_Title"]["data_type"] == "ASCII_String"


def test_message_and_event_csv(tmp_path: Path) -> None:
    warnings: list[str] = []
    msg_csv = tmp_path / "messages.csv"
    generate_message_csv(
        [
            {"message_number": 1, "text": "E-Stop Tripped!", "text_color": "Red"},
            {"number": 2, "text": ""},
        ],
        output_path=msg_csv,
        warnings_out=warnings,
    )
    msgs = parse_message_csv(msg_csv)
    assert len(msgs) == 2
    assert msgs[0].message_text == "E-Stop Tripped!"
    assert len(warnings) == 1

    evt_csv = tmp_path / "events.csv"
    txt = generate_event_csv(
        [{"event_name": "ALM_ESTOP", "tag_name": "EStop_OK", "condition": "==", "value": "0", "message_number": 1}],
        output_path=evt_csv,
    )
    assert "ALM_ESTOP" in txt
    assert evt_csv.is_file()


def test_ea9_screen_layout_planner_landscape_and_portrait() -> None:
    plan_l = generate_screen_layout_plan(
        "EA9-T10WCL",
        "Widescreen Main",
        [
            {"object_type": "Pushbutton", "label": "Start", "tag_name": "HMI_Start"},
            {"object_type": "Numeric Display", "label": "Temp", "tag_name": "Tank_Temp_F"},
            {"object_type": "Bar/Circle Meter", "label": "Level", "tag_name": "Tank_Temp_F"},
        ],
    )
    assert plan_l["resolution"] == {"width": 1024, "height": 600}
    assert plan_l["orientation"] == "Landscape"
    assert plan_l["placed_count"] == 3

    plan_p = generate_screen_layout_plan(
        "EA9-T7CL",
        "Portrait Main",
        [{"object_type": "Pushbutton", "label": "Start", "tag_name": "HMI_Start"}],
        portrait=True,
    )
    assert plan_p["resolution"] == {"width": 480, "height": 800}
    assert plan_p["orientation"] == "Portrait"


def test_ea9_knowledge_catalogs_and_menu_ids() -> None:
    assert len(CMORE_PANEL_MODELS) == 11
    assert "EA9-T10CL" in CMORE_PANEL_MODELS
    assert "EA9-T10WCL" in CMORE_PANEL_MODELS
    assert "EA9-RHMI" in CMORE_PANEL_MODELS
    assert CMORE_PANEL_MODELS["EA9-RHMI"]["width"] == 1280
    assert 2510 in CMORE_PROTOCOLS
    assert 2511 in CMORE_PROTOCOLS
    assert 212 in CMORE_PROTOCOLS
    assert len(CMORE_HMI_OBJECTS) == 53
    assert all(info.get("cmd_id", 0) >= 50001 for info in CMORE_HMI_OBJECTS.values())
    # Verified EA9 v6.8 shifted Win32 WM_COMMAND IDs!
    assert CMORE_MENU_COMMANDS["file.simulation"] == 40325
    assert CMORE_MENU_COMMANDS["tool.tag_cross_reference"] == 40395
    assert CMORE_MENU_COMMANDS["database.tag_name"] == 40396
    assert CMORE_MENU_COMMANDS["database.message"] == 40397
    assert CMORE_MENU_COMMANDS["database.event_manager"] == 40398
    assert CMORE_MENU_COMMANDS["database.log_manager"] == 40635
    assert CMORE_MENU_COMMANDS["tool.runtime_memory"] == 40552
    assert len(search_hmi_objects("trend")) >= 2


def test_safety_interlocks(tmp_path: Path) -> None:
    cfg = ServerConfig(
        backup_root=str(tmp_path / "backups"),
        audit_log_path=str(tmp_path / "audit.jsonl"),
        require_live_panel_confirmation=True,
    )
    safety = SafetyManager(cfg)
    backend = MockUIABackend()
    ctrl = CmoreController(cfg, safety, backend=backend)

    with pytest.raises(SafetyViolationError):
        ctrl.run_menu_command("file.project_transfer", confirm_live_panel=False)

    res = ctrl.run_menu_command("file.project_transfer", confirm_live_panel=True, wait_for_dialog_seconds=0)
    assert res["ok"] is True
    assert (100100, 40302) in backend.command_log


def test_controller_winforms_tag_export_and_import_mock(tmp_path: Path) -> None:
    cfg = ServerConfig(
        backup_root=str(tmp_path / "backups"),
        audit_log_path=str(tmp_path / "audit.jsonl"),
    )
    safety = SafetyManager(cfg)
    backend = MockUIABackend()
    ctrl = CmoreController(cfg, safety, backend=backend)

    out_csv = tmp_path / "exported_ea9_tags.csv"
    res = ctrl.export_tag_database(str(out_csv))
    assert res["ok"] is True
    assert res["tag_count"] == 1
    assert Path(res["exported_path"]).is_file()

    # Test EA9 two-step import (#32770 Open -> WinForms Import)
    imp = ctrl.import_tag_database(res["exported_path"])
    assert imp["ok"] is True
    assert "completed_open_file_dialog" in imp["steps"]
    assert "clicked_import" in imp["steps"]


@pytest.mark.asyncio
async def test_mcp_server_registration() -> None:
    server = create_server(uia_backend=MockUIABackend())
    tools = await server.list_tools()
    resources = await server.list_resources()
    prompts = await server.list_prompts()
    tool_names = {t.name for t in tools}

    assert len(tools) == 91
    assert "cmore_discover_environment" in tool_names
    assert "cmore_convert_domore_tags" in tool_names
    assert "cmore_convert_plc_tags" in tool_names
    assert "cmore_generate_event_xls" in tool_names
    assert "cmore_generate_message_xls" in tool_names
    assert "cmore_generate_recipe_csv" in tool_names
    assert "cmore_create_project" in tool_names
    assert "cmore_configure_panel_manager" in tool_names
    assert "cmore_configure_panel_network" in tool_names
    assert "cmore_list_screens" in tool_names
    assert "cmore_list_screen_objects" in tool_names
    assert "cmore_modify_screen_object" in tool_names
    assert "cmore_simulator_control" in tool_names
    assert "cmore_get_project_diagnostics" in tool_names
    assert "cmore_export_screen_images" in tool_names
    assert "cmore_export_tag_database" in tool_names
    assert "cmore_import_tag_database" in tool_names
    assert "cmore_launch_simulator" in tool_names
    assert "cmore_transfer_to_panel" in tool_names
    assert "cmore_place_objects_batch" in tool_names
    assert "cmore_switch_screen" in tool_names
    assert "cmore_configure_screen" in tool_names
    assert "cmore_configure_plc_to_panel" in tool_names
    assert "cmore_clear_screen" in tool_names
    assert "cmore_set_grid_options" in tool_names
    # V2.2 11 new tools
    for v22_tool in (
        "cmore_configure_passwords",
        "cmore_manage_plc_devices",
        "cmore_configure_languages",
        "cmore_configure_clock_and_protection",
        "cmore_configure_data_logging",
        "cmore_manage_recipe_sheets",
        "cmore_inspect_screen_objects",
        "cmore_arrange_screen_objects",
        "cmore_manage_libraries",
        "cmore_audit_project",
        "cmore_close_project",
    ):
        assert v22_tool in tool_names

    # V2.4 6 new Section 4 tools
    for v24_tool in (
        "cmore_inspect_object_properties",
        "cmore_manage_tags",
        "cmore_inspect_cross_reference_and_flow",
        "cmore_save_protected_project",
        "cmore_configure_custom_keypad",
        "cmore_convert_l5k_tags",
    ):
        assert v24_tool in tool_names

    # Verify Neon 3.4 fix: dict-array tools expose rich typed $defs/properties in JSON Schema
    by_name = {t.name: t for t in tools}
    for schema_tool in (
        "cmore_generate_tag_csv",
        "cmore_place_objects_batch",
        "cmore_generate_event_xls",
        "cmore_generate_address_book_xls",
        "cmore_configure_passwords",
    ):
        js = by_name[schema_tool].inputSchema
        assert "$defs" in js and len(js["$defs"]) >= 1
    assert len(resources) == 4
    assert len(prompts) == 3


def test_ea9_transient_and_untitled_helper_dialogs_ignored(tmp_path: Path) -> None:
    cfg = ServerConfig(backup_root=str(tmp_path / "b"), audit_log_path=str(tmp_path / "a.jsonl"))
    safety = SafetyManager(cfg)
    backend = MockUIABackend()
    ctrl = CmoreController(cfg, safety, backend=backend)

    # SysShadow / tooltips must be ignored
    backend.active_dialog = WindowInfo(pid=6810, handle=999, title="", class_name="SysShadow")
    assert ctrl.get_state()["active_dialog"] is None

    # EA9 untitled #32770 startup helper window must be ignored
    backend.active_dialog = WindowInfo(pid=6810, handle=998, title="", class_name="#32770")
    assert ctrl.get_state()["active_dialog"] is None

    # EA9 Simulation posts 40325 (not 40324!)
    backend.active_dialog = None
    sim = ctrl.launch_simulator()
    assert sim["ok"] is True
    assert (100100, 40325) in backend.command_log


def test_ea9_screen_navigation_aid102_and_doubleclick_bg_color(tmp_path: Path) -> None:
    cfg = ServerConfig(backup_root=str(tmp_path / "b"), audit_log_path=str(tmp_path / "a.jsonl"))
    safety = SafetyManager(cfg)
    backend = MockUIABackend()
    ctrl = CmoreController(cfg, safety, backend=backend)

    # Already-open .eap9 guard
    eap9 = tmp_path / "demo_ea9.eap9"
    eap9.write_bytes(b"mock")
    lr = ctrl.launch(project_path=str(eap9))
    assert lr["already_open"] is True

    # switch_screen(3) finds EA9 Navigation aid='102' -> SysListView32 aid='105' -> double-clicks!
    sw = ctrl.switch_screen(3)
    assert sw["ok"] is True
    assert any(c["type"] == "screen" and c["double"] is True for c in backend.clicks_log)

    # configure_screen clicks Static cid=1316/108 and picks 128-swatch color (dos_blue = 34 in EA9 16x8 grid)!
    backend.clicks_log.clear()
    scfg = ctrl.configure_screen(screen_number=1, name="Main HMI", background_color="dos_blue", background_screen=9)
    assert scfg["ok"] is True
    assert "background_color_swatch:34" in scfg["actions"]
    assert any(c["type"] == "color_swatch" and c["swatch_index"] == 34 for c in backend.clicks_log)


def test_ea9_direct_cmd_batch_placement_aliases_and_fail_fast(tmp_path: Path) -> None:
    assert resolve_cmore_color_index("dos_blue") == 34
    assert resolve_cmore_color_index("#0000C6") == 34
    assert resolve_cmore_color_index("red") == 112
    assert resolve_cmore_color_index("green") == 31
    assert resolve_cmore_color_index("yellow") == 127
    assert escape_pywinauto_keys("Vac\nPump\nCtrl-F7", multiline=True) == "Vac{ENTER}Pump{ENTER}Ctrl-F7"

    # EA7 backwards-compatible aliases map cleanly to EA9 canonical object names
    assert resolve_hmi_object_type("Multi-State Indicator") == "Multi-State Text Indicator"
    assert resolve_hmi_object_type("Bar Meter") == "Bar/Circle Meter"
    assert resolve_hmi_object_type("Alarm History") == "Call Alarm Screen"
    assert resolve_hmi_object_type("QR Code") == "QR"

    cfg = ServerConfig(backup_root=str(tmp_path / "b"), audit_log_path=str(tmp_path / "a.jsonl"))
    safety = SafetyManager(cfg)
    backend = MockUIABackend()
    ctrl = CmoreController(cfg, safety, backend=backend)

    # Fail-fast before touching GUI
    with pytest.raises(ValueError, match="requires a non-empty 'tag_name'"):
        ctrl.place_objects_batch([{"object_type": "Numeric Entry", "x": 10, "y": 10}])
    with pytest.raises(ValueError, match="Missing required 'object_type'"):
        ctrl.place_objects_batch([{"x": 10, "y": 10, "tag_name": "C0"}])
    assert len(backend.clicks_log) == 0

    # Direct WM_COMMAND (50070 Numeric Entry, 50002 Rectangle, 50040 Indicator Light, 50202 Dynamic Text) + 1px Property List!
    res = ctrl.place_objects_batch(
        [
            {
                "type": "Numeric Entry",
                "x": 20,
                "y": 40,
                "w": 52,
                "h": 22,
                "tag": "V2100",
                "digits": 4,
                "decimals": 2,
                "zero_fill": True,
                "bold": True,
                "font_size": 12,
                "display_frame": False,
                "fg_color": "black",
                "bg_color": "white",
            },
            {
                "type": "Rectangle",
                "x": 8,
                "y": 32,
                "w": 200,
                "h": 90,
                "fill_color": 31,
                "line_color": "silver",
                "border_width": 2,
            },
            {
                "type": "Indicator Light",
                "x": 120,
                "y": 40,
                "w": 68,
                "h": 24,
                "tag": "C10",
                "off_text": "DOOR\nOK",
                "on_text": "DOOR\nOPEN",
                "off_back_color": "green",
                "on_back_color": "red",
                "bold": True,
                "font_size": 9,
            },
            {
                "type": "Dynamic Text",
                "x": 8,
                "y": 130,
                "w": 240,
                "h": 28,
                "string_tag": "SYS_STATUS_STR",
                "trigger_tag": "SYS BIT ON",
            },
        ],
        dry_run=False,
    )
    assert res["ok"] is True
    assert res["placed_count"] == 4
    assert (100100, 50070) in backend.command_log
    assert (100100, 50002) in backend.command_log
    assert (100100, 50040) in backend.command_log
    assert (100100, 50202) in backend.command_log
    assert res["results"][0]["geometry"] == {"x": 20, "y": 40, "width": 52, "height": 22}


def test_live_host_cmore_ea9_discovery_on_windows() -> None:
    inst = discover_cmore_installation()
    if inst.ea_pgm_exe:
        assert "C-more_EA9" in inst.ea_pgm_exe
        assert inst.ea_pgm_version and inst.ea_pgm_version.startswith("6.8")


def test_v2_event_xls_simple_and_all_roundtrip(tmp_path: Path) -> None:
    simple_xls = tmp_path / "evt_simple.XLS"
    gen_s = generate_event_xls(
        [
            {
                "event_name": "E-Stop Tripped",
                "tag_name": "C0",
                "data_type": "Discrete",
                "alarm_state": "ON",
                "alarm_text": "EMERGENCY STOP ACTIVE",
                "back_color": "red",
                "text_color": "white",
                "confirmation": True,
                "log": True,
            },
            {
                "event_name": "High Temp",
                "tag_name": "V100",
                "data_type": "Unsigned_int_16",
                "alarm_state": "INSIDE",
                "limit_min": 250,
                "limit_max": 999,
                "alarm_text": "OVEN OVER-TEMP",
                "back_color": "yellow",
            },
        ],
        simple_xls,
        mode="simple",
    )
    assert gen_s["ok"] is True
    parsed_s = parse_event_xls(simple_xls)
    assert parsed_s["mode"] == "simple"
    assert parsed_s["count"] == 2
    assert parsed_s["events"][0]["alarm_text"] == "EMERGENCY STOP ACTIVE"
    assert parsed_s["events"][0]["back_color"] == 112
    assert parsed_s["events"][1]["tag_data_type"] == "U16"

    all_xls = tmp_path / "evt_all.XLS"
    gen_a = generate_event_xls(
        [
            {
                "event_no": 1,
                "event_type": "EventTag",
                "event_name": "Multi Action Alarm",
                "tag_name": "C1",
                "tag_data_type": "D",
                "alarm_state": "ON",
                "actions": [
                    {"action_type": "Alarm", "text": "Critical Fault!", "back_color": "red"},
                    {"action_type": "Tag", "tag_name": "V200", "tag_data_type": "U16", "write_value": "99"},
                    {"action_type": "ScreenChange", "screen_change": 2},
                ],
            }
        ],
        all_xls,
        mode="all",
    )
    assert gen_a["ok"] is True
    parsed_a = parse_event_xls(all_xls)
    assert parsed_a["mode"] == "all"
    assert parsed_a["count"] == 1
    assert len(parsed_a["events"][0]["actions"]) == 3
    assert parsed_a["events"][0]["actions"][1]["write_value"] == "99"


def test_v2_message_address_language_xls_and_utf16_recipe_roundtrip(tmp_path: Path) -> None:
    msg_xls = tmp_path / "messages.XLS"
    generate_message_xls(
        [
            {"msg_id": 1, "text": "System Ready", "text_color": "green", "back_color": "black", "font_size": 14, "String2": "Sistema Listo"},
            {"msg_id": 2, "text": "Fault Active", "text_color": "white", "back_color": "red", "log": True},
        ],
        msg_xls,
    )
    p_msg = parse_message_xls(msg_xls)
    assert p_msg["count"] == 2
    assert p_msg["messages"][0]["String2"] == "Sistema Listo"
    assert p_msg["messages"][1]["log"] is True

    mail_xls = tmp_path / "(Mail)book.XLS"
    generate_address_book_xls(
        [{"id": 1, "name": "PlantMgr", "email": "mgr@plant.local"}],
        mail_xls,
        book_type="mail",
    )
    p_mail = parse_address_book_xls(mail_xls)
    assert p_mail["book_type"] == "mail"
    assert p_mail["count"] == 1

    # Language XLS update roundtrip
    import xlwt

    lang_src = tmp_path / "lang_src.XLS"
    wb = xlwt.Workbook()
    ws = wb.add_sheet("Lang")
    hdrs = ["Key1", "Key2", "Key3"] + [f"Language{i}" for i in range(1, 10)] + ["Key4"]
    for c, h in enumerate(hdrs):
        ws.write(0, c, h)
    ws.write(1, 0, "_DO NOT MODIFY THIS ROW_")
    ws.write(2, 0, "Main")
    ws.write(2, 1, "PushButton1")
    ws.write(2, 2, "OnText")
    ws.write(2, 3, "START")
    ws.write(2, 12, "0000000001")
    wb.save(str(lang_src))

    upd = update_language_xls(lang_src, [{"Key4": "1", "Language2": "INICIAR"}])
    assert upd["updated_rows"] == 1
    p_lang = parse_language_xls(lang_src)
    assert p_lang["records"][0]["Language2"] == "INICIAR"

    # UTF-16LE Recipe Sheet CSV roundtrip
    rec_csv = tmp_path / "BatchRecipe.csv"
    generate_recipe_csv(
        columns=[
            {"tag_name": "BATCH_NAME", "data_type": "ASCII_String"},
            {"tag_name": "TARGET_TEMP", "data_type": "Unsigned_int_16"},
            {"tag_name": "LINE_SPEED", "data_type": "Floating_PT_32"},
        ],
        rows=[
            {"name": "Grade_A", "values": ["ABS-Black", 385, 12.5]},
            {"name": "Grade_B", "values": {"BATCH_NAME": "PETG-Clear", "TARGET_TEMP": 410, "LINE_SPEED": 9.75}},
        ],
        output_path=rec_csv,
    )
    assert rec_csv.read_bytes().startswith(b"\xff\xfe")
    p_rec = parse_recipe_csv(rec_csv)
    assert p_rec["row_count"] == 2
    assert p_rec["rows"][0]["name"] == "Grade_A"
    assert p_rec["rows"][0]["values"]["BATCH_NAME"] == "ABS-Black"
    assert p_rec["rows"][0]["values"]["TARGET_TEMP"] == 385
    assert p_rec["rows"][1]["values"]["LINE_SPEED"] == 9.75


def test_v2_domore_symbolic_and_click_productivity_bridges() -> None:
    sym_csv = (
        "// NICKNAMES\n"
        "OvenPID.SP,Oven_Setpoint,REAL,Oven PID Setpoint\n"
        "CycleTimer.ACC,Cycle_Elapsed_ms,DINT,Elapsed ms\n"
        "CycleTimer.Done,Cycle_Complete,BIT,Timer Done\n"
        "X0,Main_Air_OK,,Air Pressure Switch\n"
    )
    sym_res = convert_domore_doc_csv_to_cmore_tags(sym_csv, protocol_id=2511, device_name="BRX_SYM")
    assert sym_res["ok"] is True
    assert sym_res["converted_count"] == 4
    by_tag = {t["tag_name"]: t for t in sym_res["tags"]}
    assert by_tag["Oven_Setpoint"]["address"] == "OvenPID.SP"
    assert by_tag["Oven_Setpoint"]["data_type"] == "Floating_PT_32"
    assert by_tag["Cycle_Elapsed_ms"]["data_type"] == "Signed_int_32"
    assert by_tag["Cycle_Complete"]["data_type"] == "Discrete"

    click_csv = (
        "Address,Nickname,Data Type\n"
        "X001,Start_PB,Bit\n"
        "DS1,Batch_Target,INT\n"
        "DF1,Line_FPM,FLOAT\n"
        "TXT1,Lot_Code,TEXT\n"
    )
    click_res = convert_plc_tags_to_cmore(click_csv, plc_family="click", device_name="CLICK_PLC")
    assert click_res["ok"] is True
    assert click_res["converted_count"] == 4
    c_by_tag = {t["tag_name"]: t for t in click_res["tags"]}
    assert c_by_tag["Start_PB"]["data_type"] == "Discrete"
    assert c_by_tag["Line_FPM"]["data_type"] == "Floating_PT_32"
    assert c_by_tag["Lot_Code"]["data_type"] == "ASCII_String"

    prod_csv = (
        "Tag Name,Data Type,System ID\n"
        "MainMotorRun,BO,C-000001\n"
        "TankLevel,F32,F32-000001\n"
        "BatchNumber,S32,S32-000001\n"
        "RecipeCode,STR,STR-000001\n"
    )
    prod_res = convert_plc_tags_to_cmore(prod_csv, plc_family="productivity", device_name="PROD_PLC")
    assert prod_res["ok"] is True
    p_by_tag = {t["tag_name"]: t for t in prod_res["tags"]}
    assert p_by_tag["MainMotorRun"]["data_type"] == "Discrete"
    assert p_by_tag["TankLevel"]["data_type"] == "Floating_PT_32"
    assert p_by_tag["BatchNumber"]["data_type"] == "Signed_int_32"
    assert p_by_tag["RecipeCode"]["data_type"] == "ASCII_String"


def test_v2_ftp_address_book_string_id_and_aliases(tmp_path: Path) -> None:
    from cmore_ea9_programmer_mcp.cmore_xls_recipe import (
        generate_address_book_xls,
        parse_address_book_xls,
    )

    ftp_xls = tmp_path / "ftp_alias.xls"
    gen = generate_address_book_xls(
        [{"name": "LogSrv", "ip_address": "192.168.1.50", "path": "/logs", "id": "cmoreftp", "password": "pw"}],
        ftp_xls,
        book_type="ftp",
    )
    assert gen["ok"] is True
    parsed = parse_address_book_xls(ftp_xls)
    assert parsed["count"] == 1
    assert parsed["entries"][0]["FTPAddrID"] == 1.0
    assert parsed["entries"][0]["ServerName"] == "LogSrv"
    assert parsed["entries"][0]["ServerAddress"] == "192.168.1.50"
    assert parsed["entries"][0]["ID"] == "cmoreftp"


def test_v2_controller_screen_object_crud_and_simulator_mock(tmp_path: Path) -> None:
    cfg = ServerConfig(backup_root=str(tmp_path / "b"), audit_log_path=str(tmp_path / "a.jsonl"))
    safety = SafetyManager(cfg)
    backend = MockUIABackend()
    ctrl = CmoreController(cfg, safety, backend=backend)

    scr = ctrl.list_screens()
    assert scr["ok"] is True
    assert scr["count"] == 2

    objs = ctrl.list_screen_objects()
    assert objs["ok"] is True
    assert objs["count"] == 2
    assert objs["objects"][0]["name"] == "PushButton1"

    mod = ctrl.modify_screen_object("PushButton1", action="resize", x=30, y=50, width=140, height=64)
    assert mod["ok"] is True
    assert mod["geometry"] == {"ok": True, "left": 30, "top": 50, "width": 140, "height": 64}

    # Line Trend Graph with pens list passes pre-GUI validation without single tag_name
    trend_dry = ctrl.place_objects_batch(
        [{"type": "Line Trend Graph", "x": 40, "y": 80, "w": 360, "h": 220, "pens": [{"tag": "R10", "legend": "Temp"}]}],
        dry_run=True,
    )
    assert trend_dry["ok"] is True

    sim_set = ctrl.simulator_control("set_tag", tag_name="C0", value=1)
    assert sim_set["ok"] is True
    assert sim_set["after"]["value"] == "1"
    sim_stop = ctrl.simulator_control("stop")
    assert sim_stop["ok"] is True


def test_v22_patched_offline_generators_and_bridges(tmp_path: Path) -> None:
    # 1. Case-insensitive & PLC alias DataType normalization
    alias_tags = [
        {"protocol_id": 2510, "device_name": "DEV001", "tag_name": "T_Float", "data_type": "FLOAT_PT_32", "address": "R0"},
        {"protocol_id": 2510, "device_name": "DEV001", "tag_name": "T_Real", "data_type": "real", "address": "R1"},
        {"protocol_id": 0, "device_name": "<INTERNAL>", "tag_name": "T_Bool", "data_type": "BOOL"},
        {"protocol_id": 2510, "device_name": "DEV001", "tag_name": "T_Dint", "data_type": "DINT", "address": "D0"},
        {"protocol_id": 0, "device_name": "<INTERNAL>", "tag_name": "T_Str", "data_type": "STRING", "data_count": 24},
    ]
    v_res = validate_tags(alias_tags)
    assert v_res.valid is True
    parsed_aliases = parse_tag_csv(generate_tag_csv(alias_tags))
    assert [t.data_type for t in parsed_aliases] == [
        "Floating_PT_32",
        "Floating_PT_32",
        "Discrete",
        "Signed_int_32",
        "ASCII_String",
    ]

    # 2. Do-more Symbolic 2511 nickname starting with 'Timer...' must NOT be dropped as a schema row
    sym_timer_csv = "// NICKNAMES\nMyTimer.Acc,TimerAcc,SD,Accumulator\n"
    sym_timer = convert_domore_doc_csv_to_cmore_tags(sym_timer_csv, protocol_id=2511, device_name="BRX_SYM")
    assert sym_timer["converted_count"] == 1
    assert sym_timer["tags"][0]["tag_name"] == "TimerAcc"
    assert sym_timer["tags"][0]["address"] == "MyTimer.Acc"
    assert sym_timer["tags"][0]["data_type"] == "Signed_int_32"

    # 3. CLICK native 113 vs 1-origin 6-digit Modbus 211 translation
    click_csv = "Address,Nickname,Data Type\nX001,Start_PB,Bit\nDS1,Set_Temp,INT\nDF1,Flow_GPM,FLOAT\n"
    click_113 = convert_plc_tags_to_cmore(click_csv, plc_family="click", protocol_id=113, device_name="CLK_ETH")
    assert click_113["protocol_id"] == 113
    assert {t["tag_name"]: t["address"] for t in click_113["tags"]} == {
        "Start_PB": "X001",
        "Set_Temp": "DS1",
        "Flow_GPM": "DF1",
    }
    click_211 = convert_plc_tags_to_cmore(click_csv, plc_family="click", protocol_id=211, device_name="CLK_MB")
    assert click_211["protocol_id"] == 211
    assert {t["tag_name"]: t["address"] for t in click_211["tags"]} == {
        "Start_PB": "100001",
        "Set_Temp": "400001",
        "Flow_GPM": "428673",
    }

    # 4. Event XLS mode='all' lowercase action normalization & invalid action ValueError
    evt_xls = tmp_path / "evt_norm.xls"
    generate_event_xls(
        [
            {
                "name": "LowercaseActionEvt",
                "trigger_tag": "C1",
                "actions": [
                    {"action_type": "alarm", "message": "Fault!"},
                    {"action_type": "tag", "tag_name": "V10", "write_value": "5"},
                    {"action_type": "screen_change", "screen_change": 2},
                ],
            }
        ],
        evt_xls,
        mode="all",
    )
    p_evt = parse_event_xls(evt_xls)
    assert [a["action_type"] for a in p_evt["events"][0]["actions"]] == ["Alarm", "Tag", "ScreenChange"]

    with pytest.raises(ValueError, match="Unrecognized EA9 Event Manager action_type"):
        generate_event_xls(
            [{"name": "BadEvt", "tag": "C1", "actions": [{"action_type": "BogusAction"}]}],
            tmp_path / "bad_evt.xls",
            mode="all",
        )

    # Event CSV aliases & empty-tag fail-fast
    ecsv = generate_event_csv([{"name": "E1", "trigger_tag": "C0", "alarm_message": "Hi"}])
    assert "E1" in ecsv and "C0" in ecsv
    with pytest.raises(ValueError, match="requires a non-empty"):
        generate_event_csv([{"name": "NoTagEvt"}])

    # 5. Address Book ip/folder aliases & empty ServerAddress / MailAddress fail-fast
    ftp_xls = tmp_path / "ftp_ip_folder.xls"
    generate_address_book_xls(
        [{"name": "NAS", "ip": "10.0.0.25", "folder": "/exports", "username": "op", "password": "secret"}],
        ftp_xls,
        book_type="ftp",
    )
    p_ftp = parse_address_book_xls(ftp_xls)
    assert p_ftp["entries"][0]["ServerAddress"] == "10.0.0.25"
    assert p_ftp["entries"][0]["Path"] == "/exports"

    with pytest.raises(ValueError, match="requires a non-empty 'server_address'"):
        generate_address_book_xls([{"name": "BrokenFTP"}], tmp_path / "bad_ftp.xls", book_type="ftp")
    with pytest.raises(ValueError, match="requires a non-empty 'mail_address'"):
        generate_address_book_xls([{"name": "BrokenMail"}], tmp_path / "bad_mail.xls", book_type="mail")

    # 6. Recipe CSV positional row lists & case-insensitive dict keys
    rec_out = tmp_path / "pos_recipe.csv"
    generate_recipe_csv(
        columns=[{"tag_name": "BATCH_CODE", "data_type": "ASCII_String"}, {"tag_name": "SET_TEMP", "data_type": "U16"}],
        rows=[
            ["Lot_101", "NYLON-6", 420],
            {"name": "Lot_102", "values": {"batch_code": "PEEK", "set_temp": 510}},
        ],
        output_path=rec_out,
    )
    p_pos = parse_recipe_csv(rec_out)
    assert p_pos["row_count"] == 2
    assert p_pos["rows"][0] == {"name": "Lot_101", "values": {"BATCH_CODE": "NYLON-6", "SET_TEMP": 420}}
    assert p_pos["rows"][1] == {"name": "Lot_102", "values": {"BATCH_CODE": "PEEK", "SET_TEMP": 510}}

    # 7. Literal '\n' unescaping, Calendar -> 50231, and Screen Selector tagless validation
    assert escape_pywinauto_keys(r"START\nOVEN", multiline=True) == "START{ENTER}OVEN"
    assert CMORE_HMI_OBJECTS["Calendar"]["cmd_id"] == 50231
    assert 113 in CMORE_PROTOCOLS and 107 in CMORE_PROTOCOLS


def test_v22_safety_and_11_new_controller_tools_mock(tmp_path: Path) -> None:
    cfg = ServerConfig(
        backup_root=str(tmp_path / "b"),
        audit_log_path=str(tmp_path / "a.jsonl"),
        require_live_panel_confirmation=True,
    )
    safety = SafetyManager(cfg)
    backend = MockUIABackend()
    ctrl = CmoreController(cfg, safety, backend=backend)

    # panel.information is read-only; all 5 newly guarded panel commands must block without confirm_live_panel=True
    info_res = ctrl.run_menu_command("panel.information", confirm_live_panel=False, wait_for_dialog_seconds=0)
    assert info_res["ok"] is True
    for guarded_cmd in (
        "panel.change_ip_name",
        "panel.factory_reset",
        "panel.reset_web_server",
        "panel.web_server",
        "panel.ftp_server",
    ):
        with pytest.raises(SafetyViolationError):
            ctrl.run_menu_command(guarded_cmd, confirm_live_panel=False)

    # Screen Selector does not require a tag_name, while multi-tag Indicator Button accepts tag_name + indicator_tag
    dry = ctrl.place_objects_batch(
        [
            {"type": "Screen Selector", "x": 10, "y": 10, "w": 120, "h": 40},
            {"type": "Calendar", "x": 140, "y": 10, "w": 160, "h": 36},
            {"type": "Indicator Button", "x": 10, "y": 60, "w": 110, "h": 48, "tag": "C0", "indicator_tag": "C1"},
            {"type": "Text Entry", "x": 140, "y": 60, "w": 160, "h": 36, "string_tag": "BATCH_STR"},
        ],
        dry_run=True,
    )
    assert dry["ok"] is True and dry["object_count"] == 4

    # Partial modify_screen_object move (x, y only without width/height)
    mv = ctrl.modify_screen_object("PushButton1", action="move", x=88, y=144)
    assert mv["ok"] is True
    assert mv["geometry"]["left"] == 88 and mv["geometry"]["top"] == 144

    # Exercise all 11 new V2.2 controller tools against MockUIABackend
    pw = ctrl.configure_passwords([{"group": 1, "name": "Supervisor", "password": "2468"}])
    assert pw["ok"] is True

    plcs = ctrl.manage_plc_devices("list")
    assert plcs["ok"] is True and "DEV001" in plcs["devices"]

    langs = ctrl.configure_languages([{"slot": 2, "name": "Spanish"}])
    assert langs["ok"] is True

    clk = ctrl.configure_clock_and_protection(
        clock_source="internal",
        alarm_protection_enabled=True,
        alarm_protection_groups=[1],
        auto_save_enabled=True,
        auto_save_minutes=10,
    )
    assert clk["ok"] is True

    dlog = ctrl.configure_data_logging(alarm_save_to="SD1", add_header_row=True)
    assert dlog["ok"] is True

    rsheets = ctrl.manage_recipe_sheets("list")
    assert rsheets["ok"] is True

    insp = ctrl.inspect_screen_objects(include_geometry=True, panel_width=800, panel_height=600)
    assert insp["ok"] is True and insp["count"] == 2
    assert "x" in insp["objects"][0] and "overlap_count" in insp

    arr = ctrl.arrange_screen_objects("align_left", object_names=["PushButton1", "NumericDisplay1"])
    assert arr["ok"] is True

    libs = ctrl.manage_libraries("sound", action="list")
    assert libs["ok"] is True

    aud = ctrl.audit_project(check_geometry=True)
    assert aud["ok"] is True and "navigation_flow" in aud and "tag_audit" in aud

    cls = ctrl.close_project(save_changes=False, exit_app=False)
    assert cls["ok"] is True


def test_v23_zero_touch_regressions(tmp_path: Path) -> None:
    import cmore_ea9_programmer_mcp as pkg
    from cmore_ea9_programmer_mcp.server import HmiObjectPlacementInput

    assert pkg.__version__ == "2.5.0"

    # 1. Event XLS action aliases ('Beep', 'PopupMessage', 'Backlight Off')
    evt_v23 = tmp_path / "evt_v23.xls"
    generate_event_xls(
        [
            {
                "name": "AliasActionsEvt",
                "trigger_tag": "C1",
                "actions": [
                    {"action_type": "Beep"},
                    {"action_type": "PopupMessage", "text": "Check Guard Door"},
                    {"action_type": "Backlight Off"},
                ],
            }
        ],
        evt_v23,
        mode="all",
    )
    parsed_v23 = parse_event_xls(evt_v23)
    assert [a["action_type"] for a in parsed_v23["events"][0]["actions"]] == [
        "Sound",
        "MessageBox",
        "Backlight",
    ]

    # 2. HmiObjectPlacementInput JSON schema exposes rich zero-touch placement fields
    props = HmiObjectPlacementInput.model_json_schema()["properties"]
    for expected_prop in (
        "target_screen",
        "mode",
        "recipe_sheet",
        "log_data",
        "scale_min",
        "scale_max",
        "language_number",
    ):
        assert expected_prop in props

    # 3. Upfront <= 8-char EA9 PLC device name validation
    cfg = ServerConfig(backup_root=str(tmp_path / "b"), audit_log_path=str(tmp_path / "a.jsonl"))
    ctrl = CmoreController(cfg, SafetyManager(cfg), backend=MockUIABackend())
    with pytest.raises(ValueError, match="<= 8 characters"):
        ctrl.manage_plc_devices("rename", device_name="DEV001", new_name="TOO_LONG_9")
    with pytest.raises(ValueError, match="<= 8 characters"):
        ctrl.manage_plc_devices("add", device_name="DEV_9CHAR")


def test_v24_section4_tools_and_l5k_bridge(tmp_path: Path) -> None:
    from cmore_ea9_programmer_mcp.server import HmiObjectPlacementInput

    # 1. Allen-Bradley Studio 5000 .L5K bridge (UDT + custom StringFamily + TIMER + Array + ALIAS + Program tags)
    l5k_sample = """
    CONTROLLER DemoLogix (ProcessorType := "1769-L33ER")
        DATATYPE STR_24 (FamilyType := StringFamily)
            DINT LEN;
            SINT DATA[24];
        END_DATATYPE
        DATATYPE UDT_Motor
            BIT Running ZZZZZZZZZZ0 : 0;
            REAL Speed_RPM;
        END_DATATYPE
        TAG
            Line_Motor : UDT_Motor;
            Lot_Code : STR_24;
            Zone_Temps : REAL[3];
            Base_EStop : BOOL := 1;
            EStop_Alias OF Base_EStop;
            Start_IO_Alias OF Local:1:I.Data.0;
        END_TAG
        PROGRAM MainProgram
            TAG
                Bake_Timer : TIMER;
            END_TAG
        END_PROGRAM
    END_CONTROLLER
    """
    l5k_csv_out = tmp_path / "ab_l5k_tags.csv"
    res_l5k = convert_l5k_tags_to_cmore(
        l5k_sample,
        device_name="AB_CLX",
        protocol_id=409,
        output_csv_path=l5k_csv_out,
    )
    assert res_l5k["ok"] is True
    assert res_l5k["source_format"] == "l5k"
    assert res_l5k["udt_count"] == 1
    assert res_l5k["custom_string_types"] == {"STR_24": 24}
    assert l5k_csv_out.is_file()
    by_addr = {t["address"]: t for t in res_l5k["tags"]}
    assert by_addr["Line_Motor.Running"]["data_type"] == "Discrete"
    assert by_addr["Line_Motor.Speed_RPM"]["data_type"] == "Floating_PT_32"
    assert by_addr["Lot_Code"]["data_type"] == "ASCII_String"
    assert by_addr["Lot_Code"]["data_count"] == 24
    assert by_addr["Zone_Temps[2]"]["data_type"] == "Floating_PT_32"
    assert by_addr["EStop_Alias"]["data_type"] == "Discrete"
    assert by_addr["Start_IO_Alias"]["data_type"] == "Discrete"
    assert by_addr["Program:MainProgram.Bake_Timer.ACC"]["data_type"] == "Signed_int_32"
    assert by_addr["Program:MainProgram.Bake_Timer.DN"]["data_type"] == "Discrete"

    # 2. Studio 5000 .L5X XML format
    l5x_sample = """<?xml version="1.0" encoding="UTF-8"?>
    <RSLogix5000Content SchemaRevision="1.0">
      <Controller Name="CompactCell">
        <DataTypes>
          <DataType Name="STR_16" Family="StringFamily" Class="User">
            <Members>
              <Member Name="LEN" DataType="DINT" Dimension="0" Hidden="false"/>
              <Member Name="DATA" DataType="SINT" Dimension="16" Hidden="false"/>
            </Members>
          </DataType>
        </DataTypes>
        <Tags>
          <Tag Name="Recipe_ID" TagType="Base" DataType="STR_16"/>
          <Tag Name="Press_Force" TagType="Base" DataType="REAL"/>
        </Tags>
        <Programs>
          <Program Name="CellProg">
            <Tags>
              <Tag Name="Part_Counter" TagType="Base" DataType="COUNTER"/>
            </Tags>
          </Program>
        </Programs>
      </Controller>
    </RSLogix5000Content>
    """
    res_l5x = convert_l5k_tags_to_cmore(l5x_sample, device_name="AB_L5X", protocol_id=409)
    assert res_l5x["ok"] is True
    assert res_l5x["source_format"] == "l5x"
    l5x_addrs = {t["address"]: t for t in res_l5x["tags"]}
    assert l5x_addrs["Recipe_ID"]["data_count"] == 16
    assert l5x_addrs["Press_Force"]["data_type"] == "Floating_PT_32"
    assert l5x_addrs["Program:CellProg.Part_Counter.ACC"]["data_type"] == "Signed_int_32"

    # 3. RSLogix 5000 Tag CSV & Micro800 CCW CSV (Protocol 415)
    rslogix_csv = (
        "remark,CSV-Import-Export\n"
        "0.3\n"
        "TYPE,SCOPE,NAME,DESCRIPTION,DATATYPE,SPECIFIER,ATTRIBUTES\n"
        "TAG,,Tank_Level,Main Tank,REAL,,\n"
        "TAG,FillProg,Valve_Open,Inlet Valve,BOOL,,\n"
    )
    res_rcsv = convert_l5k_tags_to_cmore(rslogix_csv, protocol_id=409, device_name="AB_CSV")
    assert res_rcsv["ok"] is True and res_rcsv["converted_count"] == 2
    assert {t["address"] for t in res_rcsv["tags"]} == {"Tank_Level", "Program:FillProg.Valve_Open"}

    m800_csv = "Variable Name,Data Type,Dimension\nPump_Enable,BOOL,\nHeater_KW,REAL[0..1],\n"
    res_m800 = convert_l5k_tags_to_cmore(m800_csv, protocol_id=415, device_name="M850")
    assert res_m800["ok"] is True and res_m800["source_format"] == "micro800_csv"
    assert {t["address"] for t in res_m800["tags"]} == {"Pump_Enable", "Heater_KW[0]", "Heater_KW[1]"}

    # 4. Extended V2.4 HmiObjectPlacementInput JSON Schema properties
    props = HmiObjectPlacementInput.model_json_schema()["properties"]
    for v24_prop in (
        "bar_color",
        "entry_min",
        "entry_max",
        "prefix",
        "suffix",
        "header_label",
        "screens",
        "select_all_screens",
        "selector_type",
        "key_text",
        "x_tag",
        "y_tag",
        "rotation_tag",
        "rollover",
        "high_alarm",
        "low_alarm",
        "alarm_low_color",
        "alarm_high_color",
        "top_left_color",
        "bottom_right_color",
    ):
        assert v24_prop in props

    # 5. Exercise all new V2.4 CmoreController methods & enhancements against MockUIABackend
    cfg = ServerConfig(backup_root=str(tmp_path / "b"), audit_log_path=str(tmp_path / "a.jsonl"))
    backend = MockUIABackend()
    ctrl = CmoreController(cfg, SafetyManager(cfg), backend=backend)

    # 5a. inspect_object_properties
    obj_p = ctrl.inspect_object_properties("PushButton1")
    assert obj_p["ok"] is True
    assert obj_p["object_name"] == "PushButton1"
    assert obj_p["properties"]["primary_tag"] == "C0"
    assert obj_p["geometry"]["width"] == 120

    # 5b. manage_tags CRUD (list, add, rename, delete, delete_unused)
    t_list = ctrl.manage_tags("list")
    assert t_list["ok"] is True and t_list["count"] == 2
    t_add = ctrl.manage_tags("add", tag_name="NEW_SPEED", data_type="REAL")
    assert t_add["ok"] is True and t_add["tag"]["data_type"] == "Floating_PT_32"
    t_ren = ctrl.manage_tags("rename", tag_name="NEW_SPEED", new_name="LINE_SPEED_RPM")
    assert t_ren["ok"] is True and t_ren["tag"]["tag_name"] == "LINE_SPEED_RPM"
    t_del = ctrl.manage_tags("delete", tag_name="LINE_SPEED_RPM")
    assert t_del["ok"] is True
    t_unused = ctrl.manage_tags("delete_unused")
    assert t_unused["ok"] is True and "OLD_SPARE" in t_unused["deleted"]

    # 5c. inspect_cross_reference_and_flow
    xref = ctrl.inspect_cross_reference_and_flow()
    assert xref["ok"] is True
    assert "C0" in xref["tag_cross_reference"]
    assert "navigation_graph" in xref and "orphan_screens" in xref["navigation_graph"]

    # 5d. save_protected_project (40292)
    prot_out = tmp_path / "oem_protected.eap9"
    prot_res = ctrl.save_protected_project(str(prot_out))
    assert prot_res["ok"] is True
    assert prot_out.is_file()

    # 5e. configure_custom_keypad (40403)
    kp_res = ctrl.configure_custom_keypad("list")
    assert kp_res["ok"] is True and kp_res["keypad_count"] == 12

    # 5f. Dual-Ethernet Port 2 (EA-ECOM) in configure_panel_network
    net_res = ctrl.configure_panel_network(
        ethernet_port=2,
        use_dhcp=False,
        ip_address="192.168.20.55",
        subnet_mask="255.255.255.0",
    )
    assert net_res["ok"] is True
    assert "port2_ip_address:192.168.20.55" in net_res["applied"]

    # 5g. Simulator enter_password & ack_alarm
    sim_pw = ctrl.simulator_control("enter_password", pin="1234")
    assert sim_pw["ok"] is True and sim_pw["unlocked"] is True
    sim_ack = ctrl.simulator_control("ack_alarm")
    assert sim_ack["ok"] is True


def test_v25_zero_touch_live_verification_fixes(tmp_path: Path) -> None:
    import xlwt

    from cmore_ea9_programmer_mcp.cmore_xls_recipe import parse_language_xls, update_language_xls

    # 1. Custom-named QR widget ('QR_ASSET') factory URL sanitization & Text -> EmbeddedDataArray propagation
    src_lang = tmp_path / "lang_qr_custom.xls"
    wb = xlwt.Workbook()
    ws = wb.add_sheet("Lang")
    headers = [
        "Key1",
        "Key2",
        "Key3",
        "Language1",
        "Language2",
        "Language3",
        "Language4",
        "Language5",
        "Language6",
        "Language7",
        "Language8",
        "Language9",
        "Key4",
    ]
    for c_idx, h in enumerate(headers):
        ws.write(0, c_idx, h)
    ws.write(1, 0, "***** DO NOT MODIFY *****")
    factory_url = "https://www.automationdirect.com/adc/Home/Home"
    rows_data = [
        ["Dashboard", "HDR_TITLE", "Text", "MAIN DASHBOARD", "STATIC TEXT", *([""] * 7), "0000000001"],
        ["Dashboard", "CUSTOM_QR_BADGE", "LabelText", "QR", "QR", *(["QR"] * 7), "0000000002"],
        ["Dashboard", "CUSTOM_QR_BADGE", "Text", "https://plant.local/ext1", *([factory_url] * 8), "0000000003"],
        ["Dashboard", "CUSTOM_QR_BADGE", "EmbeddedDataArray", "https://plant.local/ext1", *([factory_url] * 8), "0000000004|0"],
    ]
    for r_idx, row in enumerate(rows_data, start=2):
        for c_idx, val in enumerate(row):
            ws.write(r_idx, c_idx, val)
    wb.save(str(src_lang))

    out_lang = tmp_path / "lang_qr_sanitized.xls"
    upd = update_language_xls(
        src_lang,
        translations=[{"Key4": "0000000001", "Language2": "PANEL PRINCIPAL"}],
        output_xls_path=out_lang,
    )
    assert upd["ok"] is True
    assert upd["updated_rows"] == 1
    parsed = parse_language_xls(out_lang)
    by_k4 = {r["Key4"]: r for r in parsed["records"]}
    assert by_k4["0000000001"]["Language2"] == "PANEL PRINCIPAL"
    # Both Text and EmbeddedDataArray rows on custom-named QR object must auto-sanitize Language2..9!
    for qr_k4 in ("0000000003", "0000000004|0"):
        for lang_i in range(2, 10):
            assert by_k4[qr_k4][f"Language{lang_i}"] == "https://plant.local/ext1"

    # Explicit (Key1, Key2, 'Text') translation on QR object also propagates to EmbeddedDataArray rows
    out_lang2 = tmp_path / "lang_qr_explicit.xls"
    update_language_xls(
        out_lang,
        translations=[
            {
                "Key1": "Dashboard",
                "Key2": "CUSTOM_QR_BADGE",
                "Key3": "Text",
                "Language2": "https://plant.local/es",
            }
        ],
        output_xls_path=out_lang2,
    )
    parsed2 = parse_language_xls(out_lang2)
    by_k4_2 = {r["Key4"]: r for r in parsed2["records"]}
    assert by_k4_2["0000000003"]["Language2"] == "https://plant.local/es"
    assert by_k4_2["0000000004|0"]["Language2"] == "https://plant.local/es"

    # 2. Controller: arrange_screen_objects via Object Layer List multi-select & raw import_language_edit QR staging
    cfg = ServerConfig(backup_root=str(tmp_path / "b"), audit_log_path=str(tmp_path / "a.jsonl"))
    backend = MockUIABackend()
    ctrl = CmoreController(cfg, SafetyManager(cfg), backend=backend)

    arr_ok = ctrl.arrange_screen_objects("align_top", object_names=["PushButton1", "NumericDisplay1"])
    assert arr_ok["ok"] is True
    assert arr_ok["selected_objects"] == ["PushButton1", "NumericDisplay1"]

    arr_missing = ctrl.arrange_screen_objects("align_top", object_names=["PushButton1", "DoesNotExist"])
    assert arr_missing["ok"] is False
    assert "DoesNotExist" in arr_missing["error"]

    imp_raw = ctrl.import_language_edit(str(src_lang))
    assert imp_raw["ok"] is True
    assert imp_raw.get("qr_factory_url_sanitized") is True
    assert imp_raw["xls_path"] == str(src_lang)



