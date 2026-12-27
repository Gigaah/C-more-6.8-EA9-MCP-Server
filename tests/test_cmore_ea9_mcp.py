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

    assert len(tools) == 74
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
