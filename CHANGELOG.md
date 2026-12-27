# Changelog

All notable changes to `cmore-ea9-programmer-mcp` are documented in this file.

## [2.5.0] - 2026-12-27

### Fixed
- **100% Zero-Touch Live Verification Hardening Across All `91 / 91` Tools (`EA-PGM.exe` `v6.81.0.0` & `EA-Run.exe` on Windows 11 4K `250%` HiDPI)**:
  - **3x Faster `.NET WinForms` Dialog Readback & Full-Project Cross-Reference (`cmore_inspect_cross_reference_and_flow`, `cmore_inspect_object_properties`)**:
    - Replaced recursive pywinauto UIA COM tree walks in `read_ea9_object_dialog` with direct Win32 `WM_GETCONTROLNAME` child-HWND scanning (`~100 ms`/tab vs `~1.4 s`/tab), direct `button_Cancel` HWND dismissal, and deterministic `TabPage` child-count readiness polling (ensuring 16-pen `Line Trend Graph` `"Pen"` tabs finish instantiating all ~400 controls before readback).
    - Skipped pure static non-tag/non-navigation objects (`Line`, `Rectangle`, `Circle`, `Triangle`, `Frame`, `Static Bitmap`, `QR`) and `"Password"` tab switches during `cmore_inspect_cross_reference_and_flow`, cutting 40+ object multi-screen cross-reference scans from `>180 s` down to `<60 s`, and wired `export_event_manager`'s `exported_path` into `event_count_scanned`.
    - Added automatic `Property List` focus commit + single `edit.edit_object` (`40179`) retry in `cmore_inspect_object_properties` when called immediately after `Property List` inline cell edits.
  - **Scroll- & Pane-Occlusion-Proof Subset Multi-Selection (`cmore_arrange_screen_objects`)**:
    - Added `select_multiple_objects_via_layer_list` targeting EA9's docked `Object Layer List` (`SysListView32` `cid=40464` with `LVM_ENSUREVISIBLE` + 250% HiDPI `ListItem` bounding-box clicks offset past the Eye/Hide and Padlock/Lock columns) so named `object_names` below the visible canvas scroll viewport or behind docked panes multi-select and align accurately in `<0.4 s`.
  - **`Radio Button` (`cmd_id: 50012`) Word & Discrete Tag Binding (`cmore_place_objects_batch`, `cmore_modify_screen_object`)**:
    - Added explicit `uiTagControl1..uiTagControl16` (no underscore) tag binding support for `EARadioButton.dll` across both `radioButton_TagAssign_Word` (`tag_name`) and `radioButton_TagAssign_Discrete` (`step_tags`), broadened dynamic tag container matching to `uiTagControl*`, and mapped `tags["1"]` into `primary_tag` readback.
  - **Custom-Named `QR` Widget `Language Edit` `.XLS` Auto-Sanitization & Stdio Hygiene (`cmore_update_language_xls`, `cmore_import_language_edit`)**:
    - Detects all `QR` widgets regardless of custom `object_name` (via `Key3='LabelText'`, `Language1='QR'` rows as well as `QR*` names), automatically replaces EA9 v6.81's 46-char factory URL (`https://www.automationdirect.com/adc/Home/Home`) in `Language2..Language9` across all 256 `Text` + `EmbeddedDataArray` rows when `len(Language1) <= 45`, propagates explicit `(Key1, Key2, 'Text')` QR translations across `EmbeddedDataArray`, auto-stages raw `.XLS` imports in `cmore_import_language_edit`, and redirects `xlrd` OLE2 warnings away from `stdout` for strict MCP stdio JSON-RPC safety.
- **Single-File Windows 11 Self-Extracting Installer (`V2.5`)**: `dist/C-more-6.8-EA9-MCP-InstallerV2.5.cmd` and `dist/C-more-6.8-EA9-MCP-InstallerV2.5-Revision-Notes--And-SHA256-Hashes.txt`.

## [2.4.0] - 2026-12-27

### Added
- **6 New Zero-Touch Tools & 3 Major Subsystem Enhancements (`85` -> `91` Tools, Live-Verified on `EA-PGM.exe` `v6.81.0.0` & `EA-Run.exe` on Windows 11 4K `250%` HiDPI)**:
  - `cmore_inspect_object_properties`: Non-mutating readback of any existing HMI object's dialog (`40179`) across `General`, `Pen`, `Screen`, `Move`, `Rotation`, `Option`, and `Password` tabs (bound PLC tag dictionary, action mode, `target_screen`, `popup_screen`, `selectable_screens`, `trend_pens`, captions, numeric spinners, checkboxes, radio selections, password groups, and 1px geometry) with clean `Cancel` dismissal.
  - `cmore_manage_tags`: Direct live CRUD (`list`, `add`, `edit`, `rename`, `delete`, `delete_unused`) inside `Database -> Tag Name Database` (`40396`), including in-place tag renames that automatically propagate across all bound HMI screen objects and events without breaking references.
  - `cmore_inspect_cross_reference_and_flow`: Builds a structured per-tag cross-reference map (`TagName -> [{source, screen_number, object_name, object_type, property}]` across screen objects and Event Manager `.XLS` triggers/actions) plus a directed screen navigation flow graph (`Background Screen`, `Screen Change Pushbutton`, `Popup Window Frame`, `Screen Selector`, and Event `ScreenChange` edges) with BFS `reachable_screens`, `orphan_screens`, and `broken_screen_targets` detection.
  - `cmore_save_protected_project`: Automates `File -> Save Project As Protected Copy...` (`40292`) two-stage warning confirmation (`#32770` `&Yes` `cid=6`) + `"Save Copy As"` file dialog + `"Confirm Save As"` overwrite handling with pre-overwrite safety backup.
  - `cmore_configure_custom_keypad`: Automates `Database -> Define Keypad` (`40403`) to list, select, inspect, or customize EA9's 12 virtual keypads (`#11000..#11005` `EA9 System Default 0..5` & `#11400..#11405` `Classic Default 0..5`) and return cleanly to standard HMI screen navigation mode.
  - `cmore_convert_l5k_tags`: Offline Allen-Bradley / Rockwell Studio 5000 / RSLogix 5000 (`.L5K`, `.L5X` XML, Tag CSV) and Connected Components Workbench Micro800 CSV tag converter bridge for EA9 EtherNet/IP & Serial drivers (`409` Control/CompactLogix, `415` Micro800 Ethernet, `413` Micro800 Serial), supporting custom `DATATYPE` UDTs, custom `StringFamily` strings, `TIMER`/`COUNTER`/`CONTROL`/`PID` member expansion, 1D arrays, `ALIAS` resolution, and `Program:<Prog>.<Tag>` scoping.
  - **Extended Widget Dialog Coverage (`cmore_place_objects_batch` & `cmore_modify_screen_object`)**: Full zero-touch dialog automation and `HmiObjectPlacementInput` schema fields (+36 fields) for `Analog Meter` (`scale_min`/`scale_max` + `Alarm Band` low/high ranges & colors), `Bar/Circle Meter` (`bar_color`), `Slider`, `Numeric Entry` (`entry_min`/`entry_max`, `prefix`, `suffix`/`units`, `header_label`), `Radio Button`, `Step Switch`, `Tri-State Switch`, `Thumbwheel` (`digits`, `rollover`), `Screen Selector` (`screens`, `select_all_screens`, `selector_type`), `Key Button` (`key_text`, `control_key`, `system_key`), `Multi-State Bitmap`, `Animation Bitmap` (`x_tag`, `y_tag`, `rotation_tag`), `Frame` (`top_left_color`, `bottom_right_color`), and `Set Language` (`language_slot`).
  - **Dual-Ethernet Port 2 (`EA-ECOM`) Support (`cmore_configure_panel_network`)**: Added `ethernet_port` (`1` or `2`) plus simultaneous `port2_use_dhcp`, `port2_ip_address`, and `port2_subnet_mask` parameters automating EA9's `EA-ECOM` tab (`checkBox_ECOM_SaveSetting`, `radioButton_ECOM_DHCP`, `radioButton_ECOM_UseFollowingIP`, `textBox_ECOM_IP`, `textBox_ECOM_Subnet`) on dual-NIC panels (`EA9-T10WCL`, `EA9-T12CL`, `EA9-T15CL`).
  - **Simulator Password Touch-Keypad & Alarm Acknowledge (`cmore_simulator_control`)**: Added `action="enter_password"` (`pin` typed via relative touch coordinates on `EA-Run.exe`'s childless `"Enter Security Code"` keypad: `CLR`, `0..9`, `ENT`) and `action="ack_alarm"`.

### Fixed
- **Digits-Only `uiNumericTextBox_Static` PIN Entry (`cmore_configure_passwords`)**: Replaced `{END}{SPACE}{BACKSPACE}` (where ignored `{SPACE}` backspaced the trailing digit of static PINs) with `{HOME}+{END}<pin>{TAB}` so multi-digit static passwords save exact digits and unlock `EA-Run.exe` on the first try.
- **Scrolled/Clipped WinForms `TextBox` Setter & Safe `Screen Selector` Pruning (`win_uia.py`)**: Replaced physical click + `{SPACE}` keystrokes on HWND-backed `TextBox` controls with pure `WM_SETTEXT` + `EN_CHANGE` (`0x0300`) `WM_COMMAND` notification so scrolled-off fields never click non-focusable preview panes or trigger focused `button_OK` prematurely, and replaced `button_DeleteAll` on `Screen Selector` with safe one-by-one `button_Delete` pruning (preventing native `EAScreenSelector.dll` 0-screen divide-by-zero crashes).
- **Sub-2s `Tag Name Database` (`40396`) Button Dispatch & 4K DPI Row Selection (`cmore_manage_tags`)**: Bypassed UIA tree walks over 1,000+ `listView_Tag` `DataItem` cells via direct Win32 child HWND enumeration (`_enum_hwnd_controls`) and switched row selection to DPI-exact UIA `ListItem.rectangle()` coordinates.
- **Single-File Windows 11 Self-Extracting Installer (`V2.4`)**: `dist/C-more-6.8-EA9-MCP-InstallerV2.4.cmd` and `dist/C-more-6.8-EA9-MCP-InstallerV2.4-Revision-Notes--And-SHA256-Hashes.txt`.

## [2.3.0] - 2026-12-27

### Fixed
- **100% Zero-Touch Live Verification Hardening Across All `85 / 85` Tools (`EA-PGM.exe` `v6.81.0.0` & `EA-Run.exe` on Windows 11 4K `250%` HiDPI)**:
  - **Interactive Simulator Tiling, Value-Cell Targeting & Cross-Process Screen Switching (`cmore_launch_simulator`, `cmore_simulator_control`)**:
    - `cmore_launch_simulator` now waits for the secondary `#32770` `Simulation` Tag/Screen List control window to spawn before tiling and repositions `EA9-Run` + `Simulation` non-overlapping side-by-side even on 4K `250%` displays where a centered `EA9-Run` canvas exceeds remaining side margin (`window_layout.tiled: true`).
    - `cmore_simulator_control(action="set_tag")` auto-tiles windows, scrolls horizontal/vertical `SysListView32` (`cid=1005`) viewports so clicks land strictly inside the 4th `Value` subitem cell (never on the vertical scrollbar), handles Discrete double-click toggling idempotently alongside Numeric/ASCII `Edit` (`cid=1007`) entry, and verifies `after.value` against the requested value instead of unconditionally returning `ok: true`.
    - `cmore_simulator_control(action="switch_screen")` replaces unmarshaled cross-process `LB_GETITEMRECT` pointers with cross-process UIA `ListItem` bounding-box double-clicks on `Screen List` (`cid=1008`), verifies `selected: true` readback, and detects runtime password prompts (`password_prompt_open`).
  - **Selective & Full `Import Project Data` Automation (`cmore_import_project_data`)**:
    - Added `select_all: bool = True`, `screen_numbers: list[int] | None = None`, and `databases: list[str] | None = None` parameters.
    - Automates `Screen Data` (`cid=1444`), Win32 multi-select `ListBox` (`cid=1308`) `LB_SETSEL` (`0x0185`) clearing/selection (`1225`/`1226`), and Database checkboxes (`1708` Tag Name, `1709` Message, `1710` Event, `1711` Address Book, `1714` Recipe, `1291` Log Manager, `1445` Define Keypad), confirming overwrite popups zero-touch.
  - **`Save Project As` Overwrite Confirmation (`cmore_save_project`)**: Automatically detects and confirms Win32 `#32770` `"Confirm Save As"` (`Yes`) when saving onto an existing `.eap9` path instead of leaving a modal dialog open.
  - **PLC Device In-Place Rename & `<= 8`-Char Validation (`cmore_manage_plc_devices`)**: Automates `Panel Manager` (`SysTreeView32` `cid=1002`) right-click -> `Rename` (`r`) -> in-place label `Edit` (`cid=0`) commit in both `action="rename"` and `action="configure"`, enforces EA9's 8-character device-name limit upfront with a clear `ValueError`, and verifies the renamed node in `tree_nodes`.
  - **Locale Normalization & Guaranteed Modal Cleanup on Error (`cmore_configure_languages`, `cmore_configure_passwords`)**: Normalizes regional locale strings (e.g. `"English (United States)"` -> `"English"`, `"Spanish (Mexico)"` -> `"Spanish"`) and wraps WinForms modal sessions in `try...except` dialog cleanup so invalid inputs never leave `EA-PGM.exe` blocked behind an open modal.
  - **WinForms `"Import Library"` Automation & Clean `Screen Library` Inventory (`cmore_manage_libraries`)**:
    - Automates EA9 v6.81's WinForms `Import Library` (`40370`) folder selection, `Select Library` tree targeting, `File List` row selection, and `Import` confirmation (with `User Sound` / `User Graphic` / `User Object` raw asset copy fallback for `.wav`/`.bmp`/`.olb9` files).
    - Scopes `library_type="screen", action="list"` strictly to `Screen Library` template `SysListView32` (`cid=1715`), excluding `Project Screen List` (`cid=116`) and category filter (`cid=1714`).
  - **`Line Trend Graph` `Save Log Data`, `Set Language` Slot & `Frame` Styling (`cmore_place_objects_batch`, `cmore_modify_screen_object`)**:
    - Enables `Option`-tab `checkBox_SaveLogData` (`Save Log Data` + default `textBox_LogFileName`) when `log_data=True` is set either top-level or on any pen dict, and works during standalone `cmore_modify_screen_object(action="edit")` calls without re-passing `pens`.
    - Wires `language_number` (`1..9`) on `Set Language` (`comboBox_PanelLanguage`) and `fill_color`/`line_color` on `Frame` (`uiColorPalette_InteriorColor` / `uiColorPalette_OutlineColor`).
  - **WinForms `"Close"` Button Clicks & Safe Pre-Close Dialog Cancellation (`cmore_ui_action`, `cmore_close_project`)**:
    - Checks parent HWND class for `WindowsForms10` in `click_control` so WinForms modal `"Close"` buttons always use physical screen-click activation rather than no-op UIA `InvokePattern.Invoke()`.
    - `cmore_close_project` cancels unrelated pre-existing modals (such as `"Communication Config"`) via `Cancel`/`Close`/`WM_CLOSE` rather than clicking `OK` in a loop, reserving `Yes`/`No` strictly for `"Save changes"` prompts.
  - **Long-Session COM/UIA Pointer Stability & Process Group Isolation (`win_uia.py`)**: Deterministically clears transient UIA element caches and runs `gc.collect()` on the STA thread after `inspect_controls` and `configure_ea9_object_dialog`, and spawns child processes with `CREATE_NEW_PROCESS_GROUP`.
  - **Complete `HmiObjectPlacementInput` Schema Exposure (`35+` Properties), Event Action Aliases & V2.3 Prompts (`server.py`, `cmore_xls_recipe.py`)**:
    - Exposed all `45+` supported object placement properties (`object_name`, `mode`, `target_screen`, `popup_screen`, `title_text`, `modal`, `language_number`, `read_tag`, `write_tag`, `open_tag`, `close_tag`, `sp_tag`, `pv_tag`, `output_tag`, `mode_tag`, `alarm_tag`, `total_digits`, `fractional_digits`, `leading_zeros`, `alignment`, `display_frame`, `transparent`, `line_width`, `off_image_path`, `on_image_path`, `scale_min`, `scale_max`, `log_data`, `recipe_sheet`, `qr_text`, `error_level`, `qr_version`, `show_confirm_buttons`, etc.) in MCP JSON Schema.
    - Added `'Beep'` -> `'Sound'`, `'PopupMessage'` -> `'MessageBox'`, and `'Backlight Off'` -> `'Backlight'` aliases in `cmore_generate_event_xls` and updated all 3 `@mcp.prompt()` workflows to BIFF8 `.XLS` & atomic `cmore_create_project`.
- **Single-File Windows 11 Self-Extracting Installer (`V2.3`)**: `dist/C-more-6.8-EA9-MCP-InstallerV2.3.cmd` and `dist/C-more-6.8-EA9-MCP-InstallerV2.3-Revision-Notes--And-SHA256-Hashes.txt`.

## [2.2.0] - 2026-12-27

### Added
- **11 New Zero-Touch Subsystems (`74` -> `85` Tools, Live-Verified on `EA-PGM.exe` `v6.81.0.0` & `EA-Run.exe`)**:
  - `cmore_configure_passwords`: Automates `Setup -> Configure Password` (`40406`) for Password Groups `1..8` (static numeric PIN or dynamic PLC Tag) with full group readback.
  - `cmore_manage_plc_devices`: Lists, adds (`DEV002+` on Ethernet or `COM Port1..3` Serial), configures (protocol, IP/port, poll time, baud/parity/stop bits/station), renames, or deletes PLC devices in `Panel Manager` (`40404`).
  - `cmore_configure_languages`: Automates `Setup -> Language` (`40407`) for Language Slots `1..9` (`name`, `system_language`, `font`) plus startup `default_language`.
  - `cmore_configure_clock_and_protection`: Automates `Setup -> Clock Source` (`40248`), `Setup -> Alarm Log Protection` (`40408`), and `File -> Auto Save and Backup` (`40551`).
  - `cmore_configure_data_logging`: Automates `Panel Manager` (`40404`: Alarm/Message/Capture `SD1`/`SD2`/`USB` + Header Row) and `Database -> Log Manager` (`40635`).
  - `cmore_manage_recipe_sheets`: Lists, deletes, and renames Recipe Sheets in `Database -> Recipe` (`40401`).
  - `cmore_inspect_screen_objects`: Reads 1-pixel bounding-box geometry (`x`, `y`, `width`, `height`, `right`, `bottom`) from EA9's docked `Property List` and reports foreground widget overlaps & out-of-bounds coordinates.
  - `cmore_arrange_screen_objects`: Multi-selects objects and executes alignment (`align_left`/`right`/`top`/`bottom`/`center`/`middle`), distribution, size matching (`same_size`/`same_width`/`same_height`), `group`/`ungroup`, z-order, or `copy_to_screen`.
  - `cmore_manage_libraries`: Lists, imports, exports, and places items from EA9's `sound` (`40254`), `graphic` (`40253`), `object` (`40252`), and `screen` (`40251`) libraries.
  - `cmore_audit_project`: Runs a structured project validation & navigation flow audit (7-column screen table, startup/background dependencies, broken references, unused user tags, runtime memory, and optional screen overlap scan).
  - `cmore_close_project`: Cleanly closes the active `.eap9` project (`40363`) or exits `EA-PGM.exe` (`57665`), optionally stopping `EA-Run.exe` and handling `"Save changes?"` dialogs zero-touch.
- **Rich Typed MCP Item Schemas**: Replaced opaque `items: {"type": "object"}` across all dict-array tools with typed Pydantic `BaseModel` schemas (`extra="allow"`) documenting every field and alias on turn 1.
- **Native CLICK PLC Protocols (`113` & `107`)**: Added `113` (`AutomationDirect CLICK Ethernet`) and `107` (`AutomationDirect CLICK Serial`) to `CMORE_PROTOCOLS`.

### Fixed
- **Deterministic `cmore_set_grid_options` on MFC `CMFCToolBar`**: Replaces broken Win32 `GetMenu(hwnd) == 0` checks with live `View` Toolbar (`cid=269`) Office2007 checked-button pixel state readback for `Display Grid` (`40193`) and `Snap Objects to Grid` (`40194`).
- **Project-Wide Tag Inventory & `with_unused=True` Export Default**: `cmore_get_project_diagnostics` now reads project-wide `Tag Name Database` (`40396`) tag counts (`plc_tags`, `internal_tags`, `system_tags`, `used`/`unused`) alongside active-screen `Tag Cross Reference` (`40395`), and `cmore_export_tag_database` defaults to `with_unused=True`.
- **Mixed `<INTERNAL>` + PLC Tag Import**: `cmore_import_tag_database` selects `radioButton_Device_All` (`Use Devices in File`) whenever a CSV mixes `<INTERNAL>` and PLC tags (with automatic temporary CSV remap if `device_name` overrides the file's PLC device).
- **PLC Tag Bridge & Offline Generator Hardening**:
  - Case-insensitive `normalize_cmore_data_type()` across `generate_tag_csv` & `validate_tags` (accepting `FLOAT_PT_32`, `REAL`, `BOOL`, `DINT`, `INT`, `WORD`, `STRING`, etc.).
  - Fixed Do-more Symbolic (`2511`/`2501`) nickname preservation when nicknames start with type prefixes (e.g. `"TimerAcc"`).
  - Automatic CLICK -> 6-digit 1-origin Modbus (`100001`, `400001`, `428673`, etc.) translation when `protocol_id in (200, 211)`.
  - Case-insensitive Event XLS `mode='all'` action types + `ValueError` on unknown action types, FTP/Mail Address Book `ip`/`folder` aliases + non-empty address validation, and Recipe CSV positional row lists & case-insensitive tag keys.
- **Screen Management, Keypad Mode Recovery, Multi-Tag/Bitmap Objects & Simulator**:
  - `cmore_manage_screen(action="new")` sets explicit `screen_number` (`Edit 1311` / `Spin 1313`) and `description` (`Edit 1314`); `cmore_configure_screen` supports `description` & `password_groups`; `cmore_list_screens` returns full 7-column metadata; `cmore_switch_screen` auto-exits `Define Keypad` mode (`#11000+`) and verifies exact screen activation.
  - Unescaped literal `"\\n"` captions; fixed `Rectangle`/`Triangle` `uiColorPalette_FillOff` swatch, `Multi-State Text Indicator` state `0` (`uiNumericTextBox_MessageNumber`) & `BlankMessage` default, `Calendar` (`50231` Date mode), `Screen Selector` tagless validation, `Static Bitmap`/`Bitmap Button`/`Dynamic Bitmap` `image_path`, all dual/multi-tag objects (`Indicator Button`, `Valve Indicator`, `Switch`, `Increment/Decrement Value`, `PID Faceplate`, `Text Entry`), `Line Trend Graph` `log_data`, and partial `x`/`y`/`width`/`height` moves in `cmore_modify_screen_object`.
  - `cmore_launch_simulator` auto-tiles `EA9-Run` and `Simulation` Tag List side-by-side; `cmore_screenshot(target="simulator")` captures `EA9-Run` display while `target="simulator_tags"` / `"simulator_control"` captures the Tag List window.
  - Added all 5 remaining state-changing panel commands (`change_ip_name`, `factory_reset`, `reset_web_server`, `web_server`, `ftp_server`) to `LIVE_PANEL_COMMANDS` while keeping `panel.information` read-only.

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
