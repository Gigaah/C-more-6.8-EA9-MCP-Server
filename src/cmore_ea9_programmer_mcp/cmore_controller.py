"""High-level controller orchestrating C-more Programming Software Ver 6.8 (EA9 Series Panels)."""

from __future__ import annotations

import re
import time
from pathlib import Path
from typing import Any

from .cmore_csv import parse_tag_csv, validate_tags
from .cmore_xls_recipe import (
    parse_address_book_xls,
    parse_event_xls,
    parse_language_xls,
    parse_message_xls,
    parse_recipe_csv,
)
from .config import ServerConfig, discover_cmore_installation, is_process_elevated
from .knowledge import (
    CMORE_HMI_OBJECTS,
    CMORE_MENU_COMMANDS,
    TAG_REQUIRED_HMI_OBJECTS,
    resolve_cmore_color_index,
    resolve_hmi_object_type,
)
from .safety import SafetyManager
from .win_uia import (
    ControlSpec,
    ElevationMismatchError,
    UIABackend,
    UIAutomationError,
    WindowInfo,
    WindowsUIABackend,
)

# Matches: "C-more Programming Software (Ver6.81) - [project.eap9 - #1 Main Screen]"
_TITLE_RE = re.compile(
    r"C-more Programming Software\s*\((?P<version>[^)]+)\)(?:\s*-\s*\[(?P<project>[^\]]+?)(?:\s*-\s*#(?P<screen_num>\d+)\s*(?P<screen_name>[^\]]*))?\])?",
    re.IGNORECASE,
)

LIVE_PANEL_COMMANDS: set[str] = {
    "file.project_transfer",
    "file.read_from_panel",
    "panel.display_screen",
    "panel.reboot",
    "panel.adjust_clock",
    "panel.memory_clear",
    "panel.data_maintenance",
    "panel.update_firmware",
}


def parse_cmore_window_title(title: str) -> dict[str, Any]:
    """Extract software version, project name (.eap9), active screen number, and screen name from EA-PGM title."""
    m = _TITLE_RE.search(title or "")
    if not m:
        return {
            "raw_title": title,
            "version": None,
            "project_name": None,
            "screen_number": None,
            "screen_name": None,
        }
    snum = m.group("screen_num")
    return {
        "raw_title": title,
        "version": (m.group("version") or "").strip() or None,
        "project_name": (m.group("project") or "").strip() or None,
        "screen_number": int(snum) if snum and snum.isdigit() else None,
        "screen_name": (m.group("screen_name") or "").strip() or None,
    }


class CmoreController:
    """Orchestrates EA-PGM.exe Ver 6.8 (EA9), EA-Run.exe Simulator, WinForms/MFC dialogs, and CSV workflows."""

    def __init__(
        self,
        config: ServerConfig,
        safety: SafetyManager,
        *,
        backend: UIABackend | None = None,
    ) -> None:
        self.config = config
        self.safety = safety
        self.backend: UIABackend = backend or WindowsUIABackend(
            timeout_seconds=config.uia_timeout_seconds
        )

    def _require_main_window(self) -> WindowInfo:
        win = self.backend.find_cmore_window()
        if win is None:
            raise UIAutomationError(
                "C-more Programming Software Ver 6.8 (EA-PGM.exe) is not running. "
                "Call cmore_launch first."
            )
        mcp_elev = is_process_elevated()
        if win.elevated is True and mcp_elev is False:
            raise ElevationMismatchError(
                "UIPI elevation mismatch: EA-PGM.exe is running as Administrator while the "
                "MCP server is running as a standard user. Restart EA-PGM.exe unelevated."
            )
        return win

    def _wait_for_dialog(
        self,
        main: WindowInfo,
        timeout: float = 6.0,
        *,
        poll_interval: float = 0.05,
    ) -> WindowInfo | None:
        deadline = time.time() + timeout
        while time.time() < deadline:
            dlg = self.backend.get_active_dialog(main.handle, main.pid)
            if dlg is not None:
                return dlg
            time.sleep(poll_interval)
        return None

    def _dismiss_dialogs(self, main: WindowInfo, *, max_rounds: int = 5) -> list[str]:
        """Dismiss completion/overwrite popups (Yes/OK) and close residual export/import dialogs cleanly."""
        dismissed: list[str] = []
        for _ in range(max_rounds):
            dlg = self.backend.get_active_dialog(main.handle, main.pid)
            if dlg is None:
                break
            title = dlg.title or dlg.class_name
            clicked = False
            # For #32770 overwrite/completion popups prefer OK/Yes; for WinForms Export/Import close via Close/Cancel/WM_CLOSE!
            is_winforms = "windowsforms" in dlg.class_name.lower()
            btn_order = ("Close", "Cancel", "OK") if is_winforms else ("OK", "Yes", "Close", "Cancel")
            for btn_name in btn_order:
                try:
                    self.backend.click_control(
                        dlg.handle, ControlSpec(name=btn_name, control_type="Button")
                    )
                    dismissed.append(f"{title}:{btn_name}")
                    clicked = True
                    break
                except Exception:
                    continue
            if not clicked:
                self.backend.close_window(dlg.handle)
                dismissed.append(f"{title}:WM_CLOSE")
            time.sleep(0.30)
        return dismissed

    def _handle_legacy_conversion_prompt(self, main: WindowInfo, *, make_backup_copy: bool = False) -> list[str]:
        """If opening an older EA9/EA7 project (.eap / older .eap9) shows a conversion prompt, convert in-place ('No') or Save backup ('Yes')."""
        handled: list[str] = []
        for _ in range(3):
            dlg = self.backend.get_active_dialog(main.handle, main.pid)
            if dlg is None or dlg.class_name != "#32770":
                break
            msg = (self.backend.read_dialog_message_text(dlg.handle) or dlg.title).lower()
            if "make a copy of your original project" in msg:
                # Note:SafetyManager already handles backups; clicking 'No' converts in-place without popping a Save As dialog!
                choice = "Yes" if make_backup_copy else "No"
                try:
                    self.backend.click_control(dlg.handle, ControlSpec(name=choice, control_type="Button"))
                    handled.append(f"conversion_backup_copy:{choice}")
                except Exception:
                    break
                time.sleep(0.6)
            elif "convert" in msg or "earlier version" in msg:
                try:
                    self.backend.click_control(dlg.handle, ControlSpec(name="Yes", control_type="Button"))
                    handled.append("conversion_prompt:Yes")
                except Exception:
                    break
                time.sleep(0.6)
            else:
                break
        return handled

    # -------------------------------------------------------------------------
    # State & Lifecycle
    # -------------------------------------------------------------------------

    def get_state(self) -> dict[str, Any]:
        """Return live state of EA-PGM.exe Ver 6.8, active .eap9 project/screen, active modal dialog, and Simulator."""
        main = self.backend.find_cmore_window()
        sim = self.backend.find_simulator_window()
        if main is None:
            return {
                "running": False,
                "main_window": None,
                "parsed_title": None,
                "active_dialog": None,
                "simulator_running": sim is not None,
                "simulator_window": sim.to_dict() if sim else None,
            }
        dlg = self.backend.get_active_dialog(main.handle, main.pid)
        return {
            "running": True,
            "main_window": main.to_dict(),
            "parsed_title": parse_cmore_window_title(main.title),
            "active_dialog": dlg.to_dict() if dlg else None,
            "simulator_running": sim is not None,
            "simulator_window": sim.to_dict() if sim else None,
        }

    def launch(
        self,
        project_path: str | None = None,
        wait_seconds: float = 4.0,
        *,
        maximize: bool = True,
    ) -> dict[str, Any]:
        """Launch EA-PGM.exe Ver 6.8 (or reuse existing), skipping File->Open if project_path is already open."""
        existing = self.backend.find_cmore_window()
        if existing is not None:
            if maximize:
                self.backend.maximize_window(existing.handle)
            if project_path:
                active_proj = (parse_cmore_window_title(existing.title).get("project_name") or "").strip().lower()
                req_name = Path(project_path).name.strip().lower()
                req_stem = Path(project_path).stem.strip().lower()
                if active_proj and active_proj in (req_name, req_stem):
                    return {
                        "ok": True,
                        "reused_existing": True,
                        "already_open": True,
                        "maximized": maximize,
                        "state": self.get_state(),
                    }
                return self.open_project(project_path)
            return {
                "ok": True,
                "reused_existing": True,
                "maximized": maximize,
                "state": self.get_state(),
            }

        inst = discover_cmore_installation(self.config)
        exe = self.config.ea_pgm_exe or inst.ea_pgm_exe
        if not exe:
            raise UIAutomationError(
                "EA-PGM.exe (Ver 6.8 / EA9) not found. Set CMORE_EA9_EXE_PATH or install C-more_EA9_V6."
            )

        args: list[str] = []
        if project_path:
            p = Path(project_path)
            if not p.is_file():
                raise FileNotFoundError(f"C-more project file not found: {project_path}")
            args.append(str(p))

        pid = self.backend.launch_process(exe, args=args, wait_seconds=min(wait_seconds, 1.0))
        win: WindowInfo | None = None
        conversion_notes: list[str] = []
        # Poll until main window appears AND (if project_path was passed) finishes loading out of transient 'C-more' splash title!
        load_deadline = time.time() + max(wait_seconds + 8.0, 12.0)
        while time.time() < load_deadline:
            win = self.backend.find_cmore_window()
            if win is not None:
                conv = self._handle_legacy_conversion_prompt(win)
                if conv:
                    conversion_notes.extend(conv)
                parsed_t = parse_cmore_window_title(win.title)
                if not project_path:
                    if parsed_t.get("version") or "C-more Programming Software" in win.title:
                        break
                else:
                    if parsed_t.get("project_name"):
                        break
            time.sleep(0.3)

        if win is not None and maximize:
            self.backend.maximize_window(win.handle)
            time.sleep(0.25)
        self.safety.record_audit(
            "cmore_launch",
            target=project_path or exe,
            details={"pid": pid, "maximize": maximize, "conversion_notes": conversion_notes},
        )
        return {
            "ok": True,
            "reused_existing": False,
            "pid": pid,
            "exe": exe,
            "project_path": project_path,
            "maximized": maximize,
            "conversion_notes": conversion_notes,
            "state": self.get_state(),
        }

    def launch_simulator(self, project_path: str | None = None, *, timeout: float = 10.0) -> dict[str, Any]:
        """Start C-more EA9 Project Simulator (WM_COMMAND 40325 in Ver 6.8), confirming 'Simulate' and waiting for EA-Run.exe."""
        main = self.backend.find_cmore_window()
        if main is not None and not project_path:
            self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["file.simulation"])
            dlg = self._wait_for_dialog(main, timeout=3.5)
            confirmed_dialog: str | None = None
            if dlg is not None and ("simulate" in dlg.title.lower() or dlg.class_name == "#32770"):
                confirmed_dialog = dlg.title
                clicked_sim = False
                for btn_label in ("Start", "OK", "Yes"):
                    try:
                        self.backend.click_control(dlg.handle, ControlSpec(name=btn_label, control_type="Button"))
                        clicked_sim = True
                        break
                    except Exception:
                        continue
                if not clicked_sim:
                    self.backend.send_keys(dlg.handle, "{ENTER}")

            sim: WindowInfo | None = None
            deadline = time.time() + timeout
            while time.time() < deadline:
                sim = self.backend.find_simulator_window()
                if sim is not None:
                    break
                time.sleep(0.35)

            self.safety.record_audit("cmore_launch_simulator", target="EA-Run.exe (via EA9 IDE)")
            return {
                "ok": sim is not None,
                "method": "menu_command",
                "confirmed_dialog": confirmed_dialog,
                "simulator_running": sim is not None,
                "simulator_window": sim.to_dict() if sim else None,
            }

        inst = discover_cmore_installation(self.config)
        sim_exe = self.config.ea_run_exe or inst.ea_run_exe
        if not sim_exe:
            raise UIAutomationError("EA-Run.exe (C-more EA9 Simulator) not found.")
        args = [str(project_path)] if project_path else []
        pid = self.backend.launch_process(sim_exe, args=args, wait_seconds=2.5)
        sim = self.backend.find_simulator_window()
        self.safety.record_audit("cmore_launch_simulator", target=project_path or sim_exe, details={"pid": pid})
        return {
            "ok": sim is not None,
            "method": "direct_launch",
            "pid": pid,
            "simulator_running": sim is not None,
            "simulator_window": sim.to_dict() if sim else None,
        }

    # -------------------------------------------------------------------------
    # Project Operations
    # -------------------------------------------------------------------------

    def new_project(self) -> dict[str, Any]:
        """Open the File -> Start a Project wizard dialog (WM_COMMAND 40290)."""
        main = self._require_main_window()
        self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["file.start_project"])
        dlg = self._wait_for_dialog(main, timeout=5.0)
        self.safety.record_audit("cmore_new_project", target=main.title)
        return {
            "ok": True,
            "dialog": dlg.to_dict() if dlg else None,
            "note": "Start a Project controls: Edit 1240 (Save Location), Edit 1218 (Project Name), ComboBox 1233 (EA9 Panel Type), ComboBox 1235 (Orientation), ComboBox 1234 (PLC Protocol), Button 1 (OK).",
        }

    def open_project(self, project_path: str) -> dict[str, Any]:
        """Open an existing .eap9 (or convertible .eap) project in running EA-PGM.exe (with already-open guard)."""
        p = Path(project_path)
        if not p.is_file():
            raise FileNotFoundError(f"C-more project file not found: {project_path}")
        main = self._require_main_window()
        active_proj = (parse_cmore_window_title(main.title).get("project_name") or "").strip().lower()
        if active_proj and active_proj in (p.name.strip().lower(), p.stem.strip().lower()):
            return {"ok": True, "already_open": True, "state": self.get_state()}
        self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["file.open_project"])
        dlg = self._wait_for_dialog(main, timeout=5.0)
        if dlg is None:
            raise UIAutomationError("Open Project dialog did not appear.")
        res = self.backend.complete_file_dialog(dlg.handle, str(p), mode="open")
        time.sleep(0.9)
        conversion_notes = self._handle_legacy_conversion_prompt(main)
        self.safety.record_audit(
            "cmore_open_project", target=str(p), details={"conversion_notes": conversion_notes}
        )
        return {
            "ok": True,
            "dialog_result": res,
            "conversion_notes": conversion_notes,
            "state": self.get_state(),
        }

    def save_project(self, target_path: str | None = None) -> dict[str, Any]:
        """Save the active .eap9 project (WM_COMMAND 40364) or Save Project As (40365)."""
        self.safety.check_write_allowed(
            "cmore_save_project", target=target_path or "active_project", is_live_panel_action=False
        )
        main = self._require_main_window()
        if target_path:
            backup = self.safety.backup_file(target_path, reason="pre_save_as")
            self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["file.save_project_as"])
            dlg = self._wait_for_dialog(main, timeout=5.0)
            if dlg is None:
                raise UIAutomationError("Save Project As dialog did not appear.")
            res = self.backend.complete_file_dialog(dlg.handle, str(target_path), mode="save")
            time.sleep(0.8)
            self.safety.record_audit("cmore_save_project_as", target=str(target_path))
            return {"ok": True, "backup_path": backup, "dialog_result": res, "state": self.get_state()}

        self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["file.save_project"])
        time.sleep(0.8)
        self.safety.record_audit("cmore_save_project", target=main.title)
        return {"ok": True, "state": self.get_state()}

    # -------------------------------------------------------------------------
    # Tag Name Database Export / Import (EA9 v6.8 WinForms Workflows)
    # -------------------------------------------------------------------------

    def export_tag_database(
        self,
        output_csv_path: str,
        *,
        with_internal: bool = True,
        with_unused: bool = False,
    ) -> dict[str, Any]:
        """Export Tag Name Database to CSV via EA9's WinForms 'Export Tag Name Database' dialog (40371)."""
        main = self._require_main_window()
        out_path = Path(output_csv_path)
        out_path.parent.mkdir(parents=True, exist_ok=True)
        stem = out_path.stem

        self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["file.export.tag_database"])
        dlg = self._wait_for_dialog(main, timeout=6.0)
        if dlg is None:
            raise UIAutomationError("Export Tag Name Database dialog did not appear.")

        export_dlg_handle = dlg.handle
        res = self.backend.complete_winforms_tag_export_dialog(
            export_dlg_handle,
            folder=str(out_path.parent),
            filename_stem=stem,
            fmt="CSV",
            with_internal=with_internal,
            with_unused=with_unused,
        )

        # Handle optional #32770 'Warning' overwrite confirmation ('Yes') + completion 'OK' while polling for CSV!
        actual_file: Path | None = None
        dismissed: list[str] = []
        deadline = time.time() + 8.0
        while time.time() < deadline:
            time.sleep(0.20)
            cur = self.backend.get_active_dialog(main.handle, main.pid)
            if cur is not None and cur.class_name == "#32770" and cur.handle != export_dlg_handle:
                for bname in ("Yes", "OK"):
                    try:
                        self.backend.click_control(cur.handle, ControlSpec(name=bname, control_type="Button"))
                        dismissed.append(f"{cur.title}:{bname}")
                        break
                    except Exception:
                        continue
            for cand in (out_path.parent / f"{stem}.CSV", out_path.parent / f"{stem}.csv"):
                if cand.is_file() and cand.stat().st_size > 0:
                    actual_file = cand
                    break
            if actual_file:
                break

        time.sleep(0.2)
        dismissed.extend(self._dismiss_dialogs(main, max_rounds=4))
        # Ensure the WinForms Export dialog itself is closed if still open
        cur_after = self.backend.get_active_dialog(main.handle, main.pid)
        if cur_after is not None and cur_after.handle == export_dlg_handle:
            self.backend.close_window(export_dlg_handle)
            dismissed.append("Export Tag Name Database:WM_CLOSE")
            time.sleep(0.2)

        tags = parse_tag_csv(actual_file) if actual_file else []
        self.safety.record_audit(
            "cmore_export_tag_database",
            target=str(actual_file or out_path),
            details={"tag_count": len(tags), "dismissed": dismissed},
        )
        return {
            "ok": actual_file is not None,
            "exported_path": str(actual_file) if actual_file else None,
            "tag_count": len(tags),
            "tags_preview": [t.to_dict() for t in tags[:25]],
            "dismissed_dialogs": dismissed,
            "dialog_result": res,
        }

    def import_tag_database(
        self,
        csv_path: str,
        *,
        device_name: str | None = None,
        validate_first: bool = True,
        auto_complete: bool = True,
    ) -> dict[str, Any]:
        """Validate a Tag CSV and complete EA9 v6.8's two-step Import (#32770 Open FIRST -> WinForms Import dialog)."""
        self.safety.check_write_allowed(
            "cmore_import_tag_database", target=csv_path, is_live_panel_action=False
        )
        p = Path(csv_path)
        if not p.is_file():
            raise FileNotFoundError(f"Tag CSV file not found: {csv_path}")

        validation_report: dict[str, Any] | None = None
        if validate_first:
            tags = parse_tag_csv(p)
            val = validate_tags(tags)
            validation_report = val.to_dict()
            if not val.valid:
                return {
                    "ok": False,
                    "error": "Tag CSV failed validation; import aborted before touching EA-PGM.exe.",
                    "validation": validation_report,
                }

        main = self._require_main_window()
        self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["file.import.tag_database"])
        dlg = self._wait_for_dialog(main, timeout=6.0)
        if dlg is None:
            raise UIAutomationError("Import Tag Name Database Open dialog did not appear.")

        steps_done: list[str] = []
        if auto_complete:
            # Step 1 in EA9 v6.8: 40366 immediately opens Windows #32770 'Open' file dialog FIRST!
            if dlg.class_name == "#32770" or dlg.title.strip().lower() == "open":
                open_handle = dlg.handle
                self.backend.complete_file_dialog(open_handle, str(p), mode="open")
                steps_done.append("completed_open_file_dialog")
                # Wait for WinForms 'Import Tag Name Database from Excel/CSV File' dialog to open
                imp_dlg: WindowInfo | None = None
                dl = time.time() + 5.0
                while time.time() < dl:
                    time.sleep(0.15)
                    cand = self.backend.get_active_dialog(main.handle, main.pid)
                    if cand is not None and cand.handle != open_handle:
                        imp_dlg = cand
                        break
            else:
                imp_dlg = dlg

            if imp_dlg is None:
                raise UIAutomationError(
                    "WinForms 'Import Tag Name Database from Excel/CSV File' dialog did not appear after Open."
                )

            if imp_dlg.class_name == "#32770" and "error" in imp_dlg.title.lower():
                err_msg = self.backend.read_dialog_message_text(imp_dlg.handle) or imp_dlg.title
                self._dismiss_dialogs(main, max_rounds=3)
                return {
                    "ok": False,
                    "error": f"C-more EA9 rejected CSV file before import: {err_msg}",
                    "csv_path": str(p),
                    "steps": steps_done,
                    "validation": validation_report,
                }

            # Step 2: Select optional device_name and click 'Import' in WinForms Import dialog
            imp_handle = imp_dlg.handle
            imp_res = self.backend.complete_winforms_tag_import_dialog(
                imp_handle, device_name=device_name
            )
            if imp_res.get("selected_device"):
                steps_done.append(f"selected_device:{imp_res['selected_device']}")
            steps_done.append("clicked_import")

            # Wait for completion or error #32770 popup
            time.sleep(0.8)
            post_dlg = self.backend.get_active_dialog(main.handle, main.pid)
            if post_dlg is not None and (
                "error" in post_dlg.title.lower()
                or "error" in (self.backend.read_dialog_message_text(post_dlg.handle) or "").lower()
            ):
                err_text = self.backend.read_dialog_message_text(post_dlg.handle) or post_dlg.title
                self._dismiss_dialogs(main, max_rounds=4)
                return {
                    "ok": False,
                    "error": f"C-more EA9 reported import error: {err_text}",
                    "csv_path": str(p),
                    "steps": steps_done,
                    "validation": validation_report,
                }

            dismissed = self._dismiss_dialogs(main, max_rounds=4)
            steps_done.extend([f"dismissed:{d}" for d in dismissed])

        self.safety.record_audit("cmore_import_tag_database", target=str(p), details={"steps": steps_done})
        return {
            "ok": True,
            "csv_path": str(p),
            "auto_completed": auto_complete,
            "steps": steps_done,
            "validation": validation_report,
            "state": self.get_state(),
        }

    # -------------------------------------------------------------------------
    # Screen Management & PLC <-> Panel
    # -------------------------------------------------------------------------

    def _confirm_dialog_ok_and_wait_closed(self, main: WindowInfo, dlg_handle: int, timeout: float = 3.0) -> bool:
        """Click OK on a #32770 or WinForms dialog and verify it actually closes."""
        for attempt in range(3):
            cur = self.backend.get_active_dialog(main.handle, main.pid)
            if cur is None or cur.handle != dlg_handle:
                return True
            if attempt == 0:
                try:
                    self.backend.click_control(dlg_handle, ControlSpec(name="OK", control_type="Button"))
                except Exception:
                    try:
                        self.backend.click_control(dlg_handle, ControlSpec(automation_id="button_OK"))
                    except Exception:
                        self.backend.send_keys(dlg_handle, "{ENTER}")
            elif attempt == 1:
                try:
                    ctrls = self.backend.inspect_controls(
                        dlg_handle, max_depth=3, max_controls=80, control_type_filter="Button"
                    )
                    ok_btn = next(
                        (
                            c
                            for c in ctrls
                            if (c.get("name") or "").strip().lower() == "ok"
                            or c.get("automation_id") == "button_OK"
                        ),
                        None,
                    )
                    if ok_btn:
                        self.backend.click_screen(int(ok_btn["center_x"]), int(ok_btn["center_y"]))
                    else:
                        self.backend.send_keys(dlg_handle, "{ENTER}")
                except Exception:
                    self.backend.send_keys(dlg_handle, "{ENTER}")
            else:
                self.backend.send_keys(dlg_handle, "{ENTER}")

            deadline = time.time() + (timeout / 3.0)
            while time.time() < deadline:
                time.sleep(0.15)
                cur2 = self.backend.get_active_dialog(main.handle, main.pid)
                if cur2 is None or cur2.handle != dlg_handle:
                    return True
        cur3 = self.backend.get_active_dialog(main.handle, main.pid)
        return cur3 is None or cur3.handle != dlg_handle

    def switch_screen(self, screen_number: int) -> dict[str, Any]:
        """Switch active HMI screen via EA9 Navigation (aid='102' or '103') -> SysListView32 (aid='105') + double-click."""
        if screen_number < 1 or screen_number > 999:
            raise ValueError(f"screen_number must be 1..999 (got {screen_number}).")
        main = self._require_main_window()
        parsed = parse_cmore_window_title(main.title)
        if parsed.get("screen_number") == screen_number:
            return {"ok": True, "already_active": True, "screen_number": screen_number, "state": self.get_state()}

        closed_props = self.backend.close_floating_property_panes(main.handle, main.pid)

        top_children = self.backend.inspect_controls(main.handle, max_depth=1, max_controls=60)
        nav = next(
            (
                c
                for c in top_children
                if c.get("automation_id") in ("102", "103") or c.get("name") == "Navigation"
            ),
            None,
        )
        if nav is None:
            self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["view.window.navigation"])
            time.sleep(0.3)
            top_children = self.backend.inspect_controls(main.handle, max_depth=1, max_controls=60)
            nav = next(
                (
                    c
                    for c in top_children
                    if c.get("automation_id") in ("102", "103") or c.get("name") == "Navigation"
                ),
                None,
            )

        switched = False
        matched_item: dict[str, Any] | None = None
        if nav is not None and nav.get("handle"):
            nav_controls = self.backend.inspect_controls(int(nav["handle"]), max_depth=4, max_controls=80)
            lv = next(
                (
                    c
                    for c in nav_controls
                    if c.get("automation_id") == "105"
                    or (c.get("class_name") == "SysListView32" and c.get("control_type") == "List")
                ),
                None,
            )
            if lv is not None and lv.get("handle"):
                matched_item = self.backend.ensure_listview_item_visible(
                    int(lv["handle"]),
                    name_prefix=f"{screen_number} -",
                    index=screen_number - 1,
                )
                if matched_item is not None:
                    self.backend.bring_to_foreground(main.handle)
                    self.backend.click_screen(
                        int(matched_item["center_x"]),
                        int(matched_item["center_y"]),
                        double=True,
                    )
                    time.sleep(0.45)
                    switched = True

        new_state = self.get_state()
        new_num = (new_state.get("parsed_title") or {}).get("screen_number")
        self.safety.record_audit("cmore_switch_screen", target=f"#{screen_number}", details={"actual": new_num})
        return {
            "ok": (new_num == screen_number) or switched,
            "requested_screen": screen_number,
            "active_screen": new_num,
            "matched_item": matched_item,
            "closed_property_panes": closed_props,
            "state": new_state,
        }

    def set_grid_options(
        self,
        *,
        snap_to_grid: bool | None = None,
        display_grid: bool | None = None,
    ) -> dict[str, Any]:
        """Idempotently set View -> Snap Objects to Grid (40194) and Display Grid (40193)."""
        main = self._require_main_window()
        res = self.backend.set_grid_options(
            main.handle,
            snap_to_grid=snap_to_grid,
            display_grid=display_grid,
        )
        self.safety.record_audit("cmore_set_grid_options", target="view.grid", details=res)
        return {"ok": True, **res}

    def clear_screen(self, screen_number: int | None = None) -> dict[str, Any]:
        """Wipe all objects from a screen cleanly (Select All + Delete) before rebuilding."""
        self.safety.check_write_allowed(
            "cmore_clear_screen", target=f"screen:{screen_number or 'active'}", is_live_panel_action=False
        )
        main = self._require_main_window()
        self.backend.close_floating_property_panes(main.handle, main.pid)
        if screen_number is not None:
            self.switch_screen(screen_number)

        top_children = self.backend.inspect_controls(main.handle, max_depth=1, max_controls=60)
        ws = next(
            (c for c in top_children if c.get("automation_id") == "59648" and c.get("class_name") == "MDIClient"),
            None,
        ) or next((c for c in top_children if c.get("class_name") == "MDIClient"), None)
        if ws is None:
            raise UIAutomationError("Could not locate Workspace (MDIClient 59648).")

        dpi_scale = self.backend.get_window_dpi_scale(main.handle)
        cx = int(round(int(ws["rect"]["left"]) + 80 * dpi_scale))
        cy = int(round(int(ws["rect"]["top"]) + 80 * dpi_scale))
        self.backend.bring_to_foreground(main.handle)
        self.backend.click_screen(cx, cy)
        time.sleep(0.12)
        self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["edit.select_all"])
        time.sleep(0.16)
        self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["edit.delete"])
        time.sleep(0.22)
        dismissed = self._dismiss_dialogs(main, max_rounds=2)

        self.safety.record_audit("cmore_clear_screen", target=f"screen:{screen_number or 'active'}")
        return {
            "ok": True,
            "screen_number": screen_number,
            "dismissed_dialogs": dismissed,
            "state": self.get_state(),
        }

    def configure_screen(
        self,
        *,
        screen_number: int | None = None,
        name: str | None = None,
        background_screen: int | None = None,
        background_color: int | str | None = None,
    ) -> dict[str, Any]:
        """Configure screen name, background color (double-click cid=1316 -> 128-swatch Background Color), and background screen."""
        self.safety.check_write_allowed(
            "cmore_configure_screen", target=f"screen:{screen_number or 'active'}", is_live_panel_action=False
        )
        main = self._require_main_window()
        actions: list[str] = []

        if screen_number is not None:
            self.switch_screen(screen_number)
            actions.append(f"switched_to:{screen_number}")

        if name is not None:
            cur_num = screen_number
            if cur_num is None:
                cur_num = (parse_cmore_window_title(self._require_main_window().title).get("screen_number") or 1)
            self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["screen.rename"])
            dlg = self._wait_for_dialog(main, timeout=4.0)
            if dlg is not None:
                try:
                    # EA9 v6.81 Rename Screen (40218) has From (1317/1319) and To (1320 Screen Number, 1322 Screen Name, Button 1 'Rename')!
                    set_via_hwnd = False
                    if hasattr(self.backend, "_enum_hwnd_controls"):
                        rctrls = self.backend._enum_hwnd_controls(dlg.handle, visible_only=True)  # type: ignore[attr-defined]
                        ed_1320 = next((c for c in rctrls if c.ctrl_id == 1320), None)
                        ed_1322 = next((c for c in rctrls if c.ctrl_id == 1322), None)
                        if ed_1320 is not None and ed_1322 is not None:
                            from_1317 = next((c for c in rctrls if c.ctrl_id == 1317 and c.text.strip().isdigit()), None)
                            target_num_str = from_1317.text.strip() if from_1317 else str(int(cur_num))
                            self.backend._send_msg_timeout(ed_1320.hwnd, 0x000C, 0, target_num_str)  # type: ignore[attr-defined]
                            self.backend._send_msg_timeout(ed_1322.hwnd, 0x000C, 0, str(name))  # type: ignore[attr-defined]
                            set_via_hwnd = True
                    if not set_via_hwnd:
                        try:
                            self.backend.set_control_text(
                                dlg.handle, ControlSpec(automation_id="1320", control_type="Edit"), str(int(cur_num))
                            )
                            self.backend.set_control_text(
                                dlg.handle, ControlSpec(automation_id="1322", control_type="Edit"), str(name)
                            )
                        except Exception:
                            self.backend.set_control_text(dlg.handle, ControlSpec(control_type="Edit", found_index=0), name)

                    try:
                        self.backend.click_control(dlg.handle, ControlSpec(name="Rename", control_type="Button"))
                    except Exception:
                        self._confirm_dialog_ok_and_wait_closed(main, dlg.handle)

                    close_dl = time.time() + 2.0
                    while time.time() < close_dl:
                        cur_d = self.backend.get_active_dialog(main.handle, main.pid)
                        if cur_d is None:
                            break
                        if cur_d.handle != dlg.handle and cur_d.class_name == "#32770":
                            # Dismiss any popup if triggered
                            try:
                                self.backend.click_control(cur_d.handle, ControlSpec(name="OK", control_type="Button"))
                            except Exception:
                                self.backend.close_window(cur_d.handle)
                        time.sleep(0.10)
                    actions.append(f"renamed:{name}")
                except Exception as exc:
                    actions.append(f"rename_warn:{exc}")
            time.sleep(0.20)

        bg_swatch = resolve_cmore_color_index(background_color)
        if background_screen is not None or bg_swatch is not None:
            self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["screen.option"])
            dlg = self._wait_for_dialog(main, timeout=4.0)
            if dlg is not None:
                # EA9 v6.8 Screen Option (40223): DOUBLE-CLICK Static cid=1316 ('...') on General tab
                # to open the WinForms 'Background Color' 128-swatch dialog!
                if bg_swatch is not None:
                    try:
                        self.backend.click_control(dlg.handle, ControlSpec(name="General", control_type="TabItem"))
                        time.sleep(0.10)
                    except Exception:
                        pass
                    try:
                        self.backend.bring_to_foreground(dlg.handle)
                        ctrls = self.backend.inspect_controls(dlg.handle, max_depth=3, max_controls=80)
                        c1316 = next(
                            (c for c in ctrls if c.get("automation_id") in ("108", "1586", "1316")),
                            None,
                        )
                        if c1316 is not None:
                            # Single-click the swatch preview inside 1316/108 (with double-click fallback if needed)
                            self.backend.click_screen(int(c1316["center_x"]), int(c1316["center_y"]))
                        else:
                            self.backend.click_control(dlg.handle, ControlSpec(automation_id="1316"))
                        time.sleep(0.18)
                        picked = False
                        if hasattr(self.backend, "pick_ea9_color_swatch"):
                            try:
                                picked = self.backend.pick_ea9_color_swatch(
                                    main.handle, main.pid, bg_swatch, exclude_hwnds={main.handle, dlg.handle}  # type: ignore[call-arg]
                                )
                            except TypeError:
                                picked = self.backend.pick_ea9_color_swatch(main.handle, main.pid, bg_swatch)
                        if not picked and c1316 is not None:
                            self.backend.click_screen(int(c1316["center_x"]), int(c1316["center_y"]), double=True)
                            time.sleep(0.18)
                            try:
                                picked = self.backend.pick_ea9_color_swatch(
                                    main.handle, main.pid, bg_swatch, exclude_hwnds={main.handle, dlg.handle}  # type: ignore[call-arg]
                                )
                            except TypeError:
                                picked = self.backend.pick_ea9_color_swatch(main.handle, main.pid, bg_swatch)
                        if picked:
                            actions.append(f"background_color_swatch:{bg_swatch}")
                        else:
                            actions.append("bg_color_warn:ea9_color_dialog_not_found")
                    except Exception as exc:
                        actions.append(f"bg_color_warn:{exc}")

                if background_screen is not None:
                    try:
                        self.backend.click_control(dlg.handle, ControlSpec(name="View", control_type="TabItem"))
                        time.sleep(0.16)
                    except Exception:
                        pass
                    try:
                        ctrls = self.backend.inspect_controls(dlg.handle, max_depth=4, max_controls=80)
                        cb_1291 = next(
                            (
                                c
                                for c in ctrls
                                if c.get("automation_id") == "1291"
                                or "use background screen" in (c.get("name") or "").lower()
                            ),
                            None,
                        )
                        if cb_1291 is not None:
                            checked = False
                            if cb_1291.get("handle") and hasattr(self.backend, "_send_msg_timeout"):
                                checked = bool(self.backend._send_msg_timeout(int(cb_1291["handle"]), 0x00F0, 0, 0))  # type: ignore[attr-defined]
                            if not checked:
                                self.backend.click_screen(int(cb_1291["center_x"]), int(cb_1291["center_y"]))
                                time.sleep(0.08)
                                actions.append("checked_use_background_screen:1291")
                    except Exception:
                        pass

                    try:
                        self.backend.set_control_text(
                            dlg.handle,
                            ControlSpec(automation_id="1311", control_type="Edit"),
                            str(int(background_screen)),
                        )
                        actions.append(f"background_screen:{int(background_screen)}(aid=1311)")
                    except Exception:
                        try:
                            self.backend.set_control_text(
                                dlg.handle,
                                ControlSpec(control_type="Edit", found_index=0),
                                str(int(background_screen)),
                            )
                            actions.append(f"background_screen:{int(background_screen)}(Edit0)")
                        except Exception as exc:
                            actions.append(f"bg_screen_warn:{exc}")

                closed = self._confirm_dialog_ok_and_wait_closed(main, dlg.handle)
                if not closed:
                    try:
                        self.backend.click_control(dlg.handle, ControlSpec(automation_id="1", control_type="Button"))
                        time.sleep(0.20)
                        closed = self.backend.get_active_dialog(main.handle, main.pid) is None
                    except Exception:
                        pass
                actions.append(f"screen_option_closed:{closed}")
            time.sleep(0.20)

        self.safety.record_audit(
            "cmore_configure_screen", target=str(screen_number or "active"), details={"actions": actions}
        )
        return {"ok": True, "actions": actions, "state": self.get_state()}

    def configure_plc_to_panel(
        self,
        *,
        current_screen_tag: str | None = None,
        switch_screen_tag: str | None = None,
        backlight_tag: str | None = None,
        buzzer_tag: str | None = None,
    ) -> dict[str, Any]:
        """Automate EA9 v6.8 Setup -> PLC <-> Panel (WM_COMMAND 40320 WinForms dialog) across both tabs."""
        self.safety.check_write_allowed(
            "cmore_configure_plc_to_panel", target="setup.plc_to_panel", is_live_panel_action=False
        )
        main = self._require_main_window()
        self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["setup.plc_to_panel"])
        dlg = self._wait_for_dialog(main, timeout=5.0)
        if dlg is None:
            raise UIAutomationError("PLC <-> Panel dialog did not appear.")

        def _set_plc_panel_tag(container_aid: str, fallback_idx: int, tag_val: str) -> None:
            try:
                ctrls = self.backend.inspect_controls(dlg.handle, max_depth=6, max_controls=180)
                cont = next((c for c in ctrls if c.get("automation_id") == container_aid), None)
                if cont and cont.get("handle"):
                    sub = self.backend.inspect_controls(int(cont["handle"]), max_depth=3, max_controls=20)
                    cb = next((s for s in sub if s.get("control_type") == "ComboBox"), None)
                    if cb and cb.get("automation_id"):
                        self.backend.set_tag_combo(
                            int(cont["handle"]),
                            ControlSpec(automation_id=str(cb["automation_id"]), control_type="ComboBox"),
                            tag_val,
                        )
                        return
            except Exception:
                pass
            self.backend.set_tag_combo(
                dlg.handle, ControlSpec(control_type="ComboBox", found_index=fallback_idx), tag_val
            )

        applied: list[str] = []
        if current_screen_tag:
            try:
                self.backend.click_control(dlg.handle, ControlSpec(name_regex="Panel to PLC", control_type="TabItem"))
                time.sleep(0.18)
            except Exception:
                pass
            try:
                _set_plc_panel_tag("uiTagControl_Panel_CurrentScreen", 0, current_screen_tag)
                applied.append(f"current_screen_tag={current_screen_tag}")
            except Exception as exc:
                applied.append(f"current_screen_tag_warn={exc}")

        if any((switch_screen_tag, backlight_tag, buzzer_tag)):
            try:
                self.backend.click_control(dlg.handle, ControlSpec(name_regex="PLC to Panel", control_type="TabItem"))
                time.sleep(0.20)
            except Exception:
                pass
            # Verified EA9 v6.8 WinForms automation_ids on PLC to Panel tab:
            # - uiTagControl_PLC_SwitchToScreen
            # - uiTagControl_PLC_Beep
            # - uiTagControl_PLC_StartScreenSaver
            for label, cont_aid, fb_idx, tag_val in (
                ("switch_screen_tag", "uiTagControl_PLC_SwitchToScreen", 0, switch_screen_tag),
                ("buzzer_tag", "uiTagControl_PLC_Beep", 1, buzzer_tag),
                ("backlight_tag", "uiTagControl_PLC_StartScreenSaver", 2, backlight_tag),
            ):
                if tag_val:
                    try:
                        _set_plc_panel_tag(cont_aid, fb_idx, tag_val)
                        applied.append(f"{label}={tag_val}")
                    except Exception as exc:
                        applied.append(f"{label}_warn={exc}")

        dialog_closed = self._confirm_dialog_ok_and_wait_closed(main, dlg.handle, timeout=3.5)
        self.safety.record_audit(
            "cmore_configure_plc_to_panel",
            target="plc_to_panel",
            details={"applied": applied, "dialog_closed": dialog_closed},
        )
        return {"ok": True, "dialog_closed": dialog_closed, "applied": applied, "state": self.get_state()}

    # -------------------------------------------------------------------------
    # Batch Object Placement (Direct WM_COMMAND 50001..50255 + WinForms + 1px Property List!)
    # -------------------------------------------------------------------------

    def place_objects_batch(
        self,
        objects: list[dict[str, Any]],
        *,
        screen_number: int | None = None,
        dry_run: bool = False,
        disable_snap_to_grid: bool = True,
        display_grid: bool | None = None,
    ) -> dict[str, Any]:
        """Place, style, and 1-pixel position/size multiple EA9 HMI objects via direct WM_COMMAND + Property List."""
        self.safety.check_write_allowed(
            "cmore_place_objects_batch",
            target=f"screen:{screen_number or 'active'}",
            is_live_panel_action=False,
        )
        if not objects:
            return {"ok": True, "placed_count": 0, "results": []}

        # Fail-Fast Pre-GUI Validation (<1 ms) + Ergonomic Aliases (type/tag/w/h/zero_fill/fg_color/bg_color/border_width)
        validated: list[dict[str, Any]] = []
        for idx, obj in enumerate(objects):
            if not isinstance(obj, dict):
                raise ValueError(f"Object[{idx}] must be a dict (got {type(obj).__name__}).")
            raw_otype = obj.get("object_type") if obj.get("object_type") is not None else obj.get("type")
            otype = resolve_hmi_object_type(raw_otype, index=idx)
            defaults = CMORE_HMI_OBJECTS.get(otype, {"default_w": 100, "default_h": 50, "cmd_id": None})

            raw_w = obj.get("width") if obj.get("width") is not None else obj.get("w", defaults["default_w"])
            raw_h = obj.get("height") if obj.get("height") is not None else obj.get("h", defaults["default_h"])
            ow = int(raw_w)
            oh = int(raw_h)
            ox = int(obj.get("x", 20))
            oy = int(obj.get("y", 60))
            if ow <= 0 or oh <= 0:
                raise ValueError(f"Object[{idx}] ({otype!r}) width ({ow}) and height ({oh}) must be >= 1.")

            tag_val = obj.get("tag_name") if obj.get("tag_name") is not None else obj.get("tag")
            str_tag_val = obj.get("string_tag")
            pens_val = obj.get("pens")
            if otype == "Dynamic Text":
                if not (str_tag_val or tag_val):
                    raise ValueError(
                        f"Object[{idx}] ('Dynamic Text') requires 'string_tag' or 'tag_name' (or alias 'tag') before GUI placement."
                    )
            elif otype == "Line Trend Graph" and isinstance(pens_val, list) and pens_val:
                pass
            elif otype in TAG_REQUIRED_HMI_OBJECTS:
                if tag_val is None or not str(tag_val).strip():
                    raise ValueError(
                        f"Object[{idx}] ({otype!r}) requires a non-empty 'tag_name' (or alias 'tag') before GUI placement."
                    )

            disp_frame = obj.get("display_frame")
            if otype.lower() == "static text" and disp_frame is None and oh <= 36:
                disp_frame = False

            raw_lz = obj.get("leading_zeros") if obj.get("leading_zeros") is not None else obj.get("zero_fill")
            raw_text_col = obj.get("text_color") if obj.get("text_color") is not None else obj.get("fg_color")
            raw_back_col = obj.get("back_color") if obj.get("back_color") is not None else obj.get("bg_color")
            raw_line_w = obj.get("line_width") if obj.get("line_width") is not None else obj.get("border_width")

            validated.append(
                {
                    "index": idx,
                    "object_type": otype,
                    "cmd_id": defaults.get("cmd_id"),
                    "x": ox,
                    "y": oy,
                    "width": ow,
                    "height": oh,
                    "tag_name": str(tag_val).strip() if tag_val is not None and str(tag_val).strip() else None,
                    "string_tag": str(str_tag_val).strip() if str_tag_val is not None and str(str_tag_val).strip() else None,
                    "trigger_tag": obj.get("trigger_tag"),
                    "label": obj.get("label") if obj.get("label") is not None else obj.get("text"),
                    "off_text": obj.get("off_text"),
                    "on_text": obj.get("on_text"),
                    "target_screen": obj.get("target_screen"),
                    "mode": obj.get("mode"),
                    "total_digits": obj.get("total_digits") if obj.get("total_digits") is not None else obj.get("digits"),
                    "fractional_digits": obj.get("fractional_digits") if obj.get("fractional_digits") is not None else obj.get("decimals"),
                    "leading_zeros": bool(raw_lz) if raw_lz is not None else None,
                    "line_width": int(raw_line_w) if raw_line_w is not None else None,
                    "display_frame": disp_frame,
                    "transparent": obj.get("transparent"),
                    "font_size": obj.get("font_size"),
                    "bold": obj.get("bold"),
                    "alignment": obj.get("alignment"),
                    "simulate_off": obj.get("simulate_off", True),
                    "back_color": resolve_cmore_color_index(raw_back_col),
                    "fill_color": resolve_cmore_color_index(obj.get("fill_color")),
                    "text_color": resolve_cmore_color_index(raw_text_col),
                    "line_color": resolve_cmore_color_index(obj.get("line_color")),
                    "border_color": resolve_cmore_color_index(obj.get("border_color")),
                    "off_back_color": resolve_cmore_color_index(obj.get("off_back_color")),
                    "on_back_color": resolve_cmore_color_index(obj.get("on_back_color")),
                    "off_text_color": resolve_cmore_color_index(obj.get("off_text_color")),
                    "on_text_color": resolve_cmore_color_index(obj.get("on_text_color")),
                    # V2.0 Multi-tab complex object & universal Option/Password properties
                    "object_name": obj.get("object_name"),
                    "visibility_tag": obj.get("visibility_tag"),
                    "visibility_value": obj.get("visibility_value"),
                    "password_groups": obj.get("password_groups"),
                    "states": obj.get("states"),
                    "message_mode": obj.get("message_mode"),
                    "pens": obj.get("pens"),
                    "scale_min": obj.get("scale_min"),
                    "scale_max": obj.get("scale_max"),
                    "log_data": obj.get("log_data"),
                    "recipe_sheet": obj.get("recipe_sheet"),
                    "recipe_mode": obj.get("recipe_mode"),
                    "write_event_tag": obj.get("write_event_tag"),
                    "popup_screen": obj.get("popup_screen"),
                    "title_text": obj.get("title_text"),
                    "modal": obj.get("modal"),
                    "qr_text": obj.get("qr_text"),
                    "error_level": obj.get("error_level"),
                    "qr_version": obj.get("qr_version"),
                    "show_confirm_buttons": obj.get("show_confirm_buttons"),
                }
            )

        if dry_run:
            return {
                "ok": True,
                "dry_run": True,
                "screen_number": screen_number,
                "object_count": len(validated),
                "validated_objects": validated,
            }

        main = self._require_main_window()
        self.backend.close_floating_property_panes(main.handle, main.pid)
        if screen_number is not None:
            self.switch_screen(screen_number)

        grid_state = self.backend.set_grid_options(
            main.handle,
            snap_to_grid=(False if disable_snap_to_grid else None),
            display_grid=display_grid,
        )

        top_children = self.backend.inspect_controls(main.handle, max_depth=1, max_controls=60)
        ws = next(
            (c for c in top_children if c.get("automation_id") == "59648" and c.get("class_name") == "MDIClient"),
            None,
        ) or next((c for c in top_children if c.get("class_name") == "MDIClient"), None)
        if ws is None:
            raise UIAutomationError("Could not locate depth=1 Workspace (MDIClient 59648).")

        dpi_scale = self.backend.get_window_dpi_scale(main.handle)
        ws_rect = dict(ws["rect"])
        ws_left = int(ws_rect["left"])
        ws_top = int(ws_rect["top"])
        ws_right = int(ws_rect["right"])
        ws_bottom = int(ws_rect["bottom"])
        CANVAS_BORDER_LOGICAL_PX = 2

        def _force_close_stuck_dialogs() -> list[str]:
            cleaned: list[str] = []
            for _ in range(4):
                d = self.backend.get_active_dialog(main.handle, main.pid)
                if d is None:
                    break
                label = d.title or d.class_name
                closed_one = False
                btn_order = ("OK", "Close", "Cancel") if d.class_name == "#32770" else ("Cancel", "Close")
                for bname in btn_order:
                    try:
                        self.backend.click_control(d.handle, ControlSpec(name=bname, control_type="Button"))
                        cleaned.append(f"{label}:{bname}")
                        closed_one = True
                        break
                    except Exception:
                        continue
                if not closed_one:
                    self.backend.close_window(d.handle)
                    cleaned.append(f"{label}:WM_CLOSE")
                time.sleep(0.25)
            return cleaned

        results: list[dict[str, Any]] = []

        for item in validated:
            entry: dict[str, Any] = {
                "index": item["index"],
                "object_type": item["object_type"],
                "cmd_id": item["cmd_id"],
                "ok": False,
                "dpi_scale": dpi_scale,
            }
            try:
                if self.backend.get_active_dialog(main.handle, main.pid) is not None:
                    entry["pre_cleaned_dialogs"] = _force_close_stuck_dialogs()

                # Drop near top-left interior (80, 60 logical px) so default-size objects (120x80) ALWAYS fit inside
                # even the smallest EA9-T6CL (320x240) canvas before 1-pixel Property List positioning!
                safe_log_x = 80
                safe_log_y = 60
                drop_x = min(
                    ws_right - 40,
                    int(round(ws_left + (CANVAS_BORDER_LOGICAL_PX + safe_log_x) * dpi_scale)),
                )
                drop_y = min(
                    ws_bottom - 40,
                    int(round(ws_top + (CANVAS_BORDER_LOGICAL_PX + safe_log_y) * dpi_scale)),
                )

                cmd_id = item.get("cmd_id")
                dlg: WindowInfo | None = None
                for _attempt in range(2):
                    self.backend.bring_to_foreground(main.handle)
                    if cmd_id:
                        self.backend.post_menu_command(main.handle, int(cmd_id))
                        time.sleep(0.14)
                        self.backend.click_screen(drop_x, drop_y)
                        entry["drop_method"] = f"wm_command:{cmd_id}"
                    else:
                        raise UIAutomationError(f"No direct cmd_id defined for EA9 object {item['object_type']!r}")
                    dlg = self._wait_for_dialog(main, timeout=2.2, poll_interval=0.03)
                    if dlg is not None:
                        break
                    time.sleep(0.15)

                if dlg is None:
                    entry["error"] = (
                        f"EA9 property dialog did not open after WM_COMMAND {cmd_id} + click ({drop_x}, {drop_y})."
                    )
                    results.append(entry)
                    continue

                prop_dlg_handle = dlg.handle
                cfg_res = self.backend.configure_ea9_object_dialog(prop_dlg_handle, item)
                entry["configured_fields"] = cfg_res.get("applied", [])

                # Click OK (non-blocking screen click on WinForms button_OK)
                try:
                    self.backend.click_control(prop_dlg_handle, ControlSpec(name="OK", control_type="Button"))
                except Exception:
                    try:
                        self.backend.click_control(prop_dlg_handle, ControlSpec(automation_id="button_OK"))
                    except Exception:
                        self.backend.send_keys(prop_dlg_handle, "{ENTER}")

                post_dlg: WindowInfo | None = None
                close_deadline = time.time() + 0.65
                while time.time() < close_deadline:
                    time.sleep(0.03)
                    post_dlg = self.backend.get_active_dialog(main.handle, main.pid)
                    if post_dlg is None or post_dlg.handle != prop_dlg_handle:
                        break

                # If clicking OK opened EA9's WinForms 'Tag Name - Add' dialog for an unlisted <INTERNAL> tag,
                # auto-select <INTERNAL> + matching DataType, click Add, and re-confirm OK if needed!
                if post_dlg is not None and "tag name - add" in (post_dlg.title or "").lower():
                    is_str = item["object_type"] in ("Dynamic Text", "Text Entry")
                    if hasattr(self.backend, "resolve_ea9_tag_add_dialog"):
                        if self.backend.resolve_ea9_tag_add_dialog(  # type: ignore[attr-defined]
                            post_dlg.handle,
                            object_type=item["object_type"],
                            expect_string=is_str,
                        ):
                            entry["configured_fields"].append("auto_added_internal_tag:True")
                    time.sleep(0.15)
                    post_dlg = self.backend.get_active_dialog(main.handle, main.pid)
                    if post_dlg is not None and post_dlg.handle == prop_dlg_handle:
                        try:
                            self.backend.click_control(prop_dlg_handle, ControlSpec(name="OK", control_type="Button"))
                        except Exception:
                            self.backend.send_keys(prop_dlg_handle, "{ENTER}")
                        re_dl = time.time() + 0.55
                        while time.time() < re_dl:
                            time.sleep(0.03)
                            post_dlg = self.backend.get_active_dialog(main.handle, main.pid)
                            if post_dlg is None or post_dlg.handle != prop_dlg_handle:
                                break

                if post_dlg is not None and (
                    post_dlg.class_name == "#32770"
                    or "error" in (post_dlg.title or "").lower()
                    or post_dlg.handle != prop_dlg_handle
                ):
                    err_text = self.backend.read_dialog_message_text(post_dlg.handle) or post_dlg.title
                    cleaned = _force_close_stuck_dialogs()
                    entry["error"] = f"C-more EA9 validation error: {err_text}"
                    entry["cleaned_dialogs"] = cleaned
                    results.append(entry)
                    continue

                if post_dlg is not None and post_dlg.handle == prop_dlg_handle:
                    closed_ok = self._confirm_dialog_ok_and_wait_closed(main, prop_dlg_handle, timeout=1.6)
                    if not closed_ok:
                        after_err = self.backend.get_active_dialog(main.handle, main.pid)
                        err_text = (
                            self.backend.read_dialog_message_text(after_err.handle)
                            if after_err is not None
                            else "EA9 property dialog remained open after OK"
                        )
                        cleaned = _force_close_stuck_dialogs()
                        entry["error"] = f"Object dialog did not close: {err_text}"
                        entry["cleaned_dialogs"] = cleaned
                        results.append(entry)
                        continue

                time.sleep(0.06)

                # Sub-second 1-pixel Left, Top, Width, Height via EA9's docked Property List DataGridView!
                geom_res = self.backend.set_selected_object_geometry_via_property_list(
                    main.handle,
                    main.pid,
                    left=item["x"],
                    top=item["y"],
                    width=item["width"],
                    height=item["height"],
                )
                if geom_res.get("ok"):
                    entry["geometry"] = {
                        "x": item["x"],
                        "y": item["y"],
                        "width": item["width"],
                        "height": item["height"],
                    }
                    entry["resized_to"] = [item["width"], item["height"]]
                else:
                    entry["geometry_warn"] = geom_res.get("error")

                entry["ok"] = True
                entry["dropped_at"] = [drop_x, drop_y]
            except Exception as exc:
                _force_close_stuck_dialogs()
                entry["error"] = str(exc)
            results.append(entry)

        self.backend.close_floating_property_panes(main.handle, main.pid)

        placed = sum(1 for r in results if r["ok"])
        self.safety.record_audit(
            "cmore_place_objects_batch",
            target=f"screen:{screen_number or 'active'}",
            details={"requested": len(validated), "placed": placed},
        )
        return {
            "ok": placed == len(validated),
            "requested_count": len(validated),
            "placed_count": placed,
            "grid_state": grid_state,
            "results": results,
        }

    # -------------------------------------------------------------------------
    # Menu Commands & Generic UI Inspection / Actions / Screenshots
    # -------------------------------------------------------------------------

    def run_menu_command(
        self,
        command: str | int,
        *,
        confirm_live_panel: bool = False,
        target: str | None = None,
        wait_for_dialog_seconds: float = 2.5,
    ) -> dict[str, Any]:
        """Dispatch any verified C-more EA9 v6.8 menu command by canonical name or Win32 ID."""
        if isinstance(command, int):
            cmd_id = command
            cmd_name = next((k for k, v in CMORE_MENU_COMMANDS.items() if v == cmd_id), f"id:{cmd_id}")
        else:
            key = command.strip().lower()
            if key not in CMORE_MENU_COMMANDS:
                raise ValueError(
                    f"Unknown C-more EA9 menu command {command!r}. "
                    "Call cmore_list_menu_commands or read cmore://knowledge/menu-commands."
                )
            cmd_name = key
            cmd_id = CMORE_MENU_COMMANDS[key]

        is_live = cmd_name in LIVE_PANEL_COMMANDS
        if is_live:
            self.safety.check_write_allowed(
                f"menu:{cmd_name}",
                target=target or self.config.default_panel_ip or "live_panel",
                confirm_live_panel=confirm_live_panel,
                is_live_panel_action=True,
            )

        main = self._require_main_window()
        posted = self.backend.post_menu_command(main.handle, cmd_id)
        dlg = self._wait_for_dialog(main, timeout=wait_for_dialog_seconds) if wait_for_dialog_seconds > 0 else None
        self.safety.record_audit(
            "cmore_menu_command",
            target=cmd_name,
            details={"command_id": cmd_id, "posted": posted, "live_panel": is_live},
        )
        return {
            "ok": posted,
            "command_name": cmd_name,
            "command_id": cmd_id,
            "active_dialog": dlg.to_dict() if dlg else None,
        }

    def inspect_ui(
        self,
        *,
        target: str = "auto",
        max_depth: int = 4,
        max_controls: int = 120,
        control_type: str | None = None,
    ) -> dict[str, Any]:
        """Inspect UIA controls of the active dialog (if any) or main EA-PGM.exe Ver 6.8 window."""
        main = self._require_main_window()
        dlg = self.backend.get_active_dialog(main.handle, main.pid)
        if target == "dialog" or (target == "auto" and dlg is not None):
            if dlg is None:
                return {"ok": False, "error": "No active modal dialog found.", "controls": []}
            win = dlg
        else:
            win = main
        controls = self.backend.inspect_controls(
            win.handle,
            max_depth=max_depth,
            max_controls=max_controls,
            control_type_filter=control_type,
        )
        return {
            "ok": True,
            "window": win.to_dict(),
            "control_count": len(controls),
            "controls": controls,
        }

    def ui_action(
        self,
        action: str,
        *,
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
        """Execute a UI action: click, set_text, select_combo, set_tag_combo, send_keys, click_xy, double_click_xy, right_click_xy, drag_drop."""
        main = self._require_main_window()
        dlg = self.backend.get_active_dialog(main.handle, main.pid)
        win = dlg if (target == "dialog" or (target == "auto" and dlg is not None)) else main
        if win is None:
            win = main

        act = action.strip().lower()
        spec = ControlSpec(
            name=name,
            name_regex=name_regex,
            automation_id=automation_id,
            control_type=control_type,
            class_name=class_name,
            found_index=found_index,
        )

        if act == "click":
            res = self.backend.click_control(win.handle, spec)
        elif act == "set_text":
            res = self.backend.set_control_text(win.handle, spec, text or "")
        elif act == "select_combo":
            res = self.backend.select_combo(win.handle, spec, item_text=text, index=index)
        elif act == "set_tag_combo":
            res = self.backend.set_tag_combo(win.handle, spec, text or "")
        elif act == "send_keys":
            self.backend.send_keys(win.handle, keys or text or "")
            res = {"sent_keys": keys or text or ""}
        elif act in ("click_xy", "double_click_xy", "right_click_xy"):
            if x is None or y is None:
                raise ValueError(f"{act} requires x and y physical screen coordinates.")
            self.backend.click_screen(
                x, y, double=(act == "double_click_xy"), right=(act == "right_click_xy")
            )
            res = {"action": act, "x": x, "y": y}
        elif act == "drag_drop":
            if None in (x, y, x2, y2):
                raise ValueError("drag_drop requires x, y, x2, y2 physical screen coordinates.")
            self.backend.drag_drop_screen(int(x), int(y), int(x2), int(y2))  # type: ignore[arg-type]
            res = {"action": "drag_drop", "from": [x, y], "to": [x2, y2]}
        else:
            raise ValueError(
                f"Unknown ui_action {action!r}. Supported: click, set_text, select_combo, "
                "set_tag_combo, send_keys, click_xy, double_click_xy, right_click_xy, drag_drop."
            )

        self.safety.record_audit("cmore_ui_action", target=win.title, details={"action": act})
        return {"ok": True, "window_title": win.title, "result": res}

    def screenshot(self, *, target: str = "main", output_path: str | None = None) -> bytes:
        """Capture unoccluded PNG screenshot of EA-PGM.exe Ver 6.8, active dialog, Simulator, or full screen."""
        handle: int | None = None
        if target == "simulator":
            sim = self.backend.find_simulator_window()
            if sim:
                handle = sim.handle
        elif target == "dialog":
            main = self._require_main_window()
            dlg = self.backend.get_active_dialog(main.handle, main.pid)
            handle = dlg.handle if dlg else main.handle
        elif target == "main":
            main = self._require_main_window()
            handle = main.handle
        return self.backend.capture_screenshot(handle=handle, output_path=output_path)

    # =========================================================================
    # V2.0 Tier 1-3 Live Automation Methods
    # =========================================================================

    _PROTOCOL_GUI_NAMES: dict[str, str] = {
        "2510": "Do-more Ethernet (Built-in memory only)",
        "domore_ethernet": "Do-more Ethernet (Built-in memory only)",
        "do-more ethernet": "Do-more Ethernet (Built-in memory only)",
        "automationdirect do-more ethernet": "Do-more Ethernet (Built-in memory only)",
        "2511": "Do-more Ethernet Symbolic Addressing (Full Memory)",
        "domore_symbolic_ethernet": "Do-more Ethernet Symbolic Addressing (Full Memory)",
        "do-more symbolic ethernet": "Do-more Ethernet Symbolic Addressing (Full Memory)",
        "automationdirect do-more symbolic ethernet": "Do-more Ethernet Symbolic Addressing (Full Memory)",
        "2500": "Do-more Serial (Built-in memory only)",
        "domore_serial": "Do-more Serial (Built-in memory only)",
        "2501": "Do-more Serial Symbolic Addressing (Full Memory)",
        "domore_symbolic_serial": "Do-more Serial Symbolic Addressing (Full Memory)",
        "212": "Productivity Ethernet",
        "productivity_ethernet": "Productivity Ethernet",
        "automationdirect productivity series ethernet": "Productivity Ethernet",
        "201": "Productivity Serial",
        "211": "Modbus TCP/IP Ethernet",
        "modbus_tcp": "Modbus TCP/IP Ethernet",
        "modbus tcp/ip": "Modbus TCP/IP Ethernet",
        "200": "Modbus RTU",
        "modbus_rtu": "Modbus RTU",
        "click_ethernet": "CLICK Ethernet",
        "click ethernet": "CLICK Ethernet",
        "click_serial": "CLICK Serial",
        "click serial": "CLICK Serial",
        "409": "EtherNet/IP Client Tag-Based (Control/CompactLogix)",
        "407": "EtherNet/IP Client (MicroLogix 1100/1400)",
        "415": "EtherNet/IP Client Tag-Based (Micro800)",
    }

    def _resolve_gui_protocol_label(self, raw_proto: str | int | None) -> str | None:
        if raw_proto is None:
            return None
        s = str(raw_proto).strip()
        if not s:
            return None
        key = s.lower().replace("-", "-")
        if key in self._PROTOCOL_GUI_NAMES:
            return self._PROTOCOL_GUI_NAMES[key]
        key_u = key.replace(" ", "_")
        if key_u in self._PROTOCOL_GUI_NAMES:
            return self._PROTOCOL_GUI_NAMES[key_u]
        return s

    def _set_win32_ip_control(self, dlg_handle: int, ip_ctrl_id: int, ip_str: str) -> bool:
        """Populate a Win32 SysIPAddress32 (4 child Edit octets) inside Panel Manager / Protocol Setup."""
        parts = [p.strip() for p in ip_str.strip().split(".")]
        if len(parts) != 4 or not all(p.isdigit() and 0 <= int(p) <= 255 for p in parts):
            raise ValueError(f"Invalid IPv4 address {ip_str!r}.")
        if not hasattr(self.backend, "_enum_hwnd_controls"):
            self.backend.set_control_text(dlg_handle, ControlSpec(automation_id=str(ip_ctrl_id)), ip_str)
            return True
        ctrls = self.backend._enum_hwnd_controls(dlg_handle, visible_only=True)  # type: ignore[attr-defined]
        octet_edits = sorted(
            [c for c in ctrls if c.ctrl_id == ip_ctrl_id and c.class_name.lower() == "edit"],
            key=lambda c: c.rect.left,
        )
        if len(octet_edits) == 4:
            for ed, oct_val in zip(octet_edits, parts, strict=True):
                self.backend._send_msg_timeout(ed.hwnd, 0x000C, 0, oct_val)  # type: ignore[attr-defined]
            return True
        ip_sys = next((c for c in ctrls if c.ctrl_id == ip_ctrl_id and "ipaddress" in c.class_name.lower()), None)
        if ip_sys is not None:
            # IPM_SETADDRESS = WM_USER + 101 = 0x0465, packed (b0<<24)|(b1<<16)|(b2<<8)|b3
            packed = (int(parts[0]) << 24) | (int(parts[1]) << 16) | (int(parts[2]) << 8) | int(parts[3])
            self.backend._send_msg_timeout(ip_sys.hwnd, 0x0465, 0, packed)  # type: ignore[attr-defined]
            return True
        return False

    def create_project(
        self,
        project_name: str,
        save_dir: str,
        *,
        panel_model: str = "EA9-T10CL",
        orientation: str = "Landscape (Default)",
        plc_protocol: str | int | None = "Do-more Ethernet (Built-in memory only)",
        plc_ip: str | None = None,
        plc_port: int | None = None,
    ) -> dict[str, Any]:
        """Atomically create a brand-new C-more EA9 `.eap9` project via Start a Project (40290) + optional Panel Manager IP setup."""
        self.safety.check_write_allowed("cmore_create_project", target=f"{save_dir}\\{project_name}", is_live_panel_action=False)
        clean_stem = Path(project_name).stem.strip()
        if not clean_stem:
            raise ValueError("project_name must not be empty.")
        dest_dir = Path(save_dir)
        dest_dir.mkdir(parents=True, exist_ok=True)
        expected_eap9 = dest_dir / f"{clean_stem}.eap9"
        if expected_eap9.is_file():
            self.safety.backup_file(str(expected_eap9), reason="pre_create_project_overwrite")

        if self.backend.find_cmore_window() is None:
            self.launch(wait_seconds=4.0, maximize=True)
        main = self._require_main_window()
        self._dismiss_dialogs(main, max_rounds=3)

        self.backend.bring_to_foreground(main.handle)
        self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["file.start_project"])
        dlg = self._wait_for_dialog(main, timeout=5.0)
        if dlg is None:
            raise UIAutomationError("Start a Project dialog (40290) did not appear.")

        applied: list[str] = []
        # Select 'Make a New Project' radio (cid=1206) if present
        try:
            self.backend.click_control(dlg.handle, ControlSpec(automation_id="1206"))
            time.sleep(0.12)
        except Exception:
            pass

        # Set Save Location (Edit 1240) and Project Name (Edit 1218)
        if hasattr(self.backend, "_enum_hwnd_controls"):
            ctrls = self.backend._enum_hwnd_controls(dlg.handle, visible_only=True)  # type: ignore[attr-defined]
            for cid, val, lbl in ((1240, str(dest_dir), "save_dir"), (1218, clean_stem, "project_name")):
                ed = next((c for c in ctrls if c.ctrl_id == cid), None)
                if ed:
                    self.backend._send_msg_timeout(ed.hwnd, 0x000C, 0, val)  # type: ignore[attr-defined]
                    applied.append(f"{lbl}:{val}")
            cb_panel = next((c for c in ctrls if c.ctrl_id == 1233), None)
            if cb_panel and self.backend._select_combo_hwnd_text(cb_panel.hwnd, panel_model.strip().upper()) >= 0:  # type: ignore[attr-defined]
                applied.append(f"panel_model:{panel_model.strip().upper()}")
            cb_ori = next((c for c in ctrls if c.ctrl_id == 1235), None)
            if cb_ori and orientation:
                if self.backend._select_combo_hwnd_text(cb_ori.hwnd, orientation) >= 0:  # type: ignore[attr-defined]
                    applied.append(f"orientation:{orientation}")
            proto_lbl = self._resolve_gui_protocol_label(plc_protocol)
            if proto_lbl:
                cb_brand = next((c for c in ctrls if c.ctrl_id == 1236), None)
                if cb_brand:
                    self.backend._select_combo_hwnd_text(cb_brand.hwnd, "[All]")  # type: ignore[attr-defined]
                    time.sleep(0.12)
                ctrls2 = self.backend._enum_hwnd_controls(dlg.handle, visible_only=True)  # type: ignore[attr-defined]
                cb_proto = next((c for c in ctrls2 if c.ctrl_id == 1234), None)
                if cb_proto and self.backend._select_combo_hwnd_text(cb_proto.hwnd, proto_lbl) >= 0:  # type: ignore[attr-defined]
                    applied.append(f"plc_protocol:{proto_lbl}")
        else:
            self.backend.set_control_text(dlg.handle, ControlSpec(automation_id="1240"), str(dest_dir))
            self.backend.set_control_text(dlg.handle, ControlSpec(automation_id="1218"), clean_stem)
            self.backend.select_combo(dlg.handle, ControlSpec(automation_id="1233"), item_text=panel_model)
            applied.extend([f"save_dir:{dest_dir}", f"project_name:{clean_stem}", f"panel_model:{panel_model}"])

        # Confirm OK on Start a Project and handle any 'Save changes to previous project?' ('No') / Overwrite ('Yes') prompts
        self.backend.click_control(dlg.handle, ControlSpec(name="OK", control_type="Button"))
        deadline = time.time() + 8.0
        while time.time() < deadline:
            time.sleep(0.20)
            cur = self.backend.get_active_dialog(main.handle, main.pid)
            if cur is None:
                break
            if cur.handle == dlg.handle:
                continue
            msg = (self.backend.read_dialog_message_text(cur.handle) or cur.title).lower()
            if "save changes" in msg:
                try:
                    self.backend.click_control(cur.handle, ControlSpec(name="No", control_type="Button"))
                    applied.append("previous_project_unsaved:No")
                    continue
                except Exception:
                    pass
            for bname in ("Yes", "OK"):
                try:
                    self.backend.click_control(cur.handle, ControlSpec(name=bname, control_type="Button"))
                    applied.append(f"prompt:{bname}")
                    break
                except Exception:
                    continue

        time.sleep(0.5)
        pm_res: dict[str, Any] | None = None
        if plc_ip is not None or plc_port is not None:
            pm_res = self.configure_panel_manager(plc_ip=plc_ip, plc_port=plc_port)

        self.save_project(target_path=str(expected_eap9) if not expected_eap9.is_file() else None)
        self.safety.record_audit("cmore_create_project", target=str(expected_eap9), details={"applied": applied})
        return {
            "ok": True,
            "project_path": str(expected_eap9),
            "applied": applied,
            "panel_manager": pm_res,
            "state": self.get_state(),
        }

    def configure_panel_manager(
        self,
        *,
        panel_model: str | None = None,
        start_screen: int | None = None,
        screen_saver_minutes: int | None = None,
        default_language: int | None = None,
        device_name: str = "DEV001",
        plc_protocol: str | int | None = None,
        plc_ip: str | None = None,
        plc_port: int | None = None,
        poll_time_ms: int | None = None,
    ) -> dict[str, Any]:
        """Automate Setup -> Panel Manager (40404) for EA9 panel hardware settings and Ethernet/Serial DEV001 PLC IP/protocol."""
        self.safety.check_write_allowed("cmore_configure_panel_manager", target="setup.panel_manager", is_live_panel_action=False)
        main = self._require_main_window()
        self.backend.bring_to_foreground(main.handle)
        self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["setup.panel_manager"])
        dlg: WindowInfo | None = None
        dl = time.time() + 5.0
        while time.time() < dl:
            cand = self.backend.get_active_dialog(main.handle, main.pid)
            if cand is not None and (
                "panel manager" in (cand.title or "").lower()
                or not hasattr(self.backend, "_user32")
            ):
                dlg = cand
                break
            if cand is not None and cand.class_name == "#32770":
                # Dismiss any lingering Save/Notice #32770 popup so Panel Manager can open
                for bn in ("OK", "Yes"):
                    try:
                        self.backend.click_control(cand.handle, ControlSpec(name=bn, control_type="Button"))
                        break
                    except Exception:
                        pass
            time.sleep(0.15)
        if dlg is None:
            raise UIAutomationError("Panel Manager dialog (40404) did not appear.")

        applied: list[str] = []

        def _click_tree_item(substr: str) -> bool:
            try:
                ctrls = self.backend.inspect_controls(dlg.handle, max_depth=5, max_controls=140, control_type_filter="TreeItem")
                ti = next((c for c in ctrls if substr.lower() in (c.get("name") or "").lower()), None)
                if ti:
                    self.backend.click_screen(int(ti["center_x"]), int(ti["center_y"]))
                    time.sleep(0.20)
                    return True
            except Exception:
                pass
            return False

        if any(v is not None for v in (panel_model, start_screen, screen_saver_minutes, default_language)):
            self.backend.bring_to_foreground(dlg.handle)
            _click_tree_item("Panel")
            if panel_model:
                if hasattr(self.backend, "_enum_hwnd_controls"):
                    pmc = self.backend._enum_hwnd_controls(dlg.handle, visible_only=True)  # type: ignore[attr-defined]
                    cb1008 = next((c for c in pmc if c.ctrl_id == 1008), None)
                    if cb1008:
                        self.backend._select_combo_hwnd_text(cb1008.hwnd, panel_model.strip().upper())  # type: ignore[attr-defined]
                else:
                    self.backend.select_combo(dlg.handle, ControlSpec(automation_id="1008"), item_text=panel_model.strip().upper())
                time.sleep(0.2)
                cur = self.backend.get_active_dialog(main.handle, main.pid)
                if cur and cur.handle != dlg.handle:
                    for bn in ("Yes", "OK"):
                        try:
                            self.backend.click_control(cur.handle, ControlSpec(name=bn, control_type="Button"))
                            break
                        except Exception:
                            pass
                    time.sleep(0.2)
                applied.append(f"panel_model:{panel_model.strip().upper()}")

            def _set_pm_edit(cid: int, val_s: str) -> bool:
                if hasattr(self.backend, "_enum_hwnd_controls"):
                    pmc = self.backend._enum_hwnd_controls(dlg.handle, visible_only=True)  # type: ignore[attr-defined]
                    ed = next((c for c in pmc if c.ctrl_id == cid), None)
                    if ed:
                        self.backend._send_msg_timeout(ed.hwnd, 0x000C, 0, val_s)  # type: ignore[attr-defined]
                        return True
                try:
                    self.backend.set_control_text(dlg.handle, ControlSpec(automation_id=str(cid)), val_s)
                    return True
                except Exception:
                    return False

            if start_screen is not None and _set_pm_edit(8260, str(int(start_screen))):
                applied.append(f"start_screen:{int(start_screen)}")
            if screen_saver_minutes is not None and _set_pm_edit(8263, str(int(screen_saver_minutes))):
                applied.append(f"screen_saver_minutes:{int(screen_saver_minutes)}")
            if default_language is not None and _set_pm_edit(8265, str(int(default_language))):
                applied.append(f"default_language:{int(default_language)}")

        if any(v is not None for v in (plc_protocol, plc_ip, plc_port, poll_time_ms)):
            if not _click_tree_item(device_name):
                _click_tree_item("Ethernet")
                _click_tree_item(device_name)
            proto_lbl = self._resolve_gui_protocol_label(plc_protocol)
            if proto_lbl:
                if hasattr(self.backend, "_enum_hwnd_controls"):
                    pmc = self.backend._enum_hwnd_controls(dlg.handle, visible_only=True)  # type: ignore[attr-defined]
                    cb1011 = next((c for c in pmc if c.ctrl_id == 1011), None)
                    if cb1011 and self.backend._select_combo_hwnd_text(cb1011.hwnd, proto_lbl) >= 0:  # type: ignore[attr-defined]
                        applied.append(f"plc_protocol:{proto_lbl}")
                else:
                    self.backend.select_combo(dlg.handle, ControlSpec(automation_id="1011"), item_text=proto_lbl)
                    applied.append(f"plc_protocol:{proto_lbl}")
                time.sleep(0.25)
                cur = self.backend.get_active_dialog(main.handle, main.pid)
                if cur and cur.handle != dlg.handle:
                    for bn in ("Yes", "OK"):
                        try:
                            self.backend.click_control(cur.handle, ControlSpec(name=bn, control_type="Button"))
                            break
                        except Exception:
                            pass
                    time.sleep(0.20)
            if plc_ip is not None:
                if self._set_win32_ip_control(dlg.handle, 8153, plc_ip):
                    applied.append(f"plc_ip:{plc_ip}")
            if plc_port is not None:
                if hasattr(self.backend, "_enum_hwnd_controls"):
                    pmc = self.backend._enum_hwnd_controls(dlg.handle, visible_only=True)  # type: ignore[attr-defined]
                    ed_port = next((c for c in pmc if c.ctrl_id == 6025), None)
                    if ed_port:
                        self.backend._send_msg_timeout(ed_port.hwnd, 0x000C, 0, str(int(plc_port)))  # type: ignore[attr-defined]
                        applied.append(f"plc_port:{int(plc_port)}")
                else:
                    self.backend.set_control_text(dlg.handle, ControlSpec(automation_id="6025"), str(int(plc_port)))
                    applied.append(f"plc_port:{int(plc_port)}")
            if poll_time_ms is not None:
                if hasattr(self.backend, "_enum_hwnd_controls"):
                    pmc = self.backend._enum_hwnd_controls(dlg.handle, visible_only=True)  # type: ignore[attr-defined]
                    ed_poll = next((c for c in pmc if c.ctrl_id == 6029), None)
                    if ed_poll:
                        self.backend._send_msg_timeout(ed_poll.hwnd, 0x000C, 0, str(int(poll_time_ms)))  # type: ignore[attr-defined]
                        applied.append(f"poll_time_ms:{int(poll_time_ms)}")

        # Click OK (cid=8093) on Panel Manager and confirm any protocol-change notice
        try:
            self.backend.click_control(dlg.handle, ControlSpec(automation_id="8093"))
        except Exception:
            self.backend.click_control(dlg.handle, ControlSpec(name="OK", control_type="Button"))
        time.sleep(0.35)
        dismissed = self._dismiss_dialogs(main, max_rounds=4)
        self.safety.record_audit("cmore_configure_panel_manager", target=device_name, details={"applied": applied})
        return {"ok": True, "applied": applied, "dismissed_dialogs": dismissed, "state": self.get_state()}

    # -------------------------------------------------------------------------
    # Generic WinForms Database Export / Import Helper (.XLS & Screen Images)
    # -------------------------------------------------------------------------

    def _run_winforms_folder_stem_export(
        self,
        command_key: str,
        output_path: str,
        *,
        radio_label: str | None = None,
        expected_globs: list[str] | None = None,
        checkbox_options: dict[str, bool] | None = None,
    ) -> dict[str, Any]:
        """Automate EA9 v6.8's WinForms folder+filename export dialogs (40439 Event, 40372 Message, 40374 Addr, 40376 Lang, 40296 Images)."""
        main = self._require_main_window()
        out_p = Path(output_path)
        folder = out_p if out_p.suffix == "" else out_p.parent
        folder.mkdir(parents=True, exist_ok=True)
        stem = out_p.name if out_p.suffix == "" else out_p.stem

        # Remove stale pre-existing .XLS export files for this stem so polling never returns a stale artifact
        if out_p.suffix.lower() == ".xls":
            for stale in (
                out_p,
                folder / f"{stem}.XLS",
                folder / f"{stem}.xls",
                folder / f"(Mail){stem}.XLS",
                folder / f"(FTP){stem}.XLS",
            ):
                if stale.is_file():
                    try:
                        stale.unlink()
                    except OSError:
                        pass
        export_started_at = time.time() - 0.5

        self.backend.bring_to_foreground(main.handle)
        self._dismiss_dialogs(main, max_rounds=3)
        self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS[command_key])
        dlg: WindowInfo | None = None
        dl_exp = time.time() + 5.0
        while time.time() < dl_exp:
            cand = self.backend.get_active_dialog(main.handle, main.pid)
            if cand is not None:
                if "export" in (cand.title or "").lower() or not hasattr(self.backend, "_user32"):
                    dlg = cand
                    break
                # Dismiss any stale #32770 or residual editor dialog so Export can open
                self.backend.close_window(cand.handle)
            time.sleep(0.15)
        if dlg is None:
            raise UIAutomationError(f"Export dialog for {command_key} did not appear.")
        dlg_h = dlg.handle

        if hasattr(self.backend, "_enum_hwnd_controls"):
            from pywinauto.keyboard import send_keys as pwa_send_keys

            ctrls = self.backend._enum_hwnd_controls(dlg_h, visible_only=True)  # type: ignore[attr-defined]
            edits = sorted(
                [c for c in ctrls if ".edit." in c.class_name.lower() or c.class_name.lower() == "edit"],
                key=lambda c: c.rect.top,
            )
            if len(edits) >= 2:
                for ed, val in ((edits[0], str(folder)), (edits[1], stem)):
                    self.backend._send_msg_timeout(ed.hwnd, 0x000C, 0, val)  # type: ignore[attr-defined]
                    self.backend.click_screen((ed.rect.left + ed.rect.right) // 2, (ed.rect.top + ed.rect.bottom) // 2)
                    time.sleep(0.035)
                    pwa_send_keys("{END}{SPACE}{BACKSPACE}", pause=0.01)
            if radio_label:
                rb = next(
                    (
                        c
                        for c in ctrls
                        if ".button." in c.class_name.lower() and radio_label.lower() in c.text.strip().lower()
                    ),
                    None,
                )
                if rb:
                    self.backend.click_screen((rb.rect.left + rb.rect.right) // 2, (rb.rect.top + rb.rect.bottom) // 2)
                    time.sleep(0.08)
            if checkbox_options:
                for sub_lbl, want_val in checkbox_options.items():
                    cb = next(
                        (
                            c
                            for c in ctrls
                            if ".button." in c.class_name.lower() and sub_lbl.lower() in c.text.strip().lower()
                        ),
                        None,
                    )
                    if cb:
                        self.backend._set_checkbox_hwnd(cb.hwnd, want_val)  # type: ignore[attr-defined]
            exp_btn = next(
                (c for c in ctrls if ".button." in c.class_name.lower() and c.text.strip().lower() == "export"),
                None,
            )
            if exp_btn:
                self.backend.click_screen(
                    (exp_btn.rect.left + exp_btn.rect.right) // 2,
                    (exp_btn.rect.top + exp_btn.rect.bottom) // 2,
                )
            else:
                self.backend.click_control(dlg_h, ControlSpec(name="Export", control_type="Button"))
        else:
            self.backend.click_control(dlg_h, ControlSpec(name="Export", control_type="Button"))

        globs = expected_globs or [f"{stem}.XLS", f"{stem}.xls", f"*{stem}*.XLS", f"*{stem}*.xls"]
        found_files: list[Path] = []
        dismissed: list[str] = []
        deadline = time.time() + 7.5
        while time.time() < deadline:
            time.sleep(0.20)
            cur = self.backend.get_active_dialog(main.handle, main.pid)
            if cur is not None and cur.class_name == "#32770" and cur.handle != dlg_h:
                msg_txt = self.backend.read_dialog_message_text(cur.handle)
                for bname in ("Yes", "OK"):
                    try:
                        self.backend.click_control(cur.handle, ControlSpec(name=bname, control_type="Button"))
                        dismissed.append(f"{cur.title}:{bname}({msg_txt[:60]})")
                        break
                    except Exception:
                        continue
            for pat in globs:
                for m_file in sorted(folder.glob(pat)):
                    if m_file.exists() and m_file not in found_files:
                        try:
                            if m_file.is_file() and m_file.stat().st_mtime < export_started_at:
                                continue
                        except OSError:
                            pass
                        found_files.append(m_file)
            if found_files:
                break

        time.sleep(0.20)
        dismissed.extend(self._dismiss_dialogs(main, max_rounds=4))
        cur_after = self.backend.get_active_dialog(main.handle, main.pid)
        if cur_after is not None and cur_after.handle == dlg_h:
            self.backend.close_window(dlg_h)
            time.sleep(0.20)

        return {
            "ok": len(found_files) > 0,
            "folder": str(folder),
            "stem": stem,
            "files": [str(f) for f in found_files],
            "dismissed_dialogs": dismissed,
        }

    def _run_two_step_xls_import(
        self,
        command_key: str,
        xls_path: str,
        *,
        radio_aid: str | None = None,
        contain_header_row: bool | None = True,
        overwrite: bool | None = True,
    ) -> dict[str, Any]:
        """Automate EA9 v6.8's two-step `.XLS` Import (#32770 Open -> WinForms Import dialog -> Import button)."""
        p = Path(xls_path)
        if not p.is_file():
            raise FileNotFoundError(f"Import .XLS file not found: {xls_path}")
        main = self._require_main_window()
        self.backend.bring_to_foreground(main.handle)
        self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS[command_key])
        odlg = self._wait_for_dialog(main, timeout=5.0)
        if odlg is None:
            raise UIAutomationError(f"Open file dialog for {command_key} did not appear.")

        steps: list[str] = []
        if odlg.class_name == "#32770" or "open" in odlg.title.lower():
            open_h = odlg.handle
            self.backend.complete_file_dialog(open_h, str(p), mode="open")
            steps.append("completed_open_file_dialog")
            idlg: WindowInfo | None = None
            dl = time.time() + 5.0
            while time.time() < dl:
                time.sleep(0.15)
                cand = self.backend.get_active_dialog(main.handle, main.pid)
                if cand is not None and cand.handle != open_h:
                    idlg = cand
                    break
        else:
            idlg = odlg

        if idlg is None:
            return {"ok": True, "xls_path": str(p), "steps": steps, "state": self.get_state()}

        if idlg.class_name == "#32770" and "error" in idlg.title.lower():
            err_msg = self.backend.read_dialog_message_text(idlg.handle) or idlg.title
            self._dismiss_dialogs(main, max_rounds=3)
            return {"ok": False, "error": err_msg, "xls_path": str(p), "steps": steps}

        if radio_aid:
            try:
                self.backend.click_control(idlg.handle, ControlSpec(automation_id=radio_aid))
                steps.append(f"radio:{radio_aid}")
                time.sleep(0.08)
            except Exception:
                pass

        if hasattr(self.backend, "_enum_hwnd_controls"):
            ictrls = self.backend._enum_hwnd_controls(idlg.handle, visible_only=True)  # type: ignore[attr-defined]
            if contain_header_row is not None:
                cb_hdr = next(
                    (c for c in ictrls if ".button." in c.class_name.lower() and "header" in c.text.lower()),
                    None,
                )
                if cb_hdr:
                    self.backend._set_checkbox_hwnd(cb_hdr.hwnd, contain_header_row)  # type: ignore[attr-defined]
                    steps.append(f"header_row:{contain_header_row}")
            if overwrite is not None:
                cb_ov = next(
                    (c for c in ictrls if ".button." in c.class_name.lower() and "overwrite" in c.text.lower()),
                    None,
                )
                if cb_ov:
                    self.backend._set_checkbox_hwnd(cb_ov.hwnd, overwrite)  # type: ignore[attr-defined]
                    steps.append(f"overwrite:{overwrite}")
            imp_b = next(
                (c for c in ictrls if ".button." in c.class_name.lower() and c.text.strip().lower() == "import"),
                None,
            )
            if imp_b:
                self.backend.bring_to_foreground(idlg.handle)
                self.backend.click_screen(
                    (imp_b.rect.left + imp_b.rect.right) // 2,
                    (imp_b.rect.top + imp_b.rect.bottom) // 2,
                )
                steps.append("clicked_import")
            else:
                self.backend.click_control(idlg.handle, ControlSpec(name="Import", control_type="Button"))
                steps.append("clicked_import")
        else:
            self.backend.click_control(idlg.handle, ControlSpec(name="Import", control_type="Button"))
            steps.append("clicked_import")

        time.sleep(0.85)
        post = self.backend.get_active_dialog(main.handle, main.pid)
        log_view_text = ""
        if post is not None and "log view" in (post.title or "").lower():
            try:
                w_lv = self.backend._window_from_handle(post.handle)  # type: ignore[attr-defined]
                for d in w_lv.descendants():
                    if str(d.element_info.automation_id or "") == "textBox_Log":
                        try:
                            log_view_text = str(d.iface_value.CurrentValue or "").strip()
                        except Exception:
                            log_view_text = str(d.window_text() or "").strip()
                        break
            except Exception:
                pass
            if log_view_text:
                self._dismiss_dialogs(main, max_rounds=5)
                return {
                    "ok": False,
                    "error": f"{post.title}: {log_view_text}",
                    "xls_path": str(p),
                    "steps": steps,
                }
        if post is not None and (
            "error" in post.title.lower()
            or "error" in (self.backend.read_dialog_message_text(post.handle) or "").lower()
        ):
            err_txt = self.backend.read_dialog_message_text(post.handle) or post.title
            self._dismiss_dialogs(main, max_rounds=4)
            return {"ok": False, "error": err_txt, "xls_path": str(p), "steps": steps}

        dismissed = self._dismiss_dialogs(main, max_rounds=5)
        steps.extend([f"dismissed:{d}" for d in dismissed])
        return {"ok": True, "xls_path": str(p), "steps": steps, "state": self.get_state()}

    def export_event_manager(self, output_xls_path: str, *, mode: str = "simple") -> dict[str, Any]:
        """Export Event Manager Database to `.XLS` (`mode='simple'` -> `Simple(Alarm)` or `mode='all'` -> `All`)."""
        radio = "Simple(Alarm)" if mode.strip().lower() == "simple" else "All"
        res = self._run_winforms_folder_stem_export(
            "file.export.event_manager",
            output_xls_path,
            radio_label=radio,
        )
        exported = res["files"][0] if res["files"] else None
        parsed = parse_event_xls(exported) if exported else {"count": 0, "events": []}
        self.safety.record_audit("cmore_export_event_manager", target=str(exported or output_xls_path))
        return {
            "ok": res["ok"],
            "mode": mode.strip().lower(),
            "exported_path": exported,
            "event_count": parsed.get("count", 0),
            "events_preview": parsed.get("events", [])[:20],
            "dismissed_dialogs": res["dismissed_dialogs"],
        }

    def import_event_manager(
        self,
        xls_path: str,
        *,
        mode: str = "simple",
        overwrite: bool = True,
    ) -> dict[str, Any]:
        """Import a binary `.XLS` Event Manager Database (`mode='simple'` or `'all'`) into the active EA9 project."""
        self.safety.check_write_allowed("cmore_import_event_manager", target=xls_path, is_live_panel_action=False)
        radio_aid = "radioButton_Action_Simple" if mode.strip().lower() == "simple" else "radioButton_Action_All"
        res = self._run_two_step_xls_import(
            "file.import.event_manager",
            xls_path,
            radio_aid=radio_aid,
            contain_header_row=None,
            overwrite=overwrite,
        )
        self.safety.record_audit("cmore_import_event_manager", target=xls_path, details={"ok": res.get("ok")})
        return res

    def export_message_database(self, output_xls_path: str) -> dict[str, Any]:
        """Export Message Database to `.XLS` (`sheet='Message'`) via EA9 WinForms Export Message Database (40372)."""
        res = self._run_winforms_folder_stem_export("file.export.message_database", output_xls_path)
        exported = res["files"][0] if res["files"] else None
        parsed = parse_message_xls(exported) if exported else {"count": 0, "messages": []}
        self.safety.record_audit("cmore_export_message_database", target=str(exported or output_xls_path))
        return {
            "ok": res["ok"],
            "exported_path": exported,
            "message_count": parsed.get("count", 0),
            "messages_preview": parsed.get("messages", [])[:25],
            "dismissed_dialogs": res["dismissed_dialogs"],
        }

    def import_message_database(
        self,
        xls_path: str,
        *,
        contain_header_row: bool = True,
        overwrite: bool = True,
    ) -> dict[str, Any]:
        """Import a binary `.XLS` Message Database into the active EA9 project (40298)."""
        self.safety.check_write_allowed("cmore_import_message_database", target=xls_path, is_live_panel_action=False)
        res = self._run_two_step_xls_import(
            "file.import.message_database",
            xls_path,
            contain_header_row=contain_header_row,
            overwrite=overwrite,
        )
        self.safety.record_audit("cmore_import_message_database", target=xls_path, details={"ok": res.get("ok")})
        return res

    def export_address_book(self, output_xls_path: str) -> dict[str, Any]:
        """Export E-mail (`(Mail)<stem>.XLS`) and FTP (`(FTP)<stem>.XLS`) Address Books via 40374."""
        stem = Path(output_xls_path).stem
        res = self._run_winforms_folder_stem_export(
            "file.export.address_book",
            output_xls_path,
            expected_globs=[f"(Mail){stem}.XLS", f"(FTP){stem}.XLS", f"*{stem}*.XLS"],
        )
        books = [parse_address_book_xls(f) for f in res["files"]]
        self.safety.record_audit("cmore_export_address_book", target=output_xls_path)
        return {
            "ok": True,
            "files": res["files"],
            "books": books,
            "note": "C-more EA9 only writes Address Book .XLS files when >=1 E-mail or FTP address exists in the project."
            if not res["files"]
            else None,
            "dismissed_dialogs": res["dismissed_dialogs"],
        }

    def import_address_book(self, xls_path: str, *, contain_header_row: bool = True) -> dict[str, Any]:
        """Import a MailAddrBook or FTPAddrBook `.XLS` into the active EA9 project (40367)."""
        self.safety.check_write_allowed("cmore_import_address_book", target=xls_path, is_live_panel_action=False)
        res = self._run_two_step_xls_import(
            "file.import.address_book",
            xls_path,
            contain_header_row=contain_header_row,
            overwrite=None,
        )
        self.safety.record_audit("cmore_import_address_book", target=xls_path, details={"ok": res.get("ok")})
        return res

    def export_language_edit(self, output_xls_path: str) -> dict[str, Any]:
        """Export Multi-Language `Language Edit` `.XLS` (`sheet='Lang'`, `Language1..Language9`) via 40376."""
        res = self._run_winforms_folder_stem_export("file.export.language_edit", output_xls_path)
        exported = res["files"][0] if res["files"] else None
        parsed = parse_language_xls(exported) if exported else {"count": 0, "records": []}
        self.safety.record_audit("cmore_export_language_edit", target=str(exported or output_xls_path))
        return {
            "ok": res["ok"],
            "exported_path": exported,
            "record_count": parsed.get("count", 0),
            "records_preview": parsed.get("records", [])[:20],
            "dismissed_dialogs": res["dismissed_dialogs"],
        }

    def import_language_edit(self, xls_path: str, *, contain_header_row: bool = True) -> dict[str, Any]:
        """Import an updated `Language Edit` `.XLS` (`sheet='Lang'`) back into the active EA9 project (40369)."""
        self.safety.check_write_allowed("cmore_import_language_edit", target=xls_path, is_live_panel_action=False)
        res = self._run_two_step_xls_import(
            "file.import.language_edit",
            xls_path,
            contain_header_row=contain_header_row,
            overwrite=None,
        )
        self.safety.record_audit("cmore_import_language_edit", target=xls_path, details={"ok": res.get("ok")})
        return res

    # -------------------------------------------------------------------------
    # Recipe Database Live Export / Import (40401 Recipe Database)
    # -------------------------------------------------------------------------

    def export_recipe_sheet(self, sheet_name: str, output_csv_path: str) -> dict[str, Any]:
        """Export a named Recipe Sheet from EA9's Recipe Database (40401) to a UTF-16 `.csv` file."""
        main = self._require_main_window()
        out_p = Path(output_csv_path)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        stem = out_p.stem

        self.backend.bring_to_foreground(main.handle)
        self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["database.recipe"])
        rd = self._wait_for_dialog(main, timeout=5.0)
        if rd is None:
            raise UIAutomationError("Recipe Database dialog (40401) did not appear.")

        try:
            items = self.backend.inspect_controls(rd.handle, max_depth=4, max_controls=80, control_type_filter="ListItem")
            needle = sheet_name.strip().lower()
            target = next((it for it in items if (it.get("name") or "").strip().lower() == needle), None) or (
                items[0] if items and not needle else None
            )
            if target is None:
                avail = [it.get("name") for it in items]
                self.backend.close_window(rd.handle)
                time.sleep(0.2)
                return {"ok": False, "error": f"Recipe sheet {sheet_name!r} not found.", "available_sheets": avail}

            self.backend.click_screen(int(target["center_x"]), int(target["center_y"]))
            time.sleep(0.15)
            self.backend.click_control(rd.handle, ControlSpec(automation_id="button_Export"))
            time.sleep(0.40)

            edlg = self.backend.get_active_dialog(main.handle, main.pid)
            if edlg and edlg.handle != rd.handle:
                self.backend.set_control_text(edlg.handle, ControlSpec(automation_id="textBox_Path"), str(out_p.parent))
                self.backend.set_control_text(edlg.handle, ControlSpec(automation_id="textBox_FileName"), stem)
                self.backend.click_control(edlg.handle, ControlSpec(automation_id="button_Export"))
                time.sleep(0.75)
                for _ in range(4):
                    cur = self.backend.get_active_dialog(main.handle, main.pid)
                    if cur and cur.class_name == "#32770":
                        for bn in ("Yes", "OK"):
                            try:
                                self.backend.click_control(cur.handle, ControlSpec(name=bn, control_type="Button"))
                                break
                            except Exception:
                                pass
                        time.sleep(0.2)
        finally:
            self.backend.close_window(rd.handle)
            time.sleep(0.25)
            self._dismiss_dialogs(main, max_rounds=3)

        actual = next(
            (c for c in (out_p.parent / f"{stem}.csv", out_p.parent / f"{stem}.CSV") if c.is_file()),
            None,
        )
        parsed = parse_recipe_csv(actual) if actual else {"columns": [], "rows": [], "row_count": 0}
        self.safety.record_audit("cmore_export_recipe_sheet", target=str(actual or out_p))
        return {
            "ok": actual is not None,
            "sheet_name": sheet_name,
            "exported_path": str(actual) if actual else None,
            "recipe": parsed,
        }

    def import_recipe_sheet(self, csv_path: str, *, sheet_name: str | None = None) -> dict[str, Any]:
        """Import a UTF-16 Recipe Sheet `.csv` into EA9's Recipe Database (40401 -> `button_Import`)."""
        self.safety.check_write_allowed("cmore_import_recipe_sheet", target=csv_path, is_live_panel_action=False)
        p = Path(csv_path)
        if not p.is_file():
            raise FileNotFoundError(f"Recipe CSV file not found: {csv_path}")

        # If user passed a sheet_name different from filename stem, stage a matching copy so EA9 names the sheet cleanly
        import_file = p
        temp_copy: Path | None = None
        if sheet_name and sheet_name.strip() and sheet_name.strip().lower() != p.stem.lower():
            temp_copy = p.parent / f"{sheet_name.strip()}.csv"
            temp_copy.write_bytes(p.read_bytes())
            import_file = temp_copy

        main = self._require_main_window()
        self.backend.bring_to_foreground(main.handle)
        self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["database.recipe"])
        rd = self._wait_for_dialog(main, timeout=5.0)
        if rd is None:
            raise UIAutomationError("Recipe Database dialog (40401) did not appear.")

        steps: list[str] = []
        sheets_after: list[str] = []
        try:
            self.backend.click_control(rd.handle, ControlSpec(automation_id="button_Import"))
            time.sleep(0.45)
            idlg = self.backend.get_active_dialog(main.handle, main.pid)
            if idlg and idlg.handle != rd.handle:
                if idlg.class_name == "#32770":
                    self.backend.complete_file_dialog(idlg.handle, str(import_file), mode="open")
                    steps.append("completed_open_file_dialog")
                    time.sleep(0.55)
                idlg2 = self.backend.get_active_dialog(main.handle, main.pid)
                if idlg2 and idlg2.handle != rd.handle:
                    if idlg2.class_name == "#32770":
                        for bn in ("Yes", "OK"):
                            try:
                                self.backend.click_control(idlg2.handle, ControlSpec(name=bn, control_type="Button"))
                                steps.append(f"confirmed:{bn}")
                                break
                            except Exception:
                                pass
                    else:
                        try:
                            if sheet_name:
                                self.backend.set_control_text(
                                    idlg2.handle, ControlSpec(control_type="Edit", found_index=0), sheet_name.strip()
                                )
                        except Exception:
                            pass
                        for bn in ("Import", "OK"):
                            try:
                                self.backend.click_control(idlg2.handle, ControlSpec(name=bn, control_type="Button"))
                                steps.append(f"clicked:{bn}")
                                break
                            except Exception:
                                pass
                    time.sleep(0.5)
                    for _ in range(3):
                        cur = self.backend.get_active_dialog(main.handle, main.pid)
                        if cur and cur.handle != rd.handle and cur.class_name == "#32770":
                            for bn in ("Yes", "OK"):
                                try:
                                    self.backend.click_control(cur.handle, ControlSpec(name=bn, control_type="Button"))
                                    steps.append(f"popup:{bn}")
                                    break
                                except Exception:
                                    pass
                            time.sleep(0.25)
            items = self.backend.inspect_controls(rd.handle, max_depth=4, max_controls=80, control_type_filter="ListItem")
            sheets_after = [str(it.get("name") or "") for it in items]
            # If EA9 opened 'Recipe Sheet - <Name>' editor after Import, click 'Save to Project' so it commits into Recipe Database!
            cur_ed = self.backend.get_active_dialog(main.handle, main.pid)
            if cur_ed and "recipe sheet" in (cur_ed.title or "").lower() and cur_ed.handle != rd.handle:
                try:
                    self.backend.click_control(cur_ed.handle, ControlSpec(name="Save to Project", control_type="Button"))
                    steps.append("saved_recipe_sheet_to_project")
                    time.sleep(0.35)
                except Exception:
                    pass
                self.backend.close_window(cur_ed.handle)
                time.sleep(0.25)
                for _ in range(2):
                    pop = self.backend.get_active_dialog(main.handle, main.pid)
                    if pop and pop.handle != rd.handle and pop.class_name == "#32770":
                        for bn in ("Yes", "OK"):
                            try:
                                self.backend.click_control(pop.handle, ControlSpec(name=bn, control_type="Button"))
                                break
                            except Exception:
                                pass
                        time.sleep(0.2)
                items = self.backend.inspect_controls(rd.handle, max_depth=4, max_controls=80, control_type_filter="ListItem")
                sheets_after = [str(it.get("name") or "") for it in items]
        finally:
            self.backend.close_window(rd.handle)
            time.sleep(0.25)
            self._dismiss_dialogs(main, max_rounds=3)
            if temp_copy and temp_copy.is_file():
                try:
                    temp_copy.unlink()
                except Exception:
                    pass

        self.safety.record_audit("cmore_import_recipe_sheet", target=str(p), details={"sheets": sheets_after})
        return {"ok": True, "csv_path": str(p), "steps": steps, "recipe_sheets": sheets_after}

    # -------------------------------------------------------------------------
    # Screen Inventory & Existing-Object CRUD (Tier 1 #3)
    # -------------------------------------------------------------------------

    def list_screens(self) -> dict[str, Any]:
        """List all screens in the active C-more EA9 project from Navigation (`SysListView32` `aid=105`)."""
        main = self._require_main_window()
        screens = (
            self.backend.list_navigation_screens(main.handle, main.pid)  # type: ignore[attr-defined]
            if hasattr(self.backend, "list_navigation_screens")
            else []
        )
        parsed = parse_cmore_window_title(main.title)
        return {
            "ok": True,
            "active_screen": parsed.get("screen_number"),
            "active_screen_name": parsed.get("screen_name"),
            "count": len(screens),
            "screens": screens,
        }

    def manage_screen(
        self,
        action: str,
        *,
        screen_number: int | None = None,
        name: str | None = None,
    ) -> dict[str, Any]:
        """Create, duplicate, delete, copy, or paste an HMI screen atomically (`action='new'|'duplicate'|'delete'|'copy'|'paste'`)."""
        act = action.strip().lower()
        if act not in ("new", "duplicate", "delete", "copy", "paste"):
            raise ValueError(f"Unsupported screen action {action!r}. Valid: new, duplicate, delete, copy, paste.")
        self.safety.check_write_allowed("cmore_manage_screen", target=f"{act}:{screen_number}", is_live_panel_action=False)
        main = self._require_main_window()

        if screen_number is not None and act in ("duplicate", "delete", "copy"):
            self.switch_screen(screen_number)

        cmd_map = {
            "new": "screen.new",
            "duplicate": "screen.duplicate",
            "delete": "screen.delete",
            "copy": "screen.copy",
            "paste": "screen.paste",
        }
        self.backend.bring_to_foreground(main.handle)
        self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS[cmd_map[act]])
        time.sleep(0.35)

        dlg = self.backend.get_active_dialog(main.handle, main.pid)
        if dlg is not None:
            if act in ("new", "duplicate", "paste"):
                if name:
                    placed_nm = False
                    if hasattr(self.backend, "_enum_hwnd_controls"):
                        nctrls = self.backend._enum_hwnd_controls(dlg.handle, visible_only=True)  # type: ignore[attr-defined]
                        ed_1312 = next((c for c in nctrls if c.ctrl_id == 1312), None)
                        if ed_1312:
                            self.backend._send_msg_timeout(ed_1312.hwnd, 0x000C, 0, name)  # type: ignore[attr-defined]
                            placed_nm = True
                    if not placed_nm:
                        try:
                            self.backend.set_control_text(
                                dlg.handle, ControlSpec(automation_id="1312", control_type="Edit"), name
                            )
                        except Exception:
                            pass
                self._confirm_dialog_ok_and_wait_closed(main, dlg.handle)
            elif act == "delete":
                # EA9 v6.81 Delete Screen (40219) opens a modal with SysListView32 (aid=104), Button 'Delete' (aid=1), and Button 'Close' (aid=2).
                del_target_num = screen_number
                if del_target_num is None:
                    del_target_num = parse_cmore_window_title(main.title).get("screen_number")

                if "delete screen" in (dlg.title or "").lower():
                    lv_hwnd = 0
                    if hasattr(self.backend, "_enum_hwnd_controls"):
                        dctrls = self.backend._enum_hwnd_controls(dlg.handle, visible_only=True)  # type: ignore[attr-defined]
                        lv_c = next((c for c in dctrls if c.ctrl_id == 104 or c.class_name == "SysListView32"), None)
                        if lv_c is not None:
                            lv_hwnd = lv_c.hwnd
                    if lv_hwnd and del_target_num is not None:
                        item_info = self.backend.ensure_listview_item_visible(
                            lv_hwnd,
                            name=str(int(del_target_num)),
                        )
                        if item_info is not None:
                            self.backend.bring_to_foreground(dlg.handle)
                            self.backend.click_screen(int(item_info["center_x"]), int(item_info["center_y"]))
                            time.sleep(0.12)
                    try:
                        self.backend.click_control(dlg.handle, ControlSpec(name="Delete", control_type="Button"))
                    except Exception:
                        try:
                            self.backend.click_control(dlg.handle, ControlSpec(automation_id="1", control_type="Button"))
                        except Exception:
                            pass
                    time.sleep(0.25)
                    confirm_dlg = self.backend.get_active_dialog(main.handle, main.pid)
                    if confirm_dlg is not None and confirm_dlg.handle != dlg.handle:
                        for bn in ("Yes", "OK"):
                            try:
                                self.backend.click_control(confirm_dlg.handle, ControlSpec(name=bn, control_type="Button"))
                                break
                            except Exception:
                                pass
                        time.sleep(0.25)
                    cur_del = self.backend.get_active_dialog(main.handle, main.pid)
                    if cur_del is not None and cur_del.handle == dlg.handle:
                        try:
                            self.backend.click_control(dlg.handle, ControlSpec(name="Close", control_type="Button"))
                        except Exception:
                            self.backend.close_window(dlg.handle)
                        time.sleep(0.20)
                else:
                    for bn in ("Yes", "OK"):
                        try:
                            self.backend.click_control(dlg.handle, ControlSpec(name=bn, control_type="Button"))
                            break
                        except Exception:
                            pass
                    time.sleep(0.3)
        self._dismiss_dialogs(main, max_rounds=3)
        self.safety.record_audit("cmore_manage_screen", target=f"{act}:{screen_number or 'active'}")
        return {"ok": True, "action": act, **self.list_screens()}

    def list_screen_objects(self, screen_number: int | None = None) -> dict[str, Any]:
        """List all existing HMI objects on a screen via EA9's docked `Property List` (`aid=661`) object dropdown."""
        main = self._require_main_window()
        if screen_number is not None:
            self.switch_screen(screen_number)
            main = self._require_main_window()
        items = (
            self.backend.list_property_list_objects(main.handle, main.pid)  # type: ignore[attr-defined]
            if hasattr(self.backend, "list_property_list_objects")
            else []
        )
        objs = [it for it in items if not it.get("is_screen")]
        screen_entry = next((it for it in items if it.get("is_screen")), None)
        return {
            "ok": True,
            "screen": screen_entry,
            "count": len(objs),
            "objects": objs,
        }

    def modify_screen_object(
        self,
        object_name: str,
        *,
        screen_number: int | None = None,
        action: str = "select",
        x: int | None = None,
        y: int | None = None,
        width: int | None = None,
        height: int | None = None,
        properties: dict[str, Any] | None = None,
    ) -> dict[str, Any]:
        """Select an existing object by name (`PushButton1`, etc.) and resize/move, edit properties, delete, lock/unlock, hide/show, or reorder it."""
        act = action.strip().lower()
        valid_acts = {
            "select",
            "resize",
            "move",
            "edit",
            "delete",
            "duplicate",
            "lock",
            "unlock",
            "hide",
            "show",
            "bring_to_front",
            "send_to_back",
        }
        if act not in valid_acts:
            raise ValueError(f"Unsupported object action {action!r}. Valid: {', '.join(sorted(valid_acts))}.")
        if act != "select":
            self.safety.check_write_allowed("cmore_modify_screen_object", target=f"{act}:{object_name}", is_live_panel_action=False)

        main = self._require_main_window()
        if screen_number is not None:
            self.switch_screen(screen_number)
            main = self._require_main_window()

        if not hasattr(self.backend, "select_property_list_object"):
            raise UIAutomationError("Backend does not support Property List object selection.")

        sel_res = self.backend.select_property_list_object(main.handle, main.pid, object_name)  # type: ignore[attr-defined]
        if not sel_res.get("ok"):
            return sel_res

        details: dict[str, Any] = {"selected": sel_res["selected"], "action": act}

        if act == "edit" or properties:
            self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["edit.edit_object"])  # 40179
            dlg = self._wait_for_dialog(main, timeout=3.5)
            if dlg is None:
                return {"ok": False, "error": f"Property dialog did not open for {object_name!r} (object may be locked)."}
            raw_props = dict(properties or {})
            norm_props: dict[str, Any] = dict(raw_props)
            if "text" in norm_props and "label" not in norm_props:
                norm_props["label"] = norm_props["text"]
            for ckey in ("back_color", "fill_color", "text_color", "line_color", "border_color", "off_back_color", "on_back_color", "off_text_color", "on_text_color"):
                if ckey in norm_props:
                    norm_props[ckey] = resolve_cmore_color_index(norm_props[ckey])
            norm_props.setdefault("object_type", sel_res["selected"].get("object_type", ""))
            cfg_res = self.backend.configure_ea9_object_dialog(dlg.handle, norm_props)
            closed = self._confirm_dialog_ok_and_wait_closed(main, dlg.handle, timeout=3.0)
            details["edited_fields"] = cfg_res.get("applied", [])
            details["dialog_closed"] = closed

        if act in ("resize", "move") or all(v is not None for v in (x, y, width, height)):
            if any(v is None for v in (x, y, width, height)):
                raise ValueError("Resizing/moving via Property List requires x, y, width, and height.")
            geom = self.backend.set_selected_object_geometry_via_property_list(
                main.handle,
                main.pid,
                left=int(x),  # type: ignore[arg-type]
                top=int(y),  # type: ignore[arg-type]
                width=int(width),  # type: ignore[arg-type]
                height=int(height),  # type: ignore[arg-type]
            )
            details["geometry"] = geom

        cmd_for_act = {
            "delete": "edit.delete",
            "duplicate": "edit.duplicate",
            "lock": "edit.lock",
            "unlock": "edit.unlock",
            "hide": "edit.hide",
            "show": "edit.show",
            "bring_to_front": "edit.order.bring_to_front",
            "send_to_back": "edit.order.send_to_back",
        }.get(act)
        if cmd_for_act:
            self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS[cmd_for_act])
            time.sleep(0.20)
            self._dismiss_dialogs(main, max_rounds=2)

        self.safety.record_audit("cmore_modify_screen_object", target=object_name, details={"action": act})
        return {"ok": True, **details}

    # -------------------------------------------------------------------------
    # Batch Export Screen Images, Panel Network, Languages, Project Reuse & Diagnostics
    # -------------------------------------------------------------------------

    def export_screen_images(
        self,
        output_dir: str,
        *,
        folder_name: str = "ScreenImages",
        all_screens: bool = True,
        with_object_names: bool = False,
    ) -> dict[str, Any]:
        """Batch export screen PNG/BMP images via File -> Export -> Screen Image (40296)."""
        out_root = Path(output_dir)
        out_root.mkdir(parents=True, exist_ok=True)
        res = self._run_winforms_folder_stem_export(
            "file.export.screen_image",
            str(out_root / f"{folder_name}.imgdir"),
            expected_globs=[f"{folder_name}/*", f"{folder_name}/*/*"],
            checkbox_options={
                "All Screen": all_screens,
                "Object Name": with_object_names,
            },
        )
        sub_dir = out_root / folder_name
        exported_imgs = sorted(str(p) for p in sub_dir.rglob("*") if p.is_file()) if sub_dir.is_dir() else res["files"]
        self.safety.record_audit("cmore_export_screen_images", target=str(sub_dir))
        return {
            "ok": len(exported_imgs) > 0,
            "export_folder": str(sub_dir),
            "image_count": len(exported_imgs),
            "images": exported_imgs,
            "dismissed_dialogs": res["dismissed_dialogs"],
        }

    def configure_panel_network(
        self,
        *,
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
        """Automate Setup -> Panel Network (40409 WinForms dialog) across Panel Name, Ethernet Port, Web, FTP, Email & Remote Access."""
        self.safety.check_write_allowed("cmore_configure_panel_network", target="setup.panel_network", is_live_panel_action=False)
        main = self._require_main_window()
        self.backend.bring_to_foreground(main.handle)
        self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["setup.panel_network"])
        dlg = self._wait_for_dialog(main, timeout=5.0)
        if dlg is None:
            raise UIAutomationError("Panel Network dialog (40409) did not appear.")

        applied: list[str] = []

        def _select_section(sec_name: str) -> None:
            self.backend.click_control(dlg.handle, ControlSpec(name=sec_name, control_type="RadioButton"))
            time.sleep(0.18)

        def _set_cb(aid: str, want: bool) -> None:
            ctrl = self.backend._resolve_control(dlg.handle, ControlSpec(automation_id=aid))  # type: ignore[attr-defined]
            if ctrl.handle:
                self.backend._set_checkbox_hwnd(int(ctrl.handle), want)  # type: ignore[attr-defined]

        if panel_name is not None:
            _select_section("Panel Name")
            if hasattr(self.backend, "_set_checkbox_hwnd"):
                _set_cb("checkBox_General_SavePanelName", True)
            self.backend.set_control_text(dlg.handle, ControlSpec(automation_id="textBox_General_PanelName"), panel_name)
            applied.append(f"panel_name:{panel_name}")

        if any(v is not None for v in (use_dhcp, ip_address, subnet_mask, gateway, dns_preferred)):
            _select_section("Ethernet Port")
            if hasattr(self.backend, "_set_checkbox_hwnd"):
                _set_cb("checkBox_Ethernet_SaveSetting", True)
            if use_dhcp is True:
                self.backend.click_control(dlg.handle, ControlSpec(automation_id="radioButton_Ethernet_DHCP"))
                applied.append("ethernet:DHCP")
            elif use_dhcp is False or ip_address is not None:
                self.backend.click_control(dlg.handle, ControlSpec(automation_id="radioButton_Ethernet_UseFollowingIP"))
                time.sleep(0.08)
                if ip_address:
                    self.backend.set_control_text(dlg.handle, ControlSpec(automation_id="textBox_Ethernet_IP"), ip_address)
                    applied.append(f"ip_address:{ip_address}")
                if subnet_mask:
                    self.backend.set_control_text(dlg.handle, ControlSpec(automation_id="textBox_Ethernet_Subnet"), subnet_mask)
                    applied.append(f"subnet_mask:{subnet_mask}")
                if gateway:
                    self.backend.set_control_text(dlg.handle, ControlSpec(automation_id="textBox_Ethernet_Gateway"), gateway)
                    applied.append(f"gateway:{gateway}")
            if dns_preferred:
                self.backend.click_control(dlg.handle, ControlSpec(automation_id="radioButton_DNS_UseFollowingDNS"))
                time.sleep(0.06)
                self.backend.set_control_text(dlg.handle, ControlSpec(automation_id="textBox_DNS_Preferred"), dns_preferred)
                applied.append(f"dns_preferred:{dns_preferred}")

        if any(v is not None for v in (web_server_enabled, web_port, web_https)):
            _select_section("Web Server")
            if web_server_enabled is not None and hasattr(self.backend, "_set_checkbox_hwnd"):
                _set_cb("checkBox_Web_Execute", bool(web_server_enabled))
                applied.append(f"web_server_enabled:{bool(web_server_enabled)}")
            if web_https is not None and hasattr(self.backend, "_set_checkbox_hwnd"):
                _set_cb("checkBox_UseHTTPs", bool(web_https))
                applied.append(f"web_https:{bool(web_https)}")

        if any(v is not None for v in (ftp_enabled, ftp_port)):
            _select_section("FTP Service")
            if ftp_enabled is not None and hasattr(self.backend, "_set_checkbox_hwnd"):
                _set_cb("checkBox_FTP_Execute", bool(ftp_enabled))
                applied.append(f"ftp_enabled:{bool(ftp_enabled)}")

        if any(v is not None for v in (smtp_server, smtp_port, email_from)):
            _select_section("Email Client")
            if smtp_server:
                self.backend.set_control_text(dlg.handle, ControlSpec(automation_id="textBox_Email_SMTPServer"), smtp_server)
                applied.append(f"smtp_server:{smtp_server}")
            if email_from:
                self.backend.set_control_text(dlg.handle, ControlSpec(automation_id="textBox_Email_MailAddress"), email_from)
                applied.append(f"email_from:{email_from}")

        if remote_access_enabled is not None:
            _select_section("Remote Access")
            if hasattr(self.backend, "_set_checkbox_hwnd"):
                _set_cb("checkBox_Remote_Execute", bool(remote_access_enabled))
                applied.append(f"remote_access_enabled:{bool(remote_access_enabled)}")

        closed = self._confirm_dialog_ok_and_wait_closed(main, dlg.handle, timeout=3.5)
        self._dismiss_dialogs(main, max_rounds=3)
        self.safety.record_audit("cmore_configure_panel_network", target="panel_network", details={"applied": applied})
        return {"ok": True, "dialog_closed": closed, "applied": applied, "state": self.get_state()}

    def get_project_diagnostics(
        self,
        *,
        project_info: bool = True,
        tag_counts: bool = True,
        runtime_memory: bool = True,
        update_project_info: dict[str, str] | None = None,
    ) -> dict[str, Any]:
        """Read Project Information (40419), Tag Cross Reference counts (40395), and Runtime Memory usage (40552)."""
        if update_project_info:
            self.safety.check_write_allowed("cmore_get_project_diagnostics", target="project_information", is_live_panel_action=False)
        main = self._require_main_window()
        report: dict[str, Any] = {"ok": True}

        def _read_cid_texts(dh: int) -> dict[int, str]:
            if not hasattr(self.backend, "_enum_hwnd_controls"):
                return {}
            return {
                c.ctrl_id: c.text.strip()
                for c in self.backend._enum_hwnd_controls(dh, visible_only=True)  # type: ignore[attr-defined]
                if c.ctrl_id > 0
            }

        if project_info or update_project_info:
            self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["file.project_information"])
            dlg = self._wait_for_dialog(main, timeout=3.5)
            if dlg:
                if update_project_info and hasattr(self.backend, "_enum_hwnd_controls"):
                    ctrls = self.backend._enum_hwnd_controls(dlg.handle, visible_only=True)  # type: ignore[attr-defined]
                    low_updates = {str(k).strip().lower(): v for k, v in update_project_info.items() if v is not None}
                    key_aliases = {
                        "company": ("company", "organization"),
                        "programmer": ("programmer", "author", "engineer"),
                        "description": ("description", "comments", "comment", "notes"),
                    }
                    field_cids = {"company": 1339, "programmer": 1340, "description": 1314}
                    for fk, cid in field_cids.items():
                        val_to_set = next((low_updates[a] for a in key_aliases[fk] if a in low_updates), None)
                        if val_to_set is not None:
                            ed = next((c for c in ctrls if c.ctrl_id == cid), None)
                            if ed:
                                self.backend._send_msg_timeout(ed.hwnd, 0x000C, 0, str(val_to_set))  # type: ignore[attr-defined]
                cids = _read_cid_texts(dlg.handle)
                report["project_information"] = {
                    "project_name": cids.get(1437, ""),
                    "date": cids.get(1332, ""),
                    "panel_type": cids.get(1334, ""),
                    "company": cids.get(1339, ""),
                    "programmer": cids.get(1340, ""),
                    "description": cids.get(1314, ""),
                }
                self._confirm_dialog_ok_and_wait_closed(main, dlg.handle, timeout=2.0)

        if tag_counts:
            self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["tool.tag_cross_reference"])
            dlg = self._wait_for_dialog(main, timeout=3.5)
            if dlg:
                # EA9 Tag Cross Reference (40395) is a modeless #32770 window showing active-screen tag counts after Refresh (cid=4053)!
                if hasattr(self.backend, "_enum_hwnd_controls"):
                    xctrls = self.backend._enum_hwnd_controls(dlg.handle, visible_only=True)  # type: ignore[attr-defined]
                    ref_btn = next((c for c in xctrls if c.ctrl_id == 4053), None)
                    if ref_btn is not None:
                        self.backend.bring_to_foreground(dlg.handle)
                        self.backend.click_screen(
                            (ref_btn.rect.left + ref_btn.rect.right) // 2,
                            (ref_btn.rect.top + ref_btn.rect.bottom) // 2,
                        )
                        time.sleep(0.25)
                cids = _read_cid_texts(dlg.handle)
                report["tag_counts"] = {
                    "plc_tags": cids.get(1563, "0"),
                    "internal_tags": cids.get(1564, "0"),
                    "system_tags": cids.get(1565, "0"),
                    "total_tags": cids.get(1566, "0"),
                }
                try:
                    self.backend.send_keys(dlg.handle, "{ESC}")
                except Exception:
                    self.backend.close_window(dlg.handle)
                time.sleep(0.25)
                cur_x = self.backend.get_active_dialog(main.handle, main.pid)
                if cur_x is not None and cur_x.handle == dlg.handle:
                    self.backend.close_window(dlg.handle)
                    time.sleep(0.20)

        if runtime_memory:
            self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["tool.runtime_memory"])
            dlg = self._wait_for_dialog(main, timeout=3.5)
            if dlg:
                cids = _read_cid_texts(dlg.handle)
                report["runtime_memory"] = cids.get(1836) or self.backend.read_dialog_message_text(dlg.handle)
                self.backend.close_window(dlg.handle)
                time.sleep(0.25)

        self._dismiss_dialogs(main, max_rounds=2)
        return report

    def inspect_data_logging(self, *, close_after: bool = True) -> dict[str, Any]:
        """Inspect Data Logging readiness (`database.log_manager` 40635 & `tool.log_list` 40636) with clear guidance when empty."""
        main = self._require_main_window()
        self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["database.log_manager"])
        dlg = self._wait_for_dialog(main, timeout=1.2)
        if dlg is None:
            self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["tool.log_list"])
            dlg = self._wait_for_dialog(main, timeout=1.2)

        if dlg is None:
            return {
                "ok": True,
                "logging_configured": False,
                "dialog_opened": False,
                "guidance": (
                    "No logged Line Trend Graph pens, Event Manager alarms with Log=True, or Message Database log items "
                    "are currently active in this project. Enable Log=True in Event Manager or place a Line Trend Graph "
                    "with pen logging enabled to populate Log Manager (40635) and Log List (40636)."
                ),
            }

        controls = self.backend.inspect_controls(dlg.handle, max_depth=4, max_controls=80)
        summary = {
            "ok": True,
            "logging_configured": True,
            "dialog_opened": True,
            "dialog_title": dlg.title,
            "control_count": len(controls),
            "items": [c.get("name") for c in controls if c.get("control_type") in ("ListItem", "DataItem", "TreeItem") and c.get("name")],
        }
        if close_after:
            self.backend.close_window(dlg.handle)
            time.sleep(0.2)
        return summary

    def import_project_data(
        self,
        source_project_path: str,
        *,
        auto_complete: bool = True,
    ) -> dict[str, Any]:
        """Import reusable screens/databases from another `.eap9` project via File -> Import -> Project Data (40297)."""
        self.safety.check_write_allowed("cmore_import_project_data", target=source_project_path, is_live_panel_action=False)
        src = Path(source_project_path)
        if not src.is_file():
            raise FileNotFoundError(f"Source .eap9 project not found: {source_project_path}")

        main = self._require_main_window()
        self.backend.bring_to_foreground(main.handle)
        self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["file.import.project_data"])
        odlg = self._wait_for_dialog(main, timeout=5.0)
        if odlg is None:
            raise UIAutomationError("Import Project Data Open dialog (40297) did not appear.")

        steps: list[str] = []
        if odlg.class_name == "#32770":
            open_h = odlg.handle
            self.backend.complete_file_dialog(open_h, str(src), mode="open")
            steps.append("selected_source_eap9")
            time.sleep(1.0)
        main = self._require_main_window()
        wiz = self._wait_for_dialog(main, timeout=5.0)
        if wiz is None:
            return {"ok": True, "source_project_path": str(src), "steps": steps, "state": self.get_state()}

        wiz_info = wiz.to_dict()
        if auto_complete:
            for bn in ("Import", "OK"):
                try:
                    self.backend.click_control(wiz.handle, ControlSpec(name=bn, control_type="Button"))
                    steps.append(f"clicked:{bn}")
                    break
                except Exception:
                    continue
            time.sleep(0.8)
            dismissed = self._dismiss_dialogs(main, max_rounds=5)
            steps.extend([f"dismissed:{d}" for d in dismissed])

        self.safety.record_audit("cmore_import_project_data", target=str(src), details={"steps": steps})
        return {
            "ok": True,
            "source_project_path": str(src),
            "auto_completed": auto_complete,
            "wizard_dialog": wiz_info,
            "steps": steps,
            "state": self.get_state(),
        }

    def simulator_control(
        self,
        action: str = "status",
        *,
        tag_name: str | None = None,
        value: str | int | float | None = None,
        screen_number: int | None = None,
        x: int | None = None,
        y: int | None = None,
    ) -> dict[str, Any]:
        """Interactive control of live `EA-Run.exe` C-more EA9 Simulator (`status`, `get_tags`, `set_tag`, `switch_screen`, `tap`, `stop`)."""
        if not hasattr(self.backend, "simulator_action"):
            raise UIAutomationError("Backend does not support interactive simulator_control.")
        res = self.backend.simulator_action(  # type: ignore[attr-defined]
            action,
            tag_name=tag_name,
            value=value,
            screen_number=screen_number,
            x=x,
            y=y,
        )
        self.safety.record_audit("cmore_simulator_control", target=action, details={"tag_name": tag_name, "screen_number": screen_number})
        return res
