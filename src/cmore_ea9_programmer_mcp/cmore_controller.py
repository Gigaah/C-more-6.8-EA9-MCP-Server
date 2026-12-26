"""High-level controller orchestrating C-more Programming Software Ver 6.8 (EA9 Series Panels)."""

from __future__ import annotations

import re
import time
from pathlib import Path
from typing import Any

from .cmore_csv import parse_tag_csv, validate_tags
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
            self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["screen.rename"])
            dlg = self._wait_for_dialog(main, timeout=4.0)
            if dlg is not None:
                try:
                    self.backend.set_control_text(dlg.handle, ControlSpec(control_type="Edit", found_index=0), name)
                    self._confirm_dialog_ok_and_wait_closed(main, dlg.handle)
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
            if otype == "Dynamic Text":
                if not (str_tag_val or tag_val):
                    raise ValueError(
                        f"Object[{idx}] ('Dynamic Text') requires 'string_tag' or 'tag_name' (or alias 'tag') before GUI placement."
                    )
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
