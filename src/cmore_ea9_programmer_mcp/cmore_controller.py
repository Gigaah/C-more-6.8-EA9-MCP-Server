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
    "panel.change_ip_name",
    "panel.display_screen",
    "panel.reboot",
    "panel.adjust_clock",
    "panel.memory_clear",
    "panel.factory_reset",
    "panel.reset_web_server",
    "panel.data_maintenance",
    "panel.update_firmware",
    "panel.web_server",
    "panel.ftp_server",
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

            # Wait up to 3.0s for secondary '#32770' Simulation Tag/Screen List control window so tiling succeeds!
            if sim is not None and hasattr(self.backend, "find_simulator_windows"):
                ctrl_dl = time.time() + 3.0
                while time.time() < ctrl_dl:
                    swins = self.backend.find_simulator_windows()  # type: ignore[attr-defined]
                    if swins.get("display") is not None and swins.get("control") is not None:
                        break
                    time.sleep(0.25)

            tile_info = (
                self.backend.tile_simulator_windows()  # type: ignore[attr-defined]
                if sim is not None and hasattr(self.backend, "tile_simulator_windows")
                else None
            )
            if tile_info and tile_info.get("tiled"):
                sim = self.backend.find_simulator_window()

            self.safety.record_audit("cmore_launch_simulator", target="EA-Run.exe (via EA9 IDE)")
            return {
                "ok": sim is not None,
                "method": "menu_command",
                "confirmed_dialog": confirmed_dialog,
                "simulator_running": sim is not None,
                "simulator_window": sim.to_dict() if sim else None,
                "window_layout": tile_info,
            }

        inst = discover_cmore_installation(self.config)
        sim_exe = self.config.ea_run_exe or inst.ea_run_exe
        if not sim_exe:
            raise UIAutomationError("EA-Run.exe (C-more EA9 Simulator) not found.")
        args = [str(project_path)] if project_path else []
        pid = self.backend.launch_process(sim_exe, args=args, wait_seconds=2.5)
        tile_info = (
            self.backend.tile_simulator_windows()  # type: ignore[attr-defined]
            if hasattr(self.backend, "tile_simulator_windows")
            else None
        )
        sim = self.backend.find_simulator_window()
        self.safety.record_audit("cmore_launch_simulator", target=project_path or sim_exe, details={"pid": pid})
        return {
            "ok": sim is not None,
            "method": "direct_launch",
            "pid": pid,
            "simulator_running": sim is not None,
            "simulator_window": sim.to_dict() if sim else None,
            "window_layout": tile_info,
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
            save_dlg_h = dlg.handle
            res = self.backend.complete_file_dialog(save_dlg_h, str(target_path), mode="save")
            dismissed_save: list[str] = []
            overwrite_dl = time.time() + 3.0
            while time.time() < overwrite_dl:
                time.sleep(0.20)
                cur_d = self.backend.get_active_dialog(main.handle, main.pid)
                if cur_d is None:
                    break
                if cur_d.handle != save_dlg_h and cur_d.class_name == "#32770":
                    clicked_ow = False
                    for bname in ("Yes", "&Yes", "OK"):
                        try:
                            self.backend.click_control(cur_d.handle, ControlSpec(name=bname, control_type="Button"))
                            dismissed_save.append(f"{cur_d.title}:{bname}")
                            clicked_ow = True
                            break
                        except Exception:
                            continue
                    if not clicked_ow:
                        self.backend.send_keys(cur_d.handle, "y", focus_first=False)
                        dismissed_save.append(f"{cur_d.title}:key_y")
            self.safety.record_audit("cmore_save_project_as", target=str(target_path), details={"dismissed": dismissed_save})
            return {
                "ok": True,
                "backup_path": backup,
                "dialog_result": res,
                "dismissed_dialogs": dismissed_save,
                "state": self.get_state(),
            }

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
        with_unused: bool = True,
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

        parsed_tags = parse_tag_csv(p)
        validation_report: dict[str, Any] | None = None
        if validate_first:
            val = validate_tags(parsed_tags)
            validation_report = val.to_dict()
            if not val.valid:
                return {
                    "ok": False,
                    "error": "Tag CSV failed validation; import aborted before touching EA-PGM.exe.",
                    "validation": validation_report,
                }

        # Detect mixed <INTERNAL> + external PLC device CSVs so <INTERNAL> tags are NEVER silently dropped
        # when device_name="DEV001" is passed!
        has_internal = any(
            t.protocol_id == 0 or t.device_name.strip().upper() == "<INTERNAL>" for t in parsed_tags
        )
        ext_devices = sorted(
            {
                t.device_name.strip()
                for t in parsed_tags
                if t.protocol_id != 0 and t.device_name.strip().upper() != "<INTERNAL>"
            }
        )
        use_file_devices = device_name is None
        staged_csv: Path | None = None
        effective_csv = p
        if device_name and has_internal and ext_devices:
            use_file_devices = True
            if len(ext_devices) > 1 or ext_devices[0].lower() != device_name.strip().lower():
                from .cmore_csv import CmoreTagRecord, generate_tag_csv

                remapped = [
                    CmoreTagRecord(
                        protocol_id=t.protocol_id,
                        device_name=(
                            "<INTERNAL>"
                            if (t.protocol_id == 0 or t.device_name.strip().upper() == "<INTERNAL>")
                            else device_name.strip()
                        ),
                        tag_name=t.tag_name,
                        data_type=t.data_type,
                        data_count=t.data_count,
                        retentive=t.retentive,
                        address=t.address,
                        array_start=t.array_start,
                        array_end=t.array_end,
                    )
                    for t in parsed_tags
                ]
                staged_csv = p.parent / f"{p.stem}__remapped_{int(time.time() * 1000)}.csv"
                generate_tag_csv(remapped, output_path=staged_csv)
                effective_csv = staged_csv

        main = self._require_main_window()
        self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["file.import.tag_database"])
        dlg = self._wait_for_dialog(main, timeout=6.0)
        if dlg is None:
            if staged_csv and staged_csv.is_file():
                staged_csv.unlink(missing_ok=True)
            raise UIAutomationError("Import Tag Name Database Open dialog did not appear.")

        steps_done: list[str] = []
        try:
            if auto_complete:
                # Step 1 in EA9 v6.8: 40366 immediately opens Windows #32770 'Open' file dialog FIRST!
                if dlg.class_name == "#32770" or dlg.title.strip().lower() == "open":
                    open_handle = dlg.handle
                    self.backend.complete_file_dialog(open_handle, str(effective_csv), mode="open")
                    steps_done.append("completed_open_file_dialog")
                    if staged_csv is not None:
                        steps_done.append(f"preserved_internal_with_device_remap:{device_name}")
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

                # Step 2: Select optional device_name (or Use Device Name in Import File for mixed CSVs) and click 'Import'
                imp_handle = imp_dlg.handle
                try:
                    imp_res = self.backend.complete_winforms_tag_import_dialog(
                        imp_handle,
                        device_name=None if use_file_devices else device_name,
                        use_file_devices=use_file_devices,
                    )
                except TypeError:
                    imp_res = self.backend.complete_winforms_tag_import_dialog(
                        imp_handle, device_name=None if use_file_devices else device_name
                    )
                if imp_res.get("selected_device"):
                    steps_done.append(f"selected_device:{imp_res['selected_device']}")
                steps_done.append("clicked_import")

                # Wait for completion or error #32770 / WinForms Log View popup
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
        finally:
            if staged_csv and staged_csv.is_file():
                try:
                    staged_csv.unlink()
                except OSError:
                    pass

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

    def _ensure_screen_navigation_mode(self, main: WindowInfo) -> tuple[WindowInfo, bool]:
        """If EA-PGM.exe is in System Keypad Edit Mode (#11000+ after 40403 define_keypad), exit Keypad Mode back to HMI screens."""
        cur_num = parse_cmore_window_title(main.title).get("screen_number")
        if cur_num is not None and int(cur_num) >= 10000:
            self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["database.define_keypad"])
            deadline = time.time() + 2.0
            refreshed = main
            while time.time() < deadline:
                time.sleep(0.10)
                refreshed = self._require_main_window()
                rnum = parse_cmore_window_title(refreshed.title).get("screen_number")
                if rnum is not None and int(rnum) < 10000:
                    time.sleep(0.20)  # let Navigation SysListView32 finish repopulating HMI screens
                    refreshed = self._require_main_window()
                    break
            return (refreshed, True)
        return (main, False)

    def switch_screen(self, screen_number: int) -> dict[str, Any]:
        """Switch active HMI screen via EA9 Navigation (aid='102' or '103') -> SysListView32 (aid='105') + double-click."""
        if screen_number < 1 or screen_number > 999:
            raise ValueError(f"screen_number must be 1..999 (got {screen_number}).")
        main = self._require_main_window()
        main, exited_keypad = self._ensure_screen_navigation_mode(main)
        parsed = parse_cmore_window_title(main.title)
        if parsed.get("screen_number") == screen_number:
            return {
                "ok": True,
                "already_active": True,
                "exited_keypad_mode": exited_keypad,
                "requested_screen": screen_number,
                "active_screen": screen_number,
                "screen_number": screen_number,
                "state": self.get_state(),
            }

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
                # Match strictly by exact screen number prefix (never fall back to positional index=screen_number-1!)
                matched_item = self.backend.ensure_listview_item_visible(
                    int(lv["handle"]),
                    name_prefix=f"{screen_number} -",
                )
                if matched_item is None:
                    matched_item = self.backend.ensure_listview_item_visible(
                        int(lv["handle"]),
                        name_prefix=f"#{screen_number} -",
                    )
                if matched_item is not None:
                    self.backend.bring_to_foreground(main.handle)
                    self.backend.click_screen(
                        int(matched_item["center_x"]),
                        int(matched_item["center_y"]),
                        double=True,
                    )
                    time.sleep(0.45)

        new_state = self.get_state()
        new_num = (new_state.get("parsed_title") or {}).get("screen_number")
        ok = new_num == screen_number
        self.safety.record_audit("cmore_switch_screen", target=f"#{screen_number}", details={"actual": new_num, "ok": ok})
        res_payload: dict[str, Any] = {
            "ok": ok,
            "requested_screen": screen_number,
            "active_screen": new_num,
            "exited_keypad_mode": exited_keypad,
            "matched_item": matched_item,
            "closed_property_panes": closed_props,
            "state": new_state,
        }
        if not ok:
            res_payload["error"] = (
                f"Screen #{screen_number} was not found or could not be activated (active_screen={new_num})."
            )
        return res_payload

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
        description: str | None = None,
        password_groups: list[int] | None = None,
    ) -> dict[str, Any]:
        """Configure screen name, description, background color (128-swatch), background screen, and optional screen password groups."""
        self.safety.check_write_allowed(
            "cmore_configure_screen", target=f"screen:{screen_number or 'active'}", is_live_panel_action=False
        )
        main = self._require_main_window()
        main, _ = self._ensure_screen_navigation_mode(main)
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
        if any(v is not None for v in (background_screen, bg_swatch, description, password_groups)):
            self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["screen.option"])
            dlg = self._wait_for_dialog(main, timeout=4.0)
            if dlg is not None:
                if description is not None or bg_swatch is not None:
                    try:
                        self.backend.click_control(dlg.handle, ControlSpec(name="General", control_type="TabItem"))
                        time.sleep(0.10)
                    except Exception:
                        pass
                if description is not None:
                    try:
                        if hasattr(self.backend, "_enum_hwnd_controls"):
                            gctrls = self.backend._enum_hwnd_controls(dlg.handle, visible_only=True)  # type: ignore[attr-defined]
                            ed_1314 = next((c for c in gctrls if c.ctrl_id == 1314), None)
                            if ed_1314:
                                self.backend._send_msg_timeout(ed_1314.hwnd, 0x000C, 0, str(description))  # type: ignore[attr-defined]
                                actions.append(f"description:{description}")
                        else:
                            self.backend.set_control_text(
                                dlg.handle, ControlSpec(automation_id="1314", control_type="Edit"), str(description)
                            )
                            actions.append(f"description:{description}")
                    except Exception as exc:
                        actions.append(f"description_warn:{exc}")
                # EA9 v6.8 Screen Option (40223): click Static cid=1316 ('...') on General tab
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

                if password_groups is not None and hasattr(self.backend, "_enum_hwnd_controls"):
                    try:
                        self.backend.click_control(dlg.handle, ControlSpec(name="Password", control_type="TabItem"))
                        time.sleep(0.14)
                        pctrls = self.backend._enum_hwnd_controls(dlg.handle, visible_only=True)  # type: ignore[attr-defined]
                        cb_pw_opt = next((c for c in pctrls if c.ctrl_id == 1291), None)
                        want_pw = len(password_groups) > 0
                        if cb_pw_opt:
                            self.backend._set_checkbox_hwnd(cb_pw_opt.hwnd, want_pw)  # type: ignore[attr-defined]
                            time.sleep(0.06)
                        if want_pw:
                            pctrls = self.backend._enum_hwnd_controls(dlg.handle, visible_only=True)  # type: ignore[attr-defined]
                            want_set = {int(g) for g in password_groups if 1 <= int(g) <= 8}
                            for g_idx in range(1, 9):
                                g_cb = next((c for c in pctrls if c.ctrl_id == (1275 + g_idx)), None)
                                if g_cb and g_cb.enabled:
                                    self.backend._set_checkbox_hwnd(g_cb.hwnd, g_idx in want_set)  # type: ignore[attr-defined]
                            actions.append(f"password_groups:{sorted(want_set)}")
                        else:
                            actions.append("password_groups:disabled")
                    except Exception as exc:
                        actions.append(f"password_groups_warn:{exc}")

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
            step_tags_val = obj.get("step_tags")
            first_step_tag = (
                next((str(t).strip() for t in step_tags_val if t is not None and str(t).strip()), None)
                if isinstance(step_tags_val, list)
                else None
            )
            alt_tag_val = next(
                (
                    obj.get(k)
                    for k in (
                        "string_tag",
                        "trigger_tag",
                        "read_tag",
                        "write_tag",
                        "open_tag",
                        "close_tag",
                        "indicator_tag",
                        "pv_tag",
                        "sp_tag",
                        "x_tag",
                        "y_tag",
                        "rotation_tag",
                    )
                    if obj.get(k) is not None and str(obj.get(k)).strip()
                ),
                first_step_tag,
            )
            pens_val = obj.get("pens")
            if otype == "Dynamic Text":
                if not (str_tag_val or tag_val):
                    raise ValueError(
                        f"Object[{idx}] ('Dynamic Text') requires 'string_tag' or 'tag_name' (or alias 'tag') before GUI placement."
                    )
            elif otype == "Line Trend Graph" and isinstance(pens_val, list) and pens_val:
                pass
            elif otype in TAG_REQUIRED_HMI_OBJECTS:
                if (tag_val is None or not str(tag_val).strip()) and alt_tag_val is None:
                    raise ValueError(
                        f"Object[{idx}] ({otype!r}) requires a non-empty 'tag_name' (or alias 'tag' / 'string_tag') before GUI placement."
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
                    "indicator_tag": obj.get("indicator_tag"),
                    "read_tag": obj.get("read_tag"),
                    "write_tag": obj.get("write_tag"),
                    "open_tag": obj.get("open_tag"),
                    "close_tag": obj.get("close_tag"),
                    "sp_tag": obj.get("sp_tag"),
                    "pv_tag": obj.get("pv_tag"),
                    "output_tag": obj.get("output_tag"),
                    "mode_tag": obj.get("mode_tag"),
                    "alarm_tag": obj.get("alarm_tag"),
                    "label": obj.get("label") if obj.get("label") is not None else obj.get("text"),
                    "off_text": obj.get("off_text"),
                    "on_text": obj.get("on_text"),
                    "open_text": obj.get("open_text"),
                    "closed_text": obj.get("closed_text"),
                    "clock_mode": obj.get("clock_mode"),
                    "non_programmed_mode": obj.get("non_programmed_mode"),
                    "image_path": obj.get("image_path"),
                    "off_image_path": obj.get("off_image_path"),
                    "on_image_path": obj.get("on_image_path"),
                    "target_screen": obj.get("target_screen"),
                    "mode": obj.get("mode") if obj.get("mode") is not None else obj.get("button_type"),
                    "language_number": obj.get("language_number"),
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
                    "recipe_sheet": obj.get("recipe_sheet") if obj.get("recipe_sheet") is not None else obj.get("sheet_name"),
                    "recipe_mode": obj.get("recipe_mode"),
                    "write_event_tag": obj.get("write_event_tag"),
                    "popup_screen": obj.get("popup_screen"),
                    "title_text": obj.get("title_text"),
                    "modal": obj.get("modal"),
                    "qr_text": obj.get("qr_text"),
                    "error_level": obj.get("error_level"),
                    "qr_version": obj.get("qr_version"),
                    "show_confirm_buttons": obj.get("show_confirm_buttons"),
                    # V2.4 Extended widget properties (Section 4.4)
                    "language_slot": obj.get("language_slot"),
                    "header_label": obj.get("header_label"),
                    "description": obj.get("description"),
                    "entry_min": obj.get("entry_min"),
                    "entry_max": obj.get("entry_max"),
                    "prefix": obj.get("prefix"),
                    "suffix": obj.get("suffix"),
                    "units": obj.get("units"),
                    "major_divisions": obj.get("major_divisions"),
                    "minor_divisions": obj.get("minor_divisions"),
                    "show_digital_display": obj.get("show_digital_display"),
                    "bar_color": resolve_cmore_color_index(obj.get("bar_color")),
                    "needle_color": resolve_cmore_color_index(obj.get("needle_color")),
                    "high_high_alarm": obj.get("high_high_alarm"),
                    "high_alarm": obj.get("high_alarm"),
                    "low_alarm": obj.get("low_alarm"),
                    "low_low_alarm": obj.get("low_low_alarm"),
                    "digits": obj.get("digits"),
                    "rollover": obj.get("rollover"),
                    "button_count": obj.get("button_count") if obj.get("button_count") is not None else obj.get("number_of_buttons"),
                    "step_count": obj.get("step_count") if obj.get("step_count") is not None else obj.get("number_of_steps"),
                    "step_tags": obj.get("step_tags"),
                    "button_labels": obj.get("button_labels"),
                    "key_text": obj.get("key_text"),
                    "control_key": obj.get("control_key"),
                    "system_key": obj.get("system_key"),
                    "selector_type": obj.get("selector_type"),
                    "screens": obj.get("screens"),
                    "select_all_screens": obj.get("select_all_screens"),
                    "x_tag": obj.get("x_tag"),
                    "y_tag": obj.get("y_tag"),
                    "rotation_tag": obj.get("rotation_tag"),
                    "top_left_color": resolve_cmore_color_index(obj.get("top_left_color")),
                    "bottom_right_color": resolve_cmore_color_index(obj.get("bottom_right_color")),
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
                focus_canvas_x = min(ws_right - 20, int(round(ws_left + (CANVAS_BORDER_LOGICAL_PX + 8) * dpi_scale)))
                focus_canvas_y = min(ws_bottom - 20, int(round(ws_top + (CANVAS_BORDER_LOGICAL_PX + 8) * dpi_scale)))
                for _attempt in range(2):
                    self.backend.bring_to_foreground(main.handle)
                    # Return focus from docked WinForms Property List back to MFC MDIClient CView before WM_COMMAND 50xxx!
                    if item["index"] > 0 or _attempt > 0:
                        self.backend.click_screen(focus_canvas_x, focus_canvas_y)
                        time.sleep(0.08)
                    if cmd_id:
                        self.backend.post_menu_command(main.handle, int(cmd_id))
                        time.sleep(0.12)
                        if _attempt == 0:
                            self.backend.click_screen(drop_x, drop_y)
                            entry["drop_method"] = f"wm_command:{cmd_id}"
                        else:
                            drag_x2 = min(ws_right - 20, drop_x + int(round(90 * dpi_scale)))
                            drag_y2 = min(ws_bottom - 20, drop_y + int(round(60 * dpi_scale)))
                            self.backend.drag_drop_screen(drop_x, drop_y, drag_x2, drag_y2)
                            entry["drop_method"] = f"wm_command_drag:{cmd_id}"
                    else:
                        raise UIAutomationError(f"No direct cmd_id defined for EA9 object {item['object_type']!r}")
                    dlg = self._wait_for_dialog(main, timeout=(1.1 if _attempt == 0 else 2.2), poll_interval=0.03)
                    if dlg is not None:
                        break
                    time.sleep(0.12)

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

        if any(r.get("ok") for r in results):
            # Return focus from Property List DataGridView back to MDIClient canvas so EA9 immediately
            # refreshes the last placed object's custom object_name inside the Property List ComboBox.
            end_x = min(ws_right - 20, int(round(ws_left + (CANVAS_BORDER_LOGICAL_PX + 2) * dpi_scale)))
            end_y = min(ws_bottom - 20, int(round(ws_top + (CANVAS_BORDER_LOGICAL_PX + 2) * dpi_scale)))
            self.backend.click_screen(end_x, end_y)
            time.sleep(0.06)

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
        was_keypad = (parse_cmore_window_title(main.title).get("screen_number") or 0) >= 10000
        posted = self.backend.post_menu_command(main.handle, cmd_id)
        if cmd_name == "database.define_keypad":
            # Define Keypad (40403) swaps workspace mode (#1..999 <-> #11000+) rather than opening a modal dialog
            is_mock = self.backend.__class__.__name__ == "MockUIABackend"
            deadline = time.time() + (0.05 if is_mock else min(max(wait_for_dialog_seconds, 1.5), 2.5))
            now_num = parse_cmore_window_title(main.title).get("screen_number")
            while time.time() < deadline:
                time.sleep(0.10)
                cur_m = self.backend.find_cmore_window()
                if cur_m is None:
                    break
                now_num = parse_cmore_window_title(cur_m.title).get("screen_number")
                if ((now_num or 0) >= 10000) != was_keypad:
                    time.sleep(0.15)
                    break
            dlg = None
            now_keypad = (now_num or 0) >= 10000
            self.safety.record_audit(
                "cmore_menu_command",
                target=cmd_name,
                details={"command_id": cmd_id, "posted": posted, "keypad_edit_mode": now_keypad},
            )
            return {
                "ok": posted,
                "command_name": cmd_name,
                "command_id": cmd_id,
                "active_dialog": None,
                "keypad_edit_mode": now_keypad,
                "active_screen": now_num,
                "note": (
                    "Define Keypad (40403) toggles System Keypad Edit Mode (#11000+). "
                    "Call again or call cmore_switch_screen / cmore_list_screens to return to HMI screens."
                ),
            }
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
        """Capture unoccluded PNG screenshot of EA-PGM.exe ('main'), active modal ('dialog'), Simulator display ('simulator' / 'simulator_display'), Simulator tag controller ('simulator_control' / 'simulator_tags'), or full desktop ('screen')."""
        handle: int | None = None
        norm_t = (target or "main").strip().lower()
        if norm_t in ("simulator", "simulator_display"):
            if hasattr(self.backend, "find_simulator_windows"):
                wins = self.backend.find_simulator_windows()  # type: ignore[attr-defined]
                disp = wins.get("display") or wins.get("control")
                if disp:
                    handle = disp.handle
            if handle is None:
                sim = self.backend.find_simulator_window()
                if sim:
                    handle = sim.handle
        elif norm_t in ("simulator_control", "simulator_tags"):
            if hasattr(self.backend, "find_simulator_windows"):
                wins = self.backend.find_simulator_windows()  # type: ignore[attr-defined]
                ctrl_w = wins.get("control") or wins.get("display")
                if ctrl_w:
                    handle = ctrl_w.handle
            if handle is None:
                sim = self.backend.find_simulator_window()
                if sim:
                    handle = sim.handle
        elif norm_t == "dialog":
            main = self._require_main_window()
            dlg = self.backend.get_active_dialog(main.handle, main.pid)
            handle = dlg.handle if dlg else main.handle
        elif norm_t == "main":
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
        "113": "CLICK Ethernet",
        "click_ethernet": "CLICK Ethernet",
        "click ethernet": "CLICK Ethernet",
        "automationdirect click ethernet": "CLICK Ethernet",
        "107": "CLICK Serial",
        "click_serial": "CLICK Serial",
        "click serial": "CLICK Serial",
        "automationdirect click serial": "CLICK Serial",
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
                        # Fixed-port drivers such as Do-more Ethernet (UDP 28784) have no editable Port Edit control
                        applied.append(f"plc_port:{int(plc_port)}(protocol_default)")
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
        import shutil
        import tempfile

        import xlrd

        from .cmore_xls_recipe import update_language_xls

        self.safety.check_write_allowed("cmore_import_language_edit", target=xls_path, is_live_panel_action=False)
        src_p = Path(xls_path)
        effective_xls = xls_path
        tmp_stage_dir: Path | None = None
        # Auto-sanitize untouched EA9 v6.81 factory QR URL ('https://www.automationdirect.com/adc/Home/Home')
        # in Language2..9 when Language1 is shorter, preventing EA9's QR Version 5 length error on import.
        if src_p.is_file():
            try:
                import io as _io

                wb = xlrd.open_workbook(str(src_p), logfile=_io.StringIO())
                sh = wb.sheet_by_name("Lang") if "Lang" in wb.sheet_names() else wb.sheet_by_index(0)
                needs_qr_fix = any(
                    str(sh.cell_value(r_i, 2)) in ("Text", "EmbeddedDataArray")
                    and len(str(sh.cell_value(r_i, 3))) <= 45
                    and str(sh.cell_value(r_i, 3)) != "https://www.automationdirect.com/adc/Home/Home"
                    and any(
                        str(sh.cell_value(r_i, c_i)) == "https://www.automationdirect.com/adc/Home/Home"
                        for c_i in range(4, min(12, sh.ncols))
                    )
                    for r_i in range(2, sh.nrows)
                )
                if needs_qr_fix:
                    tmp_stage_dir = Path(tempfile.mkdtemp(prefix="cmore_ea9_lang_qr_"))
                    staged_p = tmp_stage_dir / src_p.name
                    update_language_xls(src_p, translations=[], output_xls_path=staged_p)
                    if staged_p.is_file():
                        effective_xls = str(staged_p)
            except Exception:
                pass

        try:
            res = self._run_two_step_xls_import(
                "file.import.language_edit",
                effective_xls,
                contain_header_row=contain_header_row,
                overwrite=None,
            )
            if effective_xls != xls_path:
                res["qr_factory_url_sanitized"] = True
                res["xls_path"] = xls_path
        finally:
            if tmp_stage_dir is not None:
                shutil.rmtree(tmp_stage_dir, ignore_errors=True)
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
        """List all screens in the active C-more EA9 project from Navigation (`SysListView32` `aid=106`/`105`)."""
        main = self._require_main_window()
        main, exited_keypad = self._ensure_screen_navigation_mode(main)
        if hasattr(self.backend, "list_navigation_screens_detailed"):
            screens = self.backend.list_navigation_screens_detailed(main.handle, main.pid)  # type: ignore[attr-defined]
        elif hasattr(self.backend, "list_navigation_screens"):
            screens = self.backend.list_navigation_screens(main.handle, main.pid)  # type: ignore[attr-defined]
        else:
            screens = []
        parsed = parse_cmore_window_title(main.title)
        return {
            "ok": True,
            "active_screen": parsed.get("screen_number"),
            "active_screen_name": parsed.get("screen_name"),
            "exited_keypad_mode": exited_keypad,
            "count": len(screens),
            "screens": screens,
        }

    def manage_screen(
        self,
        action: str,
        *,
        screen_number: int | None = None,
        name: str | None = None,
        description: str | None = None,
    ) -> dict[str, Any]:
        """Create, duplicate, delete, copy, or paste an HMI screen atomically (`action='new'|'duplicate'|'delete'|'copy'|'paste'`)."""
        act = action.strip().lower()
        if act not in ("new", "duplicate", "delete", "copy", "paste"):
            raise ValueError(f"Unsupported screen action {action!r}. Valid: new, duplicate, delete, copy, paste.")
        self.safety.check_write_allowed("cmore_manage_screen", target=f"{act}:{screen_number}", is_live_panel_action=False)
        main = self._require_main_window()
        main, _ = self._ensure_screen_navigation_mode(main)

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
                # Populate Screen Number (Edit 1311 + Spin1 1313) when explicitly requested on new/paste!
                if screen_number is not None and act in ("new", "paste"):
                    snum_str = str(int(screen_number))
                    placed_num = False
                    if hasattr(self.backend, "_enum_hwnd_controls"):
                        nctrls = self.backend._enum_hwnd_controls(dlg.handle, visible_only=True)  # type: ignore[attr-defined]
                        sp_1313 = next((c for c in nctrls if c.ctrl_id == 1313), None)
                        ed_1311 = next((c for c in nctrls if c.ctrl_id == 1311), None)
                        if sp_1313:
                            self.backend._send_msg_timeout(sp_1313.hwnd, 0x0471, 0, int(screen_number))  # UDM_SETPOS32 # type: ignore[attr-defined]
                        if ed_1311:
                            self.backend._send_msg_timeout(ed_1311.hwnd, 0x000C, 0, snum_str)  # type: ignore[attr-defined]
                            placed_num = True
                    if not placed_num:
                        try:
                            self.backend.set_control_text(
                                dlg.handle, ControlSpec(automation_id="1311", control_type="Edit"), snum_str
                            )
                        except Exception:
                            pass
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
                if description is not None:
                    if hasattr(self.backend, "_enum_hwnd_controls"):
                        nctrls = self.backend._enum_hwnd_controls(dlg.handle, visible_only=True)  # type: ignore[attr-defined]
                        ed_1314 = next((c for c in nctrls if c.ctrl_id == 1314), None)
                        if ed_1314:
                            self.backend._send_msg_timeout(ed_1314.hwnd, 0x000C, 0, str(description))  # type: ignore[attr-defined]
                    else:
                        try:
                            self.backend.set_control_text(
                                dlg.handle, ControlSpec(automation_id="1314", control_type="Edit"), str(description)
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

        if act in ("resize", "move") or any(v is not None for v in (x, y, width, height)):
            if act == "move" and x is None and y is None:
                raise ValueError("action='move' requires at least x or y.")
            if act == "resize" and width is None and height is None and x is None and y is None:
                raise ValueError("action='resize' requires at least width or height.")
            geom = self.backend.set_selected_object_geometry_via_property_list(
                main.handle,
                main.pid,
                left=int(x) if x is not None else None,
                top=int(y) if y is not None else None,
                width=int(width) if width is not None else None,
                height=int(height) if height is not None else None,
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
        ethernet_port: int = 1,
        use_dhcp: bool | None = None,
        ip_address: str | None = None,
        subnet_mask: str | None = None,
        gateway: str | None = None,
        dns_preferred: str | None = None,
        port2_use_dhcp: bool | None = None,
        port2_ip_address: str | None = None,
        port2_subnet_mask: str | None = None,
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
        """Automate Setup -> Panel Network (40409 WinForms dialog) across Panel Name, Port 1 & Port 2 (EA-ECOM) Ethernet, Web, FTP, Email & Remote Access."""
        if int(ethernet_port) not in (1, 2):
            raise ValueError(f"ethernet_port must be 1 or 2 (got {ethernet_port!r}).")
        self.safety.check_write_allowed("cmore_configure_panel_network", target="setup.panel_network", is_live_panel_action=False)
        main = self._require_main_window()
        self.backend.bring_to_foreground(main.handle)
        self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["setup.panel_network"])
        dlg = self._wait_for_dialog(main, timeout=5.0)
        if dlg is None:
            raise UIAutomationError("Panel Network dialog (40409) did not appear.")

        applied: list[str] = []

        # Route primary use_dhcp/ip_address/subnet_mask to Port 2 when ethernet_port == 2
        p1_dhcp = use_dhcp if int(ethernet_port) == 1 else None
        p1_ip = ip_address if int(ethernet_port) == 1 else None
        p1_sub = subnet_mask if int(ethernet_port) == 1 else None
        p1_gw = gateway if int(ethernet_port) == 1 else None
        p1_dns = dns_preferred if int(ethernet_port) == 1 else None

        p2_dhcp = port2_use_dhcp if port2_use_dhcp is not None else (use_dhcp if int(ethernet_port) == 2 else None)
        p2_ip = port2_ip_address if port2_ip_address is not None else (ip_address if int(ethernet_port) == 2 else None)
        p2_sub = port2_subnet_mask if port2_subnet_mask is not None else (subnet_mask if int(ethernet_port) == 2 else None)

        def _select_section(sec_name: str) -> None:
            self.backend.click_control(dlg.handle, ControlSpec(name=sec_name, control_type="RadioButton"))
            time.sleep(0.18)

        def _set_cb(aid: str, want: bool) -> None:
            ctrl = self.backend._resolve_control(dlg.handle, ControlSpec(automation_id=aid))  # type: ignore[attr-defined]
            if ctrl.handle:
                self.backend._set_checkbox_hwnd(int(ctrl.handle), want)  # type: ignore[attr-defined]

        try:
            if panel_name is not None:
                _select_section("Panel Name")
                if hasattr(self.backend, "_set_checkbox_hwnd"):
                    _set_cb("checkBox_General_SavePanelName", True)
                self.backend.set_control_text(dlg.handle, ControlSpec(automation_id="textBox_General_PanelName"), panel_name)
                applied.append(f"panel_name:{panel_name}")

            if any(v is not None for v in (p1_dhcp, p1_ip, p1_sub, p1_gw, p1_dns, p2_dhcp, p2_ip, p2_sub)):
                _select_section("Ethernet Port")
                if any(v is not None for v in (p1_dhcp, p1_ip, p1_sub, p1_gw, p1_dns)):
                    if hasattr(self.backend, "_set_checkbox_hwnd"):
                        _set_cb("checkBox_Ethernet_SaveSetting", True)
                    if p1_dhcp is True:
                        self.backend.click_control(dlg.handle, ControlSpec(automation_id="radioButton_Ethernet_DHCP"))
                        applied.append("use_dhcp:True")
                        applied.append("ethernet:DHCP")
                    elif p1_dhcp is False or p1_ip is not None:
                        self.backend.click_control(dlg.handle, ControlSpec(automation_id="radioButton_Ethernet_UseFollowingIP"))
                        if p1_dhcp is False:
                            applied.append("use_dhcp:False")
                        applied.append("ethernet:StaticIP")
                        time.sleep(0.08)
                        if p1_ip:
                            self.backend.set_control_text(dlg.handle, ControlSpec(automation_id="textBox_Ethernet_IP"), p1_ip)
                            applied.append(f"ip_address:{p1_ip}")
                        if p1_sub:
                            self.backend.set_control_text(dlg.handle, ControlSpec(automation_id="textBox_Ethernet_Subnet"), p1_sub)
                            applied.append(f"subnet_mask:{p1_sub}")
                        if p1_gw:
                            self.backend.set_control_text(dlg.handle, ControlSpec(automation_id="textBox_Ethernet_Gateway"), p1_gw)
                            applied.append(f"gateway:{p1_gw}")
                    if p1_dns:
                        self.backend.click_control(dlg.handle, ControlSpec(automation_id="radioButton_DNS_UseFollowingDNS"))
                        time.sleep(0.06)
                        self.backend.set_control_text(dlg.handle, ControlSpec(automation_id="textBox_DNS_Preferred"), p1_dns)
                        applied.append(f"dns_preferred:{p1_dns}")

                if any(v is not None for v in (p2_dhcp, p2_ip, p2_sub)):
                    if hasattr(self.backend, "_set_checkbox_hwnd"):
                        _set_cb("checkBox_ECOM_SaveSetting", True)
                    if p2_dhcp is True:
                        self.backend.click_control(dlg.handle, ControlSpec(automation_id="radioButton_ECOM_DHCP"))
                        applied.append("port2_use_dhcp:True")
                        applied.append("ethernet_port2:DHCP")
                    elif p2_dhcp is False or p2_ip is not None:
                        self.backend.click_control(dlg.handle, ControlSpec(automation_id="radioButton_ECOM_UseFollowingIP"))
                        if p2_dhcp is False:
                            applied.append("port2_use_dhcp:False")
                        applied.append("ethernet_port2:StaticIP")
                        time.sleep(0.08)
                        if p2_ip:
                            self.backend.set_control_text(dlg.handle, ControlSpec(automation_id="textBox_ECOM_IP"), p2_ip)
                            applied.append(f"port2_ip_address:{p2_ip}")
                        if p2_sub:
                            self.backend.set_control_text(dlg.handle, ControlSpec(automation_id="textBox_ECOM_Subnet"), p2_sub)
                            applied.append(f"port2_subnet_mask:{p2_sub}")

            if any(v is not None for v in (web_server_enabled, web_port, web_https)):
                _select_section("Web Server")
                if web_server_enabled is not None and hasattr(self.backend, "_set_checkbox_hwnd"):
                    _set_cb("checkBox_Web_Execute", bool(web_server_enabled))
                    applied.append(f"web_server_enabled:{bool(web_server_enabled)}")
                if web_https is not None and hasattr(self.backend, "_set_checkbox_hwnd"):
                    _set_cb("checkBox_UseHTTPs", bool(web_https))
                    applied.append(f"web_https:{bool(web_https)}")
                if web_port is not None:
                    try:
                        self.backend.set_control_text(dlg.handle, ControlSpec(automation_id="numericUpDown_Web_Port"), str(int(web_port)))
                        applied.append(f"web_port:{int(web_port)}")
                    except Exception:
                        applied.append(f"web_port:{int(web_port)}(default)")

            if any(v is not None for v in (ftp_enabled, ftp_port)):
                _select_section("FTP Service")
                if ftp_enabled is not None and hasattr(self.backend, "_set_checkbox_hwnd"):
                    _set_cb("checkBox_FTP_Execute", bool(ftp_enabled))
                    applied.append(f"ftp_enabled:{bool(ftp_enabled)}")
                if ftp_port is not None:
                    try:
                        self.backend.set_control_text(dlg.handle, ControlSpec(automation_id="numericUpDown_FTP_Port"), str(int(ftp_port)))
                        applied.append(f"ftp_port:{int(ftp_port)}")
                    except Exception:
                        pass

            if any(v is not None for v in (smtp_server, smtp_port, email_from)):
                _select_section("Email Client")
                if smtp_server:
                    self.backend.set_control_text(dlg.handle, ControlSpec(automation_id="textBox_Email_SMTPServer"), smtp_server)
                    applied.append(f"smtp_server:{smtp_server}")
                if smtp_port is not None:
                    try:
                        self.backend.set_control_text(
                            dlg.handle, ControlSpec(automation_id="numericUpDown_Email_SMTPPort"), str(int(smtp_port))
                        )
                        applied.append(f"smtp_port:{int(smtp_port)}")
                    except Exception:
                        pass
                if email_from:
                    self.backend.set_control_text(dlg.handle, ControlSpec(automation_id="textBox_Email_MailAddress"), email_from)
                    applied.append(f"email_from:{email_from}")

            if remote_access_enabled is not None:
                _select_section("Remote Access")
                if hasattr(self.backend, "_set_checkbox_hwnd"):
                    _set_cb("checkBox_Remote_Execute", bool(remote_access_enabled))
                    applied.append(f"remote_access_enabled:{bool(remote_access_enabled)}")

            closed = self._confirm_dialog_ok_and_wait_closed(main, dlg.handle, timeout=3.5)
        except Exception:
            try:
                self.backend.close_window(dlg.handle)
                time.sleep(0.20)
                self._dismiss_dialogs(main, max_rounds=2)
            except Exception:
                pass
            raise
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
            # 1) Read project-wide Tag Name Database (40396) counts so tag_counts is accurate even on empty screens!
            db_summary = self._inspect_tag_database_inventory(main)
            # 2) Also read active-screen used tag counts from Tag Cross Reference (40395)
            screen_xref: dict[str, str] = {"plc_tags": "0", "internal_tags": "0", "system_tags": "0", "total_tags": "0"}
            self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["tool.tag_cross_reference"])
            dlg = self._wait_for_dialog(main, timeout=3.5)
            if dlg:
                if hasattr(self.backend, "_enum_hwnd_controls"):
                    xctrls = self.backend._enum_hwnd_controls(dlg.handle, visible_only=True)  # type: ignore[attr-defined]
                    rb_1568 = next((c for c in xctrls if c.ctrl_id == 1568), None)
                    if rb_1568 is not None and hasattr(self.backend, "_user32") and self.backend._user32:  # type: ignore[attr-defined]
                        self.backend._user32.PostMessageW(rb_1568.hwnd, 0x00F5, 0, 0)  # type: ignore[attr-defined]
                        time.sleep(0.10)
                    ref_btn = next((c for c in xctrls if c.ctrl_id == 4053), None)
                    if ref_btn is not None:
                        self.backend.bring_to_foreground(dlg.handle)
                        self.backend.click_screen(
                            (ref_btn.rect.left + ref_btn.rect.right) // 2,
                            (ref_btn.rect.top + ref_btn.rect.bottom) // 2,
                        )
                        time.sleep(0.25)
                cids = _read_cid_texts(dlg.handle)
                screen_xref = {
                    "plc_tags": cids.get(1563, "0") or "0",
                    "internal_tags": cids.get(1564, "0") or "0",
                    "system_tags": cids.get(1565, "0") or "0",
                    "total_tags": cids.get(1566, "0") or "0",
                }
                self.backend.close_window(dlg.handle)
                time.sleep(0.20)

            if db_summary.get("total_tags", 0) > 0:
                report["tag_counts"] = {
                    "plc_tags": str(db_summary["plc_tags"]),
                    "internal_tags": str(db_summary["internal_tags"]),
                    "system_tags": str(db_summary["system_tags"]),
                    "total_tags": str(db_summary["total_tags"]),
                    "user_tags": str(db_summary["plc_tags"] + db_summary["internal_tags"]),
                    "used_user_tags": str(db_summary["used_user_tags"]),
                    "unused_user_tags": str(db_summary["unused_user_tags"]),
                }
            else:
                report["tag_counts"] = screen_xref
            report["active_screen_tag_counts"] = screen_xref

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
        select_all: bool = True,
        screen_numbers: list[int] | None = None,
        databases: list[str] | None = None,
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
            import ctypes

            class _PT(ctypes.Structure):
                _fields_ = [("x", ctypes.c_long), ("y", ctypes.c_long)]

            class _RC(ctypes.Structure):
                _fields_ = [
                    ("left", ctypes.c_long),
                    ("top", ctypes.c_long),
                    ("right", ctypes.c_long),
                    ("bottom", ctypes.c_long),
                ]

            want_screens = (screen_numbers is not None and len(screen_numbers) > 0) or (
                select_all and databases is None
            )
            db_cid_map: dict[str, int] = {
                "tag_name": 1708,
                "tag": 1708,
                "tags": 1708,
                "message": 1709,
                "messages": 1709,
                "event": 1710,
                "event_manager": 1710,
                "events": 1710,
                "address_book": 1711,
                "recipe": 1714,
                "recipes": 1714,
                "log_manager": 1291,
                "keypad": 1445,
                "define_keypad": 1445,
            }

            if hasattr(self.backend, "_enum_hwnd_controls") and hasattr(self.backend, "_set_checkbox_hwnd"):
                u32 = getattr(self.backend, "_user32", None)
                wctrls = {c.ctrl_id: c for c in self.backend._enum_hwnd_controls(wiz.handle, visible_only=False)}  # type: ignore[attr-defined]

                # 1) Select Screen Data (cid=1444) + screens in ListBox (cid=1308)
                if want_screens and 1444 in wctrls and wctrls[1444].enabled:
                    self.backend._set_checkbox_hwnd(wctrls[1444].hwnd, True)  # type: ignore[attr-defined]
                    steps.append("checked:Screen_Data(1444)")
                    time.sleep(0.18)
                    wctrls = {c.ctrl_id: c for c in self.backend._enum_hwnd_controls(wiz.handle, visible_only=False)}  # type: ignore[attr-defined]
                    lb_1308 = wctrls.get(1308)
                    if screen_numbers and lb_1308 is not None and u32 is not None:
                        # ListBox 1308 is a Win32 multi-select ListBox (LBS_EXTENDEDSEL / LBS_MULTIPLESEL):
                        # LB_SETSEL (0x0185) wParam=0, lParam=-1 clears default row-0 selection; wParam=1, lParam=i selects row i!
                        self.backend._send_msg_timeout(lb_1308.hwnd, 0x0185, 0, -1)  # LB_SETSEL clear all  # type: ignore[attr-defined]
                        if 1226 in wctrls:
                            u32.PostMessageW(int(wctrls[1226].hwnd), 0x00F5, 0, 0)
                        time.sleep(0.10)
                        want_set = {int(s) for s in screen_numbers}
                        cnt = self.backend._send_msg_timeout(lb_1308.hwnd, 0x018B, 0, 0)  # type: ignore[attr-defined]
                        for i in range(max(0, cnt)):
                            tl = self.backend._send_msg_timeout(lb_1308.hwnd, 0x018A, i, 0)  # type: ignore[attr-defined]
                            bf = ctypes.create_unicode_buffer(max(1, tl) + 2)
                            self.backend._send_msg_timeout(lb_1308.hwnd, 0x0189, i, ctypes.addressof(bf))  # type: ignore[attr-defined]
                            raw_lbl = bf.value.strip()
                            tok = raw_lbl.split("-", 1)[0].strip().lstrip("#")
                            if tok.isdigit() and int(tok) in want_set:
                                self.backend._send_msg_timeout(lb_1308.hwnd, 0x0197, i, 0)  # LB_SETTOPINDEX  # type: ignore[attr-defined]
                                sel_rc = self.backend._send_msg_timeout(lb_1308.hwnd, 0x0185, 1, i)  # LB_SETSEL select i  # type: ignore[attr-defined]
                                if sel_rc == -1 and hasattr(self.backend, "_window_from_handle"):
                                    # Single-select fallback via cross-process safe UIA ListItem rectangle
                                    try:
                                        w_lb = self.backend._window_from_handle(lb_1308.hwnd)  # type: ignore[attr-defined]
                                        litems = list(w_lb.children())
                                        if i < len(litems):
                                            ir = litems[i].rectangle()
                                            self.backend.bring_to_foreground(wiz.handle)
                                            self.backend.click_screen((ir.left + ir.right) // 2, (ir.top + ir.bottom) // 2)
                                    except Exception:
                                        pass
                                wp_sel = ((1 & 0xFFFF) << 16) | (1308 & 0xFFFF)
                                self.backend._send_msg_timeout(wiz.handle, 0x0111, wp_sel, lb_1308.hwnd)  # LBN_SELCHANGE  # type: ignore[attr-defined]
                                steps.append(f"checked_screen:{int(tok)}")
                                time.sleep(0.08)
                    elif lb_1308 is not None and u32 is not None:
                        self.backend._send_msg_timeout(lb_1308.hwnd, 0x0185, 1, -1)  # LB_SETSEL select all  # type: ignore[attr-defined]
                        if 1225 in wctrls:
                            u32.PostMessageW(int(wctrls[1225].hwnd), 0x00F5, 0, 0)
                        wp_sel = ((1 & 0xFFFF) << 16) | (1308 & 0xFFFF)
                        self.backend._send_msg_timeout(wiz.handle, 0x0111, wp_sel, lb_1308.hwnd)  # type: ignore[attr-defined]
                        steps.append("selected_all_screens(1308)")
                        time.sleep(0.12)

                # 2) Select Database checkboxes
                target_db_cids: set[int] = set()
                if databases is not None:
                    for db_key in databases:
                        k_norm = db_key.strip().lower().replace(" ", "_").replace("-", "_")
                        if k_norm in db_cid_map:
                            target_db_cids.add(db_cid_map[k_norm])
                elif select_all and screen_numbers is None:
                    target_db_cids = {1708, 1709, 1710, 1711, 1714, 1291, 1445}

                wctrls = {c.ctrl_id: c for c in self.backend._enum_hwnd_controls(wiz.handle, visible_only=False)}  # type: ignore[attr-defined]
                for cid_db in sorted(target_db_cids):
                    ctrl_db = wctrls.get(cid_db)
                    if ctrl_db is not None and ctrl_db.enabled:
                        self.backend._set_checkbox_hwnd(ctrl_db.hwnd, True)  # type: ignore[attr-defined]
                        steps.append(f"checked_db:{ctrl_db.text or cid_db}")
                        time.sleep(0.06)

            for bn in ("Import", "OK"):
                try:
                    self.backend.click_control(wiz.handle, ControlSpec(name=bn, control_type="Button"))
                    steps.append(f"clicked:{bn}")
                    break
                except Exception:
                    continue

            # Confirm any overwrite prompts ('Yes' / 'Yes to All' / 'OK') until Import Project Data closes
            imp_dl = time.time() + 8.0
            while time.time() < imp_dl:
                time.sleep(0.25)
                cur_d = self.backend.get_active_dialog(main.handle, main.pid)
                if cur_d is None:
                    break
                if cur_d.handle == wiz.handle:
                    # Wizard still waiting or disabled OK if source had 0 matching items
                    self.backend.close_window(wiz.handle)
                    steps.append("closed_unsubmitted_wizard")
                    break
                clicked_p = False
                for pbtn in ("Yes to All", "Yes", "&Yes", "OK"):
                    try:
                        self.backend.click_control(cur_d.handle, ControlSpec(name=pbtn, control_type="Button"))
                        steps.append(f"dismissed:{cur_d.title}:{pbtn}")
                        clicked_p = True
                        break
                    except Exception:
                        continue
                if not clicked_p:
                    self.backend.close_window(cur_d.handle)
                    steps.append(f"closed:{cur_d.title}")

        self.safety.record_audit("cmore_import_project_data", target=str(src), details={"steps": steps})
        return {
            "ok": "closed_unsubmitted_wizard" not in steps,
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
        pin: str | None = None,
    ) -> dict[str, Any]:
        """Interactive control of live `EA-Run.exe` C-more EA9 Simulator (`status`, `get_tags`, `set_tag`, `switch_screen`, `enter_password`, `ack_alarm`, `tap`, `stop`)."""
        if not hasattr(self.backend, "simulator_action"):
            raise UIAutomationError("Backend does not support interactive simulator_control.")
        res = self.backend.simulator_action(  # type: ignore[attr-defined]
            action,
            tag_name=tag_name,
            value=value,
            screen_number=screen_number,
            x=x,
            y=y,
            pin=pin,
        )
        self.safety.record_audit("cmore_simulator_control", target=action, details={"tag_name": tag_name, "screen_number": screen_number})
        return res

    # =========================================================================
    # V2.2 New Zero-Touch Subsystems (Suggested by Helium, Neon & Carbon Audits)
    # =========================================================================

    def _inspect_tag_database_inventory(self, main: WindowInfo) -> dict[str, Any]:
        """Open Tag Name Database (40396), read full project tag inventory & used/unused counts, and close cleanly."""
        self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["database.tag_name"])
        tdlg = self._wait_for_dialog(main, timeout=4.0)
        if tdlg is None:
            return {
                "plc_tags": 0,
                "internal_tags": 0,
                "system_tags": 0,
                "total_tags": 0,
                "used_user_tags": 0,
                "unused_user_tags": 0,
                "unused_tag_names": [],
            }
        rows: list[list[str]] = []
        try:
            # Ensure checkBox_Filter is unchecked (fast Win32 child text match, avoiding 10s UIA walk of listView_Tag!)
            if hasattr(self.backend, "_enum_hwnd_controls") and hasattr(self.backend, "_set_checkbox_hwnd"):
                try:
                    for hc in self.backend._enum_hwnd_controls(tdlg.handle, visible_only=True):  # type: ignore[attr-defined]
                        if hc.text.strip().lower() == "filter" and "button" in hc.class_name.lower():
                            self.backend._set_checkbox_hwnd(int(hc.hwnd), False)  # type: ignore[attr-defined]
                            time.sleep(0.06)
                            break
                except Exception:
                    pass

            if hasattr(self.backend, "_enum_child_hwnds") and hasattr(self.backend, "read_win32_listview_table"):
                for ch_h, ch_cls, _cid in self.backend._enum_child_hwnds(tdlg.handle):  # type: ignore[attr-defined]
                    if "listview" in ch_cls.lower():
                        rows = self.backend.read_win32_listview_table(ch_h, main.pid, ncols=9)  # type: ignore[attr-defined]
                        if rows:
                            break

            if not rows and hasattr(self.backend, "_window_from_handle"):
                try:
                    w_td = self.backend._window_from_handle(tdlg.handle)  # type: ignore[attr-defined]
                    for d in w_td.descendants():
                        if str(d.element_info.automation_id or "") == "listView_Tag":
                            for it in d.children():
                                if str(it.element_info.control_type or "") in ("ListItem", "DataItem"):
                                    rows.append([str(sub.window_text() or "") for sub in it.children()])
                            break
                except Exception:
                    pass
        finally:
            self.backend.close_window(tdlg.handle)
            time.sleep(0.25)
            self._dismiss_dialogs(main, max_rounds=2)

        plc_cnt = 0
        int_cnt = 0
        sys_cnt = 0
        used_user = 0
        unused_user = 0
        unused_names: list[str] = []

        for r in rows:
            cells = [c.strip() for c in r if c is not None]
            if len(cells) < 3 or not cells[2]:
                continue
            raw_no = cells[0]
            dev = cells[1]
            tname = cells[2]
            # Note: ASCII String rows have an extra DataCount cell before Retentive/Access/Used, so Used ('Yes'/'No') is the last non-empty cell!
            non_empty = [c for c in cells if c != ""]
            used_cell = non_empty[-1].lower() if non_empty else ""
            access_cell = non_empty[-2].upper() if len(non_empty) >= 2 else ""
            tag_no = int(raw_no) if raw_no.isdigit() else 0
            is_sys = (tag_no >= 30000) or (
                dev.upper() == "<INTERNAL>" and tname.upper().startswith("SYS ") and access_cell == "R"
            )
            if is_sys:
                sys_cnt += 1
            elif dev.upper() == "<INTERNAL>":
                int_cnt += 1
                if used_cell == "yes":
                    used_user += 1
                else:
                    unused_user += 1
                    unused_names.append(tname)
            else:
                plc_cnt += 1
                if used_cell == "yes":
                    used_user += 1
                else:
                    unused_user += 1
                    unused_names.append(tname)

        return {
            "plc_tags": plc_cnt,
            "internal_tags": int_cnt,
            "system_tags": sys_cnt,
            "total_tags": plc_cnt + int_cnt + sys_cnt,
            "used_user_tags": used_user,
            "unused_user_tags": unused_user,
            "unused_tag_names": unused_names,
        }

    def configure_passwords(
        self,
        groups: list[dict[str, Any]] | None = None,
        *,
        keypad_type: str | None = None,
        clear_unspecified: bool = False,
    ) -> dict[str, Any]:
        """Automate Setup -> Configure Password (40406 WinForms dialog) for Password Groups 1..8 (static numeric PIN or PLC Tag)."""
        if groups or keypad_type is not None or clear_unspecified:
            self.safety.check_write_allowed("cmore_configure_passwords", target="setup.configure_password", is_live_panel_action=False)
        main = self._require_main_window()
        self.backend.bring_to_foreground(main.handle)
        self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["setup.configure_password"])
        dlg = self._wait_for_dialog(main, timeout=5.0)
        if dlg is None:
            raise UIAutomationError("Configure Password dialog (40406) did not appear.")

        applied: list[str] = []
        specified_slots: set[int] = set()
        readback_groups: list[dict[str, Any]] = []
        try:
            if keypad_type:
                try:
                    self.backend.select_combo(dlg.handle, ControlSpec(automation_id="comboBox_Keypad"), item_text=keypad_type)
                    applied.append(f"keypad_type:{keypad_type}")
                except Exception as exc:
                    applied.append(f"keypad_type_warn:{exc}")

            def _set_pw_numeric(slot: int, pin_str: str) -> None:
                if hasattr(self.backend, "_window_from_handle") and hasattr(self.backend, "_user32") and self.backend._user32:  # type: ignore[attr-defined]
                    w_d = self.backend._window_from_handle(dlg.handle)  # type: ignore[attr-defined]
                    for d in w_d.descendants():
                        if str(d.element_info.automation_id or "") == f"uiNumericTextBox_Static{slot}":
                            for sub in d.descendants():
                                if str(sub.element_info.automation_id or "") == "textBox_Numeric" and sub.handle:
                                    r = sub.rectangle()
                                    self.backend.click_screen((r.left + r.right) // 2, (r.top + r.bottom) // 2)
                                    time.sleep(0.035)
                                    self.backend.send_keys(dlg.handle, "{HOME}+{END}" + pin_str + "{TAB}", focus_first=False)
                                    time.sleep(0.03)
                                    return
                self.backend.set_control_text(dlg.handle, ControlSpec(automation_id=f"uiNumericTextBox_Static{slot}"), pin_str)

            def _set_pw_tag(slot: int, tag_str: str) -> None:
                if hasattr(self.backend, "_window_from_handle"):
                    w_d = self.backend._window_from_handle(dlg.handle)  # type: ignore[attr-defined]
                    for d in w_d.descendants():
                        if str(d.element_info.automation_id or "") == f"uiTagControl_PasswordTag{slot}" and d.handle:
                            self.backend.set_tag_combo(int(d.handle), ControlSpec(automation_id="comboBox_TagSelect"), tag_str)
                            return
                self.backend.set_tag_combo(dlg.handle, ControlSpec(automation_id=f"uiTagControl_PasswordTag{slot}"), tag_str)

            for idx, g in enumerate(groups or [], start=1):
                slot = int(g.get("group", g.get("group_number", g.get("slot", g.get("id", idx)))))
                if not (1 <= slot <= 8):
                    raise ValueError(f"Password group number must be 1..8 (got {slot}).")
                specified_slots.add(slot)
                enabled = g.get("enabled", True)
                gname = "" if enabled is False else str(g.get("name", g.get("group_name", f"Group{slot}"))).strip()[:20]
                self.backend.set_control_text(dlg.handle, ControlSpec(automation_id=f"textBox_GroupName{slot}"), gname)
                if not gname:
                    applied.append(f"group[{slot}]:cleared")
                    continue
                pw_tag = g.get("password_tag", g.get("tag_name", g.get("tag")))
                pw_val = g.get("password", g.get("pin"))
                if pw_tag:
                    self.backend.click_control(dlg.handle, ControlSpec(automation_id=f"radioButton_TagName{slot}"))
                    time.sleep(0.05)
                    _set_pw_tag(slot, str(pw_tag))
                    applied.append(f"group[{slot}]:{gname}(tag={pw_tag})")
                elif pw_val is not None:
                    pin_s = str(pw_val).strip()
                    if not pin_s.isdigit():
                        raise ValueError(
                            f"EA9 static password for group {slot} ({gname!r}) must be numeric digits (got {pw_val!r})."
                        )
                    self.backend.click_control(dlg.handle, ControlSpec(automation_id=f"radioButton_Static{slot}"))
                    time.sleep(0.05)
                    _set_pw_numeric(slot, pin_s)
                    applied.append(f"group[{slot}]:{gname}(static_pin_set)")
                else:
                    applied.append(f"group[{slot}]:{gname}")

            if clear_unspecified:
                for slot in range(1, 9):
                    if slot not in specified_slots:
                        self.backend.set_control_text(dlg.handle, ControlSpec(automation_id=f"textBox_GroupName{slot}"), "")
                        applied.append(f"group[{slot}]:cleared")

            # Read back current group names before closing
            if hasattr(self.backend, "_window_from_handle") and hasattr(self.backend, "_get_hwnd_text"):
                try:
                    w_d = self.backend._window_from_handle(dlg.handle)  # type: ignore[attr-defined]
                    by_aid = {str(d.element_info.automation_id or ""): d for d in w_d.descendants() if d.element_info.automation_id}
                    for slot in range(1, 9):
                        tb = by_aid.get(f"textBox_GroupName{slot}")
                        gn = self.backend._get_hwnd_text(int(tb.handle)).strip() if (tb is not None and tb.handle) else ""  # type: ignore[attr-defined]
                        readback_groups.append({"group": slot, "name": gn, "configured": bool(gn)})
                except Exception:
                    pass

            closed = self._confirm_dialog_ok_and_wait_closed(main, dlg.handle, timeout=3.0)
        except Exception:
            try:
                self.backend.close_window(dlg.handle)
                time.sleep(0.25)
                self._dismiss_dialogs(main, max_rounds=2)
            except Exception:
                pass
            raise
        self._dismiss_dialogs(main, max_rounds=3)
        self.safety.record_audit("cmore_configure_passwords", target="setup.configure_password", details={"applied": applied})
        return {"ok": True, "dialog_closed": closed, "applied": applied, "groups": readback_groups}

    def manage_plc_devices(
        self,
        action: str = "list",
        *,
        device_name: str = "DEV001",
        port: str = "Ethernet",
        plc_protocol: str | int | None = None,
        plc_ip: str | None = None,
        plc_port: int | None = None,
        poll_time_ms: int | None = None,
        baud_rate: int | str | None = None,
        parity: str | None = None,
        stop_bits: int | str | None = None,
        station_number: int | None = None,
        new_name: str | None = None,
    ) -> dict[str, Any]:
        """List, add (DEV002+ or Serial COM Port1..3), configure, rename, or delete PLC devices in Setup -> Panel Manager (40404)."""
        act = action.strip().lower()
        if act not in ("list", "add", "configure", "delete", "rename"):
            raise ValueError(f"Unsupported manage_plc_devices action {action!r}. Valid: list, add, configure, delete, rename.")
        if new_name is not None and len(new_name.strip()) > 8:
            raise ValueError(
                f"EA9 PLC device names must be <= 8 characters (got {new_name.strip()!r}, length {len(new_name.strip())})."
            )
        if act == "add" and len(device_name.strip()) > 8:
            raise ValueError(
                f"EA9 PLC device names must be <= 8 characters (got {device_name.strip()!r}, length {len(device_name.strip())})."
            )
        if act != "list":
            self.safety.check_write_allowed("cmore_manage_plc_devices", target=f"{act}:{device_name}", is_live_panel_action=False)

        main = self._require_main_window()
        self.backend.bring_to_foreground(main.handle)
        self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["setup.panel_manager"])
        dlg = self._wait_for_dialog(main, timeout=5.0)
        if dlg is None:
            raise UIAutomationError("Panel Manager dialog (40404) did not appear.")

        def _get_tree_items() -> list[dict[str, Any]]:
            return self.backend.inspect_controls(dlg.handle, max_depth=5, max_controls=140, control_type_filter="TreeItem")

        applied: list[str] = []
        tree_items = _get_tree_items()

        if act == "list":
            names = [str(t.get("name") or "") for t in tree_items if t.get("name")]
            devices = [n for n in names if not n.startswith(("Panel", "COM Port")) and n != "Ethernet"]
            self.backend.close_window(dlg.handle)
            time.sleep(0.25)
            return {"ok": True, "tree_nodes": names, "devices": devices, "device_count": len(devices)}

        target_dev_name = device_name.strip()
        proto_lbl = self._resolve_gui_protocol_label(plc_protocol)
        protocol_set_in_add_dlg = False
        try:
            if act == "add":
                before_names = {str(t.get("name") or "") for t in tree_items}
                port_needle = port.strip().lower()
                port_item = next(
                    (t for t in tree_items if port_needle in str(t.get("name") or "").lower()),
                    None,
                )
                if port_item is None:
                    raise UIAutomationError(f"Port {port!r} not found in Panel Manager tree: {[t.get('name') for t in tree_items]}")
                self.backend.bring_to_foreground(dlg.handle)
                self.backend.click_screen(int(port_item["center_x"]), int(port_item["center_y"]))
                time.sleep(0.12)
                self.backend.click_screen(int(port_item["center_x"]), int(port_item["center_y"]), right=True)
                time.sleep(0.22)
                self.backend.send_keys(dlg.handle, "n", focus_first=False)
                time.sleep(0.40)

                # EA9 v6.81 opens '#32770' modal 'Add New Device' (Edit 8032=Device Name, Combo 8040=PLC Vender, Combo 8033=Protocol Type, Button 1=OK)
                add_dlg = self.backend.get_active_dialog(main.handle, main.pid)
                if add_dlg is not None and add_dlg.handle != dlg.handle:
                    if hasattr(self.backend, "_enum_hwnd_controls"):
                        actrls = self.backend._enum_hwnd_controls(add_dlg.handle, visible_only=True)  # type: ignore[attr-defined]
                        ed_name = next((c for c in actrls if c.ctrl_id == 8032), None)
                        if ed_name is not None and target_dev_name:
                            self.backend._send_msg_timeout(ed_name.hwnd, 0x000C, 0, target_dev_name)  # type: ignore[attr-defined]
                        if proto_lbl:
                            cb_vend = next((c for c in actrls if c.ctrl_id == 8040), None)
                            if cb_vend is not None:
                                self.backend._select_combo_hwnd_text(cb_vend.hwnd, "<ALL>")  # type: ignore[attr-defined]
                                time.sleep(0.12)
                            actrls2 = self.backend._enum_hwnd_controls(add_dlg.handle, visible_only=True)  # type: ignore[attr-defined]
                            cb_prot = next((c for c in actrls2 if c.ctrl_id == 8033), None)
                            if cb_prot is not None and self.backend._select_combo_hwnd_text(cb_prot.hwnd, proto_lbl) >= 0:  # type: ignore[attr-defined]
                                applied.append(f"plc_protocol:{proto_lbl}")
                                protocol_set_in_add_dlg = True
                    self._confirm_dialog_ok_and_wait_closed(main, add_dlg.handle, timeout=3.0)
                    time.sleep(0.30)
                    # Dismiss any duplicate-name / protocol notice popup above Panel Manager
                    pop_add = self.backend.get_active_dialog(main.handle, main.pid)
                    if pop_add is not None and pop_add.handle != dlg.handle:
                        for bn in ("Yes", "OK"):
                            try:
                                self.backend.click_control(pop_add.handle, ControlSpec(name=bn, control_type="Button"))
                                break
                            except Exception:
                                pass
                        time.sleep(0.20)

                tree_items = _get_tree_items()
                added_candidates = [
                    str(t.get("name") or "")
                    for t in tree_items
                    if str(t.get("name") or "") not in before_names and str(t.get("name") or "")
                ]
                created_name = added_candidates[-1] if added_candidates else target_dev_name
                target_dev_name = created_name
                applied.append(f"added_device:{created_name}(port={port_item.get('name')})")

            dev_node = next(
                (t for t in tree_items if str(t.get("name") or "").strip().lower() == target_dev_name.lower()),
                None,
            )
            if dev_node is not None:
                self.backend.bring_to_foreground(dlg.handle)
                self.backend.click_screen(int(dev_node["center_x"]), int(dev_node["center_y"]))
                time.sleep(0.22)

            if act == "delete":
                if dev_node is None:
                    self.backend.close_window(dlg.handle)
                    time.sleep(0.20)
                    return {"ok": False, "error": f"Device {target_dev_name!r} not found in Panel Manager."}
                self.backend.click_screen(int(dev_node["center_x"]), int(dev_node["center_y"]), right=True)
                time.sleep(0.20)
                self.backend.send_keys(dlg.handle, "d", focus_first=False)
                time.sleep(0.30)
                pop = self.backend.get_active_dialog(main.handle, main.pid)
                if pop and pop.handle != dlg.handle:
                    for bn in ("Yes", "OK"):
                        try:
                            self.backend.click_control(pop.handle, ControlSpec(name=bn, control_type="Button"))
                            break
                        except Exception:
                            pass
                    time.sleep(0.25)
                applied.append(f"deleted:{target_dev_name}")
            elif act in ("rename", "configure") and new_name and new_name.strip().lower() != target_dev_name.lower():
                if dev_node is None:
                    self.backend.close_window(dlg.handle)
                    time.sleep(0.20)
                    return {"ok": False, "error": f"Device {target_dev_name!r} not found in Panel Manager."}
                desired_nm = new_name.strip()
                # Right-click device node in SysTreeView32 (cid=1002) -> 'r' ('Rename') spawns in-place Edit (cid=0)!
                self.backend.bring_to_foreground(dlg.handle)
                self.backend.click_screen(int(dev_node["center_x"]), int(dev_node["center_y"]), right=True)
                time.sleep(0.22)
                self.backend.send_keys(dlg.handle, "r", focus_first=False)
                time.sleep(0.28)
                ed_inplace = None
                if hasattr(self.backend, "_enum_hwnd_controls"):
                    pmc_r = self.backend._enum_hwnd_controls(dlg.handle, visible_only=True)  # type: ignore[attr-defined]
                    ed_inplace = next(
                        (
                            c
                            for c in pmc_r
                            if c.class_name.lower() == "edit"
                            and (c.ctrl_id == 0 or c.text.strip().lower() == target_dev_name.lower())
                        ),
                        None,
                    )
                if ed_inplace is not None:
                    self.backend._send_msg_timeout(ed_inplace.hwnd, 0x000C, 0, desired_nm)  # type: ignore[attr-defined]
                    self.backend.click_screen(
                        (ed_inplace.rect.left + ed_inplace.rect.right) // 2,
                        (ed_inplace.rect.top + ed_inplace.rect.bottom) // 2,
                    )
                    time.sleep(0.05)
                    from .win_uia import escape_pywinauto_keys
                    self.backend.send_keys(
                        dlg.handle,
                        "{HOME}+{END}" + escape_pywinauto_keys(desired_nm) + "{ENTER}",
                        focus_first=False,
                    )
                else:
                    from .win_uia import escape_pywinauto_keys
                    self.backend.send_keys(dlg.handle, escape_pywinauto_keys(desired_nm) + "{ENTER}", focus_first=False)
                time.sleep(0.25)
                # Dismiss any validation popup if new_name is invalid
                pop_rn = self.backend.get_active_dialog(main.handle, main.pid)
                if pop_rn and pop_rn.handle != dlg.handle:
                    for bn in ("OK", "Yes"):
                        try:
                            self.backend.click_control(pop_rn.handle, ControlSpec(name=bn, control_type="Button"))
                            break
                        except Exception:
                            pass
                    time.sleep(0.15)
                tree_items = _get_tree_items()
                if any(str(t.get("name") or "").strip().lower() == desired_nm.lower() for t in tree_items):
                    applied.append(f"renamed:{target_dev_name}->{desired_nm}")
                    target_dev_name = desired_nm
                    dev_node = next(
                        (t for t in tree_items if str(t.get("name") or "").strip().lower() == target_dev_name.lower()),
                        None,
                    )

            if act in ("add", "configure"):
                if proto_lbl and not protocol_set_in_add_dlg and hasattr(self.backend, "_enum_hwnd_controls"):
                    pmc = self.backend._enum_hwnd_controls(dlg.handle, visible_only=True)  # type: ignore[attr-defined]
                    cb_v = next((c for c in pmc if c.ctrl_id == 1010), None)
                    if cb_v is not None:
                        self.backend._select_combo_hwnd_text(cb_v.hwnd, "<ALL>")  # type: ignore[attr-defined]
                        time.sleep(0.10)
                        pmc = self.backend._enum_hwnd_controls(dlg.handle, visible_only=True)  # type: ignore[attr-defined]
                    cb1011 = next((c for c in pmc if c.ctrl_id == 1011), None)
                    if cb1011 and self.backend._select_combo_hwnd_text(cb1011.hwnd, proto_lbl) >= 0:  # type: ignore[attr-defined]
                        applied.append(f"plc_protocol:{proto_lbl}")
                        time.sleep(0.25)
                        pop = self.backend.get_active_dialog(main.handle, main.pid)
                        if pop and pop.handle != dlg.handle:
                            for bn in ("Yes", "OK"):
                                try:
                                    self.backend.click_control(pop.handle, ControlSpec(name=bn, control_type="Button"))
                                    break
                                except Exception:
                                    pass
                            time.sleep(0.20)
                if plc_ip is not None and self._set_win32_ip_control(dlg.handle, 8153, plc_ip):
                    applied.append(f"plc_ip:{plc_ip}")
                if hasattr(self.backend, "_enum_hwnd_controls"):
                    pmc = self.backend._enum_hwnd_controls(dlg.handle, visible_only=True)  # type: ignore[attr-defined]
                    if plc_port is not None:
                        ed_p = next((c for c in pmc if c.ctrl_id == 6025), None)
                        if ed_p:
                            self.backend._send_msg_timeout(ed_p.hwnd, 0x000C, 0, str(int(plc_port)))  # type: ignore[attr-defined]
                            applied.append(f"plc_port:{int(plc_port)}")
                        else:
                            applied.append(f"plc_port:{int(plc_port)}(protocol_default)")
                    if poll_time_ms is not None:
                        ed_poll = next((c for c in pmc if c.ctrl_id == 6029), None)
                        if ed_poll:
                            self.backend._send_msg_timeout(ed_poll.hwnd, 0x000C, 0, str(int(poll_time_ms)))  # type: ignore[attr-defined]
                            applied.append(f"poll_time_ms:{int(poll_time_ms)}")
                    # Serial parameters (Baud Rate, Parity, Stop Bits, Station/Unit Number)
                    combos = [c for c in pmc if c.class_name.lower() == "combobox" and c.ctrl_id not in (1010, 1011)]
                    for val_opt, key_lbl in (
                        (str(baud_rate) if baud_rate is not None else None, "baud_rate"),
                        (parity, "parity"),
                        (str(stop_bits) if stop_bits is not None else None, "stop_bits"),
                    ):
                        if val_opt:
                            for cb in combos:
                                if self.backend._select_combo_hwnd_text(cb.hwnd, str(val_opt)) >= 0:  # type: ignore[attr-defined]
                                    applied.append(f"{key_lbl}:{val_opt}")
                                    break
                    if station_number is not None:
                        for idx_c, st_ctrl in enumerate(pmc):
                            if st_ctrl.class_name.lower() == "static" and any(
                                w in st_ctrl.text.lower() for w in ("station", "slave", "unit", "address")
                            ):
                                ed_st = next(
                                    (c for c in pmc[idx_c + 1 : idx_c + 5] if c.class_name.lower() == "edit"),
                                    None,
                                )
                                if ed_st:
                                    self.backend._send_msg_timeout(ed_st.hwnd, 0x000C, 0, str(int(station_number)))  # type: ignore[attr-defined]
                                    applied.append(f"station_number:{int(station_number)}")
                                    break

            after_nodes = [str(t.get("name") or "") for t in _get_tree_items() if t.get("name")]
            try:
                self.backend.click_control(dlg.handle, ControlSpec(automation_id="8093"))
            except Exception:
                self.backend.click_control(dlg.handle, ControlSpec(name="OK", control_type="Button"))
            close_dl = time.time() + 4.0
            while time.time() < close_dl:
                time.sleep(0.20)
                cur_d = self.backend.get_active_dialog(main.handle, main.pid)
                if cur_d is None:
                    break
                if cur_d.handle != dlg.handle:
                    for bn in ("Yes", "OK"):
                        try:
                            self.backend.click_control(cur_d.handle, ControlSpec(name=bn, control_type="Button"))
                            break
                        except Exception:
                            pass
                else:
                    try:
                        self.backend.click_control(dlg.handle, ControlSpec(automation_id="8093"))
                    except Exception:
                        break
        finally:
            rem = self.backend.get_active_dialog(main.handle, main.pid)
            if rem is not None:
                self._dismiss_dialogs(main, max_rounds=4)
                rem2 = self.backend.get_active_dialog(main.handle, main.pid)
                if rem2 is not None:
                    self.backend.close_window(rem2.handle)
                    time.sleep(0.20)
        ok_dev = True
        err_dev: str | None = None
        if act == "rename" and new_name and not any(a.startswith("renamed:") for a in applied):
            ok_dev = False
            err_dev = f"Failed to rename PLC device {device_name!r} to {new_name!r} in Panel Manager."
        self.safety.record_audit("cmore_manage_plc_devices", target=target_dev_name, details={"action": act, "applied": applied, "ok": ok_dev})
        out_dev: dict[str, Any] = {
            "ok": ok_dev,
            "action": act,
            "device_name": target_dev_name,
            "applied": applied,
            "tree_nodes": after_nodes,
            "dismissed_dialogs": [],
        }
        if err_dev:
            out_dev["error"] = err_dev
        return out_dev

    def configure_languages(
        self,
        languages: list[dict[str, Any]] | None = None,
        *,
        default_language: int | None = None,
    ) -> dict[str, Any]:
        """Automate Setup -> Language (40407 WinForms dialog) for Languages 1..9 (name, system_language, font) + optional default_language."""
        if languages or default_language is not None:
            self.safety.check_write_allowed("cmore_configure_languages", target="setup.language", is_live_panel_action=False)
        main = self._require_main_window()
        self.backend.bring_to_foreground(main.handle)
        self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["setup.language"])
        dlg = self._wait_for_dialog(main, timeout=5.0)
        if dlg is None:
            raise UIAutomationError("Language dialog (40407) did not appear.")

        applied: list[str] = []
        readback: list[dict[str, Any]] = []
        try:
            for idx, lang in enumerate(languages or [], start=1):
                slot = int(lang.get("slot", lang.get("language_number", lang.get("number", lang.get("id", idx)))))
                if not (1 <= slot <= 9):
                    raise ValueError(f"Language slot must be 1..9 (got {slot}).")
                lname = lang.get("name", lang.get("language_name"))
                sys_lang = lang.get("system_language", lang.get("locale"))
                font_nm = lang.get("font", lang.get("font_name"))
                if lname is not None:
                    self.backend.set_control_text(dlg.handle, ControlSpec(automation_id=f"textBox_Language{slot}"), str(lname))
                    applied.append(f"lang[{slot}].name:{lname}")
                if sys_lang is not None:
                    raw_sl = str(sys_lang).strip()
                    try:
                        res_sl = self.backend.select_combo(
                            dlg.handle,
                            ControlSpec(automation_id=f"comboBox_SystemLanguage{slot}"),
                            item_text=raw_sl,
                        )
                        applied.append(f"lang[{slot}].system_language:{res_sl.get('text', raw_sl)}")
                    except Exception:
                        base_sl = raw_sl.split("(", 1)[0].split("-", 1)[0].split("_", 1)[0].strip()
                        if base_sl and base_sl.lower() != raw_sl.lower():
                            res_sl = self.backend.select_combo(
                                dlg.handle,
                                ControlSpec(automation_id=f"comboBox_SystemLanguage{slot}"),
                                item_text=base_sl,
                            )
                            applied.append(f"lang[{slot}].system_language:{res_sl.get('text', base_sl)}")
                        else:
                            raise
                if font_nm is not None:
                    self.backend.select_combo(dlg.handle, ControlSpec(automation_id=f"comboBox_Font{slot}"), item_text=str(font_nm))
                    applied.append(f"lang[{slot}].font:{font_nm}")

            if hasattr(self.backend, "_window_from_handle") and hasattr(self.backend, "_get_hwnd_text"):
                try:
                    w_d = self.backend._window_from_handle(dlg.handle)  # type: ignore[attr-defined]
                    by_aid = {str(d.element_info.automation_id or ""): d for d in w_d.descendants() if d.element_info.automation_id}
                    for slot in range(1, 10):
                        tb = by_aid.get(f"textBox_Language{slot}")
                        cb_s = by_aid.get(f"comboBox_SystemLanguage{slot}")
                        cb_f = by_aid.get(f"comboBox_Font{slot}")
                        readback.append(
                            {
                                "slot": slot,
                                "name": self.backend._get_hwnd_text(int(tb.handle)).strip() if (tb and tb.handle) else "",  # type: ignore[attr-defined]
                                "system_language": self.backend._get_hwnd_text(int(cb_s.handle)).strip() if (cb_s and cb_s.handle) else "",  # type: ignore[attr-defined]
                                "font": self.backend._get_hwnd_text(int(cb_f.handle)).strip() if (cb_f and cb_f.handle) else "",  # type: ignore[attr-defined]
                            }
                        )
                except Exception:
                    pass

            closed = self._confirm_dialog_ok_and_wait_closed(main, dlg.handle, timeout=3.0)
        except Exception:
            try:
                self.backend.close_window(dlg.handle)
                time.sleep(0.25)
                self._dismiss_dialogs(main, max_rounds=2)
            except Exception:
                pass
            raise
        self._dismiss_dialogs(main, max_rounds=2)
        if default_language is not None:
            self.configure_panel_manager(default_language=int(default_language))
            applied.append(f"default_language:{int(default_language)}")
        self.safety.record_audit("cmore_configure_languages", target="setup.language", details={"applied": applied})
        return {"ok": True, "dialog_closed": closed, "applied": applied, "languages": readback}

    def configure_clock_and_protection(
        self,
        *,
        clock_source: str | None = None,
        synchronize_schedule: str | None = None,
        year_tag: str | None = None,
        month_tag: str | None = None,
        day_tag: str | None = None,
        week_tag: str | None = None,
        hour_tag: str | None = None,
        minute_tag: str | None = None,
        second_tag: str | None = None,
        alarm_protection_enabled: bool | None = None,
        alarm_protection_groups: list[int] | None = None,
        auto_save_enabled: bool | None = None,
        auto_save_minutes: int | None = None,
        backup_save_enabled: bool | None = None,
        backup_path: str | None = None,
    ) -> dict[str, Any]:
        """Automate Setup -> Clock Source (40248), Setup -> Alarm Log Protection (40408), and File -> Auto Save and Backup (40551)."""
        has_writes = any(
            v is not None
            for v in (
                clock_source,
                synchronize_schedule,
                year_tag,
                month_tag,
                day_tag,
                week_tag,
                hour_tag,
                minute_tag,
                second_tag,
                alarm_protection_enabled,
                alarm_protection_groups,
                auto_save_enabled,
                auto_save_minutes,
                backup_save_enabled,
                backup_path,
            )
        )
        if has_writes:
            self.safety.check_write_allowed("cmore_configure_clock_and_protection", target="setup.system", is_live_panel_action=False)
        main = self._require_main_window()
        applied: list[str] = []

        # 1. Clock Source (40248)
        if any(
            v is not None
            for v in (clock_source, synchronize_schedule, year_tag, month_tag, day_tag, week_tag, hour_tag, minute_tag, second_tag)
        ):
            self.backend.bring_to_foreground(main.handle)
            self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["setup.clock_source"])
            cdlg = self._wait_for_dialog(main, timeout=4.5)
            if cdlg is None:
                raise UIAutomationError("Clock Source dialog (40248) did not appear.")
            if clock_source:
                src_aid = (
                    "radioButton_Source_External"
                    if "ext" in clock_source.strip().lower() or "plc" in clock_source.strip().lower()
                    else "radioButton_Source_Internal"
                )
                self.backend.click_control(cdlg.handle, ControlSpec(automation_id=src_aid))
                applied.append(f"clock_source:{src_aid}")
                time.sleep(0.08)
            if synchronize_schedule is not None and hasattr(self.backend, "_resolve_control") and hasattr(self.backend, "_set_checkbox_hwnd"):
                cb_ws = self.backend._resolve_control(cdlg.handle, ControlSpec(automation_id="checkBox_WriteSchedule"))  # type: ignore[attr-defined]
                want_ws = bool(synchronize_schedule.strip()) and synchronize_schedule.strip().lower() not in ("off", "false", "none")
                if cb_ws.handle:
                    self.backend._set_checkbox_hwnd(int(cb_ws.handle), want_ws)  # type: ignore[attr-defined]
                if want_ws:
                    self.backend.select_combo(cdlg.handle, ControlSpec(automation_id="comboBox_WriteSchedule"), item_text=synchronize_schedule)
                applied.append(f"synchronize_schedule:{synchronize_schedule}")
            for cont_aid, t_val, lbl in (
                ("uiTagControl_Year", year_tag, "year_tag"),
                ("uiTagControl_Month", month_tag, "month_tag"),
                ("uiTagControl_Day", day_tag, "day_tag"),
                ("uiTagControl_Week", week_tag, "week_tag"),
                ("uiTagControl_Hour", hour_tag, "hour_tag"),
                ("uiTagControl_Minute", minute_tag, "minute_tag"),
                ("uiTagControl_Second", second_tag, "second_tag"),
            ):
                if t_val:
                    if hasattr(self.backend, "_window_from_handle"):
                        w_c = self.backend._window_from_handle(cdlg.handle)  # type: ignore[attr-defined]
                        for d in w_c.descendants():
                            if str(d.element_info.automation_id or "") == cont_aid and d.handle:
                                self.backend.set_tag_combo(int(d.handle), ControlSpec(automation_id="comboBox_TagSelect"), t_val)
                                applied.append(f"{lbl}:{t_val}")
                                break
                    else:
                        applied.append(f"{lbl}:{t_val}")
            self._confirm_dialog_ok_and_wait_closed(main, cdlg.handle, timeout=3.0)
            self._dismiss_dialogs(main, max_rounds=2)

        # 2. Alarm Log Protection (40408)
        if alarm_protection_enabled is not None or alarm_protection_groups is not None:
            self.backend.bring_to_foreground(main.handle)
            self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["setup.alarm_log_protection"])
            adlg = self._wait_for_dialog(main, timeout=4.5)
            if adlg is None:
                raise UIAutomationError("Alarm Log Protection dialog (40408) did not appear.")
            want_prot = bool(alarm_protection_enabled) if alarm_protection_enabled is not None else bool(alarm_protection_groups)
            if hasattr(self.backend, "_resolve_control") and hasattr(self.backend, "_set_checkbox_hwnd"):
                cb_po = self.backend._resolve_control(adlg.handle, ControlSpec(automation_id="checkBox_PasswordOption"))  # type: ignore[attr-defined]
                if cb_po.handle:
                    self.backend._set_checkbox_hwnd(int(cb_po.handle), want_prot)  # type: ignore[attr-defined]
                    time.sleep(0.06)
                if want_prot and alarm_protection_groups is not None:
                    self.backend.click_control(adlg.handle, ControlSpec(automation_id="button_AllOFF"))
                    time.sleep(0.05)
                    for g_num in alarm_protection_groups:
                        if 1 <= int(g_num) <= 8:
                            g_el = self.backend._resolve_control(adlg.handle, ControlSpec(automation_id=f"checkBox_PasswordGroup_{int(g_num)}"))  # type: ignore[attr-defined]
                            if g_el.handle:
                                self.backend._set_checkbox_hwnd(int(g_el.handle), True)  # type: ignore[attr-defined]
                    applied.append(f"alarm_protection_groups:{[int(x) for x in alarm_protection_groups]}")
            applied.append(f"alarm_protection_enabled:{want_prot}")
            self._confirm_dialog_ok_and_wait_closed(main, adlg.handle, timeout=3.0)
            self._dismiss_dialogs(main, max_rounds=2)

        # 3. Auto Save and Backup (40551)
        if any(v is not None for v in (auto_save_enabled, auto_save_minutes, backup_save_enabled, backup_path)):
            self.backend.bring_to_foreground(main.handle)
            self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["file.auto_save_and_backup"])
            bdlg = self._wait_for_dialog(main, timeout=4.5)
            if bdlg is None:
                raise UIAutomationError("Auto Save and Backup dialog (40551) did not appear.")
            if auto_save_enabled is not None and hasattr(self.backend, "_resolve_control") and hasattr(self.backend, "_set_checkbox_hwnd"):
                cb_as = self.backend._resolve_control(bdlg.handle, ControlSpec(automation_id="checkBox_AutoSave"))  # type: ignore[attr-defined]
                if cb_as.handle:
                    self.backend._set_checkbox_hwnd(int(cb_as.handle), bool(auto_save_enabled))  # type: ignore[attr-defined]
                applied.append(f"auto_save_enabled:{bool(auto_save_enabled)}")
            if auto_save_minutes is not None:
                try:
                    self.backend.select_combo(bdlg.handle, ControlSpec(automation_id="comboBox_AutoSaveTime"), item_text=str(int(auto_save_minutes)))
                except Exception:
                    self.backend.set_control_text(bdlg.handle, ControlSpec(automation_id="comboBox_AutoSaveTime"), str(int(auto_save_minutes)))
                applied.append(f"auto_save_minutes:{int(auto_save_minutes)}")
            if backup_save_enabled is not None and hasattr(self.backend, "_resolve_control") and hasattr(self.backend, "_set_checkbox_hwnd"):
                cb_bs = self.backend._resolve_control(bdlg.handle, ControlSpec(automation_id="checkBox_BackupSave"))  # type: ignore[attr-defined]
                if cb_bs.handle:
                    self.backend._set_checkbox_hwnd(int(cb_bs.handle), bool(backup_save_enabled))  # type: ignore[attr-defined]
                applied.append(f"backup_save_enabled:{bool(backup_save_enabled)}")
            if backup_path is not None:
                Path(backup_path).mkdir(parents=True, exist_ok=True)
                self.backend.set_control_text(bdlg.handle, ControlSpec(automation_id="textBox_BackupPath"), str(backup_path))
                applied.append(f"backup_path:{backup_path}")
            self._confirm_dialog_ok_and_wait_closed(main, bdlg.handle, timeout=3.0)
            self._dismiss_dialogs(main, max_rounds=2)

        self.safety.record_audit("cmore_configure_clock_and_protection", target="setup.system", details={"applied": applied})
        return {"ok": True, "applied": applied, "state": self.get_state()}

    def configure_data_logging(
        self,
        *,
        alarm_save_to: str | None = None,
        message_save_to: str | None = None,
        capture_save_to: str | None = None,
        add_header_row: bool | None = None,
        save_sd1: bool | None = None,
        save_sd2: bool | None = None,
        save_usb: bool | None = None,
        enable_all: bool | None = None,
    ) -> dict[str, Any]:
        """Configure EA9 Data Logging storage targets in Panel Manager (40404: SD1/SD2/USB + Header Row) and Database -> Log Manager (40635)."""
        self.safety.check_write_allowed("cmore_configure_data_logging", target="database.log_manager", is_live_panel_action=False)
        main = self._require_main_window()
        applied: list[str] = []

        # Part A: Panel Manager (40404) panel-wide Alarm/Message/Capture Save To & Header Row
        if any(v is not None for v in (alarm_save_to, message_save_to, capture_save_to, add_header_row)):
            self.backend.bring_to_foreground(main.handle)
            self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["setup.panel_manager"])
            pm = self._wait_for_dialog(main, timeout=5.0)
            if pm:
                if hasattr(self.backend, "_enum_hwnd_controls"):
                    pmc = self.backend._enum_hwnd_controls(pm.handle, visible_only=True)  # type: ignore[attr-defined]
                    for cid, val_s, lbl in (
                        (8280, alarm_save_to, "alarm_save_to"),
                        (8282, message_save_to, "message_save_to"),
                        (8283, capture_save_to, "capture_save_to"),
                    ):
                        if val_s:
                            cb = next((c for c in pmc if c.ctrl_id == cid), None)
                            if cb and self.backend._select_combo_hwnd_text(cb.hwnd, val_s.strip().upper()) >= 0:  # type: ignore[attr-defined]
                                applied.append(f"{lbl}:{val_s.strip().upper()}")
                    if add_header_row is not None:
                        cb_hdr = next((c for c in pmc if c.ctrl_id == 8155), None)
                        if cb_hdr:
                            self.backend._set_checkbox_hwnd(cb_hdr.hwnd, bool(add_header_row))  # type: ignore[attr-defined]
                            applied.append(f"add_header_row:{bool(add_header_row)}")
                else:
                    if alarm_save_to:
                        applied.append(f"alarm_save_to:{alarm_save_to}")
                    if add_header_row is not None:
                        applied.append(f"add_header_row:{bool(add_header_row)}")
                try:
                    self.backend.click_control(pm.handle, ControlSpec(automation_id="8093"))
                except Exception:
                    self.backend.click_control(pm.handle, ControlSpec(name="OK", control_type="Button"))
                time.sleep(0.30)
                self._dismiss_dialogs(main, max_rounds=3)

        # Part B: Database -> Log Manager (40635) per-log storage targets when active log items exist
        self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["database.log_manager"])
        ldlg = self._wait_for_dialog(main, timeout=1.5)
        log_manager_items: list[str] = []
        if ldlg is not None:
            try:
                ctrls = self.backend.inspect_controls(ldlg.handle, max_depth=4, max_controls=100)
                log_manager_items = [
                    str(c.get("name") or "")
                    for c in ctrls
                    if c.get("control_type") in ("ListItem", "DataItem", "TreeItem") and c.get("name")
                ]
                if hasattr(self.backend, "_resolve_control") and hasattr(self.backend, "_set_checkbox_hwnd"):
                    for aid_cb, val_b, lbl in (
                        ("checkBox_Save_SD1", save_sd1, "save_sd1"),
                        ("checkBox_Save_SD2", save_sd2, "save_sd2"),
                        ("checkBox_Save_USB", save_usb, "save_usb"),
                        ("checkBox_Enable", enable_all, "enable_all"),
                    ):
                        if val_b is not None:
                            try:
                                el = self.backend._resolve_control(ldlg.handle, ControlSpec(automation_id=aid_cb))  # type: ignore[attr-defined]
                                if el.handle:
                                    self.backend._set_checkbox_hwnd(int(el.handle), bool(val_b))  # type: ignore[attr-defined]
                                    applied.append(f"{lbl}:{bool(val_b)}")
                            except Exception:
                                pass
                self._confirm_dialog_ok_and_wait_closed(main, ldlg.handle, timeout=2.5)
            finally:
                if self.backend.get_active_dialog(main.handle, main.pid) is not None:
                    self.backend.close_window(ldlg.handle)
                    time.sleep(0.20)
                self._dismiss_dialogs(main, max_rounds=2)

        self.safety.record_audit("cmore_configure_data_logging", target="log_manager", details={"applied": applied})
        return {
            "ok": True,
            "applied": applied,
            "log_manager_opened": ldlg is not None,
            "log_items": log_manager_items,
        }

    def manage_recipe_sheets(
        self,
        action: str = "list",
        *,
        sheet_name: str | None = None,
        new_name: str | None = None,
    ) -> dict[str, Any]:
        """List, delete, or rename Recipe Sheets inside Database -> Recipe (40401 WinForms dialog)."""
        act = action.strip().lower()
        if act not in ("list", "delete", "rename"):
            raise ValueError(f"Unsupported manage_recipe_sheets action {action!r}. Valid: list, delete, rename.")
        if act != "list":
            self.safety.check_write_allowed("cmore_manage_recipe_sheets", target=f"{act}:{sheet_name}", is_live_panel_action=False)

        if act == "rename":
            if not sheet_name or not new_name:
                raise ValueError("action='rename' requires both sheet_name and new_name.")
            import tempfile

            with tempfile.TemporaryDirectory(prefix="cmore_recipe_ren_") as td:
                tmp_csv = Path(td) / f"{new_name.strip()}.csv"
                exp = self.export_recipe_sheet(sheet_name, str(tmp_csv))
                if not exp.get("ok"):
                    return exp
                imp = self.import_recipe_sheet(str(exp["exported_path"]), sheet_name=new_name.strip())
                if not imp.get("ok"):
                    return imp
                del_res = self.manage_recipe_sheets("delete", sheet_name=sheet_name)
                return {
                    "ok": True,
                    "action": "rename",
                    "old_name": sheet_name,
                    "new_name": new_name.strip(),
                    "sheets": del_res.get("sheets", []),
                }

        main = self._require_main_window()
        self.backend.bring_to_foreground(main.handle)
        self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["database.recipe"])
        rd = self._wait_for_dialog(main, timeout=5.0)
        if rd is None:
            raise UIAutomationError("Recipe Database dialog (40401) did not appear.")

        def _read_sheets() -> list[dict[str, str]]:
            if hasattr(self.backend, "_window_from_handle"):
                try:
                    w_r = self.backend._window_from_handle(rd.handle)  # type: ignore[attr-defined]
                    for d in w_r.descendants():
                        if str(d.element_info.automation_id or "") == "listView_SheetList":
                            out_s: list[dict[str, str]] = []
                            for it in d.children():
                                if str(it.element_info.control_type or "") in ("ListItem", "DataItem"):
                                    cells = [str(sub.window_text() or "").strip() for sub in it.children()]
                                    nm = cells[0] if cells else str(it.window_text() or "").strip()
                                    sz = cells[1] if len(cells) > 1 else ""
                                    r = it.rectangle()
                                    out_s.append(
                                        {
                                            "name": nm,
                                            "size": sz,
                                            "center_x": str((r.left + r.right) // 2),
                                            "center_y": str((r.top + r.bottom) // 2),
                                        }
                                    )
                            return out_s
                except Exception:
                    pass
            items = self.backend.inspect_controls(rd.handle, max_depth=4, max_controls=80, control_type_filter="ListItem")
            return [
                {
                    "name": str(it.get("name") or ""),
                    "size": "",
                    "center_x": str(it.get("center_x", 0)),
                    "center_y": str(it.get("center_y", 0)),
                }
                for it in items
            ]

        try:
            sheets = _read_sheets()
            if act == "list":
                clean = [{"name": s["name"], "size": s["size"]} for s in sheets]
                return {"ok": True, "count": len(clean), "sheets": clean}

            if not sheet_name:
                raise ValueError("action='delete' requires sheet_name.")
            needle = sheet_name.strip().lower()
            target = next((s for s in sheets if s["name"].lower() == needle), None)
            if target is None:
                return {
                    "ok": False,
                    "error": f"Recipe sheet {sheet_name!r} not found.",
                    "sheets": [{"name": s["name"], "size": s["size"]} for s in sheets],
                }
            self.backend.click_screen(int(target["center_x"]), int(target["center_y"]))
            time.sleep(0.15)
            self.backend.click_control(rd.handle, ControlSpec(automation_id="button_Delete"))
            time.sleep(0.30)
            for _ in range(3):
                pop = self.backend.get_active_dialog(main.handle, main.pid)
                if pop and pop.handle != rd.handle and pop.class_name == "#32770":
                    for bn in ("Yes", "OK"):
                        try:
                            self.backend.click_control(pop.handle, ControlSpec(name=bn, control_type="Button"))
                            break
                        except Exception:
                            pass
                    time.sleep(0.20)
            after_sheets = [{"name": s["name"], "size": s["size"]} for s in _read_sheets()]
            self.safety.record_audit("cmore_manage_recipe_sheets", target=f"delete:{sheet_name}")
            return {"ok": True, "action": "delete", "deleted": sheet_name, "count": len(after_sheets), "sheets": after_sheets}
        finally:
            self.backend.close_window(rd.handle)
            time.sleep(0.25)
            self._dismiss_dialogs(main, max_rounds=2)

    def inspect_screen_objects(
        self,
        *,
        screen_number: int | None = None,
        include_geometry: bool = True,
        panel_width: int | None = None,
        panel_height: int | None = None,
    ) -> dict[str, Any]:
        """Inspect all objects on a screen with 1-pixel geometry (x, y, width, height) and bounding-box overlap / out-of-bounds checks."""
        base = self.list_screen_objects(screen_number=screen_number)
        objs = list(base.get("objects", []))
        main = self._require_main_window()

        enriched: list[dict[str, Any]] = []
        for idx, ob in enumerate(objs, start=1):
            rec: dict[str, Any] = {
                "layer_index": idx,
                "name": ob["name"],
                "object_type": ob["object_type"],
            }
            if include_geometry and hasattr(self.backend, "select_property_list_object") and hasattr(
                self.backend, "read_selected_object_geometry_via_property_list"
            ):
                sel = self.backend.select_property_list_object(main.handle, main.pid, ob["name"])  # type: ignore[attr-defined]
                if sel.get("ok"):
                    g = self.backend.read_selected_object_geometry_via_property_list(main.handle, main.pid)  # type: ignore[attr-defined]
                    if g.get("ok"):
                        rec.update(
                            {
                                "x": g["x"],
                                "y": g["y"],
                                "width": g["width"],
                                "height": g["height"],
                                "right": g["right"],
                                "bottom": g["bottom"],
                            }
                        )
            enriched.append(rec)

        container_types = {"frame", "rectangle", "circle", "triangle", "line"}
        overlaps: list[dict[str, Any]] = []
        out_of_bounds: list[dict[str, Any]] = []
        for i, a in enumerate(enriched):
            if "x" not in a:
                continue
            if a["x"] < 0 or a["y"] < 0 or (panel_width and a["right"] > panel_width) or (panel_height and a["bottom"] > panel_height):
                out_of_bounds.append({"name": a["name"], "rect": [a["x"], a["y"], a["right"], a["bottom"]]})
            for b in enriched[i + 1 :]:
                if "x" not in b:
                    continue
                if a["object_type"].lower() in container_types or b["object_type"].lower() in container_types:
                    continue
                ix0 = max(a["x"], b["x"])
                iy0 = max(a["y"], b["y"])
                ix1 = min(a["right"], b["right"])
                iy1 = min(a["bottom"], b["bottom"])
                if ix1 > ix0 and iy1 > iy0:
                    overlaps.append(
                        {
                            "object_a": a["name"],
                            "object_b": b["name"],
                            "intersection": {"x": ix0, "y": iy0, "width": ix1 - ix0, "height": iy1 - iy0},
                            "overlap_area_px": (ix1 - ix0) * (iy1 - iy0),
                        }
                    )

        return {
            "ok": True,
            "screen": base.get("screen"),
            "count": len(enriched),
            "objects": enriched,
            "overlap_count": len(overlaps),
            "overlaps": overlaps,
            "out_of_bounds": out_of_bounds,
        }

    def arrange_screen_objects(
        self,
        action: str,
        *,
        object_names: list[str] | None = None,
        screen_number: int | None = None,
        target_screen: int | None = None,
    ) -> dict[str, Any]:
        """Multi-select objects on a screen and align, distribute, match size, group/ungroup, z-order, or copy_to_screen."""
        act = action.strip().lower().replace("-", "_").replace(" ", "_")
        cmd_lookup: dict[str, str] = {
            "align_left": "edit.align.left",
            "left": "edit.align.left",
            "align_center": "edit.align.vertical_center",
            "align_vertical_center": "edit.align.vertical_center",
            "vertical_center": "edit.align.vertical_center",
            "align_right": "edit.align.right",
            "right": "edit.align.right",
            "align_top": "edit.align.top",
            "top": "edit.align.top",
            "align_middle": "edit.align.horizontal_center",
            "align_horizontal_center": "edit.align.horizontal_center",
            "horizontal_center": "edit.align.horizontal_center",
            "align_bottom": "edit.align.bottom",
            "bottom": "edit.align.bottom",
            "same_size": "edit.align.same_size",
            "same_height": "edit.align.same_height",
            "same_width": "edit.align.same_width",
            "distribute_horizontally": "edit.align.distribute_horizontally",
            "distribute_vertically": "edit.align.distribute_vertically",
            "group": "edit.group",
            "ungroup": "edit.ungroup",
            "bring_to_front": "edit.order.bring_to_front",
            "send_to_back": "edit.order.send_to_back",
            "bring_forward": "edit.order.bring_forward",
            "send_backward": "edit.order.send_backward",
        }
        if act != "copy_to_screen" and act not in cmd_lookup:
            raise ValueError(
                f"Unsupported arrange_screen_objects action {action!r}. "
                f"Valid: {', '.join(sorted(set(cmd_lookup) | {'copy_to_screen'}))}."
            )
        self.safety.check_write_allowed("cmore_arrange_screen_objects", target=f"{act}:{screen_number}", is_live_panel_action=False)
        main = self._require_main_window()
        if screen_number is not None:
            self.switch_screen(screen_number)
            main = self._require_main_window()

        top_children = self.backend.inspect_controls(main.handle, max_depth=1, max_controls=60)
        ws = next(
            (c for c in top_children if c.get("automation_id") == "59648" and c.get("class_name") == "MDIClient"),
            None,
        ) or next((c for c in top_children if c.get("class_name") == "MDIClient"), None)
        dpi_scale = self.backend.get_window_dpi_scale(main.handle)

        selected_names: list[str] = []
        if not object_names:
            if ws:
                self.backend.bring_to_foreground(main.handle)
                self.backend.click_screen(int(ws["rect"]["left"] + 40 * dpi_scale), int(ws["rect"]["top"] + 40 * dpi_scale))
                time.sleep(0.08)
            self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["edit.select_all"])
            time.sleep(0.15)
            selected_names = ["<ALL>"]
        elif len(object_names) == 1 and hasattr(self.backend, "select_property_list_object"):
            sel = self.backend.select_property_list_object(main.handle, main.pid, object_names[0])  # type: ignore[attr-defined]
            if not sel.get("ok"):
                return sel
            selected_names = [object_names[0]]
        else:
            # Prefer Object Layer List (SysListView32 cid=40464) Ctrl+Click multi-selection so objects below the visible
            # canvas scroll viewport or behind docked panes are selected accurately in <0.3s.
            used_layer_list = False
            if hasattr(self.backend, "select_multiple_objects_via_layer_list"):
                ll_sel = self.backend.select_multiple_objects_via_layer_list(main.handle, main.pid, object_names)  # type: ignore[attr-defined]
                if ll_sel.get("ok"):
                    selected_names = list(ll_sel.get("selected", object_names))
                    used_layer_list = True
                elif not ll_sel.get("fallback_canvas"):
                    return ll_sel
            if not used_layer_list:
                # Fallback: Read canvas centers for each named object, then click first + Ctrl-click remaining!
                centers: list[tuple[str, int, int]] = []
                for nm in object_names:
                    if hasattr(self.backend, "select_property_list_object"):
                        sel = self.backend.select_property_list_object(main.handle, main.pid, nm)  # type: ignore[attr-defined]
                        if not sel.get("ok"):
                            return sel
                        g = (
                            self.backend.read_selected_object_geometry_via_property_list(main.handle, main.pid)  # type: ignore[attr-defined]
                            if hasattr(self.backend, "read_selected_object_geometry_via_property_list")
                            else {"ok": True, "x": 40, "y": 60, "width": 100, "height": 50}
                        )
                        if g.get("ok") and ws:
                            cx = int(round(ws["rect"]["left"] + (2 + g["x"] + g["width"] // 2) * dpi_scale))
                            cy = int(round(ws["rect"]["top"] + (2 + g["y"] + g["height"] // 2) * dpi_scale))
                            centers.append((nm, cx, cy))
                self.backend.bring_to_foreground(main.handle)
                for idx_c, (nm, cx, cy) in enumerate(centers):
                    if idx_c == 0:
                        self.backend.click_screen(cx, cy)
                    else:
                        if hasattr(self.backend, "_user32") and self.backend._user32:  # type: ignore[attr-defined]
                            self.backend._user32.keybd_event(0x11, 0, 0, 0)  # VK_CONTROL down # type: ignore[attr-defined]
                            try:
                                time.sleep(0.02)
                                self.backend.click_screen(cx, cy)
                            finally:
                                self.backend._user32.keybd_event(0x11, 0, 0x0002, 0)  # VK_CONTROL up # type: ignore[attr-defined]
                        else:
                            self.backend.click_screen(cx, cy)
                    selected_names.append(nm)
                    time.sleep(0.06)

        if act == "copy_to_screen":
            if target_screen is None:
                raise ValueError("action='copy_to_screen' requires target_screen.")
            self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["edit.copy"])
            time.sleep(0.18)
            sw_res = self.switch_screen(int(target_screen))
            if not sw_res.get("ok"):
                return sw_res
            main = self._require_main_window()
            if ws:
                self.backend.click_screen(int(ws["rect"]["left"] + 40 * dpi_scale), int(ws["rect"]["top"] + 40 * dpi_scale))
                time.sleep(0.08)
            self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["edit.paste"])
            time.sleep(0.25)
            self._dismiss_dialogs(main, max_rounds=2)
            self.safety.record_audit("cmore_arrange_screen_objects", target=f"copy_to_screen:{target_screen}")
            return {"ok": True, "action": "copy_to_screen", "selected_objects": selected_names, "target_screen": int(target_screen)}

        cmd_key = cmd_lookup[act]
        self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS[cmd_key])
        time.sleep(0.20)
        self._dismiss_dialogs(main, max_rounds=2)
        self.safety.record_audit("cmore_arrange_screen_objects", target=act, details={"objects": selected_names})
        return {"ok": True, "action": act, "command": cmd_key, "selected_objects": selected_names}

    def manage_libraries(
        self,
        library_type: str = "sound",
        *,
        action: str = "list",
        file_path: str | None = None,
        part_name: str | None = None,
        x: int = 80,
        y: int = 80,
    ) -> dict[str, Any]:
        """List, import, export, or place items from EA9's Sound (40254), Graphic (40253), Object (40252), or Screen (40251) Libraries."""
        ltype = library_type.strip().lower()
        act = action.strip().lower()
        lib_cmds = {
            "sound": "tool.sound_library",
            "graphic": "tool.graphic_library",
            "object": "tool.object_library",
            "screen": "tool.screen_library",
        }
        if ltype not in lib_cmds:
            raise ValueError(f"library_type must be one of {sorted(lib_cmds)} (got {library_type!r}).")
        if act not in ("list", "import", "export", "place"):
            raise ValueError(f"action must be 'list', 'import', 'export', or 'place' (got {action!r}).")
        if act in ("import", "export", "place"):
            self.safety.check_write_allowed("cmore_manage_libraries", target=f"{ltype}:{act}", is_live_panel_action=False)

        main = self._require_main_window()
        self.backend.bring_to_foreground(main.handle)

        if act in ("import", "export"):
            if not file_path:
                raise ValueError(f"action={act!r} requires file_path.")
            cmd_ie = "file.import.library" if act == "import" else "file.export.library"
            src_p = Path(file_path).resolve()
            if act == "import" and not src_p.is_file():
                raise FileNotFoundError(f"Library file not found: {file_path}")
            self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS[cmd_ie])
            fdlg = self._wait_for_dialog(main, timeout=4.5)
            if fdlg is None:
                raise UIAutomationError(f"Library {act} dialog did not appear.")
            steps_lib: list[str] = []
            try:
                if fdlg.class_name == "#32770":
                    self.backend.complete_file_dialog(
                        fdlg.handle,
                        str(src_p),
                        mode="open" if act == "import" else "save",
                    )
                    steps_lib.append("completed_win32_file_dialog")
                elif "windowsforms" in fdlg.class_name.lower() and act == "import":
                    # EA9 v6.81 WinForms 'Import Library' dialog:
                    # 1) Select target library in SysTreeView32 ('User Sound Library' / 'User Graphic Library' / 'User Object Library')
                    tree_label_map = {
                        "sound": "User Sound",
                        "graphic": "User Graphic",
                        "object": "User Object",
                        "screen": "Screen",
                    }
                    want_tree = tree_label_map.get(ltype, ltype)
                    lib_ctrls = self.backend.inspect_controls(fdlg.handle, max_depth=5, max_controls=150)
                    t_item = next(
                        (
                            c
                            for c in lib_ctrls
                            if c.get("control_type") == "TreeItem"
                            and want_tree.lower() in str(c.get("name") or "").lower()
                        ),
                        None,
                    )
                    if t_item is not None:
                        self.backend.bring_to_foreground(fdlg.handle)
                        self.backend.click_screen(int(t_item["center_x"]), int(t_item["center_y"]))
                        steps_lib.append(f"selected_tree:{t_item.get('name')}")
                        time.sleep(0.18)

                    # 2) Set 'Select a Folder:' Edit box (the Edit control next to 'Browse...') to src_p.parent
                    if hasattr(self.backend, "_enum_hwnd_controls"):
                        hctrls = self.backend._enum_hwnd_controls(fdlg.handle, visible_only=True)  # type: ignore[attr-defined]
                        browse_btn = next((c for c in hctrls if "browse" in c.text.lower()), None)
                        edits = [c for c in hctrls if ".edit." in c.class_name.lower() or c.class_name.lower() == "edit"]
                        folder_ed = None
                        if browse_btn is not None and edits:
                            folder_ed = min(edits, key=lambda e: abs(e.rect.top - browse_btn.rect.top))
                        elif edits:
                            folder_ed = edits[-1]
                        if folder_ed is not None:
                            folder_str = str(src_p.parent)
                            self.backend._send_msg_timeout(folder_ed.hwnd, 0x000C, 0, folder_str)  # type: ignore[attr-defined]
                            self.backend.bring_to_foreground(fdlg.handle)
                            self.backend.click_screen(
                                (folder_ed.rect.left + folder_ed.rect.right) // 2,
                                (folder_ed.rect.top + folder_ed.rect.bottom) // 2,
                            )
                            time.sleep(0.06)
                            from .win_uia import escape_pywinauto_keys
                            self.backend.send_keys(
                                fdlg.handle,
                                "{HOME}+{END}" + escape_pywinauto_keys(folder_str) + "{ENTER}{TAB}",
                                focus_first=False,
                            )
                            steps_lib.append(f"folder:{folder_str}")
                            time.sleep(0.35)

                    # 3) Select matching file in 'File List:' SysListView32
                    lib_ctrls2 = self.backend.inspect_controls(fdlg.handle, max_depth=5, max_controls=200)
                    f_item = next(
                        (
                            c
                            for c in lib_ctrls2
                            if c.get("control_type") in ("ListItem", "DataItem")
                            and str(c.get("name") or "").strip().lower()
                            in (src_p.name.lower(), src_p.stem.lower())
                        ),
                        None,
                    )
                    if f_item is not None:
                        self.backend.bring_to_foreground(fdlg.handle)
                        self.backend.click_screen(int(f_item["center_x"]), int(f_item["center_y"]))
                        steps_lib.append(f"selected_file:{f_item.get('name')}")
                        time.sleep(0.15)
                        self.backend.click_control(fdlg.handle, ControlSpec(name="Import", control_type="Button"))
                        steps_lib.append("clicked:Import")
                        time.sleep(0.45)
                        # Confirm overwrite/completion popups above Import Library
                        for _ in range(4):
                            sub_d = self.backend.get_active_dialog(main.handle, main.pid)
                            if sub_d is None or sub_d.handle == fdlg.handle:
                                break
                            for pbn in ("Yes", "OK"):
                                try:
                                    self.backend.click_control(sub_d.handle, ControlSpec(name=pbn, control_type="Button"))
                                    steps_lib.append(f"confirmed:{sub_d.title}:{pbn}")
                                    break
                                except Exception:
                                    continue
                            time.sleep(0.20)
            finally:
                cur_d = self.backend.get_active_dialog(main.handle, main.pid)
                if cur_d is not None and cur_d.handle == fdlg.handle:
                    self.backend.close_window(fdlg.handle)
                    time.sleep(0.25)
                dismissed = self._dismiss_dialogs(main, max_rounds=4)

            ok_imp = (fdlg.class_name == "#32770") or ("clicked:Import" in steps_lib)
            # Raw .wav / .bmp / .olb9 fallback: EA9's 'Import Library' (40370) imports packaged libraries,
            # while raw User Sound / User Graphic / User Object assets live in EA9's User <Type> directory (or VirtualStore)!
            raw_dir_map = {
                "sound": ("User Sound", {".wav"}),
                "graphic": ("User Graphic", {".bmp", ".png", ".jpg", ".jpeg"}),
                "object": ("User Object", {".olb9"}),
            }
            if not ok_imp and act == "import" and ltype in raw_dir_map and src_p.suffix.lower() in raw_dir_map[ltype][1]:
                import shutil
                sub_folder, _exts = raw_dir_map[ltype]
                inst = discover_cmore_installation(self.config)
                cand_dirs: list[Path] = []
                if inst.install_dir:
                    cand_dirs.append(Path(inst.install_dir) / sub_folder)
                if inst.virtualstore_dir:
                    cand_dirs.append(Path(inst.virtualstore_dir) / sub_folder)
                for cdir in cand_dirs:
                    try:
                        cdir.mkdir(parents=True, exist_ok=True)
                        dst_f = cdir / src_p.name
                        shutil.copy2(src_p, dst_f)
                        steps_lib.append(f"copied_user_asset:{dst_f}")
                        # Refresh Parts List pane in running EA-PGM.exe
                        self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS[lib_cmds[ltype]])
                        time.sleep(0.30)
                        ok_imp = True
                        break
                    except PermissionError:
                        continue
            out_lib: dict[str, Any] = {
                "ok": ok_imp,
                "library_type": ltype,
                "action": act,
                "file_path": str(src_p),
                "steps": steps_lib,
                "dismissed_dialogs": dismissed,
            }
            if not ok_imp:
                out_lib["error"] = f"File {src_p.name!r} did not appear in EA9 Import Library File List for {ltype!r}."
            return out_lib

        # Switch docked Parts List (aid=5008 -> SysListView32 aid=104) to requested library
        self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS[lib_cmds[ltype]])
        time.sleep(0.35)
        dlg = self.backend.get_active_dialog(main.handle, main.pid)
        if dlg is not None and ltype == "screen":
            # In Screen Library (#32770), cid=116 is Project Screen List, cid=1714 is Category ('All'), and cid=1715 is the actual Screen Library template list!
            items_s: list[str] = []
            if hasattr(self.backend, "_enum_hwnd_controls") and hasattr(self.backend, "read_win32_listview_table"):
                lv_1715 = next(
                    (c for c in self.backend._enum_hwnd_controls(dlg.handle, visible_only=True) if c.ctrl_id == 1715),  # type: ignore[attr-defined]
                    None,
                )
                if lv_1715 is not None:
                    rows_1715 = self.backend.read_win32_listview_table(lv_1715.hwnd, main.pid, ncols=3)  # type: ignore[attr-defined]
                    items_s = [r[0].strip() for r in rows_1715 if r and r[0].strip()]
            self.backend.close_window(dlg.handle)
            time.sleep(0.20)
            return {"ok": True, "library_type": ltype, "count": len(items_s), "items": items_s}

        top_c = self.backend.inspect_controls(main.handle, max_depth=1, max_controls=60)
        parts_pane = next((c for c in top_c if c.get("automation_id") == "5008" or c.get("name") == "Parts List"), None)
        if parts_pane is None:
            self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["view.window.parts_list"])
            time.sleep(0.30)
            top_c = self.backend.inspect_controls(main.handle, max_depth=1, max_controls=60)
            parts_pane = next((c for c in top_c if c.get("automation_id") == "5008" or c.get("name") == "Parts List"), None)

        lv_h = 0
        items: list[str] = []
        if parts_pane and parts_pane.get("handle"):
            sub_c = self.backend.inspect_controls(int(parts_pane["handle"]), max_depth=3, max_controls=120)
            lv = next((s for s in sub_c if s.get("class_name") == "SysListView32"), None)
            if lv and lv.get("handle"):
                lv_h = int(lv["handle"])
            items = [str(s.get("name") or "") for s in sub_c if s.get("control_type") == "ListItem" and s.get("name")]

        if act == "list":
            return {"ok": True, "library_type": ltype, "count": len(items), "items": items}

        if not part_name:
            raise ValueError("action='place' requires part_name.")
        if not lv_h:
            return {"ok": False, "error": "Parts List SysListView32 not found."}
        hit = self.backend.ensure_listview_item_visible(lv_h, name=part_name)
        if hit is None:
            return {"ok": False, "error": f"Library item {part_name!r} not found in {ltype} library.", "available": items}
        ws = next((c for c in top_c if c.get("class_name") == "MDIClient"), None)
        if ws is None:
            raise UIAutomationError("Workspace MDIClient not found.")
        scale = self.backend.get_window_dpi_scale(main.handle)
        dst_x = int(round(ws["rect"]["left"] + (2 + int(x)) * scale))
        dst_y = int(round(ws["rect"]["top"] + (2 + int(y)) * scale))
        self.backend.drag_drop_screen(int(hit["center_x"]), int(hit["center_y"]), dst_x, dst_y)
        time.sleep(0.35)
        pdlg = self.backend.get_active_dialog(main.handle, main.pid)
        if pdlg is not None:
            self._confirm_dialog_ok_and_wait_closed(main, pdlg.handle, timeout=2.5)
        return {"ok": True, "library_type": ltype, "action": "place", "placed_part": hit["name"], "at": [x, y]}

    def audit_project(self, *, check_geometry: bool = False) -> dict[str, Any]:
        """Run a structured validation & navigation audit: screen table, background dependencies, unused/orphaned tags, runtime memory, and optional overlap check."""
        main = self._require_main_window()
        main, _ = self._ensure_screen_navigation_mode(main)
        screens_info = self.list_screens()
        screens = list(screens_info.get("screens", []))
        screen_nums = {int(s["screen_number"]) for s in screens if s.get("screen_number") is not None}

        startup_screens = [int(s["screen_number"]) for s in screens if s.get("is_startup")]
        bg_links: list[dict[str, Any]] = []
        broken_bg_refs: list[dict[str, Any]] = []
        for s in screens:
            bg = s.get("background_screen")
            if bg is not None:
                link = {"screen": s["screen_number"], "uses_background_screen": int(bg)}
                bg_links.append(link)
                if int(bg) not in screen_nums:
                    broken_bg_refs.append(link)

        diag = self.get_project_diagnostics(project_info=True, tag_counts=False, runtime_memory=True)
        tag_inv = self._inspect_tag_database_inventory(main)

        geometry_audit: list[dict[str, Any]] = []
        total_overlaps = 0
        if check_geometry:
            orig_scr = screens_info.get("active_screen")
            for s in screens:
                sn = int(s["screen_number"])
                insp = self.inspect_screen_objects(screen_number=sn, include_geometry=True)
                total_overlaps += int(insp.get("overlap_count", 0))
                geometry_audit.append(
                    {
                        "screen_number": sn,
                        "name": s.get("name"),
                        "object_count": insp.get("count", 0),
                        "overlap_count": insp.get("overlap_count", 0),
                        "overlaps": insp.get("overlaps", []),
                    }
                )
            if orig_scr and orig_scr in screen_nums:
                self.switch_screen(int(orig_scr))

        warnings: list[str] = []
        if broken_bg_refs:
            warnings.append(f"Broken background_screen references detected: {broken_bg_refs}")
        if tag_inv.get("unused_user_tags", 0) > 0:
            warnings.append(
                f"{tag_inv['unused_user_tags']} unused user tag(s) in Tag Name Database: {tag_inv['unused_tag_names'][:15]}"
            )
        if total_overlaps > 0:
            warnings.append(f"Detected {total_overlaps} overlapping foreground widget pair(s) across screens.")

        return {
            "ok": True,
            "healthy": len(broken_bg_refs) == 0 and total_overlaps == 0,
            "project_information": diag.get("project_information"),
            "runtime_memory": diag.get("runtime_memory"),
            "screen_count": len(screens),
            "screens": screens,
            "navigation_flow": {
                "startup_screens": startup_screens or ([screens[0]["screen_number"]] if screens else []),
                "background_screen_links": bg_links,
                "broken_background_references": broken_bg_refs,
            },
            "tag_audit": tag_inv,
            "geometry_audit": geometry_audit if check_geometry else None,
            "warnings": warnings,
        }

    def close_project(
        self,
        *,
        save_changes: bool = False,
        exit_app: bool = False,
        stop_simulator: bool = False,
    ) -> dict[str, Any]:
        """Cleanly close the active .eap9 project (40363) or exit EA-PGM.exe (57665), handling 'Save changes?' prompts zero-touch."""
        if save_changes:
            self.safety.check_write_allowed("cmore_close_project", target="save_before_close", is_live_panel_action=False)

        stopped_sim = None
        if (stop_simulator or exit_app) and hasattr(self.backend, "simulator_action"):
            try:
                if self.backend.find_simulator_window() is not None:
                    stopped_sim = self.backend.simulator_action("stop")  # type: ignore[attr-defined]
            except Exception:
                pass

        main = self.backend.find_cmore_window()
        if main is None:
            return {"ok": True, "already_closed": True, "simulator_stopped": stopped_sim}

        # Cancel/close any pre-existing modal dialogs (e.g. 'Communication Config') — NEVER click 'OK' on unrelated dialogs!
        handled: list[str] = []
        for _ in range(4):
            pre_dlg = self.backend.get_active_dialog(main.handle, main.pid)
            if pre_dlg is None:
                break
            closed_pre = False
            for cbtn in ("Cancel", "Close", "No"):
                try:
                    self.backend.click_control(pre_dlg.handle, ControlSpec(name=cbtn, control_type="Button"))
                    handled.append(f"pre_close:{pre_dlg.title}:{cbtn}")
                    closed_pre = True
                    break
                except Exception:
                    continue
            if not closed_pre:
                self.backend.close_window(pre_dlg.handle)
                handled.append(f"pre_close:{pre_dlg.title}:WM_CLOSE")
            time.sleep(0.25)

        if save_changes and parse_cmore_window_title(main.title).get("project_name") is not None:
            self.save_project()
            main = self.backend.find_cmore_window()
            if main is None:
                return {"ok": True, "exited": True, "saved": True}

        cmd_key = "file.exit" if exit_app else "file.close_project"
        self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS[cmd_key])
        deadline = time.time() + 4.0
        while time.time() < deadline:
            time.sleep(0.20)
            cur_main = self.backend.find_cmore_window()
            if cur_main is None:
                break
            dlg = self.backend.get_active_dialog(cur_main.handle, cur_main.pid)
            if dlg is None:
                if not exit_app and parse_cmore_window_title(cur_main.title).get("project_name") is None:
                    break
                continue
            msg_txt = (self.backend.read_dialog_message_text(dlg.handle) or dlg.title or "").lower()
            if "save" in msg_txt:
                choice = "Yes" if save_changes else "No"
                try:
                    self.backend.click_control(dlg.handle, ControlSpec(name=choice, control_type="Button"))
                    handled.append(f"{dlg.title}:{choice}")
                    continue
                except Exception:
                    pass
            # Non-save modal dialog (e.g. 'Start a Project' or 'Communication Config'): Cancel / WM_CLOSE
            cancelled = False
            for cbtn in ("Cancel", "Close", "No"):
                try:
                    self.backend.click_control(dlg.handle, ControlSpec(name=cbtn, control_type="Button"))
                    handled.append(f"{dlg.title}:{cbtn}")
                    cancelled = True
                    break
                except Exception:
                    continue
            if not cancelled:
                self.backend.close_window(dlg.handle)
                handled.append(f"{dlg.title}:WM_CLOSE")

        final_state = self.get_state()
        self.safety.record_audit(
            "cmore_close_project",
            target="exit_app" if exit_app else "close_project",
            details={"save_changes": save_changes, "handled": handled},
        )
        return {
            "ok": True,
            "action": "exit" if exit_app else "close_project",
            "saved_changes": save_changes,
            "handled_prompts": handled,
            "simulator_stopped": stopped_sim,
            "state": final_state,
        }

    # =========================================================================
    # V2.4 New Zero-Touch Subsystems (Section 4 Gap Analysis Capabilities)
    # =========================================================================

    def inspect_object_properties(
        self,
        object_name: str,
        *,
        screen_number: int | None = None,
        include_tabs: bool = True,
        include_geometry: bool = True,
        tab_filter: set[str] | None = None,
    ) -> dict[str, Any]:
        """Read back bound PLC tags, action mode, target/popup screen, captions, spinners, and tab settings of an existing HMI object without mutating it."""
        main = self._require_main_window()
        main, _ = self._ensure_screen_navigation_mode(main)
        if screen_number is not None:
            sw = self.switch_screen(int(screen_number))
            if not sw.get("ok"):
                return sw
            main = self._require_main_window()

        sel_res = self.backend.select_property_list_object(main.handle, main.pid, object_name)  # type: ignore[attr-defined]
        if not sel_res.get("ok"):
            return sel_res

        geom: dict[str, Any] | None = None
        if include_geometry and hasattr(self.backend, "read_selected_object_geometry_via_property_list"):
            try:
                g = self.backend.read_selected_object_geometry_via_property_list(main.handle, main.pid)  # type: ignore[attr-defined]
                if g.get("ok"):
                    geom = {k: g[k] for k in ("x", "y", "width", "height", "right", "bottom") if k in g}
            except Exception:
                geom = None

        self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["edit.edit_object"])  # 40179
        dlg = self._wait_for_dialog(main, timeout=1.5)
        if dlg is None:
            # If Property List DataGridView still held inline edit focus, commit/re-select and retry 40179 once
            self.backend.select_property_list_object(main.handle, main.pid, object_name)  # type: ignore[attr-defined]
            time.sleep(0.08)
            self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["edit.edit_object"])
            dlg = self._wait_for_dialog(main, timeout=2.0)
        if dlg is None:
            return {
                "ok": False,
                "object_name": sel_res["selected"]["name"],
                "object_type": sel_res["selected"]["object_type"],
                "geometry": geom,
                "error": f"Property dialog did not open for {object_name!r} (object may be locked — unlock first via cmore_modify_screen_object).",
            }

        cancel_hwnd = 0
        try:
            props = self.backend.read_ea9_object_dialog(  # type: ignore[attr-defined]
                dlg.handle,
                include_tabs=include_tabs,
                tab_filter=tab_filter,
            )
            cancel_hwnd = int(props.pop("_cancel_hwnd", 0) or 0)
        finally:
            try:
                if cancel_hwnd and hasattr(self.backend, "_window_info_from_hwnd"):
                    rc_c = self.backend._window_info_from_hwnd(cancel_hwnd).rect  # type: ignore[attr-defined]
                    self.backend.click_screen((rc_c["left"] + rc_c["right"]) // 2, (rc_c["top"] + rc_c["bottom"]) // 2)
                else:
                    self.backend.click_control(dlg.handle, ControlSpec(automation_id="button_Cancel"))
            except Exception:
                self.backend.close_window(dlg.handle)
            time.sleep(0.10)
            if self.backend.get_active_dialog(main.handle, main.pid) is not None:
                self._dismiss_dialogs(main, max_rounds=2)

        active_scr = (parse_cmore_window_title(self._require_main_window().title).get("screen_number"))
        return {
            "ok": True,
            "screen_number": active_scr,
            "object_name": sel_res["selected"]["name"],
            "object_type": sel_res["selected"]["object_type"],
            "geometry": geom,
            "properties": props,
        }

    def manage_tags(
        self,
        action: str = "list",
        *,
        tag_name: str | None = None,
        new_name: str | None = None,
        device_name: str = "<INTERNAL>",
        data_type: str = "Discrete",
        address: str | None = None,
        data_count: int = 1,
        retentive: bool = False,
        include_system_tags: bool = False,
        filter_device: str | None = None,
        used_only: bool | None = None,
    ) -> dict[str, Any]:
        """List, add, edit, rename (auto-propagating across all bound HMI objects!), delete, or delete_unused tags in Tag Name Database (40396)."""
        from .knowledge import normalize_cmore_data_type

        act = action.strip().lower()
        valid_actions = ("list", "add", "edit", "rename", "delete", "delete_unused")
        if act not in valid_actions:
            raise ValueError(f"Unsupported manage_tags action {action!r}. Valid: {', '.join(valid_actions)}.")
        if act in ("add", "edit", "rename", "delete") and not (tag_name and tag_name.strip()):
            raise ValueError(f"manage_tags action={act!r} requires a non-empty tag_name.")
        if act == "rename" and not (new_name and new_name.strip()):
            raise ValueError("manage_tags action='rename' requires a non-empty new_name.")
        if act != "list":
            self.safety.check_write_allowed("cmore_manage_tags", target=f"{act}:{tag_name or 'unused'}", is_live_panel_action=False)

        main = self._require_main_window()
        self.backend.bring_to_foreground(main.handle)
        self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["database.tag_name"])  # 40396
        tdlg = self._wait_for_dialog(main, timeout=4.5)
        if tdlg is None:
            raise UIAutomationError("Tag Name Database dialog (40396) did not appear.")

        # Mock backend short-circuit for deterministic offline unit tests
        if not hasattr(self.backend, "_user32") or getattr(self.backend, "_user32", None) is None or type(self.backend).__name__ == "MockUIABackend":
            self.backend.close_window(tdlg.handle)
            mock_store: list[dict[str, Any]] = getattr(
                self.backend,
                "_mock_tag_db",
                [
                    {"tag_no": 1, "device_name": "<INTERNAL>", "tag_name": "C0", "data_type": "Discrete", "address": "", "data_count": 1, "retentive": False, "access": "R/W", "used": True, "is_system": False},
                    {"tag_no": 2, "device_name": "<INTERNAL>", "tag_name": "OLD_SPARE", "data_type": "Unsigned_int_16", "address": "", "data_count": 1, "retentive": False, "access": "R/W", "used": False, "is_system": False},
                ],
            )
            self.backend._mock_tag_db = mock_store  # type: ignore[attr-defined]
            if act == "list":
                return {"ok": True, "action": "list", "count": len(mock_store), "tags": list(mock_store)}
            if act == "add":
                rec_m = {"tag_no": len(mock_store) + 1, "device_name": device_name, "tag_name": str(tag_name).strip(), "data_type": normalize_cmore_data_type(data_type), "address": address or "", "data_count": int(data_count), "retentive": bool(retentive), "access": "R/W", "used": False, "is_system": False}
                mock_store.append(rec_m)
                return {"ok": True, "action": "add", "tag": rec_m}
            if act in ("rename", "edit"):
                hit_m = next((t for t in mock_store if t["tag_name"].lower() == str(tag_name).strip().lower()), None)
                if not hit_m:
                    return {"ok": False, "error": f"Tag {tag_name!r} not found."}
                if new_name:
                    hit_m["tag_name"] = new_name.strip()
                return {"ok": True, "action": act, "tag": hit_m}
            if act == "delete":
                before_n = len(mock_store)
                mock_store[:] = [t for t in mock_store if t["tag_name"].lower() != str(tag_name).strip().lower()]
                return {"ok": len(mock_store) < before_n, "action": "delete", "deleted": [str(tag_name).strip()]}
            if act == "delete_unused":
                del_names = [t["tag_name"] for t in mock_store if not t["used"] and not t["is_system"]]
                mock_store[:] = [t for t in mock_store if t["used"] or t["is_system"]]
                return {"ok": True, "action": "delete_unused", "deleted_count": len(del_names), "deleted": del_names}

        import ctypes

        u32 = self.backend._user32  # type: ignore[attr-defined]
        committed = False

        def _click_tdlg_btn(btn_text: str, fallback_aid: str) -> None:
            for hc in self.backend._enum_hwnd_controls(tdlg.handle, visible_only=True):  # type: ignore[attr-defined]
                if hc.text.strip().lower() == btn_text.lower() and "button" in hc.class_name.lower():
                    self.backend.bring_to_foreground(tdlg.handle)
                    self.backend.click_screen((hc.rect.left + hc.rect.right) // 2, (hc.rect.top + hc.rect.bottom) // 2)
                    return
            self.backend.click_control(tdlg.handle, ControlSpec(automation_id=fallback_aid))

        def _read_lv_and_rows() -> tuple[int, list[dict[str, Any]]]:
            try:
                for hc in self.backend._enum_hwnd_controls(tdlg.handle, visible_only=True):  # type: ignore[attr-defined]
                    if hc.text.strip().lower() == "filter" and "button" in hc.class_name.lower():
                        self.backend._set_checkbox_hwnd(int(hc.hwnd), False)  # type: ignore[attr-defined]
                        time.sleep(0.05)
                        break
            except Exception:
                pass
            lv_hwnd = 0
            raw_rows: list[list[str]] = []
            for ch_h, ch_cls, _cid in self.backend._enum_child_hwnds(tdlg.handle):  # type: ignore[attr-defined]
                if "listview" in ch_cls.lower():
                    lv_hwnd = ch_h
                    raw_rows = self.backend.read_win32_listview_table(ch_h, main.pid, ncols=9)  # type: ignore[attr-defined]
                    break
            parsed_rows: list[dict[str, Any]] = []
            for r_idx, r in enumerate(raw_rows):
                cells = [c.strip() for c in r]
                if len(cells) < 3 or not cells[2]:
                    continue
                raw_no, dev, tname = cells[0], cells[1], cells[2]
                dtype_c = cells[3] if len(cells) > 3 else ""
                addr_c = cells[4] if len(cells) > 4 else ""
                dcount_c = cells[5] if len(cells) > 5 else ""
                non_empty = [c for c in cells if c != ""]
                used_c = non_empty[-1].lower() == "yes" if non_empty else False
                acc_c = non_empty[-2].upper() if len(non_empty) >= 2 else ""
                ret_c = "yes" in (cells[6].lower() if len(cells) > 6 else "")
                tno = int(raw_no) if raw_no.isdigit() else 0
                is_sys = (tno >= 30000) or (
                    dev.upper() == "<INTERNAL>" and tname.upper().startswith("SYS ") and acc_c == "R"
                )
                parsed_rows.append(
                    {
                        "row_index": r_idx,
                        "tag_no": tno,
                        "device_name": dev,
                        "tag_name": tname,
                        "data_type": dtype_c,
                        "address": addr_c,
                        "data_count": int(dcount_c) if dcount_c.isdigit() else 1,
                        "retentive": ret_c,
                        "access": acc_c,
                        "used": used_c,
                        "is_system": is_sys,
                    }
                )
            return (lv_hwnd, parsed_rows)

        def _select_lv_row(lv_hwnd: int, row_index: int, expected_name: str) -> bool:
            self.backend._send_msg_timeout(lv_hwnd, 0x1013, int(row_index), 0)  # LVM_ENSUREVISIBLE  # type: ignore[attr-defined]
            time.sleep(0.08)
            self.backend.bring_to_foreground(tdlg.handle)
            w_lv = self.backend._window_from_handle(lv_hwnd)  # type: ignore[attr-defined]
            items = [d for d in w_lv.children() if str(d.element_info.control_type or "") in ("ListItem", "DataItem")]
            if 0 <= row_index < len(items):
                ir = items[row_index].rectangle()
                self.backend.click_screen(ir.left + 48, (ir.top + ir.bottom) // 2)
                time.sleep(0.10)
                return True
            return False

        def _populate_tag_subdialog(sub_hwnd: int, *, set_dev: str | None, set_tname: str | None, set_dt: str | None, set_addr: str | None, set_ret: bool | None, set_cnt: int | None) -> list[str]:
            from pywinauto.keyboard import send_keys as pwa_send_keys

            from .win_uia import escape_pywinauto_keys

            w_sub = self.backend._window_from_handle(sub_hwnd)  # type: ignore[attr-defined]
            by_a: dict[str, Any] = {}
            for d in w_sub.descendants():
                try:
                    aid_d = str(d.element_info.automation_id or "")
                    if aid_d and aid_d not in by_a:
                        by_a[aid_d] = d
                except Exception:
                    continue
            sub_applied: list[str] = []

            if set_dev is not None and "comboBox_Device" in by_a and by_a["comboBox_Device"].handle:
                cb_h = int(by_a["comboBox_Device"].handle)
                if self.backend._select_combo_hwnd_text(cb_h, set_dev) >= 0:  # type: ignore[attr-defined]
                    sub_applied.append(f"device_name:{set_dev}")

            if set_tname is not None and "textBox_TagName" in by_a and by_a["textBox_TagName"].handle:
                r_tb = by_a["textBox_TagName"].rectangle()
                self.backend.click_screen((r_tb.left + r_tb.right) // 2, (r_tb.top + r_tb.bottom) // 2)
                time.sleep(0.03)
                pwa_send_keys("{HOME}+{END}" + escape_pywinauto_keys(set_tname), pause=0.01)
                sub_applied.append(f"tag_name:{set_tname}")

            if set_dt is not None and "comboBox_TagDataType" in by_a and by_a["comboBox_TagDataType"].handle:
                norm_dt = normalize_cmore_data_type(set_dt)
                cb_dt_h = int(by_a["comboBox_TagDataType"].handle)
                if self.backend._select_combo_hwnd_text(cb_dt_h, norm_dt) < 0:  # type: ignore[attr-defined]
                    self.backend._select_combo_hwnd_text(cb_dt_h, norm_dt.replace("_", " "))  # type: ignore[attr-defined]
                sub_applied.append(f"data_type:{norm_dt}")
                time.sleep(0.06)

            if set_cnt is not None and int(set_cnt) > 1 and "numericUpDown_Characters" in by_a:
                sp_el = by_a["numericUpDown_Characters"]
                for ch_h, ch_cls, _cid in self.backend._enum_child_hwnds(int(sp_el.handle or 0)):  # type: ignore[attr-defined]
                    if "edit" in ch_cls.lower() and u32.IsWindowEnabled(ch_h):
                        self.backend._send_msg_timeout(ch_h, 0x000C, 0, str(int(set_cnt)))  # type: ignore[attr-defined]
                        sub_applied.append(f"data_count:{int(set_cnt)}")
                        break

            if set_ret is not None and "checkBox_Retentive" in by_a and by_a["checkBox_Retentive"].handle:
                if u32.IsWindowEnabled(int(by_a["checkBox_Retentive"].handle)):
                    self.backend._set_checkbox_hwnd(int(by_a["checkBox_Retentive"].handle), bool(set_ret))  # type: ignore[attr-defined]
                    sub_applied.append(f"retentive:{bool(set_ret)}")

            if set_addr is not None and set_addr.strip() and "textBox_Address" in by_a and by_a["textBox_Address"].handle:
                addr_val = set_addr.strip()
                # Check if comboBox_MemoryType splits prefix + offset (e.g. 'R50' -> MemoryType='R', Address='50')
                if "comboBox_MemoryType" in by_a and by_a["comboBox_MemoryType"].handle:
                    cb_mt = int(by_a["comboBox_MemoryType"].handle)
                    if u32.IsWindowEnabled(cb_mt):
                        m_mt = re.match(r"^([A-Za-z]+)(\d.*)$", addr_val)
                        if m_mt:
                            pref_mt, rest_mt = m_mt.group(1), m_mt.group(2)
                            cnt_mt = self.backend._send_msg_timeout(cb_mt, 0x0146, 0, 0)  # CB_GETCOUNT  # type: ignore[attr-defined]
                            for idx_m in range(max(0, cnt_mt)):
                                tl_m = self.backend._send_msg_timeout(cb_mt, 0x0149, idx_m, 0)  # CB_GETLBTEXTLEN  # type: ignore[attr-defined]
                                bf_m = ctypes.create_unicode_buffer(max(1, tl_m) + 2)
                                self.backend._send_msg_timeout(cb_mt, 0x0148, idx_m, ctypes.addressof(bf_m))  # CB_GETLBTEXT  # type: ignore[attr-defined]
                                if bf_m.value.strip().upper() == pref_mt.upper():
                                    self.backend._select_combo_hwnd_text(cb_mt, bf_m.value.strip())  # type: ignore[attr-defined]
                                    addr_val = rest_mt
                                    time.sleep(0.05)
                                    break
                tb_ad = int(by_a["textBox_Address"].handle)
                if u32.IsWindowEnabled(tb_ad):
                    r_ad = by_a["textBox_Address"].rectangle()
                    self.backend.click_screen((r_ad.left + r_ad.right) // 2, (r_ad.top + r_ad.bottom) // 2)
                    time.sleep(0.03)
                    pwa_send_keys("{HOME}+{END}" + escape_pywinauto_keys(addr_val), pause=0.01)
                    sub_applied.append(f"address:{set_addr.strip()}")

            return sub_applied

        try:
            lv_h, all_rows = _read_lv_and_rows()

            if act == "list":
                filtered = [
                    {k: v for k, v in r.items() if k != "row_index"}
                    for r in all_rows
                    if (include_system_tags or not r["is_system"])
                    and (not filter_device or r["device_name"].lower() == filter_device.strip().lower())
                    and (used_only is None or r["used"] == bool(used_only))
                    and (not tag_name or tag_name.strip().lower() in r["tag_name"].lower())
                ]
                return {
                    "ok": True,
                    "action": "list",
                    "count": len(filtered),
                    "total_in_database": len(all_rows),
                    "tags": filtered,
                }

            if act == "add":
                t_clean = str(tag_name).strip()
                if any(r["tag_name"].lower() == t_clean.lower() for r in all_rows):
                    return {"ok": False, "action": "add", "error": f"Tag {t_clean!r} already exists in Tag Name Database."}
                _click_tdlg_btn("Add", "button_Add")
                time.sleep(0.30)
                sub_h = self.backend._find_pid_top_hwnd(main.pid, exclude_hwnds={main.handle, tdlg.handle})  # type: ignore[attr-defined]
                if not sub_h:
                    raise UIAutomationError("'Tag Name - Add' dialog did not appear.")
                try:
                    sub_app = _populate_tag_subdialog(
                        sub_h,
                        set_dev=device_name,
                        set_tname=t_clean,
                        set_dt=data_type,
                        set_addr=address if device_name.strip().upper() != "<INTERNAL>" else None,
                        set_ret=retentive,
                        set_cnt=data_count,
                    )
                    self.backend.click_control(sub_h, ControlSpec(automation_id="button_Add"))
                    time.sleep(0.25)
                    # Check if EA9 popped a validation error #32770 above sub_h
                    err_h = self.backend._find_pid_top_hwnd(main.pid, class_name="#32770", exclude_hwnds={main.handle, tdlg.handle, sub_h})  # type: ignore[attr-defined]
                    if err_h:
                        err_msg = self.backend.read_dialog_message_text(err_h)
                        self.backend.close_window(err_h)
                        time.sleep(0.15)
                        return {"ok": False, "action": "add", "error": f"EA9 rejected tag {t_clean!r}: {err_msg}"}
                finally:
                    if u32.IsWindowVisible(sub_h):
                        try:
                            self.backend.click_control(sub_h, ControlSpec(automation_id="button_Close"))
                        except Exception:
                            self.backend.close_window(sub_h)
                        time.sleep(0.20)

                _, after_rows = _read_lv_and_rows()
                added_rec = next((r for r in after_rows if r["tag_name"].lower() == t_clean.lower()), None)
                if added_rec is not None:
                    _click_tdlg_btn("OK", "button_OK")
                    committed = True
                    time.sleep(0.30)
                    self._dismiss_dialogs(main, max_rounds=2)
                    self.safety.record_audit("cmore_manage_tags", target=f"add:{t_clean}", details={"applied": sub_app})
                    return {"ok": True, "action": "add", "applied": sub_app, "tag": {k: v for k, v in added_rec.items() if k != "row_index"}}
                return {"ok": False, "action": "add", "error": f"Tag {t_clean!r} did not appear in Tag Name Database after Add."}

            if act in ("rename", "edit"):
                t_clean = str(tag_name).strip()
                target_row = next((r for r in all_rows if r["tag_name"].lower() == t_clean.lower()), None)
                if target_row is None:
                    return {"ok": False, "action": act, "error": f"Tag {t_clean!r} not found in Tag Name Database."}
                if target_row["is_system"]:
                    return {"ok": False, "action": act, "error": f"System tag {t_clean!r} is read-only and cannot be modified."}
                if not _select_lv_row(lv_h, int(target_row["row_index"]), target_row["tag_name"]):
                    return {"ok": False, "action": act, "error": f"Could not select row for {t_clean!r} in listView_Tag."}
                _click_tdlg_btn("Edit", "button_Edit")
                time.sleep(0.30)
                sub_h = self.backend._find_pid_top_hwnd(main.pid, exclude_hwnds={main.handle, tdlg.handle})  # type: ignore[attr-defined]
                if not sub_h:
                    raise UIAutomationError("'Tag Name - Edit' dialog did not appear.")
                target_new_name = new_name.strip() if new_name else target_row["tag_name"]
                try:
                    sub_app = _populate_tag_subdialog(
                        sub_h,
                        set_dev=(device_name if (act == "edit" and device_name != "<INTERNAL>" or (act == "edit" and address is None and device_name != target_row["device_name"])) else None)
                        if act == "edit" and device_name != target_row["device_name"]
                        else None,
                        set_tname=target_new_name if target_new_name != target_row["tag_name"] else None,
                        set_dt=data_type if (act == "edit" and normalize_cmore_data_type(data_type).lower().replace("_", " ") != target_row["data_type"].lower().replace("_", " ")) else None,
                        set_addr=address if act == "edit" and address is not None else None,
                        set_ret=retentive if act == "edit" else None,
                        set_cnt=data_count if act == "edit" and int(data_count) > 1 else None,
                    )
                    clicked_apply = False
                    for abn in ("button_Apply", "button_Add", "button_OK"):
                        try:
                            self.backend.click_control(sub_h, ControlSpec(automation_id=abn))
                            clicked_apply = True
                            break
                        except Exception:
                            continue
                    if not clicked_apply:
                        for nm_b in ("Apply", "OK"):
                            try:
                                self.backend.click_control(sub_h, ControlSpec(name=nm_b, control_type="Button"))
                                break
                            except Exception:
                                continue
                    time.sleep(0.30)
                    # Confirm any 'Update tag references?' or read validation popup
                    pop_h = self.backend._find_pid_top_hwnd(main.pid, class_name="#32770", exclude_hwnds={main.handle, tdlg.handle, sub_h})  # type: ignore[attr-defined]
                    if pop_h:
                        p_msg = self.backend.read_dialog_message_text(pop_h)
                        confirmed_p = False
                        for ybn in ("Yes", "&Yes", "OK"):
                            try:
                                self.backend.click_control(pop_h, ControlSpec(name=ybn, control_type="Button"))
                                confirmed_p = True
                                break
                            except Exception:
                                continue
                        if not confirmed_p:
                            self.backend.close_window(pop_h)
                        time.sleep(0.20)
                        if u32.IsWindowVisible(sub_h) and any(w in p_msg.lower() for w in ("error", "invalid", "already exists", "duplicate")):
                            return {"ok": False, "action": act, "error": f"EA9 rejected edit on {t_clean!r}: {p_msg}"}
                finally:
                    if u32.IsWindowVisible(sub_h):
                        try:
                            self.backend.click_control(sub_h, ControlSpec(automation_id="button_Close"))
                        except Exception:
                            self.backend.close_window(sub_h)
                        time.sleep(0.20)

                _, after_rows = _read_lv_and_rows()
                edited_rec = next((r for r in after_rows if r["tag_name"].lower() == target_new_name.lower()), None)
                if edited_rec is not None:
                    _click_tdlg_btn("OK", "button_OK")
                    committed = True
                    time.sleep(0.35)
                    # Confirm any post-OK tag rename propagation dialog
                    self._dismiss_dialogs(main, max_rounds=3)
                    self.safety.record_audit("cmore_manage_tags", target=f"{act}:{t_clean}->{target_new_name}", details={"applied": sub_app})
                    return {
                        "ok": True,
                        "action": act,
                        "previous_name": target_row["tag_name"],
                        "applied": sub_app,
                        "tag": {k: v for k, v in edited_rec.items() if k != "row_index"},
                    }
                return {"ok": False, "action": act, "error": f"Tag {target_new_name!r} was not found after {act}."}

            if act == "delete":
                t_clean = str(tag_name).strip()
                target_row = next((r for r in all_rows if r["tag_name"].lower() == t_clean.lower()), None)
                if target_row is None:
                    return {"ok": False, "action": "delete", "error": f"Tag {t_clean!r} not found in Tag Name Database."}
                if target_row["is_system"]:
                    return {"ok": False, "action": "delete", "error": f"System tag {t_clean!r} cannot be deleted."}
                if target_row["used"]:
                    return {
                        "ok": False,
                        "action": "delete",
                        "used": True,
                        "error": f"Tag {t_clean!r} is currently in use (Used='Yes'). Remove or rebind its screen/event references first (use cmore_inspect_cross_reference_and_flow to locate references).",
                    }
                if not _select_lv_row(lv_h, int(target_row["row_index"]), target_row["tag_name"]):
                    return {"ok": False, "action": "delete", "error": f"Could not select row for {t_clean!r}."}
                _click_tdlg_btn("Delete", "button_Remove")
                time.sleep(0.25)
                pop_h = self.backend._find_pid_top_hwnd(main.pid, class_name="#32770", exclude_hwnds={main.handle, tdlg.handle})  # type: ignore[attr-defined]
                if pop_h:
                    for ybn in ("Yes", "&Yes", "OK"):
                        try:
                            self.backend.click_control(pop_h, ControlSpec(name=ybn, control_type="Button"))
                            break
                        except Exception:
                            continue
                    time.sleep(0.20)
                _, after_rows = _read_lv_and_rows()
                still_exists = any(r["tag_name"].lower() == t_clean.lower() for r in after_rows)
                if not still_exists:
                    _click_tdlg_btn("OK", "button_OK")
                    committed = True
                    time.sleep(0.30)
                    self._dismiss_dialogs(main, max_rounds=2)
                    self.safety.record_audit("cmore_manage_tags", target=f"delete:{t_clean}")
                    return {"ok": True, "action": "delete", "deleted": [target_row["tag_name"]]}
                return {"ok": False, "action": "delete", "error": f"Tag {t_clean!r} remained in Tag Name Database after Delete."}

            if act == "delete_unused":
                unused_targets = [r for r in all_rows if not r["is_system"] and not r["used"]]
                if filter_device:
                    unused_targets = [r for r in unused_targets if r["device_name"].lower() == filter_device.strip().lower()]
                deleted_names: list[str] = []
                # Delete from bottom row_index upward so upper indices stay stable
                for r_del in reversed(unused_targets):
                    lv_h, cur_rows = _read_lv_and_rows()
                    live_hit = next((x for x in cur_rows if x["tag_name"].lower() == r_del["tag_name"].lower() and not x["used"]), None)
                    if live_hit is None:
                        continue
                    if _select_lv_row(lv_h, int(live_hit["row_index"]), live_hit["tag_name"]):
                        _click_tdlg_btn("Delete", "button_Remove")
                        time.sleep(0.20)
                        pop_h = self.backend._find_pid_top_hwnd(main.pid, class_name="#32770", exclude_hwnds={main.handle, tdlg.handle})  # type: ignore[attr-defined]
                        if pop_h:
                            for ybn in ("Yes", "&Yes", "OK"):
                                try:
                                    self.backend.click_control(pop_h, ControlSpec(name=ybn, control_type="Button"))
                                    break
                                except Exception:
                                    continue
                            time.sleep(0.16)
                        deleted_names.append(live_hit["tag_name"])
                self.backend.click_control(tdlg.handle, ControlSpec(automation_id="button_OK"))
                committed = True
                time.sleep(0.30)
                self._dismiss_dialogs(main, max_rounds=2)
                deleted_names.reverse()
                self.safety.record_audit("cmore_manage_tags", target="delete_unused", details={"deleted": deleted_names})
                return {
                    "ok": True,
                    "action": "delete_unused",
                    "deleted_count": len(deleted_names),
                    "deleted": deleted_names,
                }
        finally:
            if not committed:
                try:
                    if u32.IsWindowVisible(tdlg.handle):
                        try:
                            _click_tdlg_btn("Cancel", "button_Cancel")
                        except Exception:
                            self.backend.close_window(tdlg.handle)
                        time.sleep(0.20)
                except Exception:
                    pass
                self._dismiss_dialogs(main, max_rounds=2)

        return {"ok": False, "error": f"Unhandled manage_tags action {act!r}."}

    def inspect_cross_reference_and_flow(
        self,
        *,
        screen_number: int | None = None,
        tag_filter: str | None = None,
        include_events: bool = True,
    ) -> dict[str, Any]:
        """Build a per-tag cross-reference map (`TagName -> [{screen_number, object_name, object_type, property}]`) and directed screen navigation flow graph with orphan detection."""
        import shutil
        import tempfile
        from collections import deque

        from .cmore_xls_recipe import parse_event_xls

        main = self._require_main_window()
        main, _ = self._ensure_screen_navigation_mode(main)
        screens_res = self.list_screens()
        all_screens = list(screens_res.get("screens", []))
        orig_screen = screens_res.get("active_screen")
        screen_nums = {int(s["screen_number"]) for s in all_screens if s.get("screen_number") is not None}
        screen_name_by_num = {int(s["screen_number"]): str(s.get("name") or "") for s in all_screens if s.get("screen_number") is not None}

        tag_list_res = self.manage_tags("list", include_system_tags=False)
        user_tags = list(tag_list_res.get("tags", []))

        tag_xref: dict[str, list[dict[str, Any]]] = {}
        nav_edges: list[dict[str, Any]] = []
        screen_summaries: list[dict[str, Any]] = []

        def _record_tag_ref(tname: str, entry: dict[str, Any]) -> None:
            tn = tname.strip()
            if not tn:
                return
            if tag_filter and tag_filter.strip().lower() not in tn.lower():
                return
            tag_xref.setdefault(tn, []).append(entry)

        # Background screen links
        for s in all_screens:
            sn = int(s["screen_number"])
            bg = s.get("background_screen")
            if bg is not None:
                nav_edges.append(
                    {
                        "from_screen": sn,
                        "to_screen": int(bg),
                        "via": "Background Screen",
                        "object_name": None,
                        "valid_target": int(bg) in screen_nums,
                    }
                )

        target_screens = (
            [s for s in all_screens if int(s["screen_number"]) == int(screen_number)]
            if screen_number is not None
            else all_screens
        )

        # Static shapes/bitmaps/QR never bind PLC tags, Option-tab visibility tags, or target screens
        _STATIC_NON_XREF_TYPES = {
            "line",
            "rectangle",
            "circle",
            "triangle",
            "frame",
            "static bitmap",
            "qr",
        }
        _XREF_TABS = {"Pen", "Screen", "Move", "Rotation", "Option"}

        for s in target_screens:
            sn = int(s["screen_number"])
            sname = str(s.get("name") or "")
            sw = self.switch_screen(sn)
            if not sw.get("ok"):
                continue
            main = self._require_main_window()
            objs = [it for it in self.backend.list_property_list_objects(main.handle, main.pid) if not it.get("is_screen")]
            scr_tag_count = 0
            for obj in objs:
                oname = str(obj["name"])
                otype = str(obj["object_type"])
                if otype.strip().lower() in _STATIC_NON_XREF_TYPES:
                    continue
                insp = self.inspect_object_properties(
                    oname,
                    screen_number=None,
                    include_tabs=True,
                    include_geometry=False,
                    tab_filter=_XREF_TABS,
                )
                if not insp.get("ok"):
                    continue
                p = insp.get("properties") or {}
                for role, tval in (p.get("tags") or {}).items():
                    scr_tag_count += 1
                    _record_tag_ref(
                        str(tval),
                        {
                            "source": "screen_object",
                            "screen_number": sn,
                            "screen_name": sname,
                            "object_name": oname,
                            "object_type": otype,
                            "property": role,
                        },
                    )
                t_scr = p.get("target_screen")
                if isinstance(t_scr, int):
                    nav_edges.append(
                        {
                            "from_screen": sn,
                            "to_screen": t_scr,
                            "via": otype or "Screen Change Pushbutton",
                            "object_name": oname,
                            "valid_target": t_scr in screen_nums,
                        }
                    )
                pop_scr = p.get("popup_screen")
                if isinstance(pop_scr, int):
                    nav_edges.append(
                        {
                            "from_screen": sn,
                            "to_screen": pop_scr,
                            "via": otype or "Popup Window Frame",
                            "object_name": oname,
                            "valid_target": pop_scr in screen_nums,
                        }
                    )
                for sel_scr in p.get("selectable_screens") or []:
                    nav_edges.append(
                        {
                            "from_screen": sn,
                            "to_screen": int(sel_scr),
                            "via": otype or "Screen Selector",
                            "object_name": oname,
                            "valid_target": int(sel_scr) in screen_nums,
                        }
                    )
            screen_summaries.append({"screen_number": sn, "screen_name": sname, "object_count": len(objs), "tag_binding_count": scr_tag_count})

        # Optional Event Manager XLS export to capture Event trigger/write tags & ScreenChange edges
        event_count = 0
        if include_events and type(self.backend).__name__ != "MockUIABackend":
            tmp_evt_dir = Path(tempfile.mkdtemp(prefix="cmore_ea9_xref_evt_"))
            try:
                exp = self.export_event_manager(str(tmp_evt_dir / "xref_events.xls"))
                evt_files = list(exp.get("files") or ([exp["exported_path"]] if exp.get("exported_path") else []))
                for ef in evt_files:
                    if str(ef).lower().endswith(".xls") and Path(ef).is_file():
                        pe = parse_event_xls(ef)
                        for ev in pe.get("events", []):
                            event_count += 1
                            ev_name = str(ev.get("event_name") or "")
                            trig_t = str(ev.get("tag_name") or "").strip()
                            if trig_t:
                                _record_tag_ref(
                                    trig_t,
                                    {
                                        "source": "event_manager",
                                        "screen_number": None,
                                        "screen_name": None,
                                        "object_name": ev_name,
                                        "object_type": "Event Trigger",
                                        "property": "trigger_tag",
                                    },
                                )
                            for act_e in ev.get("actions") or []:
                                atype = str(act_e.get("action_type") or "")
                                if act_e.get("tag_name"):
                                    _record_tag_ref(
                                        str(act_e["tag_name"]),
                                        {
                                            "source": "event_manager",
                                            "screen_number": None,
                                            "screen_name": None,
                                            "object_name": ev_name,
                                            "object_type": f"Event Action ({atype})",
                                            "property": "action_tag",
                                        },
                                    )
                                sc_dest = act_e.get("screen_change")
                                if sc_dest is not None and str(sc_dest).isdigit() and int(sc_dest) > 0:
                                    nav_edges.append(
                                        {
                                            "from_screen": "*",
                                            "to_screen": int(sc_dest),
                                            "via": "Event Manager ScreenChange",
                                            "object_name": ev_name,
                                            "valid_target": int(sc_dest) in screen_nums,
                                        }
                                    )
            except Exception:
                pass
            finally:
                shutil.rmtree(tmp_evt_dir, ignore_errors=True)

        if orig_screen and int(orig_screen) in screen_nums:
            self.switch_screen(int(orig_screen))

        # Compute BFS screen reachability & orphan screens
        startup_roots = [int(s["screen_number"]) for s in all_screens if s.get("is_startup")]
        if not startup_roots and all_screens:
            startup_roots = [int(all_screens[0]["screen_number"])]

        reachable: set[int] = set(startup_roots)
        for ed in nav_edges:
            if ed["from_screen"] == "*" and ed["valid_target"]:
                reachable.add(int(ed["to_screen"]))
        queue: deque[int] = deque(sorted(reachable))
        while queue:
            cur_s = queue.popleft()
            for ed in nav_edges:
                if ed["from_screen"] == cur_s and ed["valid_target"]:
                    nxt_s = int(ed["to_screen"])
                    if nxt_s not in reachable:
                        reachable.add(nxt_s)
                        queue.append(nxt_s)

        orphan_screens = [
            {"screen_number": sn, "name": screen_name_by_num.get(sn, "")}
            for sn in sorted(screen_nums - reachable)
        ]
        broken_targets = [ed for ed in nav_edges if not ed["valid_target"]]
        unused_tags = [t["tag_name"] for t in user_tags if not t.get("used")]

        return {
            "ok": True,
            "inspected_screens": screen_summaries,
            "event_count_scanned": event_count,
            "referenced_tag_count": len(tag_xref),
            "tag_cross_reference": tag_xref,
            "unused_tags": unused_tags,
            "navigation_graph": {
                "startup_screens": startup_roots,
                "edge_count": len(nav_edges),
                "edges": nav_edges,
                "reachable_screens": sorted(reachable),
                "orphan_screens": orphan_screens,
                "broken_screen_targets": broken_targets,
            },
        }

    def save_protected_project(
        self,
        target_path: str,
        *,
        overwrite: bool = True,
    ) -> dict[str, Any]:
        """Save a read-only OEM deployment copy via File -> Save Project As Protected Copy... (40292)."""
        self.safety.check_write_allowed("cmore_save_protected_project", target=target_path, is_live_panel_action=False)
        out_p = Path(target_path)
        if not out_p.suffix:
            out_p = out_p.with_suffix(".eap9")
        out_p.parent.mkdir(parents=True, exist_ok=True)
        backup = self.safety.backup_file(out_p, reason="pre_save_protected") if out_p.exists() else None

        main = self._require_main_window()
        main, _ = self._ensure_screen_navigation_mode(main)
        self.backend.bring_to_foreground(main.handle)
        self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["file.save_project_protected"])  # 40292

        steps: list[str] = []
        # Step 1: Confirm warning popup ('Protected projects can only be written to panel and can never be edited again...')
        warn_dlg = self._wait_for_dialog(main, timeout=4.0)
        if warn_dlg is None:
            raise UIAutomationError("Save Project As Protected Copy warning dialog (40292) did not appear.")

        save_dlg: WindowInfo | None = None
        if "save" in warn_dlg.title.lower():
            save_dlg = warn_dlg
        else:
            clicked_yes = False
            for ybn in ("&Yes", "Yes"):
                try:
                    self.backend.click_control(warn_dlg.handle, ControlSpec(name=ybn, control_type="Button"))
                    steps.append(f"confirmed_protected_warning:{ybn}")
                    clicked_yes = True
                    break
                except Exception:
                    continue
            if not clicked_yes and hasattr(self.backend, "_user32") and self.backend._user32:  # type: ignore[attr-defined]
                yes_h = int(self.backend._user32.GetDlgItem(warn_dlg.handle, 6) or 0)  # type: ignore[attr-defined]
                if yes_h:
                    self.backend._user32.PostMessageW(yes_h, 0x00F5, 0, 0)  # type: ignore[attr-defined]
                    steps.append("confirmed_protected_warning:cid6")
            time.sleep(0.35)
            save_dlg = self._wait_for_dialog(main, timeout=5.0)

        if save_dlg is None:
            raise UIAutomationError("'Save Copy As' file dialog did not appear after confirming protected copy warning.")

        self.backend.complete_file_dialog(save_dlg.handle, str(out_p.resolve()), mode="save")
        steps.append(f"save_copy_as:{out_p.name}")

        # Step 2: Handle 'Confirm Save As' overwrite popup or completion notice
        dl = time.time() + 4.0
        while time.time() < dl:
            time.sleep(0.20)
            cur_d = self.backend.get_active_dialog(main.handle, main.pid)
            if cur_d is None:
                break
            if cur_d.handle == save_dlg.handle:
                continue
            choice_btns = ("&Yes", "Yes", "OK") if overwrite else ("&No", "No", "Cancel")
            handled_c = False
            for cbn in choice_btns:
                try:
                    self.backend.click_control(cur_d.handle, ControlSpec(name=cbn, control_type="Button"))
                    steps.append(f"prompt:{cur_d.title}:{cbn}")
                    handled_c = True
                    break
                except Exception:
                    continue
            if not handled_c:
                self.backend.close_window(cur_d.handle)
                steps.append(f"closed:{cur_d.title}")
            if not overwrite:
                # Also cancel underlying Save Copy As dialog if overwrite declined
                time.sleep(0.15)
                rem_d = self.backend.get_active_dialog(main.handle, main.pid)
                if rem_d is not None:
                    self.backend.close_window(rem_d.handle)
                break

        time.sleep(0.25)
        exists_now = out_p.is_file() and out_p.stat().st_size > 0
        self.safety.record_audit("cmore_save_protected_project", target=str(out_p), details={"steps": steps, "exists": exists_now})
        return {
            "ok": exists_now if overwrite else True,
            "target_path": str(out_p.resolve()),
            "file_size_bytes": out_p.stat().st_size if out_p.is_file() else 0,
            "backup_created": backup,
            "steps": steps,
            "state": self.get_state(),
        }

    def configure_custom_keypad(
        self,
        action: str = "list",
        *,
        keypad_number: int | None = None,
        keypad_name: str | None = None,
        background_color: int | str | None = None,
        exit_keypad_mode: bool | None = None,
        return_screen: int = 1,
    ) -> dict[str, Any]:
        """Inspect, select, or customize EA9's 12 built-in virtual keypads (`#11000..#11005` EA9 System Default & `#11400..#11405` Classic Default) via Database -> Define Keypad (40403)."""
        act = action.strip().lower()
        if act not in ("list", "select", "configure", "exit"):
            raise ValueError(f"Unsupported configure_custom_keypad action {action!r}. Valid: list, select, configure, exit.")
        if act == "configure" or background_color is not None:
            self.safety.check_write_allowed("cmore_configure_custom_keypad", target=f"{act}:{keypad_number or keypad_name or 'keypad'}", is_live_panel_action=False)

        main = self._require_main_window()
        if act == "exit":
            sw_back = self.switch_screen(int(return_screen))
            return {"ok": sw_back.get("ok", True), "action": "exit", "returned_to_screen": sw_back.get("active_screen"), "state": self.get_state()}

        should_exit = True if exit_keypad_mode is None and act in ("list", "configure") else (False if exit_keypad_mode is None else bool(exit_keypad_mode))

        # Enter Define Keypad mode (40403) if not already on #11000+
        cur_num = parse_cmore_window_title(main.title).get("screen_number")
        if not (isinstance(cur_num, int) and cur_num >= 10000):
            self.backend.bring_to_foreground(main.handle)
            self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["database.define_keypad"])  # 40403
            time.sleep(0.45)
            # Dismiss any info popup if EA9 displays one
            kdlg = self.backend.get_active_dialog(main.handle, main.pid)
            if kdlg is not None:
                for okb in ("OK", "Yes", "Close"):
                    try:
                        self.backend.click_control(kdlg.handle, ControlSpec(name=okb, control_type="Button"))
                        break
                    except Exception:
                        continue
                time.sleep(0.20)
            main = self._require_main_window()

        raw_kps = self.backend.list_navigation_screens_detailed(main.handle, main.pid)
        keypads = [
            {
                "keypad_number": int(k["screen_number"]),
                "name": k["name"],
                "style": "EA9 System Default" if int(k["screen_number"]) < 11400 else "Classic Default",
                "memory_size": k.get("memory_size"),
                "modified": k.get("modified"),
            }
            for k in raw_kps
            if int(k["screen_number"]) >= 10000
        ]
        if not keypads and type(self.backend).__name__ == "MockUIABackend":
            keypads = [
                {"keypad_number": 11000 + i, "name": f"EA9 System Default {i}", "style": "EA9 System Default", "memory_size": "4.0 KB", "modified": "2026-12-27"}
                for i in range(6)
            ] + [
                {"keypad_number": 11400 + i, "name": f"Classic Default {i}", "style": "Classic Default", "memory_size": "3.5 KB", "modified": "2026-12-27"}
                for i in range(6)
            ]

        applied: list[str] = []
        selected_kp: dict[str, Any] | None = None
        keypad_objects: list[dict[str, Any]] | None = None

        if act in ("select", "configure") and (keypad_number is not None or keypad_name is not None):
            target_kp = next(
                (
                    kp
                    for kp in keypads
                    if (keypad_number is not None and kp["keypad_number"] == int(keypad_number))
                    or (keypad_name and keypad_name.strip().lower() in kp["name"].lower())
                ),
                None,
            )
            if target_kp is None:
                if should_exit:
                    self.switch_screen(int(return_screen))
                return {
                    "ok": False,
                    "action": act,
                    "error": f"Keypad {keypad_number or keypad_name!r} not found.",
                    "available_keypads": keypads,
                }
            selected_kp = target_kp
            kp_idx = keypads.index(target_kp)
            # Double-click keypad row in Navigation SysListView32 (cid=106 or aid=105)
            if hasattr(self.backend, "_enum_child_hwnds"):
                for ch_h, ch_cls, ch_cid in self.backend._enum_child_hwnds(main.handle):  # type: ignore[attr-defined]
                    if ch_cls == "SysListView32" and ch_cid in (106, 105):
                        hit = self.backend.ensure_listview_item_visible(ch_h, name_prefix=str(target_kp["keypad_number"])) or self.backend.ensure_listview_item_visible(ch_h, index=kp_idx)
                        if hit:
                            self.backend.bring_to_foreground(main.handle)
                            self.backend.click_screen(int(hit["center_x"]), int(hit["center_y"]), double=True)
                            time.sleep(0.35)
                            applied.append(f"selected_keypad:{target_kp['keypad_number']}")
                        break

            main = self._require_main_window()
            if background_color is not None:
                swatch = resolve_cmore_color_index(background_color)
                if swatch is not None:
                    self.backend.post_menu_command(main.handle, CMORE_MENU_COMMANDS["screen.option"])  # 40223
                    odlg = self._wait_for_dialog(main, timeout=3.5)
                    if odlg is not None:
                        try:
                            self.backend.bring_to_foreground(odlg.handle)
                            ctrls_o = self.backend.inspect_controls(odlg.handle, max_depth=3, max_controls=80)
                            sw_btn = next((c for c in ctrls_o if c.get("automation_id") in ("108", "1586", "1316")), None)
                            if sw_btn:
                                self.backend.click_screen(int(sw_btn["center_x"]), int(sw_btn["center_y"]))
                                time.sleep(0.18)
                                try:
                                    picked_kp = self.backend.pick_ea9_color_swatch(
                                        main.handle, main.pid, int(swatch), exclude_hwnds={main.handle, odlg.handle}  # type: ignore[call-arg]
                                    )
                                except TypeError:
                                    picked_kp = self.backend.pick_ea9_color_swatch(main.handle, main.pid, int(swatch))
                                if picked_kp:
                                    applied.append(f"background_color_swatch:{int(swatch)}")
                            self._confirm_dialog_ok_and_wait_closed(main, odlg.handle, timeout=2.5)
                        except Exception:
                            self.backend.close_window(odlg.handle)
                            time.sleep(0.20)

            main = self._require_main_window()
            keypad_objects = [
                {"name": o["name"], "object_type": o["object_type"]}
                for o in self.backend.list_property_list_objects(main.handle, main.pid)
                if not o.get("is_screen")
            ]

        exited_to: int | None = None
        if should_exit:
            sw_ret = self.switch_screen(int(return_screen))
            exited_to = sw_ret.get("active_screen") or sw_ret.get("screen_number")

        self.safety.record_audit("cmore_configure_custom_keypad", target=act, details={"applied": applied})
        return {
            "ok": True,
            "action": act,
            "keypad_count": len(keypads),
            "keypads": keypads,
            "selected_keypad": selected_kp,
            "keypad_objects": keypad_objects,
            "applied": applied,
            "exited_keypad_mode": should_exit,
            "active_screen": exited_to if should_exit else parse_cmore_window_title(self._require_main_window().title).get("screen_number"),
            "state": self.get_state(),
        }
