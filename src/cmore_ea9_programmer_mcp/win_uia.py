"""Windows 11 UI Automation (UIA) + Win32 + .NET WinForms engine for C-more Programming Software Ver 6.8 (EA9 Series).

Engineered from live EA-PGM.exe v6.81.0.0 4K@250% DPI probing and all V1.0-V5.1 EA7 lessons learned:
- Per-Monitor V2 DPI awareness (SetProcessDpiAwarenessContext(-4))
- Private WinDLL('user32') / WinDLL('kernel32') handles with explicit 64-bit argtypes & SendMessageTimeoutW
- Direct Win32 WM_COMMAND dispatch to EA-PGM.exe's MFC main frame (including direct 50001..50255 HMI object creation!)
- Enabled-leaf-first modal detection in get_active_dialog():
    * Excludes MicrosoftWindowsTooltip / tooltips_class32 / SysShadow / transient popups
    * Ignores EA9's untitled blank #32770 startup helper window (title == '' and 0 visible controls)
    * Excludes WS_CHILD docked panes (Property List aid=661, Navigation aid=102, Object List aid=5007)
    * Detects both Win32 #32770 modals and .NET WinForms (WindowsForms10.Window.*) dialogs/popups
- Non-blocking WinForms button activation (PostMessageW BM_CLICK / physical click_screen — never COM-blocking .invoke()!)
- Scoped WinForms ManagedPPG_EA*.dll object dialog configuration (excludes groupBox_General_Label descendants!)
- Unified 128-swatch 16x8 color picker for both WinForms object color popups and Screen Option 'Background Color'
- Sub-second 1-pixel Left, Top, Width, Height via EA9's docked WinForms Property List DataGridView ({F2}{HOME}+{END}<val>{ENTER})
- Unoccluded PrintWindow (PW_RENDERFULLCONTENT) screenshot capture with 250% HiDPI logical crop
"""

from __future__ import annotations

import abc
import ctypes
import gc
import io
import re
import subprocess
import sys
import time
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from .knowledge import resolve_cmore_color_index


class UIAutomationError(RuntimeError):
    """Raised when a Windows UI Automation / Win32 / WinForms interaction fails."""


class ElevationMismatchError(UIAutomationError):
    """Raised when EA-PGM.exe runs elevated (Admin) while the MCP server is unelevated."""


TRANSIENT_POPUP_CLASSES: set[str] = {
    "#32768",
    "tooltips_class32",
    "microsoftwindowstooltip",
    "thintwindow",
    "tooltip",
    "sysshadow",
    "ime",
    "msctfime ui",
    "internet explorer_hidden",
    "tapplication",
    "tputilwindow",
}


MODELESS_TOOL_WINDOW_TITLES: set[str] = {
    "property list",
    "property",
    "object layer list",
    "navigation",
    "object list",
    "parts list",
    "object help",
}


def _is_transient_class(class_name: str) -> bool:
    low = (class_name or "").strip().lower()
    return low in TRANSIENT_POPUP_CLASSES or "tooltip" in low or "hintwindow" in low


def escape_pywinauto_keys(text: str, *, multiline: bool = False) -> str:
    """Escape literal characters that pywinauto send_keys treats as modifiers, preserving spaces and optional '\\n'."""
    raw = str(text)
    if multiline:
        raw = raw.replace("\\r\\n", "\n").replace("\\n", "\n")
    norm = raw.replace("\r\n", "\n").replace("\r", "\n")
    special = {"+", "^", "%", "~", "(", ")", "{", "}"}
    out: list[str] = []
    for ch in norm:
        if ch == "\n":
            out.append("{ENTER}" if multiline else "{SPACE}")
        elif ch in special:
            out.append(f"{{{ch}}}")
        elif ch == " ":
            out.append("{SPACE}")
        else:
            out.append(ch)
    return "".join(out)


class _RECT(ctypes.Structure):
    _fields_ = [
        ("left", ctypes.c_long),
        ("top", ctypes.c_long),
        ("right", ctypes.c_long),
        ("bottom", ctypes.c_long),
    ]


@dataclass
class WindowInfo:
    """Metadata describing a discovered Windows process/window."""

    pid: int
    handle: int
    title: str
    class_name: str = ""
    process_name: str = ""
    is_visible: bool = True
    is_enabled: bool = True
    elevated: bool | None = None
    owner_handle: int = 0
    rect: dict[str, int] = field(default_factory=dict)

    def to_dict(self) -> dict[str, Any]:
        return {
            "pid": self.pid,
            "handle": self.handle,
            "title": self.title,
            "class_name": self.class_name,
            "process_name": self.process_name,
            "is_visible": self.is_visible,
            "is_enabled": self.is_enabled,
            "elevated": self.elevated,
            "owner_handle": self.owner_handle,
            "rect": dict(self.rect),
        }


@dataclass
class ControlSpec:
    """Flexible multi-strategy selector for locating a UIA/Win32/WinForms control."""

    name: str | None = None
    name_regex: str | None = None
    automation_id: str | None = None
    control_type: str | None = None
    class_name: str | None = None
    found_index: int = 0


def init_windows_dpi_awareness() -> None:
    """Enable Per-Monitor V2 DPI awareness on Windows 11 so UIA rects align with screen pixels."""
    if sys.platform != "win32":
        return
    try:
        ctypes.WinDLL("user32").SetProcessDpiAwarenessContext(ctypes.c_void_p(-4))
    except Exception:
        try:
            ctypes.WinDLL("shcore").SetProcessDpiAwareness(2)
        except Exception:
            pass


def is_pid_elevated(pid: int) -> bool | None:
    """Check whether another Windows process PID is running elevated (Admin)."""
    if sys.platform != "win32":
        return None
    PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
    TOKEN_QUERY = 0x0008
    TokenElevation = 20
    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
    advapi32 = ctypes.WinDLL("advapi32", use_last_error=True)
    h_proc = kernel32.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, False, int(pid))
    if not h_proc:
        return None
    try:
        h_tok = ctypes.c_void_p()
        if not advapi32.OpenProcessToken(h_proc, TOKEN_QUERY, ctypes.byref(h_tok)):
            return None
        try:
            elev = ctypes.c_uint32(0)
            ret_len = ctypes.c_uint32(0)
            if not advapi32.GetTokenInformation(
                h_tok, TokenElevation, ctypes.byref(elev), ctypes.sizeof(elev), ctypes.byref(ret_len)
            ):
                return None
            return bool(elev.value)
        finally:
            kernel32.CloseHandle(h_tok)
    finally:
        kernel32.CloseHandle(h_proc)


class UIABackend(abc.ABC):
    """Abstract UI Automation backend for C-more Programming Software Ver 6.8 (EA9 Series)."""

    @abc.abstractmethod
    def find_cmore_window(self) -> WindowInfo | None:
        """Locate the main EA-PGM.exe (Ver 6.8) MFC window."""

    @abc.abstractmethod
    def find_simulator_window(self) -> WindowInfo | None:
        """Locate a running C-more EA9 Simulator (EA-Run.exe) window."""

    @abc.abstractmethod
    def launch_process(self, exe_path: str, args: list[str] | None = None, wait_seconds: float = 3.0) -> int:
        """Launch a Windows executable and return its PID."""

    @abc.abstractmethod
    def maximize_window(self, handle: int) -> bool:
        """Maximize a window (ShowWindow SW_MAXIMIZE)."""

    @abc.abstractmethod
    def bring_to_foreground(self, handle: int) -> bool:
        """Bring a window to foreground so it is unoccluded."""

    @abc.abstractmethod
    def close_window(self, handle: int) -> bool:
        """Send WM_CLOSE to a window or dialog."""

    @abc.abstractmethod
    def post_menu_command(self, handle: int, command_id: int) -> bool:
        """Send WM_COMMAND to EA-PGM.exe main frame."""

    @abc.abstractmethod
    def send_keys(self, handle: int, keys: str, focus_first: bool = True) -> None:
        """Send keystrokes to a window."""

    @abc.abstractmethod
    def get_active_dialog(self, main_handle: int, pid: int) -> WindowInfo | None:
        """Detect the active enabled leaf modal dialog (ignoring tooltips, blank #32770 helper, and docked panes)."""

    @abc.abstractmethod
    def inspect_controls(
        self,
        handle: int,
        *,
        max_depth: int = 4,
        max_controls: int = 120,
        control_type_filter: str | None = None,
    ) -> list[dict[str, Any]]:
        """Inspect UIA controls inside a window or dialog."""

    @abc.abstractmethod
    def click_control(self, handle: int, spec: ControlSpec) -> dict[str, Any]:
        """Click a control matching ControlSpec (non-blocking for WinForms modals)."""

    @abc.abstractmethod
    def set_control_text(self, handle: int, spec: ControlSpec, text: str) -> dict[str, Any]:
        """Set text on an Edit/WinForms TextBox/ComboBox control matching ControlSpec."""

    @abc.abstractmethod
    def select_combo(
        self,
        handle: int,
        spec: ControlSpec,
        *,
        item_text: str | None = None,
        index: int | None = None,
    ) -> dict[str, Any]:
        """Deterministically select an item in a Win32 or WinForms ComboBox."""

    @abc.abstractmethod
    def set_tag_combo(self, handle: int, spec: ControlSpec, tag_name: str) -> dict[str, Any]:
        """Set a Tag Name in a WinForms/Win32 Tag ComboBox (CB_SETCURSEL fast-path or Edit click + type + TAB)."""

    @abc.abstractmethod
    def click_screen(self, x: int, y: int, *, double: bool = False, right: bool = False) -> None:
        """Click at physical screen coordinates (x, y)."""

    @abc.abstractmethod
    def drag_drop_screen(self, x1: int, y1: int, x2: int, y2: int) -> None:
        """Drag from (x1, y1) to (x2, y2) in physical screen coordinates."""

    @abc.abstractmethod
    def ensure_listview_item_visible(
        self,
        lv_handle: int,
        *,
        name: str | None = None,
        name_prefix: str | None = None,
        index: int | None = None,
    ) -> dict[str, Any] | None:
        """Scroll a SysListView32 item into view via LVM_ENSUREVISIBLE and return its physical center."""

    @abc.abstractmethod
    def complete_file_dialog(
        self,
        dialog_handle: int,
        file_path: str,
        *,
        mode: str = "open",
        timeout: float = 10.0,
    ) -> dict[str, Any]:
        """Complete a Windows 11 #32770 Open or Save As file dialog."""

    @abc.abstractmethod
    def complete_winforms_tag_export_dialog(
        self,
        dialog_handle: int,
        folder: str,
        filename_stem: str,
        *,
        fmt: str = "CSV",
        with_internal: bool = True,
        with_unused: bool = False,
    ) -> dict[str, Any]:
        """Automate C-more EA9 v6.8's WinForms 'Export Tag Name Database' dialog."""

    @abc.abstractmethod
    def complete_winforms_tag_import_dialog(
        self,
        dialog_handle: int,
        *,
        device_name: str | None = None,
        use_file_devices: bool = False,
    ) -> dict[str, Any]:
        """Automate C-more EA9 v6.8's WinForms 'Import Tag Name Database from Excel/CSV File' dialog."""

    @abc.abstractmethod
    def get_window_dpi_scale(self, handle: int) -> float:
        """Return monitor_dpi / window_dpi virtualization scale (e.g. 2.5 on 4K 250% for DPI-unaware EA-PGM.exe)."""

    @abc.abstractmethod
    def configure_ea9_object_dialog(self, dialog_handle: int, spec: dict[str, Any]) -> dict[str, Any]:
        """Deterministically populate General-tab fields on C-more EA9 v6.8 ManagedPPG_EA*.dll WinForms dialogs."""

    @abc.abstractmethod
    def set_grid_options(
        self,
        main_handle: int,
        *,
        snap_to_grid: bool | None = None,
        display_grid: bool | None = None,
    ) -> dict[str, Any]:
        """Idempotently set View -> Snap Objects to Grid (40194) and Display Grid (40193) via GetMenuState."""

    @abc.abstractmethod
    def pick_ea9_color_swatch(self, main_handle: int, pid: int, swatch_index: int) -> bool:
        """Select swatch 0..127 (16x8 grid) in an open EA9 WinForms color popup or 'Background Color' dialog."""

    @abc.abstractmethod
    def set_selected_object_geometry_via_property_list(
        self,
        main_handle: int,
        pid: int,
        *,
        left: int | None = None,
        top: int | None = None,
        width: int | None = None,
        height: int | None = None,
    ) -> dict[str, Any]:
        """Set exact 1-pixel Left, Top, Width, Height on the selected object via EA9's docked Property List (aid=661)."""

    @abc.abstractmethod
    def close_floating_property_panes(self, main_handle: int, pid: int) -> list[str]:
        """Close floating undocked 'Property List' / 'Property' windows if any cover Navigation."""

    @abc.abstractmethod
    def read_dialog_message_text(self, dialog_handle: int) -> str:
        """Read human-readable message text from a #32770 or WinForms error/warning modal."""

    @abc.abstractmethod
    def capture_screenshot(self, handle: int | None = None, output_path: str | None = None) -> bytes:
        """Capture unoccluded PNG screenshot bytes of a window (or full screen if handle is None)."""


@dataclass
class _HwndCtrl:
    """Lightweight Win32 child HWND snapshot enumerated in <0.5 ms via EnumChildWindows."""

    hwnd: int
    class_name: str
    ctrl_id: int
    text: str
    enabled: bool
    rect: _RECT


class WindowsUIABackend(UIABackend):
    """Production Windows 11 UIA + Win32 + WinForms implementation for C-more EA9 Ver 6.8."""

    WM_CLOSE = 0x0010
    WM_SETTEXT = 0x000C
    WM_GETTEXT = 0x000D
    WM_GETTEXTLENGTH = 0x000E
    WM_COMMAND = 0x0111
    WM_INITMENUPOPUP = 0x0117
    BM_GETCHECK = 0x00F0
    BM_CLICK = 0x00F5
    MF_CHECKED = 0x0008
    GWL_STYLE = -16
    WS_CHILD = 0x40000000
    LVM_GETITEMCOUNT = 0x1004
    LVM_ENSUREVISIBLE = 0x1013
    CB_GETCURSEL = 0x0147
    CB_GETCOUNT = 0x0146
    CB_GETLBTEXT = 0x0148
    CB_GETLBTEXTLEN = 0x0149
    CB_FINDSTRING = 0x014C
    CB_SETCURSEL = 0x014E
    CB_FINDSTRINGEXACT = 0x0158
    CBN_SELCHANGE = 1
    SW_RESTORE = 9
    SW_MAXIMIZE = 3
    SMTO_ABORTIFHUNG = 0x0002
    PW_RENDERFULLCONTENT = 0x00000002

    def __init__(self, timeout_seconds: float = 15.0) -> None:
        self.timeout_seconds = timeout_seconds
        init_windows_dpi_awareness()
        self._user32 = ctypes.WinDLL("user32", use_last_error=True) if sys.platform == "win32" else None
        self._kernel32 = ctypes.WinDLL("kernel32", use_last_error=True) if sys.platform == "win32" else None
        try:
            self._shcore = ctypes.WinDLL("shcore", use_last_error=True) if sys.platform == "win32" else None
        except Exception:
            self._shcore = None
        self._pid_elevated_cache: dict[int, bool | None] = {}

    def get_window_dpi_scale(self, handle: int) -> float:
        """Compute physical-to-logical DWM scale (e.g. 240 / 96 = 2.5 on 4K 250% DPI)."""
        if sys.platform != "win32" or not self._user32 or not handle:
            return 1.0
        try:
            win_dpi = int(self._user32.GetDpiForWindow(int(handle)) or 96)
            mon_dpi = win_dpi
            if self._shcore:
                hmon = self._user32.MonitorFromWindow(int(handle), 2)
                dx = ctypes.c_uint(0)
                dy = ctypes.c_uint(0)
                if hmon and self._shcore.GetDpiForMonitor(hmon, 0, ctypes.byref(dx), ctypes.byref(dy)) == 0:
                    if dx.value > 0:
                        mon_dpi = int(dx.value)
            if mon_dpi <= 0 or win_dpi <= 0:
                return 1.0
            scale = float(mon_dpi) / float(win_dpi)
            return scale if scale >= 1.0 else 1.0
        except Exception:
            return 1.0

    def _send_msg_timeout(self, hwnd: int, msg: int, wparam: int, lparam: int | str, timeout_ms: int = 3000) -> int:
        if not self._user32:
            return 0
        res = ctypes.c_size_t(0)
        if isinstance(lparam, str):
            buf = ctypes.create_unicode_buffer(lparam)
            lp = ctypes.addressof(buf)
        else:
            lp = int(lparam)
        wp_mask = (1 << (ctypes.sizeof(ctypes.c_size_t) * 8)) - 1
        ok = self._user32.SendMessageTimeoutW(
            ctypes.c_void_p(int(hwnd)),
            ctypes.c_uint(int(msg)),
            ctypes.c_size_t(int(wparam) & wp_mask),
            ctypes.c_size_t(int(lp) & wp_mask),
            ctypes.c_uint(self.SMTO_ABORTIFHUNG),
            ctypes.c_uint(int(timeout_ms)),
            ctypes.byref(res),
        )
        if not ok:
            return -1
        val = int(res.value)
        # Convert 32-bit/64-bit unsigned -1 (CB_ERR / LB_ERR = 0xFFFFFFFF or 0xFFFFFFFFFFFFFFFF) to signed -1!
        if val in (0xFFFFFFFF, 0xFFFFFFFFFFFFFFFF):
            return -1
        return val

    def _get_desktop(self):
        from pywinauto import Desktop
        return Desktop(backend="uia")

    def _window_from_handle(self, handle: int):
        from pywinauto.controls.uiawrapper import UIAWrapper
        from pywinauto.uia_element_info import UIAElementInfo
        return UIAWrapper(UIAElementInfo(handle_or_elem=int(handle)))

    def _window_info_from_wrapper(self, w, process_name: str = "") -> WindowInfo:
        r = w.rectangle()
        pid = int(w.process_id())
        owner = 0
        if self._user32 and w.handle:
            try:
                owner = int(self._user32.GetWindow(int(w.handle), 4))
            except Exception:
                owner = 0
        return WindowInfo(
            pid=pid,
            handle=int(w.handle),
            title=str(w.window_text() or ""),
            class_name=str(w.class_name() or ""),
            process_name=process_name,
            is_visible=bool(w.is_visible()),
            is_enabled=bool(w.is_enabled()),
            elevated=is_pid_elevated(pid),
            owner_handle=owner,
            rect={"left": r.left, "top": r.top, "right": r.right, "bottom": r.bottom},
        )

    def _find_pids_by_exe(self, exe_name: str) -> set[int]:
        if sys.platform != "win32":
            return set()
        try:
            out = subprocess.check_output(
                ["tasklist", "/FI", f"IMAGENAME eq {exe_name}", "/FO", "CSV", "/NH"],
                text=True,
                stderr=subprocess.DEVNULL,
                timeout=5,
            )
            pids: set[int] = set()
            for line in out.splitlines():
                parts = [p.strip().strip('"') for p in line.split(",")]
                if len(parts) >= 2 and parts[0].lower() == exe_name.lower():
                    try:
                        pids.add(int(parts[1]))
                    except ValueError:
                        pass
            return pids
        except Exception:
            return set()

    def _enum_child_hwnds(self, parent_hwnd: int) -> list[tuple[int, str, int]]:
        """Enumerate Win32 child HWNDs returning [(hwnd, class_name, ctrl_id)]."""
        if not self._user32:
            return []
        found: list[tuple[int, str, int]] = []
        WNDENUMPROC = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)

        def _cb(hwnd: int, _lparam: int) -> bool:
            cls_buf = ctypes.create_unicode_buffer(128)
            self._user32.GetClassNameW(hwnd, cls_buf, 128)
            cid = int(self._user32.GetDlgCtrlID(hwnd))
            found.append((int(hwnd), cls_buf.value, cid))
            return True

        self._user32.EnumChildWindows(int(parent_hwnd), WNDENUMPROC(_cb), 0)
        return found

    def _window_info_from_hwnd(self, hwnd: int, *, pid: int | None = None, process_name: str = "EA-PGM.exe") -> WindowInfo:
        """Build WindowInfo directly from Win32 HWND in <0.05 ms."""
        h = int(hwnd)
        if not self._user32:
            return WindowInfo(pid=pid or 0, handle=h, title="", class_name="", process_name=process_name)
        if pid is None:
            wpid = ctypes.c_ulong(0)
            self._user32.GetWindowThreadProcessId(h, ctypes.byref(wpid))
            pid = int(wpid.value)
        cbuf = ctypes.create_unicode_buffer(128)
        self._user32.GetClassNameW(h, cbuf, 128)
        tbuf = ctypes.create_unicode_buffer(512)
        self._user32.GetWindowTextW(h, tbuf, 512)
        rc = _RECT()
        self._user32.GetWindowRect(h, ctypes.byref(rc))
        owner = int(self._user32.GetWindow(h, 4) or 0)
        if pid not in self._pid_elevated_cache:
            self._pid_elevated_cache[pid] = is_pid_elevated(pid)
        return WindowInfo(
            pid=pid,
            handle=h,
            title=tbuf.value,
            class_name=cbuf.value,
            process_name=process_name,
            is_visible=bool(self._user32.IsWindowVisible(h)),
            is_enabled=bool(self._user32.IsWindowEnabled(h)),
            elevated=self._pid_elevated_cache[pid],
            owner_handle=owner,
            rect={"left": rc.left, "top": rc.top, "right": rc.right, "bottom": rc.bottom},
        )

    def _enum_hwnd_controls(self, parent_hwnd: int, *, visible_only: bool = True) -> list[_HwndCtrl]:
        """Enumerate child HWNDs with class, text, enabled state, and screen rect in <0.5 ms."""
        if not self._user32 or not parent_hwnd:
            return []
        out: list[_HwndCtrl] = []
        WNDENUMPROC = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)

        def _cb(hwnd: int, _lp: int) -> bool:
            h = int(hwnd)
            if visible_only and not self._user32.IsWindowVisible(h):
                return True
            cbuf = ctypes.create_unicode_buffer(128)
            self._user32.GetClassNameW(h, cbuf, 128)
            txt = self._get_hwnd_text(h)
            cid = int(self._user32.GetDlgCtrlID(h))
            en = bool(self._user32.IsWindowEnabled(h))
            rc = _RECT()
            self._user32.GetWindowRect(h, ctypes.byref(rc))
            out.append(_HwndCtrl(hwnd=h, class_name=cbuf.value, ctrl_id=cid, text=txt, enabled=en, rect=rc))
            return True

        self._user32.EnumChildWindows(int(parent_hwnd), WNDENUMPROC(_cb), 0)
        return out

    def _get_hwnd_text(self, hwnd: int) -> str:
        if not self._user32 or not hwnd:
            return ""
        tlen = self._send_msg_timeout(int(hwnd), self.WM_GETTEXTLENGTH, 0, 0)
        if tlen > 0:
            buf = ctypes.create_unicode_buffer(tlen + 4)
            self._send_msg_timeout(int(hwnd), self.WM_GETTEXT, tlen + 2, ctypes.addressof(buf))
            if buf.value:
                return buf.value
        tbuf = ctypes.create_unicode_buffer(256)
        self._user32.GetWindowTextW(int(hwnd), tbuf, 256)
        return tbuf.value

    def find_cmore_window(self) -> WindowInfo | None:
        """Locate EA-PGM.exe Ver 6.8 main MFC window (never mistaking an EA7 Ver2.x window if both run)."""
        if self._user32:
            ver6_matches: list[int] = []
            generic_matches: list[int] = []
            WNDENUMPROC = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)

            def _fast_cb(hwnd: int, _lp: int) -> bool:
                h = int(hwnd)
                if not self._user32.IsWindowVisible(h):
                    return True
                tbuf = ctypes.create_unicode_buffer(512)
                self._user32.GetWindowTextW(h, tbuf, 512)
                ttl = tbuf.value
                if "C-more" not in ttl:
                    return True
                # Never grab an EA7 Ver2.x instance!
                if "(Ver2." in ttl:
                    return True
                cbuf = ctypes.create_unicode_buffer(128)
                self._user32.GetClassNameW(h, cbuf, 128)
                cls = cbuf.value
                if _is_transient_class(cls) or not cls.startswith("Afx:"):
                    return True
                rc = _RECT()
                self._user32.GetWindowRect(h, ctypes.byref(rc))
                if (rc.right - rc.left) > 200 and (rc.bottom - rc.top) > 200:
                    if "(Ver6" in ttl or "C-more Programming Software" in ttl:
                        ver6_matches.append(h)
                    elif ttl.strip() == "C-more":
                        generic_matches.append(h)
                return True

            self._user32.EnumWindows(WNDENUMPROC(_fast_cb), 0)
            if ver6_matches:
                return self._window_info_from_hwnd(ver6_matches[0], process_name="EA-PGM.exe")
            if generic_matches:
                return self._window_info_from_hwnd(generic_matches[0], process_name="EA-PGM.exe")

        pids = self._find_pids_by_exe("EA-PGM.exe")
        if not pids or not self._user32:
            return None
        matched_pid: list[tuple[int, int]] = []
        WNDENUMPROC = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)

        def _pid_cb(hwnd: int, _lp: int) -> bool:
            h = int(hwnd)
            if not self._user32.IsWindowVisible(h):
                return True
            wpid = ctypes.c_ulong(0)
            self._user32.GetWindowThreadProcessId(h, ctypes.byref(wpid))
            if int(wpid.value) not in pids:
                return True
            cbuf = ctypes.create_unicode_buffer(128)
            self._user32.GetClassNameW(h, cbuf, 128)
            if _is_transient_class(cbuf.value) or not cbuf.value.startswith("Afx:"):
                return True
            tbuf = ctypes.create_unicode_buffer(512)
            self._user32.GetWindowTextW(h, tbuf, 512)
            if "(Ver2." in tbuf.value:
                return True
            rc = _RECT()
            self._user32.GetWindowRect(h, ctypes.byref(rc))
            if (rc.right - rc.left) > 200 and (rc.bottom - rc.top) > 200:
                matched_pid.append((h, int(wpid.value)))
                return False
            return True

        self._user32.EnumWindows(WNDENUMPROC(_pid_cb), 0)
        if matched_pid:
            return self._window_info_from_hwnd(matched_pid[0][0], pid=matched_pid[0][1], process_name="EA-PGM.exe")
        return None

    def find_simulator_window(self) -> WindowInfo | None:
        """Locate the primary C-more EA9 Simulator touch display window ('EA9-Run'), falling back to control dialog only if display is absent."""
        wins = self.find_simulator_windows()
        if wins.get("display") is not None:
            return wins["display"]
        if wins.get("control") is not None:
            return wins["control"]
        return None

    def tile_simulator_windows(self) -> dict[str, Any]:
        """Position EA-Run.exe's floating #32770 'Simulation' Tag/Screen controller non-overlapping beside 'EA9-Run' display."""
        wins = self.find_simulator_windows()
        disp = wins.get("display")
        ctrl_w = wins.get("control")
        if not self._user32 or disp is None or ctrl_w is None:
            return {"tiled": False}
        dr = disp.rect
        cr = ctrl_w.rect
        dw = max(200, dr["right"] - dr["left"])
        dh = max(200, dr["bottom"] - dr["top"])
        cw = max(100, cr["right"] - cr["left"])
        ch = max(100, cr["bottom"] - cr["top"])
        overlaps = not (
            cr["right"] <= dr["left"]
            or cr["left"] >= dr["right"]
            or cr["bottom"] <= dr["top"]
            or cr["top"] >= dr["bottom"]
        )
        if not overlaps:
            return {"tiled": False, "already_non_overlapping": True}
        screen_w = int(self._user32.GetSystemMetrics(0) or 1920)
        new_y = max(0, dr["top"])
        if dr["right"] + 16 + cw <= screen_w:
            new_x = dr["right"] + 16
            self._user32.SetWindowPos(int(ctrl_w.handle), 0, int(new_x), int(new_y), int(cw), int(ch), 0x0015)
            return {"tiled": True, "control_xy": [int(new_x), int(new_y)]}
        if dr["left"] - cw - 16 >= 0:
            new_x = dr["left"] - cw - 16
            self._user32.SetWindowPos(int(ctrl_w.handle), 0, int(new_x), int(new_y), int(cw), int(ch), 0x0015)
            return {"tiled": True, "control_xy": [int(new_x), int(new_y)]}
        # On 4K 250% DPI where centered EA9-Run + Simulation exceed remaining side margin, shift EA9-Run left and place Simulation on its right!
        disp_x = 12
        disp_y = max(0, dr["top"])
        fit_dw = min(dw, max(400, screen_w - cw - 36))
        self._user32.SetWindowPos(int(disp.handle), 0, int(disp_x), int(disp_y), int(fit_dw), int(dh), 0x0014)
        new_x = disp_x + fit_dw + 12
        self._user32.SetWindowPos(int(ctrl_w.handle), 0, int(new_x), int(new_y), int(cw), int(ch), 0x0015)
        return {"tiled": True, "display_xy": [int(disp_x), int(disp_y)], "control_xy": [int(new_x), int(new_y)]}

    def launch_process(self, exe_path: str, args: list[str] | None = None, wait_seconds: float = 3.0) -> int:
        cmd = [str(exe_path)] + list(args or [])
        cflags = getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0)
        proc = subprocess.Popen(cmd, cwd=str(Path(exe_path).parent), creationflags=cflags)
        if wait_seconds > 0:
            time.sleep(wait_seconds)
        return int(proc.pid)

    def maximize_window(self, handle: int) -> bool:
        if not self._user32 or not handle:
            return False
        return bool(self._user32.ShowWindow(int(handle), self.SW_MAXIMIZE))

    def bring_to_foreground(self, handle: int) -> bool:
        if not self._user32 or not handle:
            return False
        hwnd = int(handle)
        try:
            if self._user32.IsIconic(hwnd):
                self._user32.ShowWindow(hwnd, self.SW_RESTORE)
            if int(self._user32.GetForegroundWindow() or 0) == hwnd:
                return True
            fg = self._user32.GetForegroundWindow()
            cur_tid = self._kernel32.GetCurrentThreadId() if self._kernel32 else 0
            fg_tid = self._user32.GetWindowThreadProcessId(fg, None) if fg else 0
            attached = False
            if fg_tid and cur_tid and fg_tid != cur_tid:
                attached = bool(self._user32.AttachThreadInput(cur_tid, fg_tid, True))
            try:
                self._user32.BringWindowToTop(hwnd)
                self._user32.SetForegroundWindow(hwnd)
            finally:
                if attached:
                    self._user32.AttachThreadInput(cur_tid, fg_tid, False)
            # Windows 11 background-process SetForegroundWindow lock fallback:
            # pressing a dummy Alt (VK_MENU=0x12) keyup/keydown unlocks SetForegroundWindow for our input thread!
            if int(self._user32.GetForegroundWindow() or 0) != hwnd:
                self._user32.keybd_event(0x12, 0, 0, 0)       # ALT down
                self._user32.keybd_event(0x12, 0, 0x0002, 0)  # ALT up
                self._user32.BringWindowToTop(hwnd)
                self._user32.SetForegroundWindow(hwnd)
            return int(self._user32.GetForegroundWindow() or 0) == hwnd
        except Exception:
            return False

    def close_window(self, handle: int) -> bool:
        if not self._user32 or not handle:
            return False
        return bool(self._user32.PostMessageW(int(handle), self.WM_CLOSE, 0, 0))

    def post_menu_command(self, handle: int, command_id: int) -> bool:
        if not self._user32:
            raise UIAutomationError("Win32 user32 not available on this platform.")
        return bool(self._user32.PostMessageW(int(handle), self.WM_COMMAND, int(command_id), 0))

    def send_keys(self, handle: int, keys: str, focus_first: bool = True) -> None:
        from pywinauto.keyboard import send_keys as pwa_send_keys
        if focus_first:
            self.bring_to_foreground(handle)
            try:
                self._window_from_handle(handle).set_focus()
            except Exception:
                pass
            time.sleep(0.12)
        pwa_send_keys(keys, pause=0.03, with_spaces=True)

    def get_active_dialog(self, main_handle: int, pid: int) -> WindowInfo | None:
        """Return the active enabled leaf modal dialog in <0.5 ms (Win32 #32770 + EA9 .NET WinForms modals)."""
        if not self._user32:
            return None
        seen_hwnds: set[int] = {int(main_handle)}
        candidates: list[tuple[int, WindowInfo]] = []

        def _consider_hwnd(h: int, base_priority: int, *, must_be_top_level: bool = False) -> None:
            if not h or h in seen_hwnds or not self._user32.IsWindowVisible(h):
                return
            style = int(self._user32.GetWindowLongW(h, self.GWL_STYLE))
            if style & self.WS_CHILD:
                return
            # Exclude any HWND hosted inside a docked pane of main_handle (e.g. WinForms Property List host HWND at (0,1210,625,1998))!
            # Only allow an owned popup window whose parent_h != main_handle when parent_h is CURRENTLY DISABLED (meaning `h` is an active nested modal dialog such as '#32770' 'Import Recipe Sheet' blocking 'Recipe Database')!
            parent_h = int(self._user32.GetParent(h) or 0)
            if parent_h and parent_h != int(main_handle):
                p_style = int(self._user32.GetWindowLongW(parent_h, self.GWL_STYLE))
                if p_style & self.WS_CHILD:
                    return
                if self._user32.IsWindowEnabled(parent_h):
                    return
            if must_be_top_level and parent_h != 0:
                return
            cbuf = ctypes.create_unicode_buffer(128)
            self._user32.GetClassNameW(h, cbuf, 128)
            cls = cbuf.value
            if _is_transient_class(cls) or cls.startswith("Afx:"):
                return
            tbuf = ctypes.create_unicode_buffer(512)
            self._user32.GetWindowTextW(h, tbuf, 512)
            ttl = tbuf.value
            if ttl.strip().lower() in MODELESS_TOOL_WINDOW_TITLES:
                return
            # EA9 v6.8 spawns a persistent untitled #32770 splash/helper window at startup (title == '', only Static copyright text).
            # Real modal dialogs ALWAYS have a window title OR interactive child controls (Button/Edit/ComboBox)!
            if cls == "#32770" and not ttl.strip():
                vis_children = self._enum_hwnd_controls(h, visible_only=True)
                has_interactive = any(
                    c.class_name.lower() in ("button", "edit", "combobox", "syslistview32")
                    for c in vis_children
                )
                if not has_interactive:
                    return
            # Untitled WinForms windows inside main_handle are hosted dock panels, never standalone modals
            if cls.startswith("WindowsForms10.") and not ttl.strip() and parent_h != 0:
                return
            rc = _RECT()
            if not self._user32.GetWindowRect(h, ctypes.byref(rc)):
                return
            rw = rc.right - rc.left
            rh = rc.bottom - rc.top
            if rw < 40 or rh < 20:
                return
            seen_hwnds.add(h)
            is_en = bool(self._user32.IsWindowEnabled(h))
            owner = int(self._user32.GetWindow(h, 4) or 0)
            if int(pid) not in self._pid_elevated_cache:
                self._pid_elevated_cache[int(pid)] = is_pid_elevated(int(pid))
            info = WindowInfo(
                pid=int(pid),
                handle=h,
                title=ttl,
                class_name=cls,
                process_name="EA-PGM.exe",
                is_visible=True,
                is_enabled=is_en,
                elevated=self._pid_elevated_cache[int(pid)],
                owner_handle=owner,
                rect={"left": rc.left, "top": rc.top, "right": rc.right, "bottom": rc.bottom},
            )
            score = base_priority
            if is_en:
                score += 100
            if cls == "#32770":
                score += 25
            elif "Tag Name - Add" in ttl:
                score += 22
            candidates.append((score, info))

        z_idx = [0]
        WNDENUMPROC = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)

        def _top_cb(hwnd: int, _lp: int) -> bool:
            h = int(hwnd)
            if h == int(main_handle) or not self._user32.IsWindowVisible(h):
                return True
            wpid = ctypes.c_ulong(0)
            self._user32.GetWindowThreadProcessId(h, ctypes.byref(wpid))
            if int(wpid.value) != int(pid):
                return True
            idx = z_idx[0]
            z_idx[0] += 1
            _consider_hwnd(h, base_priority=50 - min(idx, 40))
            return True

        self._user32.EnumWindows(WNDENUMPROC(_top_cb), 0)

        if main_handle:
            for ch_hwnd, ch_cls, _cid in self._enum_child_hwnds(int(main_handle)):
                if ch_cls == "#32770" or ch_cls.startswith("Tfrm"):
                    _consider_hwnd(ch_hwnd, base_priority=65)

        if not candidates:
            return None

        enabled = [pair for pair in candidates if pair[1].is_enabled]
        pool = enabled if enabled else candidates
        pool.sort(key=lambda pair: pair[0], reverse=True)
        return pool[0][1]

    def inspect_controls(
        self,
        handle: int,
        *,
        max_depth: int = 4,
        max_controls: int = 120,
        control_type_filter: str | None = None,
    ) -> list[dict[str, Any]]:
        root = self._window_from_handle(handle)
        rr = root.rectangle()
        results: list[dict[str, Any]] = []

        def _walk(node, depth: int) -> None:
            if depth > max_depth or len(results) >= max_controls:
                return
            try:
                children = node.children()
            except Exception:
                return
            for c in children:
                if len(results) >= max_controls:
                    return
                try:
                    ct = str(c.element_info.control_type or "")
                    aid = str(c.element_info.automation_id or "")
                    cls = str(c.class_name() or "")
                    name = str(c.window_text() or "")
                    if not control_type_filter or ct.lower() == control_type_filter.lower():
                        r = c.rectangle()
                        cx = (r.left + r.right) // 2
                        cy = (r.top + r.bottom) // 2
                        results.append(
                            {
                                "depth": depth,
                                "control_type": ct,
                                "name": name,
                                "automation_id": aid,
                                "class_name": cls,
                                "handle": int(c.handle) if c.handle else 0,
                                "is_visible": bool(c.is_visible()),
                                "is_enabled": bool(c.is_enabled()),
                                "center_x": cx,
                                "center_y": cy,
                                "rel_center_x": cx - rr.left,
                                "rel_center_y": cy - rr.top,
                                "rect": {"left": r.left, "top": r.top, "right": r.right, "bottom": r.bottom},
                            }
                        )
                    _walk(c, depth + 1)
                except Exception:
                    continue

        _walk(root, 1)
        del root
        gc.collect()
        return results

    def _resolve_control(self, handle: int, spec: ControlSpec):
        root = self._window_from_handle(handle)
        matches = []
        name_re = re.compile(spec.name_regex, re.IGNORECASE) if spec.name_regex else None

        for d in root.descendants():
            try:
                ct = str(d.element_info.control_type or "")
                aid = str(d.element_info.automation_id or "")
                cls = str(d.class_name() or "")
                name = str(d.window_text() or "")
                if aid == "DropDown" and spec.automation_id != "DropDown":
                    continue
                if spec.control_type and ct.lower() != spec.control_type.lower():
                    continue
                if spec.automation_id and aid != spec.automation_id:
                    continue
                if spec.class_name and cls.lower() != spec.class_name.lower():
                    continue
                if spec.name is not None and name.strip().lower() != spec.name.strip().lower():
                    continue
                if name_re and not name_re.search(name):
                    continue
                if not d.is_visible():
                    continue
                matches.append(d)
            except Exception:
                continue

        if not matches:
            raise UIAutomationError(f"Control not found matching {spec!r} in hwnd={handle}")
        idx = min(max(0, spec.found_index), len(matches) - 1)
        return matches[idx]

    @staticmethod
    def _is_button_class(cls: str) -> bool:
        low = (cls or "").lower()
        return low in ("button", "tbutton", "tbitbtn") or ".button." in low

    def click_control(self, handle: int, spec: ControlSpec) -> dict[str, Any]:
        """Click a Win32 or WinForms control without blocking on modal COM Invoke()!"""
        if (
            self._user32
            and (spec.control_type is None or spec.control_type.lower() == "button")
            and (spec.name is not None or spec.automation_id is not None)
            and spec.name_regex is None
        ):
            want_name = spec.name.strip().lower().replace("&", "") if spec.name is not None else None
            matches: list[_HwndCtrl] = []
            for c in self._enum_hwnd_controls(handle, visible_only=True):
                if not self._is_button_class(c.class_name):
                    continue
                if spec.class_name and c.class_name.lower() != spec.class_name.lower():
                    continue
                if spec.automation_id and str(c.ctrl_id) != spec.automation_id:
                    continue
                if want_name is not None:
                    cname = c.text.strip().lower().replace("&", "")
                    if cname != want_name:
                        continue
                matches.append(c)
            if matches:
                chosen = matches[min(max(0, spec.found_index), len(matches) - 1)]
                if ".button." in chosen.class_name.lower():
                    self.bring_to_foreground(handle)
                    cx = (chosen.rect.left + chosen.rect.right) // 2
                    cy = (chosen.rect.top + chosen.rect.bottom) // 2
                    self.click_screen(cx, cy)
                    method = "winforms_screen_click"
                else:
                    self._user32.PostMessageW(int(chosen.hwnd), self.BM_CLICK, 0, 0)
                    method = "win32_bm_click"
                return {
                    "clicked": True,
                    "method": method,
                    "name": chosen.text,
                    "control_type": "Button",
                    "automation_id": str(chosen.ctrl_id),
                }

        ctrl = self._resolve_control(handle, spec)
        cls = str(ctrl.class_name() or "")
        parent_cls = self._window_info_from_hwnd(handle).class_name if self._user32 else ""
        # CRITICAL EA9 FIX: NEVER call ctrl.invoke() on WinForms controls — Invoke() blocks synchronously
        # across COM for 60s or silently no-ops on WinForms Close buttons!
        if "windowsforms" in cls.lower() or "windowsforms" in parent_cls.lower():
            self.bring_to_foreground(handle)
            r = ctrl.rectangle()
            self.click_screen((r.left + r.right) // 2, (r.top + r.bottom) // 2)
            method = "winforms_uia_screen_click"
        else:
            try:
                ctrl.invoke()
                method = "invoke"
            except Exception:
                r = ctrl.rectangle()
                self.bring_to_foreground(handle)
                self.click_screen((r.left + r.right) // 2, (r.top + r.bottom) // 2)
                method = "screen_click"
        return {
            "clicked": True,
            "method": method,
            "name": str(ctrl.window_text() or ""),
            "control_type": str(ctrl.element_info.control_type or ""),
            "automation_id": str(ctrl.element_info.automation_id or ""),
        }

    def set_control_text(self, handle: int, spec: ControlSpec, text: str) -> dict[str, Any]:
        ctrl = self._resolve_control(handle, spec)
        cls = str(ctrl.class_name() or "").lower()
        ct = str(ctrl.element_info.control_type or "").lower()
        if "combobox" in cls or ct == "combobox":
            return self.set_tag_combo(handle, spec, text)
        try:
            ctrl.set_edit_text(text)
            method = "set_edit_text"
        except Exception:
            ch = int(ctrl.handle or 0)
            if ch and self._user32:
                self._send_msg_timeout(ch, self.WM_SETTEXT, 0, text)
                method = "wm_settext"
            else:
                self.bring_to_foreground(handle)
                r = ctrl.rectangle()
                self.click_screen((r.left + r.right) // 2, (r.top + r.bottom) // 2)
                time.sleep(0.08)
                from pywinauto.keyboard import send_keys as pwa_send_keys
                pwa_send_keys("{HOME}+{END}{BACKSPACE}" + escape_pywinauto_keys(text), pause=0.02)
                method = "click_and_keys"
        return {
            "set": True,
            "method": method,
            "text": text,
            "automation_id": str(ctrl.element_info.automation_id or ""),
        }

    def _select_combo_hwnd_text(self, cb_hwnd: int, item_text: str) -> int:
        """Select item_text in a Win32 or WinForms ComboBox HWND via CB_FINDSTRINGEXACT / CB_FINDSTRING + CB_SETCURSEL."""
        if not self._user32 or not cb_hwnd:
            return -1
        idx = self._send_msg_timeout(cb_hwnd, self.CB_FINDSTRINGEXACT, -1, item_text)
        if idx < 0:
            idx = self._send_msg_timeout(cb_hwnd, self.CB_FINDSTRING, -1, item_text)
        if idx < 0:
            count = self._send_msg_timeout(cb_hwnd, self.CB_GETCOUNT, 0, 0)
            needle = item_text.strip().lower()
            for i in range(max(0, count)):
                tlen = self._send_msg_timeout(cb_hwnd, self.CB_GETLBTEXTLEN, i, 0)
                if tlen > 0:
                    buf = ctypes.create_unicode_buffer(tlen + 2)
                    self._send_msg_timeout(cb_hwnd, self.CB_GETLBTEXT, i, ctypes.addressof(buf))
                    if needle in buf.value.lower():
                        idx = i
                        break
        if idx >= 0:
            self._send_msg_timeout(cb_hwnd, self.CB_SETCURSEL, idx, 0)
            parent_h = int(self._user32.GetParent(cb_hwnd) or 0)
            cid = int(self._user32.GetDlgCtrlID(cb_hwnd) or 0)
            if parent_h:
                wparam = ((self.CBN_SELCHANGE & 0xFFFF) << 16) | (cid & 0xFFFF)
                self._send_msg_timeout(parent_h, self.WM_COMMAND, wparam, cb_hwnd)
            for ch_h, ch_cls, _ch_cid in self._enum_child_hwnds(cb_hwnd):
                if "edit" in ch_cls.lower():
                    tlen = self._send_msg_timeout(cb_hwnd, self.CB_GETLBTEXTLEN, idx, 0)
                    actual = item_text
                    if tlen > 0:
                        buf = ctypes.create_unicode_buffer(tlen + 2)
                        self._send_msg_timeout(cb_hwnd, self.CB_GETLBTEXT, idx, ctypes.addressof(buf))
                        actual = buf.value
                    self._send_msg_timeout(ch_h, self.WM_SETTEXT, 0, actual)
                    break
        return idx

    def select_combo(
        self,
        handle: int,
        spec: ControlSpec,
        *,
        item_text: str | None = None,
        index: int | None = None,
    ) -> dict[str, Any]:
        """Deterministic Win32/WinForms CB_SETCURSEL + CBN_SELCHANGE selector."""
        ctrl = self._resolve_control(handle, spec)
        cb_hwnd = int(ctrl.handle or 0)
        selected_idx: int | None = index
        selected_label = item_text or ""

        if cb_hwnd and self._user32:
            count = self._send_msg_timeout(cb_hwnd, self.CB_GETCOUNT, 0, 0)
            if selected_idx is None and item_text is not None:
                idx_found = self._select_combo_hwnd_text(cb_hwnd, item_text)
                if idx_found >= 0:
                    tlen = self._send_msg_timeout(cb_hwnd, self.CB_GETLBTEXTLEN, idx_found, 0)
                    if tlen > 0:
                        buf = ctypes.create_unicode_buffer(tlen + 2)
                        self._send_msg_timeout(cb_hwnd, self.CB_GETLBTEXT, idx_found, ctypes.addressof(buf))
                        selected_label = buf.value
                    return {
                        "selected": True,
                        "method": "win32_cb_setcursel",
                        "index": idx_found,
                        "text": selected_label,
                        "item_count": count,
                    }

            if selected_idx is not None and selected_idx >= 0:
                self._send_msg_timeout(cb_hwnd, self.CB_SETCURSEL, selected_idx, 0)
                parent_hwnd = int(self._user32.GetParent(cb_hwnd) or handle)
                ctrl_id = int(self._user32.GetDlgCtrlID(cb_hwnd) or 0)
                wparam = ((self.CBN_SELCHANGE & 0xFFFF) << 16) | (ctrl_id & 0xFFFF)
                self._send_msg_timeout(parent_hwnd, self.WM_COMMAND, wparam, cb_hwnd)
                tlen = self._send_msg_timeout(cb_hwnd, self.CB_GETLBTEXTLEN, selected_idx, 0)
                if tlen > 0:
                    buf = ctypes.create_unicode_buffer(tlen + 2)
                    self._send_msg_timeout(cb_hwnd, self.CB_GETLBTEXT, selected_idx, ctypes.addressof(buf))
                    selected_label = buf.value
                return {
                    "selected": True,
                    "method": "win32_cb_setcursel",
                    "index": selected_idx,
                    "text": selected_label,
                    "item_count": count,
                }

        try:
            target = index if index is not None else item_text
            ctrl.select(target)
            return {"selected": True, "method": "uia_select", "index": index, "text": str(target)}
        except Exception as exc:
            raise UIAutomationError(
                f"Failed to select combo item (text={item_text!r}, index={index!r}): {exc}"
            ) from exc

    def set_tag_combo(self, handle: int, spec: ControlSpec, tag_name: str) -> dict[str, Any]:
        """Set a Tag Name in an EA9 WinForms comboBox_TagSelect (CB_SETCURSEL fast-path or Edit click + type + TAB)."""
        ctrl = self._resolve_control(handle, spec)
        cb_hwnd = int(ctrl.handle or 0)
        if cb_hwnd and self._user32 and self._select_combo_hwnd_text(cb_hwnd, tag_name) >= 0:
            return {
                "set": True,
                "method": "win32_cb_setcursel",
                "tag_name": tag_name,
                "automation_id": str(ctrl.element_info.automation_id or ""),
            }
        self.bring_to_foreground(handle)
        r = ctrl.rectangle()
        click_x = r.left + max(15, (r.right - r.left) // 3)
        click_y = (r.top + r.bottom) // 2
        self.click_screen(click_x, click_y)
        time.sleep(0.08)
        from pywinauto.keyboard import send_keys as pwa_send_keys
        pwa_send_keys("{HOME}+{END}{BACKSPACE}" + escape_pywinauto_keys(tag_name) + "{TAB}", pause=0.02)
        return {
            "set": True,
            "method": "tag_combo_click_keys_tab",
            "tag_name": tag_name,
            "automation_id": str(ctrl.element_info.automation_id or ""),
        }

    def click_screen(self, x: int, y: int, *, double: bool = False, right: bool = False) -> None:
        if self._user32:
            ix, iy = int(x), int(y)
            self._user32.SetCursorPos(ix, iy)
            time.sleep(0.015)
            down_flag = 0x0008 if right else 0x0002
            up_flag = 0x0010 if right else 0x0004
            self._user32.mouse_event(down_flag, 0, 0, 0, 0)
            time.sleep(0.015)
            self._user32.mouse_event(up_flag, 0, 0, 0, 0)
            if double and not right:
                time.sleep(0.04)
                self._user32.mouse_event(down_flag, 0, 0, 0, 0)
                time.sleep(0.015)
                self._user32.mouse_event(up_flag, 0, 0, 0, 0)
            time.sleep(0.015)
            return
        from pywinauto import mouse
        if right:
            mouse.right_click(coords=(int(x), int(y)))
        elif double:
            mouse.double_click(coords=(int(x), int(y)))
        else:
            mouse.click(coords=(int(x), int(y)))

    def drag_drop_screen(self, x1: int, y1: int, x2: int, y2: int) -> None:
        if self._user32:
            ix1, iy1, ix2, iy2 = int(x1), int(y1), int(x2), int(y2)
            self._user32.SetCursorPos(ix1, iy1)
            time.sleep(0.015)
            self._user32.mouse_event(0x0002, 0, 0, 0, 0)
            time.sleep(0.03)
            self._user32.SetCursorPos((ix1 + ix2) // 2, (iy1 + iy2) // 2)
            time.sleep(0.025)
            self._user32.SetCursorPos(ix2, iy2)
            time.sleep(0.03)
            self._user32.mouse_event(0x0004, 0, 0, 0, 0)
            time.sleep(0.015)
            return
        from pywinauto import mouse
        mouse.press(button="left", coords=(int(x1), int(y1)))
        time.sleep(0.06)
        mouse.move(coords=(int(x2), int(y2)))
        time.sleep(0.06)
        mouse.release(button="left", coords=(int(x2), int(y2)))

    def ensure_listview_item_visible(
        self,
        lv_handle: int,
        *,
        name: str | None = None,
        name_prefix: str | None = None,
        index: int | None = None,
    ) -> dict[str, Any] | None:
        """Find a ListItem in SysListView32 (e.g. EA9 Navigation Screen List aid=105), send LVM_ENSUREVISIBLE, return coords."""
        lv = self._window_from_handle(lv_handle)
        items = [c for c in lv.children() if str(c.element_info.control_type or "") == "ListItem"]
        target_idx: int | None = None
        target_item = None

        if name is not None:
            needle = name.strip().lower()
            for i, it in enumerate(items):
                txt = str(it.window_text() or "").strip().lower()
                if txt == needle:
                    target_idx, target_item = i, it
                    break
            if target_item is None:
                for i, it in enumerate(items):
                    txt = str(it.window_text() or "").strip().lower()
                    if needle in txt:
                        target_idx, target_item = i, it
                        break
        elif name_prefix is not None:
            pref = name_prefix.strip().lower()
            for i, it in enumerate(items):
                txt = str(it.window_text() or "").strip().lower()
                if txt.startswith(pref):
                    target_idx, target_item = i, it
                    break

        if target_item is None and index is not None and 0 <= index < len(items):
            target_idx = index
            target_item = items[index]

        if target_idx is None or target_item is None:
            return None

        if self._user32 and lv_handle:
            self._send_msg_timeout(int(lv_handle), self.LVM_ENSUREVISIBLE, int(target_idx), 0)
            time.sleep(0.14)
            lv_fresh = self._window_from_handle(lv_handle)
            fresh_items = [c for c in lv_fresh.children() if str(c.element_info.control_type or "") == "ListItem"]
            if 0 <= target_idx < len(fresh_items):
                target_item = fresh_items[target_idx]

        r = target_item.rectangle()
        return {
            "index": target_idx,
            "name": str(target_item.window_text() or ""),
            "center_x": (r.left + r.right) // 2,
            "center_y": (r.top + r.bottom) // 2,
            "rect": {"left": r.left, "top": r.top, "right": r.right, "bottom": r.bottom},
        }

    def complete_file_dialog(
        self,
        dialog_handle: int,
        file_path: str,
        *,
        mode: str = "open",
        timeout: float = 8.0,
    ) -> dict[str, Any]:
        """Complete a Windows 11 #32770 Open (aid=1148) or Save As (aid=1001) dialog reliably."""
        dlg = self._window_from_handle(dialog_handle)
        self.bring_to_foreground(dialog_handle)
        preferred_ids = (1148, 1001) if mode.lower() == "open" else (1001, 1148)

        edit_hwnd = 0
        children = self._enum_child_hwnds(dialog_handle)
        for target_id in preferred_ids:
            for ch_hwnd, ch_cls, ch_id in children:
                if ch_cls.lower() == "edit" and ch_id == target_id:
                    edit_hwnd = ch_hwnd
                    break
            if edit_hwnd:
                break
        if not edit_hwnd:
            for ch_hwnd, ch_cls, _ch_id in children:
                if ch_cls.lower() == "edit" and self._user32 and self._user32.IsWindowVisible(ch_hwnd):
                    edit_hwnd = ch_hwnd
                    break

        if edit_hwnd:
            self._send_msg_timeout(edit_hwnd, self.WM_SETTEXT, 0, str(file_path))
            time.sleep(0.12)
            try:
                ew = self._window_from_handle(edit_hwnd)
                ew.set_focus()
                from pywinauto.keyboard import send_keys as pwa_send_keys
                pwa_send_keys("{END}{SPACE}{BACKSPACE}", pause=0.025)
            except Exception:
                pass
        else:
            edit_ctrl = None
            for aid in [str(x) for x in preferred_ids]:
                for d in dlg.descendants():
                    try:
                        if d.element_info.control_type == "Edit" and d.element_info.automation_id == aid:
                            edit_ctrl = d
                            break
                    except Exception:
                        continue
                if edit_ctrl is not None:
                    break
            if edit_ctrl is None:
                raise UIAutomationError(f"Could not find File name Edit control in dialog hwnd={dialog_handle}")
            edit_ctrl.set_edit_text(str(file_path))

        time.sleep(0.15)

        ok_btn_hwnd = int(self._user32.GetDlgItem(int(dialog_handle), 1) or 0) if self._user32 else 0
        if ok_btn_hwnd:
            self._user32.PostMessageW(ok_btn_hwnd, self.BM_CLICK, 0, 0)
        else:
            from pywinauto.keyboard import send_keys as pwa_send_keys
            pwa_send_keys("{ENTER}")

        deadline = time.time() + timeout
        while time.time() < deadline:
            time.sleep(0.25)
            if not self._user32 or not self._user32.IsWindowVisible(int(dialog_handle)):
                break
            # Check for 'Confirm Save As' overwrite prompt
            for c in self._enum_hwnd_controls(int(dialog_handle), visible_only=True):
                if c.class_name == "Button" and c.text.strip().lower() in ("yes", "&yes"):
                    self._user32.PostMessageW(c.hwnd, self.BM_CLICK, 0, 0)
                    break
        return {"ok": True, "mode": mode, "file_path": str(file_path)}

    def _read_checkbox_state_hwnd(self, cb_hwnd: int) -> bool:
        """Read true checked state for both native Win32 CheckBoxes and .NET WinForms owner-drawn CheckBoxes."""
        cls = ""
        if self._user32:
            cls_buf = ctypes.create_unicode_buffer(128)
            self._user32.GetClassNameW(int(cb_hwnd), cls_buf, 128)
            cls = cls_buf.value.lower()
        if "windowsforms" in cls:
            try:
                w_cb = self._window_from_handle(int(cb_hwnd))
                ts = w_cb.get_toggle_state()
                if ts in (0, 1):
                    return bool(ts == 1)
            except Exception:
                pass
        return bool(self._send_msg_timeout(cb_hwnd, self.BM_GETCHECK, 0, 0) == 1)

    def _set_checkbox_hwnd(self, cb_hwnd: int, want: bool) -> bool:
        """Idempotently set a Win32 or .NET WinForms CheckBox HWND state."""
        if not self._user32 or not cb_hwnd:
            return False
        cur = self._read_checkbox_state_hwnd(cb_hwnd)
        if cur == bool(want):
            return False
        self._user32.PostMessageW(int(cb_hwnd), self.BM_CLICK, 0, 0)
        time.sleep(0.06)
        after = self._read_checkbox_state_hwnd(cb_hwnd)
        if after != bool(want):
            rc = _RECT()
            if self._user32.GetWindowRect(int(cb_hwnd), ctypes.byref(rc)):
                # Click near left checkbox glyph (+16px) so GroupBox-header checkboxes toggle reliably
                click_x = min((rc.left + rc.right) // 2, rc.left + 16)
                self.click_screen(click_x, (rc.top + rc.bottom) // 2)
                time.sleep(0.06)
        return True

    def complete_winforms_tag_export_dialog(
        self,
        dialog_handle: int,
        folder: str,
        filename_stem: str,
        *,
        fmt: str = "CSV",
        with_internal: bool = True,
        with_unused: bool = False,
    ) -> dict[str, Any]:
        """Automate C-more EA9 v6.8's WinForms 'Export Tag Name Database' dialog without COM blocking."""
        if not self._user32:
            raise UIAutomationError("Win32 user32 unavailable")
        self.bring_to_foreground(dialog_handle)
        ctrls = self._enum_hwnd_controls(dialog_handle, visible_only=True)

        # Two .EDIT. HWNDs sorted top-to-bottom: [0]=textBox_SaveIn, [1]=textBox_FileName
        edits = sorted(
            [c for c in ctrls if ".edit." in c.class_name.lower() or c.class_name.lower() == "edit"],
            key=lambda c: c.rect.top,
        )
        if len(edits) < 2:
            raise UIAutomationError(f"Expected >=2 Edit controls in EA9 Export Tag Name Database, found {len(edits)}")

        for ed, val in ((edits[0], str(folder)), (edits[1], str(filename_stem))):
            self._send_msg_timeout(ed.hwnd, self.WM_SETTEXT, 0, val)
            self.click_screen((ed.rect.left + ed.rect.right) // 2, (ed.rect.top + ed.rect.bottom) // 2)
            time.sleep(0.04)
            from pywinauto.keyboard import send_keys as pwa_send_keys
            pwa_send_keys("{END}{SPACE}{BACKSPACE}", pause=0.01)

        # Select CSV (index 0) or XLS (index 1) in comboBox_FileType
        combos = [c for c in ctrls if ".combobox." in c.class_name.lower() or c.class_name.lower() == "combobox"]
        if combos:
            target_idx = 0 if fmt.strip().upper() == "CSV" else 1
            self._send_msg_timeout(combos[0].hwnd, self.CB_SETCURSEL, target_idx, 0)

        # Ensure 'All' devices radio + 'With Internal Tags' + 'With Unused Tags' checkboxes
        for c in ctrls:
            if ".button." in c.class_name.lower():
                lbl = c.text.strip().lower()
                if lbl == "all":
                    self._user32.PostMessageW(c.hwnd, self.BM_CLICK, 0, 0)
                elif "internal" in lbl:
                    self._set_checkbox_hwnd(c.hwnd, with_internal)
                elif "unused" in lbl:
                    self._set_checkbox_hwnd(c.hwnd, with_unused)

        export_btn = next(
            (c for c in ctrls if self._is_button_class(c.class_name) and c.text.strip().lower() == "export"),
            None,
        )
        if export_btn is None:
            raise UIAutomationError("Could not find 'Export' button in EA9 Export Tag Name Database dialog.")
        # Non-blocking PostMessageW(BM_CLICK) so any #32770 overwrite/completion popup never blocks COM!
        self._user32.PostMessageW(export_btn.hwnd, self.BM_CLICK, 0, 0)
        return {
            "ok": True,
            "folder": str(folder),
            "filename_stem": str(filename_stem),
            "format": fmt.upper(),
        }

    def complete_winforms_tag_import_dialog(
        self,
        dialog_handle: int,
        *,
        device_name: str | None = None,
        use_file_devices: bool = False,
    ) -> dict[str, Any]:
        """Automate C-more EA9 v6.8's WinForms 'Import Tag Name Database from Excel/CSV File' dialog."""
        if not self._user32:
            raise UIAutomationError("Win32 user32 unavailable")
        self.bring_to_foreground(dialog_handle)
        ctrls = self._enum_hwnd_controls(dialog_handle, visible_only=True)

        selected_dev: str | None = None
        if use_file_devices or not device_name:
            for c in ctrls:
                if ".button." in c.class_name.lower() and (
                    "import file" in c.text.strip().lower() or c.text.strip().lower() == "all"
                ):
                    self.click_screen((c.rect.left + c.rect.right) // 2, (c.rect.top + c.rect.bottom) // 2)
                    selected_dev = "<FROM_CSV>"
                    time.sleep(0.06)
                    break
        elif device_name:
            for c in ctrls:
                if (
                    ".button." in c.class_name.lower()
                    and ("select" in c.text.strip().lower() or "device" in c.text.strip().lower())
                    and "import file" not in c.text.strip().lower()
                ):
                    self.click_screen((c.rect.left + c.rect.right) // 2, (c.rect.top + c.rect.bottom) // 2)
                    time.sleep(0.06)
                    break
            ctrls = self._enum_hwnd_controls(dialog_handle, visible_only=True)
            combos = [c for c in ctrls if ".combobox." in c.class_name.lower() or c.class_name.lower() == "combobox"]
            for cb in combos:
                if cb.enabled and self._select_combo_hwnd_text(cb.hwnd, device_name) >= 0:
                    selected_dev = device_name
                    break

        import_btn = next(
            (c for c in ctrls if self._is_button_class(c.class_name) and c.text.strip().lower() == "import"),
            None,
        )
        if import_btn is None:
            raise UIAutomationError("Could not find 'Import' button in EA9 Import Tag Name Database dialog.")
        self._user32.PostMessageW(import_btn.hwnd, self.BM_CLICK, 0, 0)
        return {"ok": True, "selected_device": selected_dev}

    def _find_pid_top_hwnd(
        self,
        pid: int,
        *,
        class_name: str | None = None,
        class_prefix: str | None = None,
        title: str | None = None,
        exclude_hwnds: set[int] | None = None,
    ) -> int:
        """Ultra-fast Win32 EnumWindows scan for a visible top-level window of pid (<0.5 ms)."""
        if not self._user32:
            return 0
        matched: list[int] = []
        excl = exclude_hwnds or set()
        WNDENUMPROC = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)

        def _cb(hwnd: int, _lp: int) -> bool:
            h = int(hwnd)
            if h in excl or not self._user32.IsWindowVisible(h):
                return True
            wpid = ctypes.c_ulong(0)
            self._user32.GetWindowThreadProcessId(h, ctypes.byref(wpid))
            if int(wpid.value) != int(pid):
                return True
            cbuf = ctypes.create_unicode_buffer(128)
            self._user32.GetClassNameW(h, cbuf, 128)
            cls = cbuf.value
            if _is_transient_class(cls):
                return True
            if class_name is not None and cls != class_name:
                return True
            if class_prefix is not None and not cls.startswith(class_prefix):
                return True
            if title is not None:
                tbuf = ctypes.create_unicode_buffer(256)
                self._user32.GetWindowTextW(h, tbuf, 256)
                if tbuf.value.strip() != title:
                    return True
            matched.append(h)
            return False

        self._user32.EnumWindows(WNDENUMPROC(_cb), 0)
        return matched[0] if matched else 0

    def pick_ea9_color_swatch(
        self,
        main_handle: int,
        pid: int,
        swatch_index: int,
        *,
        exclude_hwnds: set[int] | None = None,
    ) -> bool:
        """Locate open EA9 WinForms color popup (128 square child HWNDs, 16x8 grid) or 'Background Color' dialog and click swatch."""
        if not (0 <= int(swatch_index) <= 127):
            raise ValueError(f"swatch_index must be 0..127 (got {swatch_index})")
        if not self._user32:
            return False

        excl = set(exclude_hwnds or set())
        excl.add(int(main_handle))

        color_hwnd = 0
        swatches: list[_RECT] = []
        deadline = time.time() + 2.0
        WNDENUMPROC = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)

        while time.time() < deadline:
            top_cands: list[int] = []

            def _cb(hwnd: int, _lp: int, cands: list[int] = top_cands) -> bool:
                h = int(hwnd)
                if h in excl or not self._user32.IsWindowVisible(h):
                    return True
                wpid = ctypes.c_ulong(0)
                self._user32.GetWindowThreadProcessId(h, ctypes.byref(wpid))
                if int(wpid.value) != int(pid):
                    return True
                cbuf = ctypes.create_unicode_buffer(128)
                self._user32.GetClassNameW(h, cbuf, 128)
                cls = cbuf.value
                if _is_transient_class(cls):
                    return True
                if cls.startswith("WindowsForms10.Window.") or cls == "TfrmColor":
                    cands.append(h)
                return True

            self._user32.EnumWindows(WNDENUMPROC(_cb), 0)
            for cand_h in top_cands:
                sq: list[_RECT] = []
                for ch_h, ch_cls, _cid in self._enum_child_hwnds(cand_h):
                    if not self._user32.IsWindowVisible(ch_h):
                        continue
                    if not (ch_cls.startswith("WindowsForms10.Window.") or ch_cls == "TPanel"):
                        continue
                    rc = _RECT()
                    if self._user32.GetWindowRect(ch_h, ctypes.byref(rc)):
                        w = rc.right - rc.left
                        h = rc.bottom - rc.top
                        if 14 <= w <= 85 and abs(w - h) <= 8:
                            sq.append(rc)
                if len(sq) >= 128:
                    color_hwnd = cand_h
                    swatches = sq
                    break
            if color_hwnd:
                break
            time.sleep(0.03)

        if not color_hwnd or len(swatches) < 128:
            return False

        # If more than 128 square HWNDs exist (e.g. a preview square above/below), group by the dominant square size!
        if len(swatches) > 128:
            from collections import Counter
            sizes = Counter((r.right - r.left, r.bottom - r.top) for r in swatches)
            dom_w, dom_h = sizes.most_common(1)[0][0]
            exact = [r for r in swatches if abs((r.right - r.left) - dom_w) <= 2 and abs((r.bottom - r.top) - dom_h) <= 2]
            if len(exact) >= 128:
                swatches = exact[:128]

        swatches.sort(key=lambda r: (r.top // 10, r.left))
        tr = swatches[int(swatch_index)]
        self.click_screen((tr.left + tr.right) // 2, (tr.top + tr.bottom) // 2)
        time.sleep(0.08)

        # If 'Background Color' (from Screen Option 40223) has an explicit 'OK' button and stays open after swatch click, click OK!
        if self._user32.IsWindowVisible(color_hwnd):
            for c in self._enum_hwnd_controls(color_hwnd, visible_only=True):
                if self._is_button_class(c.class_name) and c.text.strip().lower() == "ok":
                    self.click_screen((c.rect.left + c.rect.right) // 2, (c.rect.top + c.rect.bottom) // 2)
                    time.sleep(0.06)
                    break
        return True

    def _pick_ea9_alignment(
        self,
        main_handle: int,
        pid: int,
        alignment: str,
        *,
        exclude_hwnds: set[int],
    ) -> bool:
        """Click one of the 9 cells (3x3 grid) inside EA9's open WinForms alignment drop-down popup."""
        align_map = {
            "topleft": (0, 0),
            "topcenter": (1, 0),
            "topright": (2, 0),
            "middleleft": (0, 1),
            "left": (0, 1),
            "middlecenter": (1, 1),
            "center": (1, 1),
            "middleright": (2, 1),
            "right": (2, 1),
            "bottomleft": (0, 2),
            "bottomcenter": (1, 2),
            "bottomright": (2, 2),
        }
        key = alignment.strip().lower().replace("_", "").replace("-", "").replace(" ", "")
        if key not in align_map or not self._user32:
            return False
        col, row = align_map[key]

        popup_h = 0
        cells: list[_RECT] = []
        deadline = time.time() + 1.2
        while time.time() < deadline:
            cand = self._find_pid_top_hwnd(pid, class_prefix="WindowsForms10.Window.", exclude_hwnds=exclude_hwnds)
            if cand:
                ch_ctrls = [
                    c.rect
                    for c in self._enum_hwnd_controls(cand, visible_only=True)
                    if c.class_name.startswith("WindowsForms10.")
                ]
                if len(ch_ctrls) >= 9:
                    popup_h = cand
                    cells = ch_ctrls
                    break
                rc = _RECT()
                if self._user32.GetWindowRect(cand, ctypes.byref(rc)) and (rc.right - rc.left) > 30:
                    popup_h = cand
                    break
            time.sleep(0.025)

        if not popup_h:
            return False

        if len(cells) == 9:
            cells.sort(key=lambda r: (r.top // 10, r.left))
            tr = cells[row * 3 + col]
            self.click_screen((tr.left + tr.right) // 2, (tr.top + tr.bottom) // 2)
        else:
            r = _RECT()
            self._user32.GetWindowRect(popup_h, ctypes.byref(r))
            w = r.right - r.left
            h = r.bottom - r.top
            self.click_screen(r.left + int((col + 0.5) * (w / 3.0)), r.top + int((row + 0.5) * (h / 3.0)))
        time.sleep(0.07)
        return True

    def _apply_ea9_font_dialog(
        self,
        pid: int,
        font_btn_hwnd: int,
        *,
        bold: bool,
        font_size: int | None,
        exclude_hwnds: set[int],
    ) -> bool:
        """Click button_CallFontDlg -> configure EA9 WinForms 'Font Format Setting' -> click OK."""
        if not self._user32 or not font_btn_hwnd:
            return False
        rc_btn = _RECT()
        self._user32.GetWindowRect(int(font_btn_hwnd), ctypes.byref(rc_btn))
        self.click_screen((rc_btn.left + rc_btn.right) // 2, (rc_btn.top + rc_btn.bottom) // 2)

        fh = 0
        deadline = time.time() + 1.8
        while time.time() < deadline:
            time.sleep(0.03)
            fh = self._find_pid_top_hwnd(pid, title="Font Format Setting", exclude_hwnds=exclude_hwnds)
            if fh:
                break
        if not fh:
            return False

        fctrls = self._enum_hwnd_controls(fh, visible_only=True)
        # 1. Uncheck 'Use Default Font' (checkBox_UseDefault)
        for c in fctrls:
            if ".button." in c.class_name.lower() and "default" in c.text.lower():
                self._set_checkbox_hwnd(c.hwnd, False)
                time.sleep(0.04)
                break

        # 2. Sort the 3 WinForms COMBOBOX HWNDs left-to-right: [0]=comboBox_Font, [1]=comboBox_Style, [2]=comboBox_Size
        combos = [c for c in self._enum_hwnd_controls(fh, visible_only=True) if ".combobox." in c.class_name.lower()]
        combos.sort(key=lambda c: c.rect.left)
        if len(combos) >= 1:
            if self._send_msg_timeout(combos[0].hwnd, self.CB_GETCURSEL, 0, 0) < 0:
                self._select_combo_hwnd_text(combos[0].hwnd, "Arial")
        if len(combos) >= 2:
            self._select_combo_hwnd_text(combos[1].hwnd, "Bold" if bold else "Regular")
        if font_size is not None and len(combos) >= 3:
            sz_str = str(int(font_size))
            if self._select_combo_hwnd_text(combos[2].hwnd, sz_str) < 0:
                for ch_h, ch_cls, _cid in self._enum_child_hwnds(combos[2].hwnd):
                    if "edit" in ch_cls.lower():
                        self._send_msg_timeout(ch_h, self.WM_SETTEXT, 0, sz_str)
                        break

        # 3. Click OK on Font Format Setting
        ok_clicked = False
        for c in fctrls:
            if self._is_button_class(c.class_name) and c.text.strip().lower() == "ok":
                self.click_screen((c.rect.left + c.rect.right) // 2, (c.rect.top + c.rect.bottom) // 2)
                ok_clicked = True
                break
        if not ok_clicked:
            self.close_window(fh)

        close_dl = time.time() + 0.9
        while time.time() < close_dl and self._user32.IsWindowVisible(fh):
            time.sleep(0.025)
        return True

    def resolve_ea9_tag_add_dialog(
        self,
        tadd_hwnd: int,
        *,
        object_type: str = "",
        expect_string: bool = False,
    ) -> bool:
        """Auto-complete EA9's WinForms 'Tag Name - Add' popup (<INTERNAL>, matching DataType, click Add)."""
        if not self._user32 or not tadd_hwnd:
            return False
        self.bring_to_foreground(tadd_hwnd)
        ctrls = self._enum_hwnd_controls(tadd_hwnd, visible_only=True)
        combos = sorted(
            [c for c in ctrls if ".combobox." in c.class_name.lower() or c.class_name.lower() == "combobox"],
            key=lambda c: c.rect.top,
        )
        is_num = any(
            k in object_type.lower()
            for k in ("numeric", "meter", "thumbwheel", "slider", "increment", "analog", "bar")
        )
        want_dt = "ASCII_String" if expect_string else ("Unsigned_int_16" if is_num else "Discrete")

        for cb in combos:
            if not cb.enabled:
                continue
            if (
                self._send_msg_timeout(cb.hwnd, self.CB_FINDSTRING, -1, "<INTERNAL>") >= 0
                or self._send_msg_timeout(cb.hwnd, self.CB_FINDSTRING, -1, "INTERNAL") >= 0
            ):
                if self._select_combo_hwnd_text(cb.hwnd, "<INTERNAL>") < 0:
                    self._select_combo_hwnd_text(cb.hwnd, "INTERNAL")
            elif (
                self._send_msg_timeout(cb.hwnd, self.CB_FINDSTRING, -1, "Discrete") >= 0
                or self._send_msg_timeout(cb.hwnd, self.CB_FINDSTRING, -1, "Unsigned") >= 0
                or self._send_msg_timeout(cb.hwnd, self.CB_FINDSTRING, -1, "ASCII") >= 0
            ):
                if self._select_combo_hwnd_text(cb.hwnd, want_dt) < 0:
                    alt = want_dt.replace("_", " ")
                    self._select_combo_hwnd_text(cb.hwnd, alt)

        add_btn = next(
            (c for c in ctrls if self._is_button_class(c.class_name) and c.text.strip().lower() == "add"),
            None,
        )
        if add_btn is None:
            self.close_window(tadd_hwnd)
            return False

        self._user32.PostMessageW(add_btn.hwnd, self.BM_CLICK, 0, 0)
        time.sleep(0.12)
        return True

    def configure_ea9_object_dialog(self, dialog_handle: int, spec: dict[str, Any]) -> dict[str, Any]:
        """Populate General-tab controls on C-more EA9 v6.8 ManagedPPG_EA*.dll WinForms dialogs cleanly."""
        from pywinauto.keyboard import send_keys as pwa_send_keys

        if not self._user32:
            return {"ok": False, "applied": []}

        dh = int(dialog_handle)
        self.bring_to_foreground(dh)
        dlg_info = self._window_info_from_hwnd(dh)
        dlg_pid = dlg_info.pid
        dlg_title = dlg_info.title
        main_hwnd = int(self._user32.GetWindow(dh, 4) or dh)
        base_excl = {main_hwnd, dh}

        # Walk the WinForms UIA tree ONCE (skipping groupBox_General_Label descendants!) to index exact automation_ids!
        root: Any = self._window_from_handle(dh)
        by_aid: dict[str, list[Any]] = {}
        parent_aid_of: dict[int, str] = {}

        def _index_tree(node, cur_container_aid: str = "") -> None:
            try:
                children = node.children()
            except Exception:
                return
            for c in children:
                try:
                    aid = str(c.element_info.automation_id or "")
                    # CRITICAL SCOPING RULE: Skip the optional left-side Label groupbox so object text/font/color/align
                    # never accidentally modify the disabled Label controls!
                    if aid == "groupBox_General_Label":
                        continue
                    if not c.is_visible():
                        continue
                    if aid:
                        by_aid.setdefault(aid, []).append(c)
                    h_key = int(c.handle or id(c))
                    parent_aid_of[h_key] = cur_container_aid
                    next_container = aid if aid.startswith(("ui", "UI", "numericUpDown_", "groupBox_")) else cur_container_aid
                    _index_tree(c, next_container)
                except Exception:
                    continue

        _index_tree(root)

        def _first(aid: str):
            lst = by_aid.get(aid)
            return lst[0] if lst else None

        def _child_with_aid(container_aid: str, child_aid: str):
            cont = _first(container_aid)
            if cont is None:
                return None
            for d in cont.descendants():
                try:
                    if str(d.element_info.automation_id or "") == child_aid and d.is_visible():
                        return d
                except Exception:
                    continue
            return None

        def _click_elem(elem) -> None:
            eh = int(getattr(elem, "handle", 0) or 0)
            if eh:
                rc = _RECT()
                if self._user32.GetWindowRect(eh, ctypes.byref(rc)):
                    self.click_screen((rc.left + rc.right) // 2, (rc.top + rc.bottom) // 2)
                    return
            r = elem.rectangle()
            self.click_screen((r.left + r.right) // 2, (r.top + r.bottom) // 2)

        def _is_elem_enabled(elem) -> bool:
            if elem is None:
                return False
            eh = int(getattr(elem, "handle", 0) or 0)
            if eh:
                return bool(self._user32.IsWindowEnabled(eh))
            try:
                return bool(elem.is_enabled())
            except Exception:
                return False

        def _type_spinner(spinner_aid: str, val_int: int) -> bool:
            sp = _first(spinner_aid)
            if sp is None:
                return False
            sp_h = int(sp.handle or 0)
            edit_h = 0
            if sp_h:
                for ch_h, ch_cls, _cid in self._enum_child_hwnds(sp_h):
                    if "edit" in ch_cls.lower():
                        edit_h = ch_h
                        break
            if edit_h:
                erc = _RECT()
                self._user32.GetWindowRect(edit_h, ctypes.byref(erc))
                self.click_screen((erc.left + erc.right) // 2, (erc.top + erc.bottom) // 2)
            else:
                r = sp.rectangle()
                self.click_screen(r.left + max(12, (r.right - r.left) // 3), (r.top + r.bottom) // 2)
            time.sleep(0.04)
            pwa_send_keys("{HOME}+{END}" + str(int(val_int)) + "{TAB}", pause=0.01)
            time.sleep(0.04)
            return True

        def _normalize_multiline_caption(raw_val: str) -> str:
            """Unescape literal two-char '\\n' / '\\r\\n' passed by JSON tool calls into real CRLF newlines."""
            return (
                str(raw_val)
                .replace("\\r\\n", "\n")
                .replace("\\n", "\n")
                .replace("\r\n", "\n")
                .replace("\r", "\n")
                .replace("\n", "\r\n")
            )

        dlg_scale = self.get_window_dpi_scale(dh)
        tab_ctrl_el = _first("tabControl_PPG")
        tab_safe_bottom = (
            (tab_ctrl_el.rectangle().bottom - 8)
            if tab_ctrl_el is not None
            else (dlg_info.rect["bottom"] - int(round(72 * dlg_scale)))
        )

        def _is_y_in_tab_viewport(cy: int) -> bool:
            return (dlg_info.rect["top"] + int(round(28 * dlg_scale))) < cy < tab_safe_bottom

        def _set_textbox(container_aid: str, text_val: str) -> bool:
            tb = _child_with_aid(container_aid, "textBox_Main")
            if tb is None:
                return False
            tb_h = int(tb.handle or 0)
            crlf_text = _normalize_multiline_caption(str(text_val))
            if tb_h:
                self._send_msg_timeout(tb_h, self.WM_SETTEXT, 0, crlf_text)
                parent_tb = int(self._user32.GetParent(tb_h) or 0)
                cid_tb = int(self._user32.GetDlgCtrlID(tb_h) or 0)
                if parent_tb:
                    self._send_msg_timeout(parent_tb, self.WM_COMMAND, ((0x0300 & 0xFFFF) << 16) | (cid_tb & 0xFFFF), tb_h)
            else:
                r = tb.rectangle()
                cy = (r.top + r.bottom) // 2
                if _is_y_in_tab_viewport(cy):
                    _click_elem(tb)
                    time.sleep(0.04)
                    pwa_send_keys("{HOME}+{END}{BACKSPACE}" + escape_pywinauto_keys(crlf_text, multiline=True), pause=0.01)
            time.sleep(0.02)
            return True

        def _set_tag_in_container(container_aid: str, tag_str: str, *, expect_string: bool = False) -> bool:
            cb = _child_with_aid(container_aid, "comboBox_TagSelect")
            if cb is None:
                return False
            cb_h = int(cb.handle or 0)
            if cb_h and self._select_combo_hwnd_text(cb_h, tag_str) >= 0:
                return True
            # Type new/unlisted tag into child Edit (1001) and press TAB
            edit_h = 0
            if cb_h:
                for ch_h, ch_cls, _cid in self._enum_child_hwnds(cb_h):
                    if "edit" in ch_cls.lower():
                        edit_h = ch_h
                        break
            if edit_h:
                self._send_msg_timeout(edit_h, self.WM_SETTEXT, 0, tag_str)
                erc = _RECT()
                self._user32.GetWindowRect(edit_h, ctypes.byref(erc))
                self.click_screen((erc.left + erc.right) // 2, (erc.top + erc.bottom) // 2)
                time.sleep(0.035)
                pwa_send_keys("{END}{SPACE}{BACKSPACE}{TAB}", pause=0.01)
            else:
                r = cb.rectangle()
                self.click_screen(r.left + max(16, (r.right - r.left) // 3), (r.top + r.bottom) // 2)
                time.sleep(0.04)
                pwa_send_keys("{HOME}+{END}{BACKSPACE}" + escape_pywinauto_keys(tag_str) + "{TAB}", pause=0.01)
            time.sleep(0.08)
            # Check if TAB immediately opened 'Tag Name - Add'
            tadd = self._find_pid_top_hwnd(dlg_pid, title="Tag Name - Add", exclude_hwnds=base_excl)
            if tadd:
                if self.resolve_ea9_tag_add_dialog(
                    tadd,
                    object_type=str(spec.get("object_type") or dlg_title),
                    expect_string=expect_string,
                ):
                    applied.append("auto_added_internal_tag:True")
            return True

        applied: list[str] = []
        otype = str(spec.get("object_type") or dlg_title)
        is_dynamic_text = "dynamic text" in otype.lower() or "dynamic text" in dlg_title.lower()
        is_shape = any(k in otype.lower() for k in ("rectangle", "circle", "triangle", "line", "frame"))

        # 1. Screen Change Pushbutton: radioButton_Goto_OtherScreen + numericUpDown_Goto_ScreenNumber
        target_scr = spec.get("target_screen")
        if target_scr is not None:
            rb_other = _first("radioButton_Goto_OtherScreen")
            if rb_other is not None:
                _click_elem(rb_other)
                applied.append("radio:Other Screen")
                time.sleep(0.06)
                _index_tree(root)
            if _type_spinner("numericUpDown_Goto_ScreenNumber", int(target_scr)):
                applied.append(f"target_screen:{int(target_scr)}")

        # 2. Pushbutton Action Mode RadioButton
        mode = spec.get("mode")
        if mode:
            m_norm = str(mode).strip().lower().replace("_", "").replace("-", "").replace(" ", "")
            mode_aid_map = {
                "toggle": "radioButton_Toggle",
                "momentaryon": "radioButton_MomentaryON",
                "momentary": "radioButton_MomentaryON",
                "momentaryoff": "radioButton_MomentaryOFF",
                "seton": "radioButton_SetON",
                "setoff": "radioButton_SetOFF",
            }
            rb_aid = mode_aid_map.get(m_norm)
            rb_ctrl = _first(rb_aid) if rb_aid else None
            if rb_ctrl is not None:
                _click_elem(rb_ctrl)
                applied.append(f"mode:{rb_aid}")
                time.sleep(0.04)

        # 2b. Digital Clock & Calendar (EADigitalClock 50231): select Date, Time, or Time & Date radio
        clock_mode = spec.get("clock_mode")
        if otype.strip().lower() == "calendar" and not clock_mode:
            clock_mode = "date"
        if clock_mode:
            cm_key = str(clock_mode).strip().lower().replace("_", "").replace("-", "").replace(" ", "")
            cm_aid = {
                "date": "radioButton_Clock_Date",
                "calendar": "radioButton_Clock_Date",
                "time": "radioButton_Clock_Time",
                "timeanddate": "radioButton_Clock_TimeAndDate",
                "datetime": "radioButton_Clock_TimeAndDate",
                "both": "radioButton_Clock_TimeAndDate",
            }.get(cm_key)
            if cm_aid and _first(cm_aid) is not None:
                _click_elem(_first(cm_aid))
                applied.append(f"clock_mode:{cm_aid}")
                time.sleep(0.04)

        # 3. Multiline Text / OFF Text / ON Text / Valve Open-Closed Text (accept both 'label' and 'text' keys)
        label_val = spec.get("label") if spec.get("label") is not None else spec.get("text")
        off_val = spec.get("off_text")
        on_val = spec.get("on_text")
        open_txt = spec.get("open_text")
        closed_txt = spec.get("closed_text")
        if open_txt is not None and _set_textbox("uiLanguageTextBox_Open", str(open_txt)):
            applied.append(f"open_text:{open_txt}")
        if closed_txt is not None and _set_textbox("uiLanguageTextBox_Closed", str(closed_txt)):
            applied.append(f"closed_text:{closed_txt}")
        if any(v is not None for v in (label_val, off_val, on_val)):
            if _first("uiLanguageTextBox_OFFText") is not None and _first("uiLanguageTextBox_ONText") is not None:
                eff_off = str(off_val if off_val is not None else (label_val if label_val is not None else ""))
                eff_on = str(on_val if on_val is not None else (label_val if label_val is not None else ""))
                if eff_off and _set_textbox("uiLanguageTextBox_OFFText", eff_off):
                    applied.append(f"off_text:{eff_off}")
                if eff_on and _set_textbox("uiLanguageTextBox_ONText", eff_on):
                    applied.append(f"on_text:{eff_on}")
            else:
                eff_txt = str(
                    label_val if label_val is not None else (off_val if off_val is not None else (on_val or ""))
                )
                if eff_txt:
                    for single_aid in (
                        "uiLanguageTextBox_Text",
                        "uiLanguageTextBox_General_Text",
                        "uiLanguageTextBox_Button1",
                    ):
                        if _set_textbox(single_aid, eff_txt):
                            applied.append(f"text:{eff_txt}")
                            break
                    else:
                        tb_plain = _first("textBox_Text")
                        if tb_plain is not None and tb_plain.handle:
                            self._send_msg_timeout(
                                int(tb_plain.handle), self.WM_SETTEXT, 0, _normalize_multiline_caption(eff_txt)
                            )
                            applied.append(f"text:{eff_txt}")

        # 4. Tag Name(s) — full coverage across single-tag, dual-tag, PID multi-tag, and alternate-container widgets!
        tag_name = spec.get("tag_name")
        string_tag = spec.get("string_tag") or (tag_name if "text entry" in otype.lower() or is_dynamic_text else None)
        trigger_tag = spec.get("trigger_tag")
        indicator_tag = spec.get("indicator_tag")
        read_tag = spec.get("read_tag")
        write_tag = spec.get("write_tag")
        open_tag = spec.get("open_tag")
        close_tag = spec.get("close_tag")
        sp_tag = spec.get("sp_tag")
        pv_tag = spec.get("pv_tag")
        output_tag = spec.get("output_tag")
        mode_tag = spec.get("mode_tag")
        alarm_tag = spec.get("alarm_tag")

        if is_dynamic_text and (string_tag or trigger_tag):
            eff_trig = str(trigger_tag or "SYS BIT ON")
            if _set_tag_in_container("uiVisibilityControl_Trigger", eff_trig, expect_string=False):
                applied.append(f"trigger_tag:{eff_trig}")
            if string_tag and _set_tag_in_container("uiTagControl_StringTag", str(string_tag), expect_string=True):
                applied.append(f"string_tag:{string_tag}")
        elif "indicator button" in otype.lower():
            pb_t = tag_name or write_tag or indicator_tag
            ind_t = indicator_tag or read_tag or tag_name
            if pb_t and _set_tag_in_container("uiTagControl_PushButtonTag", str(pb_t)):
                applied.append(f"pushbutton_tag:{pb_t}")
            if ind_t and _set_tag_in_container("uiTagControl_IndicatorLightTag", str(ind_t)):
                applied.append(f"indicator_tag:{ind_t}")
        elif "bitmap button" in otype.lower():
            pb_t = tag_name or write_tag or indicator_tag
            ind_t = indicator_tag or read_tag or tag_name
            if pb_t and _set_tag_in_container("uiTagControl_ButtonTag", str(pb_t)):
                applied.append(f"button_tag:{pb_t}")
            if ind_t and _set_tag_in_container("uiTagControl_IndicatorTag", str(ind_t)):
                applied.append(f"indicator_tag:{ind_t}")
        elif "increment/decrement value" in otype.lower():
            rd_t = read_tag or tag_name or write_tag
            wr_t = write_tag or tag_name or read_tag
            if rd_t and _set_tag_in_container("uiTagControl_Read", str(rd_t)):
                applied.append(f"read_tag:{rd_t}")
            if wr_t and _set_tag_in_container("uiTagControl_Write", str(wr_t)):
                applied.append(f"write_tag:{wr_t}")
        elif "valve indicator" in otype.lower():
            op_t = open_tag or tag_name or close_tag
            cl_t = close_tag or indicator_tag or tag_name or open_tag
            if op_t and _set_tag_in_container("uiTagControl_OpenTagName", str(op_t)):
                applied.append(f"open_tag:{op_t}")
            if cl_t and _set_tag_in_container("uiTagControl_ClosedTagName", str(cl_t)):
                applied.append(f"close_tag:{cl_t}")
        elif "tri-state switch" in otype.lower():
            b2_t = tag_name or read_tag
            b3_t = write_tag or indicator_tag or tag_name
            if b2_t and _set_tag_in_container("uiTagControl_Button2", str(b2_t)):
                applied.append(f"button2_tag:{b2_t}")
            if b3_t and _set_tag_in_container("uiTagControl_Button3", str(b3_t)):
                applied.append(f"button3_tag:{b3_t}")
        elif "step switch" in otype.lower() and tag_name:
            for sw_aid in ("uiTagControl_SW1", "uiTagControl_SW2"):
                if _first(sw_aid) is not None and _set_tag_in_container(sw_aid, str(tag_name)):
                    applied.append(f"{sw_aid}:{tag_name}")
        elif "pid faceplate" in otype.lower():
            for pid_aid, pid_t in (
                ("uiTagControl_PV", pv_tag or tag_name),
                ("uiTagControl_SP", sp_tag or write_tag or tag_name),
                ("uiTagControl_Output", output_tag or indicator_tag or tag_name),
                ("uiTagControl_Mode", mode_tag),
                ("uiTagControl_Alarm", alarm_tag),
            ):
                if pid_t and _first(pid_aid) is not None and _set_tag_in_container(pid_aid, str(pid_t)):
                    applied.append(f"{pid_aid}:{pid_t}")
        elif "radio button" in otype.lower():
            rb_step_tags = spec.get("step_tags")
            b_cnt_rb = spec.get("button_count") if spec.get("button_count") is not None else (
                spec.get("number_of_buttons")
                if spec.get("number_of_buttons") is not None
                else (len(rb_step_tags) if isinstance(rb_step_tags, list) and len(rb_step_tags) >= 2 else None)
            )
            if isinstance(rb_step_tags, list) and rb_step_tags and not tag_name:
                if _first("radioButton_TagAssign_Discrete") is not None:
                    _click_elem(_first("radioButton_TagAssign_Discrete"))
                    time.sleep(0.05)
                    by_aid.clear()
                    _index_tree(root)
                if b_cnt_rb is not None and _type_spinner("numericUpDown_NumberOfButtons", int(b_cnt_rb)):
                    applied.append(f"button_count:{int(b_cnt_rb)}")
                    time.sleep(0.05)
                    by_aid.clear()
                    _index_tree(root)
                for idx_rbt, rbt in enumerate(rb_step_tags[:16], start=1):
                    if rbt and _set_tag_in_container(f"uiTagControl{idx_rbt}", str(rbt)):
                        applied.append(f"radio_tag[{idx_rbt}]:{rbt}")
            elif tag_name:
                if _first("radioButton_TagAssign_Word") is not None:
                    _click_elem(_first("radioButton_TagAssign_Word"))
                    time.sleep(0.06)
                    by_aid.clear()
                    _index_tree(root)
                if b_cnt_rb is not None and _type_spinner("numericUpDown_NumberOfButtons", int(b_cnt_rb)):
                    applied.append(f"button_count:{int(b_cnt_rb)}")
                    time.sleep(0.05)
                    by_aid.clear()
                    _index_tree(root)
                bound_rb = False
                for rb_cont in ("uiTagControl1", "uiTagControl_Tag", "uiTagControl_WordTag"):
                    if _first(rb_cont) is not None and _set_tag_in_container(rb_cont, str(tag_name)):
                        applied.append(f"tag_name:{tag_name}")
                        bound_rb = True
                        break
                if not bound_rb:
                    for dyn_aid in sorted(by_aid):
                        if dyn_aid.startswith("uiTagControl") and _set_tag_in_container(dyn_aid, str(tag_name)):
                            applied.append(f"tag_name({dyn_aid}):{tag_name}")
                            break
        elif tag_name or string_tag or trigger_tag:
            eff_primary = str(tag_name or string_tag or trigger_tag)
            expect_str = "text entry" in otype.lower() or (string_tag is not None and not tag_name)
            known_tag_containers = (
                "uiTagControl_Tag",
                "uiTagControl1",
                "uiTagControl_Entry",
                "uiTagControl_Display",
                "uiTagControl_StringTag",
                "uiTagControl_TagName",
                "uiTagControl_SwitchTag",
                "uiTagControl_PushButtonTag",
                "uiTagControl_ButtonTag",
                "uiTagControl_Button",
                "uiTagControl_Notification",
            )
            bound_primary = False
            for tag_cont in known_tag_containers:
                if _first(tag_cont) is not None:
                    if _set_tag_in_container(
                        tag_cont, eff_primary, expect_string=expect_str or tag_cont == "uiTagControl_StringTag"
                    ):
                        applied.append(f"tag_name:{eff_primary}")
                        bound_primary = True
                        break
            if not bound_primary:
                for dyn_aid in sorted(by_aid):
                    if dyn_aid.startswith("uiTagControl") and _set_tag_in_container(
                        dyn_aid, eff_primary, expect_string=expect_str
                    ):
                        applied.append(f"tag_name({dyn_aid}):{eff_primary}")
                        break
            if indicator_tag and _first("checkBox_UseDisplayTag") is not None:
                cb_ud = _first("checkBox_UseDisplayTag")
                if cb_ud is not None and cb_ud.handle:
                    self._set_checkbox_hwnd(int(cb_ud.handle), True)
                    time.sleep(0.04)
                    by_aid.clear()
                    _index_tree(root)
                if _set_tag_in_container("uiTagControl_Display", str(indicator_tag)):
                    applied.append(f"display_tag:{indicator_tag}")

        # 5. Numeric Digits & Leading Zeros
        tot_digits = spec.get("total_digits")
        frac_digits = spec.get("fractional_digits")
        if tot_digits is not None and _type_spinner("numericUpDown_TotalDigits", int(tot_digits)):
            applied.append(f"total_digits:{int(tot_digits)}")
        if frac_digits is not None and _type_spinner("numericUpDown_FractionalDigits", int(frac_digits)):
            applied.append(f"fractional_digits:{int(frac_digits)}")

        if spec.get("leading_zeros") is not None:
            cb_just = _first("comboBox_Justify")
            if cb_just is not None and cb_just.handle:
                want_lz = bool(spec["leading_zeros"])
                target_j = "Leading Zeros" if want_lz else "Leading Spaces"
                if self._select_combo_hwnd_text(int(cb_just.handle), target_j) >= 0:
                    applied.append(f"leading_zeros:{want_lz}")

        # 5b. Shape Line Width & Fill checkbox
        if is_shape and spec.get("line_width") is not None:
            if _type_spinner("numericUpDown_LineWidth", int(spec["line_width"])):
                applied.append(f"line_width:{int(spec['line_width'])}")

        back_col = spec.get("back_color") if spec.get("back_color") is not None else spec.get("fill_color")
        text_col = spec.get("text_color")
        line_col = spec.get("line_color") if spec.get("line_color") is not None else spec.get("border_color")
        off_bg = spec.get("off_back_color") if spec.get("off_back_color") is not None else back_col
        on_bg = spec.get("on_back_color") if spec.get("on_back_color") is not None else back_col
        off_fg = spec.get("off_text_color") if spec.get("off_text_color") is not None else text_col
        on_fg = spec.get("on_text_color") if spec.get("on_text_color") is not None else text_col

        if is_shape and back_col is not None:
            cb_fill = _first("checkBox_UseFill")
            if cb_fill is not None and cb_fill.handle:
                if self._set_checkbox_hwnd(int(cb_fill.handle), True):
                    applied.append("fill_enabled:True")
                    time.sleep(0.05)
                    by_aid.clear()
                    _index_tree(root)

        # 6. Font Bold + Font Size
        font_size = spec.get("font_size")
        bold_spec = spec.get("bold")
        font_size_done = False

        if bold_spec is not None:
            want_bold = bool(bold_spec)
            font_btn_containers = [
                aid
                for aid in (
                    "uiFontDlgButton_OFFText",
                    "uiFontDlgButton_ONText",
                    "uiFontDlgButton_Text",
                    "uiFontDlgButton_Disp",
                    "uiFontDlgButton_Font",
                    "uiFontDlgButton_ObjectText",
                )
                if _first(aid) is not None
            ]
            for idx_fb, cont_aid in enumerate(font_btn_containers):
                fbtn = _child_with_aid(cont_aid, "button_CallFontDlg") or _first(cont_aid)
                if fbtn is not None and fbtn.handle:
                    if self._apply_ea9_font_dialog(
                        dlg_pid,
                        int(fbtn.handle),
                        bold=want_bold,
                        font_size=int(font_size) if font_size is not None else None,
                        exclude_hwnds=base_excl,
                    ):
                        applied.append(f"bold[{idx_fb}]:{want_bold}")
                        if font_size is not None:
                            applied.append(f"font_size[{idx_fb}]:{int(font_size)}")
                            font_size_done = True

        if font_size is not None and not font_size_done:
            sz_str = str(int(font_size))
            size_containers = [
                aid
                for aid in (
                    "uiFontSizeComboBox_OFFText",
                    "uiFontSizeComboBox_ONText",
                    "uiFontSizeComboBox_Text",
                    "uiFontSizeComboBox_Disp",
                    "uiFontSizeComboBox_TextSize",
                    "uiFontSizeComboBox_ObjectText",
                )
                if _first(aid) is not None
            ]
            for idx_sc, cont_aid in enumerate(size_containers):
                scb = _child_with_aid(cont_aid, "comboBox_FontSize")
                if scb is not None and scb.handle:
                    if self._select_combo_hwnd_text(int(scb.handle), sz_str) < 0:
                        for ch_h, ch_cls, _cid in self._enum_child_hwnds(int(scb.handle)):
                            if "edit" in ch_cls.lower():
                                self._send_msg_timeout(ch_h, self.WM_SETTEXT, 0, sz_str)
                                break
                    applied.append(f"font_size[{idx_sc}]:{int(font_size)}")

        # 7. 128-Swatch Color Pickers
        def _pick_palette(palette_aid: str, swatch_idx: int | None, label_key: str) -> None:
            if swatch_idx is None:
                return
            pal = _first(palette_aid)
            if pal is None:
                return
            _click_elem(pal)
            time.sleep(0.06)
            if self.pick_ea9_color_swatch(main_hwnd, dlg_pid, int(swatch_idx), exclude_hwnds=base_excl):
                applied.append(f"{label_key}:{int(swatch_idx)}")

        if _first("uiColorPalette_OFFBack") is not None:
            _pick_palette("uiColorPalette_OFFText", off_fg, "off_text_color")
            _pick_palette("uiColorPalette_OFFBack", off_bg, "off_back_color")
            _pick_palette("uiColorPalette_ONText", on_fg, "on_text_color")
            _pick_palette("uiColorPalette_ONBack", on_bg, "on_back_color")
        elif is_shape:
            _pick_palette("uiColorPalette_LineColor", line_col, "line_color")
            _pick_palette("uiColorPalette_OutlineColor", line_col, "line_color")
            # EA9 Rectangle / Circle / Triangle enable uiColorPalette_FillOn once checkBox_UseFill is checked above
            want_fill_col = off_bg if off_bg is not None else back_col
            if _is_elem_enabled(_first("uiColorPalette_FillOff")):
                _pick_palette("uiColorPalette_FillOff", want_fill_col, "fill_color")
            if _is_elem_enabled(_first("uiColorPalette_FillOn")):
                _pick_palette("uiColorPalette_FillOn", on_bg if on_bg is not None else want_fill_col, "fill_color")
            if _first("uiColorPalette_InteriorColor") is not None:
                _pick_palette("uiColorPalette_InteriorColor", want_fill_col, "fill_color")
            if (
                want_fill_col is not None
                and _first("uiColorPalette_FillOff") is None
                and _first("uiColorPalette_FillOn") is None
                and _first("uiColorPalette_InteriorColor") is None
            ):
                _pick_palette("uiColorPalette_Back", want_fill_col, "fill_color")
                _pick_palette("uiColorPalette_FillColor", want_fill_col, "fill_color")
        elif _first("uiColorPalette_TextColor") is not None:
            _pick_palette("uiColorPalette_TextColor", text_col, "text_color")
            _pick_palette("uiColorPalette_BackColor", back_col, "back_color")
        elif _first("uiColorPalette_ObjectBack") is not None:
            _pick_palette("uiColorPalette_ObjectText", text_col, "text_color")
            _pick_palette("uiColorPalette_ObjectBack", back_col, "back_color")
        else:
            _pick_palette("uiColorPalette_Text", text_col, "text_color")
            _pick_palette("uiColorPalette_Back", back_col, "back_color")

        # 8. 3x3 Text Alignment Picker
        alignment = spec.get("alignment")
        if alignment:
            for align_aid in (
                "uiAlignment_OFFText",
                "uiAlignment_ONText",
                "uiAlignment_Text",
                "uiAlignment_Align",
                "uiAlignment_ObjectText",
            ):
                al_ctrl = _first(align_aid)
                if al_ctrl is not None:
                    ar = al_ctrl.rectangle()
                    self.click_screen(ar.right - 12, (ar.top + ar.bottom) // 2)
                    time.sleep(0.06)
                    if self._pick_ea9_alignment(main_hwnd, dlg_pid, str(alignment), exclude_hwnds=base_excl):
                        applied.append(f"alignment({align_aid}):{alignment}")

        # 9. Transparent checkbox & Frame Type (uiDisplayFrameEx -> 'None' vs 'Default')
        if spec.get("transparent") is not None:
            cb_tr = _first("checkBox_Transparent")
            if cb_tr is not None and cb_tr.handle:
                if self._set_checkbox_hwnd(int(cb_tr.handle), bool(spec["transparent"])):
                    applied.append(f"transparent:{bool(spec['transparent'])}")

        if spec.get("display_frame") is not None:
            want_frame = bool(spec["display_frame"])
            frame_ex = _first("uiDisplayFrameEx")
            if frame_ex is not None:
                lbl_sel = _child_with_aid("uiDisplayFrameEx", "label_Select")
                btn_main = _child_with_aid("uiDisplayFrameEx", "button_Main") or frame_ex
                cur_lbl = str(lbl_sel.window_text() or "").strip().lower() if lbl_sel is not None else ""
                need_change = (not want_frame and cur_lbl != "none") or (want_frame and cur_lbl == "none")
                if need_change:
                    _click_elem(btn_main)
                    time.sleep(0.08)
                    fpop = self._find_pid_top_hwnd(
                        dlg_pid, class_prefix="WindowsForms10.Window.", exclude_hwnds=base_excl
                    )
                    if fpop:
                        fw = self._window_from_handle(fpop)
                        imgs = [
                            fd
                            for fd in fw.descendants()
                            if str(fd.element_info.automation_id or "") == "UIImageElement"
                        ]
                        target_idx = 0 if not want_frame else (1 if len(imgs) > 1 else 0)
                        if imgs and target_idx < len(imgs):
                            _click_elem(imgs[target_idx])
                            applied.append(f"display_frame:{want_frame}")
                            time.sleep(0.06)
                        else:
                            self.close_window(fpop)

        # 10. Simulate Preview Toggle -> OFF (checkBox_SimulateONOFF text == 'ON')
        if spec.get("simulate_off", True):
            sim_cb = _first("checkBox_SimulateONOFF")
            if sim_cb is not None:
                sim_txt = str(sim_cb.window_text() or "").strip().upper()
                if sim_txt == "ON":
                    _click_elem(sim_cb)
                    applied.append("simulate:OFF")
                    time.sleep(0.03)

        # =====================================================================
        # V2.0 Multi-Tab Complex Objects + Universal Option / Password Tabs
        # =====================================================================

        def _switch_ppg_tab(tab_name: str) -> bool:
            for d in root.descendants():
                try:
                    if (
                        str(d.element_info.control_type or "") == "TabItem"
                        and str(d.window_text() or "").strip().lower() == tab_name.strip().lower()
                    ):
                        _click_elem(d)
                        time.sleep(0.14)
                        by_aid.clear()
                        _index_tree(root)
                        return True
                except Exception:
                    continue
            return False

        def _set_raw_edit_or_rich(container_aid: str, child_aid: str, text_val: str) -> bool:
            el = _child_with_aid(container_aid, child_aid) or _first(child_aid)
            if el is None:
                return False
            eh = int(el.handle or 0)
            is_numeric_box = "numeric" in child_aid.lower() or "numeric" in container_aid.lower()
            if is_numeric_box:
                if eh:
                    rc = _RECT()
                    if self._user32.GetWindowRect(eh, ctypes.byref(rc)):
                        self.click_screen((rc.left + rc.right) // 2, (rc.top + rc.bottom) // 2)
                    else:
                        _click_elem(el)
                else:
                    _click_elem(el)
                time.sleep(0.035)
                pwa_send_keys("{HOME}+{END}" + escape_pywinauto_keys(str(text_val)), pause=0.01)
                time.sleep(0.03)
                return True
            if eh:
                val_to_write = (
                    _normalize_multiline_caption(str(text_val))
                    if "richtextbox" in child_aid.lower()
                    else str(text_val)
                )
                self._send_msg_timeout(eh, self.WM_SETTEXT, 0, val_to_write)
                parent_eh = int(self._user32.GetParent(eh) or 0)
                cid_eh = int(self._user32.GetDlgCtrlID(eh) or 0)
                if parent_eh:
                    self._send_msg_timeout(parent_eh, self.WM_COMMAND, ((0x0300 & 0xFFFF) << 16) | (cid_eh & 0xFFFF), eh)
            else:
                _click_elem(el)
                time.sleep(0.03)
                pwa_send_keys(
                    "{HOME}+{END}{BACKSPACE}"
                    + escape_pywinauto_keys(str(text_val), multiline="richtextbox" in child_aid.lower()),
                    pause=0.01,
                )
            return True

        # 10b. Static Bitmap / Bitmap Button / Dynamic Bitmap local disk image binding
        def _load_bitmap_from_disk(container_aid: str, img_path_val: Any, label_key: str) -> bool:
            if not img_path_val:
                return False
            p_img = Path(str(img_path_val))
            if not p_img.is_file():
                raise FileNotFoundError(f"Bitmap image file not found: {img_path_val}")
            disk_btn = _child_with_aid(container_aid, "button_Disk") or _first("button_Disk")
            if disk_btn is None:
                return False
            # EA9's Open dialog filters for Windows 24-bit Bitmap files (*.bmp); auto-convert PNG/JPG/WEBP seamlessly!
            import tempfile

            staged_bmp: Path | None = None
            load_target = p_img.resolve()
            if p_img.suffix.lower() != ".bmp":
                from PIL import Image as _PilImage

                staged_bmp = Path(tempfile.gettempdir()) / f"cmore_ea9_{p_img.stem}_{int(time.time() * 1000)}.bmp"
                _PilImage.open(p_img).convert("RGB").save(staged_bmp, format="BMP")
                load_target = staged_bmp.resolve()

            try:
                _click_elem(disk_btn)
                open_h = 0
                dl_open = time.time() + 2.5
                while time.time() < dl_open:
                    time.sleep(0.05)
                    open_h = self._find_pid_top_hwnd(dlg_pid, class_name="#32770", exclude_hwnds=base_excl)
                    if open_h:
                        break
                if not open_h:
                    return False
                self.complete_file_dialog(open_h, str(load_target), mode="open", timeout=4.0)
                time.sleep(0.20)
                # Confirm any post-open resize / color notice popup if EA9 displays one
                extra_pop = self._find_pid_top_hwnd(dlg_pid, class_name="#32770", exclude_hwnds=base_excl)
                if extra_pop and extra_pop != open_h:
                    ok_b = int(self._user32.GetDlgItem(int(extra_pop), 1) or self._user32.GetDlgItem(int(extra_pop), 6) or 0)
                    if ok_b:
                        self._user32.PostMessageW(ok_b, self.BM_CLICK, 0, 0)
                        time.sleep(0.12)
                applied.append(f"{label_key}:{p_img.name}")
                return True
            finally:
                if staged_bmp and staged_bmp.is_file():
                    try:
                        staged_bmp.unlink()
                    except OSError:
                        pass

        img_path = spec.get("image_path")
        off_img_path = spec.get("off_image_path") or img_path
        on_img_path = spec.get("on_image_path") or img_path
        if img_path and _first("uiBitmapControl_Image") is not None:
            _load_bitmap_from_disk("uiBitmapControl_Image", img_path, "image_path")
        if off_img_path and _first("uiBitmapControl_OFF") is not None:
            _load_bitmap_from_disk("uiBitmapControl_OFF", off_img_path, "off_image_path")
        if on_img_path and _first("uiBitmapControl_ON") is not None:
            _load_bitmap_from_disk("uiBitmapControl_ON", on_img_path, "on_image_path")
        if off_img_path and _first("uiBitmapControl_OFFBitmap") is not None:
            _load_bitmap_from_disk("uiBitmapControl_OFFBitmap", off_img_path, "off_image_path")
        if on_img_path and _first("uiBitmapControl_ONBitmap") is not None:
            _load_bitmap_from_disk("uiBitmapControl_ONBitmap", on_img_path, "on_image_path")

        # 11. QR Object (50155): qr_text / source text, error_level (L/M/Q/H), version
        qr_text = spec.get("qr_text") if spec.get("qr_text") is not None else (
            label_val if otype.upper() == "QR" else None
        )
        if otype.upper() == "QR":
            eff_qr_ver = spec.get("qr_version")
            if eff_qr_ver is None and qr_text is not None and len(str(qr_text)) > 20:
                # Auto-select QR Version >= 5 (or 6 for >64 chars) so QR capacity accommodates full URLs
                eff_qr_ver = 6 if len(str(qr_text)) > 64 else 5
            if spec.get("error_level"):
                cb_err = _first("comboBox_ErrorLevel")
                if cb_err is not None and cb_err.handle:
                    if self._select_combo_hwnd_text(int(cb_err.handle), str(spec["error_level"])) >= 0:
                        applied.append(f"error_level:{spec['error_level']}")
            if eff_qr_ver is not None:
                cb_ver = _first("comboBox_Version")
                if cb_ver is not None and cb_ver.handle:
                    if self._select_combo_hwnd_text(int(cb_ver.handle), str(eff_qr_ver)) >= 0:
                        applied.append(f"qr_version:{eff_qr_ver}")
            if qr_text is not None:
                if _set_raw_edit_or_rich("uiEmbeddedTextBox_QR", "richTextBox_Main", str(qr_text)):
                    applied.append(f"qr_text:{qr_text}")
            if back_col is not None:
                _pick_palette("uiColorPalette_ObjectBackColor", back_col, "back_color")

        # 12. Popup Window Frame (50242): popup_screen / target_screen, title_text, modal, trigger_tag
        if "popup window" in otype.lower():
            pop_scr = spec.get("popup_screen") if spec.get("popup_screen") is not None else target_scr
            if pop_scr is not None:
                cb_sn = _first("comboBox_ScreenNumber")
                if cb_sn is not None and cb_sn.handle:
                    if self._select_combo_hwnd_text(int(cb_sn.handle), str(int(pop_scr))) >= 0:
                        applied.append(f"popup_screen:{int(pop_scr)}")
            title_txt = spec.get("title_text") if spec.get("title_text") is not None else label_val
            if title_txt is not None:
                cb_tb = _first("checkBox_ShowTitleBar")
                if cb_tb is not None and cb_tb.handle:
                    self._set_checkbox_hwnd(int(cb_tb.handle), True)
                    time.sleep(0.04)
                    by_aid.clear()
                    _index_tree(root)
                if _set_textbox("uiLanguageTextBox_Title", str(title_txt)):
                    applied.append(f"title_text:{title_txt}")
            if spec.get("modal") is not None:
                rb_m = _first("radioButton_Modal" if bool(spec["modal"]) else "radioButton_Modeless")
                if rb_m is not None:
                    _click_elem(rb_m)
                    applied.append(f"modal:{bool(spec['modal'])}")
            if trigger_tag:
                if _set_tag_in_container("uiTagControl_TriggerTag", str(trigger_tag), expect_string=False):
                    applied.append(f"trigger_tag:{trigger_tag}")

        # 13. Call Recipe (50171) & Recipe (50170)
        if "call recipe" in otype.lower():
            rsheet = spec.get("recipe_sheet")
            if rsheet:
                cb_rs = _first("comboBox_RecipeSheet")
                if cb_rs is not None and cb_rs.handle:
                    if self._select_combo_hwnd_text(int(cb_rs.handle), str(rsheet)) >= 0:
                        applied.append(f"recipe_sheet:{rsheet}")
            rmode = str(spec.get("recipe_mode") or "").strip().lower()
            if rmode:
                rm_aid = {
                    "edit": "radioButton_Type_Edit",
                    "download": "radioButton_Type_DownLoad",
                    "display_only": "radioButton_Type_DisplayOnly",
                    "display": "radioButton_Type_DisplayOnly",
                }.get(rmode)
                if rm_aid and _first(rm_aid) is not None:
                    _click_elem(_first(rm_aid))
                    applied.append(f"recipe_mode:{rmode}")
        elif otype.lower() == "recipe":
            we_tag = spec.get("write_event_tag") or trigger_tag
            if we_tag:
                cb_we = _first("checkBox_UseWriteEventTag")
                if cb_we is not None and cb_we.handle:
                    self._set_checkbox_hwnd(int(cb_we.handle), True)
                    time.sleep(0.04)
                    by_aid.clear()
                    _index_tree(root)
                if _set_tag_in_container("uiTagControl_WriteEventTag", str(we_tag)):
                    applied.append(f"write_event_tag:{we_tag}")

        # 14. Multi-State Text Indicator (50060): message_mode ('number' | 'bit') + 'Message' tab states list!
        states_list = spec.get("states")
        if "multi-state" in otype.lower():
            mmode = str(spec.get("message_mode") or "").strip().lower()
            is_bit_mode = mmode in ("bit", "bit_number")
            if mmode in ("number", "message_number", "value") or (
                not is_bit_mode and isinstance(states_list, list) and states_list
            ):
                rb_mn = _first("radioButton_Number_Image")
                if rb_mn is not None:
                    _click_elem(rb_mn)
                    time.sleep(0.06)
                    if mmode:
                        applied.append("message_mode:message_number")
            elif is_bit_mode:
                rb_bn = _first("radioButton_Number_Bit")
                if rb_bn is not None:
                    _click_elem(rb_bn)
                    time.sleep(0.06)
                    applied.append("message_mode:bit_number")

            non_prog_mode = str(spec.get("non_programmed_mode") or "blank").strip().lower()
            rb_np = {
                "blank": "radioButton_Default_BlankMessage",
                "previous": "radioButton_Default_PreviousMessage",
                "error": "radioButton_Default_ErrorMessage",
            }.get(non_prog_mode)
            if rb_np and _first(rb_np) is not None:
                _click_elem(_first(rb_np))
                applied.append(f"non_programmed:{non_prog_mode}")
                time.sleep(0.04)

            if isinstance(states_list, list) and states_list:
                if _switch_ppg_tab("Message"):
                    for st_idx, st in enumerate(states_list, start=1):
                        raw_st_num = (
                            st.get("state")
                            if st.get("state") is not None
                            else st.get("value")
                            if st.get("value") is not None
                            else st.get("number")
                            if st.get("number") is not None
                            else st.get("index")
                            if st.get("index") is not None
                            else st.get("bit", st_idx)
                        )
                        st_num = int(raw_st_num)
                        st_txt = str(st.get("text", st.get("message", f"State {st_num}")))
                        btn_add = _first("button_Add")
                        if _is_elem_enabled(btn_add):
                            _click_elem(btn_add)
                            time.sleep(0.08)
                            by_aid.clear()
                            _index_tree(root)
                        if _first("uiNumericTextBox_MessageNumber") is not None:
                            _set_raw_edit_or_rich("uiNumericTextBox_MessageNumber", "textBox_Numeric", str(st_num))
                        elif _first("numericUpDown_ImageNo") is not None:
                            _type_spinner("numericUpDown_ImageNo", st_num)
                        else:
                            cb_bno = _first("comboBox_BitNo")
                            if cb_bno is not None and cb_bno.handle:
                                if self._select_combo_hwnd_text(int(cb_bno.handle), str(st_num)) < 0:
                                    self._select_combo_hwnd_text(int(cb_bno.handle), str(st_idx))
                        _set_raw_edit_or_rich("uiEmbeddedTextBox_Message", "richTextBox_Main", st_txt)
                        st_fg = resolve_cmore_color_index(st.get("text_color", st.get("fg_color")))
                        st_bg = resolve_cmore_color_index(st.get("back_color", st.get("bg_color")))
                        _pick_palette("uiColorPalette_Text", st_fg, f"state[{st_num}].fg")
                        _pick_palette("uiColorPalette_Back", st_bg, f"state[{st_num}].bg")
                        # Step B: Click 'Set Attributes' (button_SetAttributes) to commit the row into listView_Message!
                        btn_set = _first("button_SetAttributes") or _first("button_ChangeAttributes")
                        if _is_elem_enabled(btn_set):
                            _click_elem(btn_set)
                            time.sleep(0.08)
                        applied.append(f"state[{st_num}]:{st_txt}")

        # 15. Line Trend Graph (50101): scale_min/scale_max on General + pens (1..16) on Pen tab + Save Log Data on Option tab!
        pens_list = spec.get("pens")
        if "trend graph" in otype.lower():
            if spec.get("scale_min") is not None:
                _set_raw_edit_or_rich("uiNumericTextBox_Scale_Min", "textBox_Numeric", str(spec["scale_min"]))
                applied.append(f"scale_min:{spec['scale_min']}")
            if spec.get("scale_max") is not None:
                _set_raw_edit_or_rich("uiNumericTextBox_Scale_Max", "textBox_Numeric", str(spec["scale_max"]))
                applied.append(f"scale_max:{spec['scale_max']}")
            if not pens_list and tag_name:
                pens_list = [{"tag_name": tag_name, "legend": label_val or tag_name, "color": line_col}]
            want_trend_log = spec.get("log_data")
            if want_trend_log is None and isinstance(pens_list, list):
                if any(isinstance(p, dict) and p.get("log_data") is True for p in pens_list):
                    want_trend_log = True
            if isinstance(pens_list, list) and pens_list:
                if _switch_ppg_tab("Pen"):
                    for p_idx, pen in enumerate(pens_list[:16], start=1):
                        if isinstance(pen, str):
                            p_tag, p_leg, p_col = pen, pen, None
                        else:
                            p_tag = str(pen.get("tag_name", pen.get("tag", "")))
                            p_leg = pen.get("legend", pen.get("label"))
                            p_col = resolve_cmore_color_index(pen.get("color"))
                        sfx = f"{p_idx:02d}"
                        if p_tag and _set_tag_in_container(f"uiTagControl_Pen_{sfx}", p_tag):
                            applied.append(f"pen[{sfx}].tag:{p_tag}")
                            time.sleep(0.06)  # Allow EA9 to enable Pen_(N+1) row after Pen_N tag is selected
                        if p_leg and _set_textbox(f"uiLanguageTextBox_Pen_{sfx}", str(p_leg)):
                            applied.append(f"pen[{sfx}].legend:{p_leg}")
                        if p_col is not None:
                            _pick_palette(f"uiColorPalette_Pen_{sfx}", p_col, f"pen[{sfx}].color")
            if want_trend_log is not None:
                if _switch_ppg_tab("Option"):
                    cb_slog = _first("checkBox_SaveLogData")
                    if cb_slog is not None:
                        want_b = bool(want_trend_log)
                        cur_b = False
                        try:
                            cur_b = bool(cb_slog.get_toggle_state() == 1)
                        except Exception:
                            if cb_slog.handle:
                                cur_b = self._read_checkbox_state_hwnd(int(cb_slog.handle))
                        if cur_b != want_b:
                            _click_elem(cb_slog)
                            time.sleep(0.12)
                        if want_b:
                            by_aid.clear()
                            _index_tree(root)
                            tb_lfn = _first("textBox_LogFileName")
                            if tb_lfn is not None and tb_lfn.handle:
                                cur_lfn = self._get_hwnd_text(int(tb_lfn.handle)).strip()
                                if not cur_lfn:
                                    self._send_msg_timeout(int(tb_lfn.handle), self.WM_SETTEXT, 0, "TrendLog")
                        applied.append(f"log_data:{want_b}")

        # 15b. Frame (50005) colors & Set Language (50254) target language slot
        if otype.lower() == "frame":
            f_fill = resolve_cmore_color_index(spec.get("fill_color"))
            if f_fill is None:
                f_fill = back_col
            f_line = resolve_cmore_color_index(spec.get("line_color"))
            if f_line is None:
                f_line = resolve_cmore_color_index(spec.get("border_color"))
            if f_fill is not None:
                _pick_palette("uiColorPalette_InteriorColor", f_fill, "interior_color")
            if f_line is not None:
                _pick_palette("uiColorPalette_OutlineColor", f_line, "outline_color")
            tl_col = resolve_cmore_color_index(spec.get("top_left_color"))
            br_col = resolve_cmore_color_index(spec.get("bottom_right_color"))
            if tl_col is not None:
                _pick_palette("uiColorPalette_TopLeftColor", tl_col, "top_left_color")
            if br_col is not None:
                _pick_palette("uiColorPalette_BottomRightColor", br_col, "bottom_right_color")

        lang_slot_val = spec.get("language_number") if spec.get("language_number") is not None else spec.get("language_slot")
        if "set language" in otype.lower() and lang_slot_val is not None:
            cb_pl = _first("comboBox_PanelLanguage")
            if cb_pl is not None and cb_pl.handle:
                lnum = int(lang_slot_val)
                if not self._select_combo_hwnd_text(int(cb_pl.handle), f"Language {lnum}") >= 0:
                    self.select_combo(dialog_handle, ControlSpec(automation_id="comboBox_PanelLanguage"), index=max(0, lnum - 1))
                applied.append(f"language_number:{lnum}")

        # 16. Alarm List (50182): Display tab button options
        if "alarm list" in otype.lower() and spec.get("show_confirm_buttons") is not None:
            if _switch_ppg_tab("Display"):
                want_cb = bool(spec["show_confirm_buttons"])
                for cb_aid in ("checkBox_UseKeyButtonAll", "checkBox_Show_Confirm", "checkBox_Show_ConfirmAll"):
                    el = _first(cb_aid)
                    if el is not None and el.handle:
                        self._set_checkbox_hwnd(int(el.handle), want_cb)
                applied.append(f"show_confirm_buttons:{want_cb}")

        # 16b. V2.4 Extended Widget Property Coverage (Meters, Sliders, Numeric Entry, Switches, Thumbwheel, Key Button, Screen Selector, Multi-State/Animation Bitmap)
        eff_min = spec.get("entry_min") if spec.get("entry_min") is not None else spec.get("scale_min")
        eff_max = spec.get("entry_max") if spec.get("entry_max") is not None else spec.get("scale_max")
        if (eff_min is not None or eff_max is not None) and "trend graph" not in otype.lower():
            cb_rng = _first("checkBox_Range")
            if cb_rng is not None and cb_rng.handle:
                self._set_checkbox_hwnd(int(cb_rng.handle), True)
                time.sleep(0.05)
                by_aid.clear()
                _index_tree(root)
            if eff_min is not None and _first("uiNumericTextBox_Range_Min") is not None:
                if _set_raw_edit_or_rich("uiNumericTextBox_Range_Min", "textBox_Numeric", str(eff_min)):
                    applied.append(f"range_min:{eff_min}")
            if eff_max is not None and _first("uiNumericTextBox_Range_Max") is not None:
                if _set_raw_edit_or_rich("uiNumericTextBox_Range_Max", "textBox_Numeric", str(eff_max)):
                    applied.append(f"range_max:{eff_max}")

        if spec.get("prefix") is not None and _first("textBox_Prefix") is not None:
            tb_p = _first("textBox_Prefix")
            if tb_p is not None and tb_p.handle:
                self._send_msg_timeout(int(tb_p.handle), self.WM_SETTEXT, 0, str(spec["prefix"]))
                applied.append(f"prefix:{spec['prefix']}")
        eff_suffix = spec.get("suffix") if spec.get("suffix") is not None else spec.get("units")
        if eff_suffix is not None and _first("textBox_Suffix") is not None:
            tb_s = _first("textBox_Suffix")
            if tb_s is not None and tb_s.handle:
                self._send_msg_timeout(int(tb_s.handle), self.WM_SETTEXT, 0, str(eff_suffix))
                applied.append(f"suffix:{eff_suffix}")

        if spec.get("major_divisions") is not None or spec.get("minor_divisions") is not None:
            cb_div = _first("checkBox_ShowDivisions")
            if cb_div is not None and cb_div.handle:
                self._set_checkbox_hwnd(int(cb_div.handle), True)
                time.sleep(0.04)
                by_aid.clear()
                _index_tree(root)
            if spec.get("major_divisions") is not None and _type_spinner("numericUpDown_NoOfMajor", int(spec["major_divisions"])):
                applied.append(f"major_divisions:{int(spec['major_divisions'])}")
            if spec.get("minor_divisions") is not None and _type_spinner("numericUpDown_NoOfMinor", int(spec["minor_divisions"])):
                applied.append(f"minor_divisions:{int(spec['minor_divisions'])}")

        if spec.get("show_digital_display") is not None and _first("checkBox_ShowDigitalDisplay") is not None:
            cb_dd = _first("checkBox_ShowDigitalDisplay")
            if cb_dd is not None and cb_dd.handle:
                self._set_checkbox_hwnd(int(cb_dd.handle), bool(spec["show_digital_display"]))
                applied.append(f"show_digital_display:{bool(spec['show_digital_display'])}")

        if "bar/circle meter" in otype.lower():
            bar_fg = resolve_cmore_color_index(spec.get("bar_color"))
            if bar_fg is None:
                bar_fg = resolve_cmore_color_index(spec.get("fill_color"))
            if bar_fg is not None:
                _pick_palette("uiColorPalette_GraphForeColor", bar_fg, "bar_color")
            if back_col is not None:
                _pick_palette("uiColorPalette_ObjectBackColor", back_col, "back_color")

        if "analog meter" in otype.lower():
            needle_c = resolve_cmore_color_index(spec.get("needle_color") or spec.get("line_color"))
            if needle_c is not None:
                _pick_palette("uiColorPalette_NeedleColor", needle_c, "needle_color")
            if back_col is not None:
                _pick_palette("uiColorPalette_ObjectBackColor", back_col, "back_color")
            alarm_bands = (
                ("HighHigh", spec.get("high_high_alarm")),
                ("High", spec.get("high_alarm")),
                ("Low", spec.get("low_alarm")),
                ("LowLow", spec.get("low_low_alarm")),
            )
            if any(v is not None for _k, v in alarm_bands):
                if _switch_ppg_tab("Alarm Band"):
                    for b_prefix, b_val in alarm_bands:
                        if b_val is None:
                            continue
                        cb_ab = _first(f"checkBox_{b_prefix}Alarm")
                        if cb_ab is not None and cb_ab.handle:
                            self._set_checkbox_hwnd(int(cb_ab.handle), True)
                            time.sleep(0.04)
                            by_aid.clear()
                            _index_tree(root)
                        if _set_raw_edit_or_rich(f"uiNumericTextBox_{b_prefix}Alarm", "textBox_Numeric", str(b_val)):
                            applied.append(f"alarm_band[{b_prefix}]:{b_val}")
                    _switch_ppg_tab("General")

        if "thumbwheel" in otype.lower():
            tw_digits = spec.get("digits") if spec.get("digits") is not None else tot_digits
            if tw_digits is not None and _type_spinner("numericUpDown_NumberWheel", int(tw_digits)):
                applied.append(f"digits:{int(tw_digits)}")
            if spec.get("rollover") is not None and _first("checkBox_Rollover") is not None:
                cb_ro = _first("checkBox_Rollover")
                if cb_ro is not None and cb_ro.handle:
                    self._set_checkbox_hwnd(int(cb_ro.handle), bool(spec["rollover"]))
                    applied.append(f"rollover:{bool(spec['rollover'])}")

        if "radio button" in otype.lower():
            b_cnt = spec.get("button_count") if spec.get("button_count") is not None else spec.get("number_of_buttons")
            if b_cnt is not None and not any(a.startswith("button_count:") for a in applied):
                if _type_spinner("numericUpDown_NumberOfButtons", int(b_cnt)):
                    applied.append(f"button_count:{int(b_cnt)}")
                    time.sleep(0.05)
                    by_aid.clear()
                    _index_tree(root)
            btn_lbls = spec.get("button_labels")
            if isinstance(btn_lbls, list) and btn_lbls:
                for idx_rb, bl in enumerate(btn_lbls[:16], start=1):
                    rb_sw = _first(f"radioButton_SwitchNo_{idx_rb:02d}")
                    if rb_sw is not None:
                        _click_elem(rb_sw)
                        time.sleep(0.04)
                        txt_rb = str(bl.get("text", bl.get("on_text", "")) if isinstance(bl, dict) else bl)
                        _set_textbox("uiLanguageTextBox_ONText", txt_rb)
                        _set_textbox("uiLanguageTextBox_OFFText", txt_rb)
                        applied.append(f"radio_label[{idx_rb}]:{txt_rb}")

        if "step switch" in otype.lower():
            step_tags = spec.get("step_tags")
            s_cnt = spec.get("step_count") if spec.get("step_count") is not None else (
                len(step_tags) if isinstance(step_tags, list) and len(step_tags) >= 2 else None
            )
            if s_cnt is not None and _type_spinner("numericUpDown_NumberOfSteps", int(s_cnt)):
                applied.append(f"step_count:{int(s_cnt)}")
                time.sleep(0.05)
                by_aid.clear()
                _index_tree(root)
            if isinstance(step_tags, list) and step_tags:
                for idx_sw, sw_t in enumerate(step_tags[:4], start=1):
                    if sw_t and _set_tag_in_container(f"uiTagControl_SW{idx_sw}", str(sw_t)):
                        applied.append(f"step_tag[{idx_sw}]:{sw_t}")
            elif tag_name:
                # Populate all enabled SW3/SW4 tag boxes too so EA9 never blocks OK on an empty step tag
                for sw_aid in ("uiTagControl_SW3", "uiTagControl_SW4"):
                    if _is_elem_enabled(_first(sw_aid)):
                        _set_tag_in_container(sw_aid, str(tag_name))
            btn_lbls = spec.get("button_labels")
            if isinstance(btn_lbls, list) and btn_lbls:
                for idx_ss, bl in enumerate(btn_lbls[:4], start=1):
                    rb_sw = _first(f"radioButton_SwitchNo_{idx_ss}")
                    if rb_sw is not None:
                        _click_elem(rb_sw)
                        time.sleep(0.04)
                        txt_ss = str(bl.get("text", bl.get("on_text", "")) if isinstance(bl, dict) else bl)
                        _set_textbox("uiLanguageTextBox_ONText", txt_ss)
                        _set_textbox("uiLanguageTextBox_OFFText", txt_ss)
                        applied.append(f"step_label[{idx_ss}]:{txt_ss}")

        if "tri-state switch" in otype.lower():
            step_tags = spec.get("step_tags")
            if isinstance(step_tags, list) and step_tags:
                for idx_ts, ts_aid in enumerate(("uiTagControl_Button1", "uiTagControl_Button2", "uiTagControl_Button3")):
                    if idx_ts < len(step_tags) and step_tags[idx_ts] and _first(ts_aid) is not None:
                        if _set_tag_in_container(ts_aid, str(step_tags[idx_ts])):
                            applied.append(f"{ts_aid}:{step_tags[idx_ts]}")
            btn_lbls = spec.get("button_labels")
            if isinstance(btn_lbls, list) and btn_lbls:
                for idx_tl, tl_aid in enumerate(("uiLanguageTextBox_Button1", "uiLanguageTextBox_Button2", "uiLanguageTextBox_Button3")):
                    if idx_tl < len(btn_lbls) and _set_textbox(tl_aid, str(btn_lbls[idx_tl])):
                        applied.append(f"tri_label[{idx_tl + 1}]:{btn_lbls[idx_tl]}")

        if "key button" in otype.lower():
            if label_val is not None and _set_textbox("uiLanguageTextBox_General_Text", str(label_val)):
                applied.append(f"key_button_label:{label_val}")
            if spec.get("key_text") is not None:
                if _first("radioButton_TextNumber") is not None:
                    _click_elem(_first("radioButton_TextNumber"))
                    time.sleep(0.04)
                tb_tn = _first("textBox_TextNumber")
                if tb_tn is not None and tb_tn.handle:
                    self._send_msg_timeout(int(tb_tn.handle), self.WM_SETTEXT, 0, str(spec["key_text"]))
                    applied.append(f"key_text:{spec['key_text']}")
            elif spec.get("control_key") is not None:
                if _first("radioButton_ControlKeyCode") is not None:
                    _click_elem(_first("radioButton_ControlKeyCode"))
                    time.sleep(0.05)
                    by_aid.clear()
                    _index_tree(root)
                cb_ck = _first("comboBox_ControlKeyCode")
                if cb_ck is not None and cb_ck.handle:
                    raw_ck = str(spec["control_key"]).strip()
                    ck_aliases = {
                        "clr": "Clear",
                        "clear": "Clear",
                        "bs": "Back Space",
                        "backspace": "Back Space",
                        "ent": "Enter",
                        "enter": "Enter",
                        "esc": "Esc",
                        "escape": "Esc",
                        "del": "Delete",
                        "up": "Up",
                        "down": "Down",
                        "left": "Left",
                        "right": "Right",
                    }
                    mapped_ck = ck_aliases.get(raw_ck.lower(), raw_ck)
                    if (
                        self._select_combo_hwnd_text(int(cb_ck.handle), mapped_ck) >= 0
                        or self._select_combo_hwnd_text(int(cb_ck.handle), raw_ck) >= 0
                    ):
                        applied.append(f"control_key:{mapped_ck}")
            elif spec.get("system_key") is not None:
                if _first("radioButton_SystemKeyCode") is not None:
                    _click_elem(_first("radioButton_SystemKeyCode"))
                    time.sleep(0.04)
                cb_sk = _first("comboBox_SystemKeyCode")
                if cb_sk is not None and cb_sk.handle:
                    if self._select_combo_hwnd_text(int(cb_sk.handle), str(spec["system_key"])) >= 0:
                        applied.append(f"system_key:{spec['system_key']}")

        if "screen selector" in otype.lower():
            stype = str(spec.get("selector_type") or "").strip().lower()
            if stype in ("popup", "static"):
                rb_st = _first("radioButton_ObjectType_Popup" if stype == "popup" else "radioButton_ObjectType_Static")
                if rb_st is not None:
                    _click_elem(rb_st)
                    applied.append(f"selector_type:{stype}")
            sel_screens = spec.get("screens")
            sel_all_scr = spec.get("select_all_screens")
            if _switch_ppg_tab("Screen"):
                cb_sa = _first("checkBox_SelectAll")

                def _is_sa_checked(el_cb: Any) -> bool:
                    if el_cb is None:
                        return False
                    if el_cb.handle:
                        return self._read_checkbox_state_hwnd(int(el_cb.handle))
                    try:
                        return int(el_cb.get_toggle_state()) == 1
                    except Exception:
                        return False

                def _lb_uia_items(lb_el: Any) -> list[Any]:
                    if lb_el is None:
                        return []
                    return [
                        ch
                        for ch in lb_el.children()
                        if str(ch.element_info.control_type or "") in ("ListItem", "DataItem")
                    ]

                if sel_all_scr is True:
                    if cb_sa is not None and not _is_sa_checked(cb_sa):
                        _click_elem(cb_sa)
                        time.sleep(0.06)
                    applied.append("select_all_screens:True")
                elif isinstance(sel_screens, list) and sel_screens:
                    want_sn_set = {int(x) for x in sel_screens}
                    if cb_sa is not None and _is_sa_checked(cb_sa):
                        _click_elem(cb_sa)
                        time.sleep(0.12)
                        by_aid.clear()
                        _index_tree(root)
                    lb_cur = _first("listBox_Current")
                    lb_av = _first("listBox_Available")
                    btn_del = _first("button_Delete")
                    btn_ad = _first("button_Add")
                    # Step A: Add any desired screen currently in listBox_Available -> listBox_Current
                    if lb_av is not None and lb_av.handle and btn_ad is not None:
                        for want_sn in sel_screens:
                            w_av = self._window_from_handle(int(lb_av.handle))
                            for av_it in _lb_uia_items(w_av):
                                raw_av = str(av_it.window_text() or "").strip()
                                tok_av = raw_av.split("-", 1)[0].strip().lstrip("#")
                                if tok_av.isdigit() and int(tok_av) == int(want_sn):
                                    _click_elem(av_it)
                                    time.sleep(0.06)
                                    _click_elem(btn_ad)
                                    applied.append(f"selector_added:{int(want_sn)}")
                                    time.sleep(0.08)
                                    break
                    # Step B: Remove unwanted screens from listBox_Current one-by-one (NEVER hitting 0 items, which crashes EAScreenSelector.dll!)
                    if lb_cur is not None and lb_cur.handle and btn_del is not None:
                        for _guard in range(30):
                            w_cur = self._window_from_handle(int(lb_cur.handle))
                            cur_items = _lb_uia_items(w_cur)
                            if len(cur_items) <= 1:
                                break
                            unwanted_el = None
                            for ci in cur_items:
                                raw_ci = str(ci.window_text() or "").strip()
                                tok_ci = raw_ci.split("-", 1)[0].strip().lstrip("#")
                                if tok_ci.isdigit() and int(tok_ci) not in want_sn_set:
                                    unwanted_el = ci
                                    break
                            if unwanted_el is None:
                                break
                            _click_elem(unwanted_el)
                            time.sleep(0.06)
                            _click_elem(btn_del)
                            time.sleep(0.08)
                        w_cur_final = self._window_from_handle(int(lb_cur.handle))
                        kept = []
                        for ci in _lb_uia_items(w_cur_final):
                            tok_ci = str(ci.window_text() or "").split("-", 1)[0].strip().lstrip("#")
                            if tok_ci.isdigit():
                                kept.append(int(tok_ci))
                        if kept:
                            applied.append(f"selector_screens:{kept}")
                    # Hard safety invariant: NEVER leave Screen Selector with 0 screens & SelectAll unchecked!
                    if lb_cur is not None and lb_cur.handle:
                        cnt_now = self._send_msg_timeout(int(lb_cur.handle), 0x018B, 0, 0)
                        if cnt_now <= 0 and cb_sa is not None and not _is_sa_checked(cb_sa):
                            _click_elem(cb_sa)
                            time.sleep(0.06)
                            applied.append("selector_safety_select_all:True")
                else:
                    lb_cur = _first("listBox_Current")
                    if len(_lb_uia_items(lb_cur)) == 0 and not _is_sa_checked(cb_sa):
                        btn_aa = _first("button_AddAll")
                        if _is_elem_enabled(btn_aa):
                            _click_elem(btn_aa)
                            applied.append("selector_default_add_all:True")
                        elif cb_sa is not None:
                            _click_elem(cb_sa)
                            applied.append("select_all_screens:True")
                _switch_ppg_tab("General")

        if "multi-state bitmap" in otype.lower() and isinstance(states_list, list) and states_list:
            if _switch_ppg_tab("Image"):
                for st_i, st_d in enumerate(states_list):
                    if not isinstance(st_d, dict) or not st_d.get("image_path"):
                        continue
                    if st_i >= 2:
                        add_sb = _child_with_aid("uiSplitButton_Add", "button_Main") or _first("uiSplitButton_Add")
                        if add_sb is not None:
                            _click_elem(add_sb)
                            time.sleep(0.06)
                    lv_im = _first("listView_Image")
                    if lv_im is not None:
                        try:
                            im_rows = [r for r in lv_im.children() if str(r.element_info.control_type or "") in ("ListItem", "DataItem")]
                            if st_i < len(im_rows):
                                _click_elem(im_rows[st_i])
                                time.sleep(0.04)
                        except Exception:
                            pass
                    _load_bitmap_from_disk("uiBitmapControl_MultiState", st_d["image_path"], f"state_bitmap[{st_i}]")
                _switch_ppg_tab("General")

        if "animation bitmap" in otype.lower():
            if img_path and _first("uiBitmapControl_MultiState") is not None:
                _load_bitmap_from_disk("uiBitmapControl_MultiState", img_path, "animation_image_path")
            x_tag = spec.get("x_tag")
            y_tag = spec.get("y_tag")
            rot_tag = spec.get("rotation_tag")
            if x_tag or y_tag:
                if _switch_ppg_tab("Move"):
                    cb_mv = _first("checkBox_UseMovingAnimation")
                    if cb_mv is not None and cb_mv.handle:
                        self._set_checkbox_hwnd(int(cb_mv.handle), True)
                        time.sleep(0.05)
                        by_aid.clear()
                        _index_tree(root)
                    if _first("radioButton_Axis") is not None:
                        _click_elem(_first("radioButton_Axis"))
                        time.sleep(0.04)
                        by_aid.clear()
                        _index_tree(root)
                    if x_tag and _set_tag_in_container("uiTagControl_Move_XAxis", str(x_tag)):
                        applied.append(f"x_tag:{x_tag}")
                    if y_tag and _set_tag_in_container("uiTagControl_Move_YAxis", str(y_tag)):
                        applied.append(f"y_tag:{y_tag}")
            if rot_tag:
                if _switch_ppg_tab("Rotation"):
                    cb_rot = _first("checkBox_UseRotationAnimation")
                    if cb_rot is not None and cb_rot.handle:
                        self._set_checkbox_hwnd(int(cb_rot.handle), True)
                        time.sleep(0.05)
                        by_aid.clear()
                        _index_tree(root)
                    if _set_tag_in_container("uiTagControl_Rotation_TagName", str(rot_tag)):
                        applied.append(f"rotation_tag:{rot_tag}")

        # Optional groupBox_General_Label header caption ('header_label') & object 'description'
        hdr_lbl = spec.get("header_label")
        if hdr_lbl is not None:
            for d_lbl in root.descendants():
                try:
                    if str(d_lbl.element_info.automation_id or "") == "checkBox_General_Label" and d_lbl.handle:
                        self._set_checkbox_hwnd(int(d_lbl.handle), True)
                        time.sleep(0.05)
                        break
                except Exception:
                    continue
            for d_lbl in root.descendants():
                try:
                    if str(d_lbl.element_info.automation_id or "") == "uiLanguageTextBox_Label":
                        for sub_l in d_lbl.descendants():
                            if str(sub_l.element_info.automation_id or "") == "textBox_Main" and sub_l.handle:
                                self._send_msg_timeout(int(sub_l.handle), self.WM_SETTEXT, 0, str(hdr_lbl))
                                applied.append(f"header_label:{hdr_lbl}")
                                break
                        break
                except Exception:
                    continue

        if spec.get("description") is not None:
            tb_desc = _first("textBox_Description")
            if tb_desc is not None and tb_desc.handle:
                self._send_msg_timeout(int(tb_desc.handle), self.WM_SETTEXT, 0, str(spec["description"]))
                applied.append(f"description:{spec['description']}")

        # 17. Universal 'Option' Tab Object Visibility Tag & Object Name
        vis_tag = spec.get("visibility_tag")
        obj_custom_name = spec.get("object_name")
        if obj_custom_name:
            tb_nm = _first("textBox_Name")
            if tb_nm is not None and tb_nm.handle:
                self._send_msg_timeout(int(tb_nm.handle), self.WM_SETTEXT, 0, str(obj_custom_name))
                applied.append(f"object_name:{obj_custom_name}")

        if vis_tag:
            if _switch_ppg_tab("Option"):
                cb_use = _child_with_aid("uiVisibilityControl_Visible", "checkBox_Use") or _first("checkBox_Use")
                if cb_use is not None and cb_use.handle:
                    self._set_checkbox_hwnd(int(cb_use.handle), True)
                    time.sleep(0.08)
                    by_aid.clear()
                    _index_tree(root)
                if _set_tag_in_container("uiVisibilityControl_Visible", str(vis_tag), expect_string=False) or _set_tag_in_container("uiTagControl_Tag", str(vis_tag), expect_string=False):
                    applied.append(f"visibility_tag:{vis_tag}")
                vis_val = spec.get("visibility_value")
                if vis_val is not None:
                    _set_raw_edit_or_rich("textBox_CompareValue", "textBox_Numeric", str(vis_val))
                    applied.append(f"visibility_value:{vis_val}")
            else:
                applied.append("visibility_tag_unsupported_no_option_tab")

        # 18. Universal 'Password' Tab Group Enable (1..8)
        pw_groups = spec.get("password_groups")
        if pw_groups:
            if _switch_ppg_tab("Password"):
                cb_pwo = _first("checkBox_PasswordOption")
                if cb_pwo is not None and cb_pwo.handle:
                    self._set_checkbox_hwnd(int(cb_pwo.handle), True)
                    time.sleep(0.05)
                    by_aid.clear()
                    _index_tree(root)
                btn_off = _first("button_Password_AllOFF")
                if btn_off is not None:
                    _click_elem(btn_off)
                    time.sleep(0.04)
                grp_list = [pw_groups] if isinstance(pw_groups, int) else list(pw_groups)
                for g_num in grp_list:
                    g_cb = _first(f"checkBox_PasswordGroup_{int(g_num)}")
                    if g_cb is not None and g_cb.handle:
                        self._set_checkbox_hwnd(int(g_cb.handle), True)
                        applied.append(f"password_group:{int(g_num)}")

        by_aid.clear()
        root = None
        gc.collect()
        return {"ok": True, "applied": applied}

    def read_ea9_object_dialog(
        self,
        dialog_handle: int,
        *,
        include_tabs: bool = True,
        tab_filter: set[str] | None = None,
    ) -> dict[str, Any]:
        """Read configured tags, target screens, action modes, captions, spinners, and tabs from an open EA9 WinForms object dialog."""
        if not self._user32:
            return {"ok": False, "error": "Win32 unavailable"}

        dh = int(dialog_handle)
        dlg_info = self._window_info_from_hwnd(dh)
        root: Any = None

        tags: dict[str, str] = {}
        texts: dict[str, str] = {}
        numerics: dict[str, str] = {}
        checkboxes: dict[str, bool] = {}
        combos: dict[str, str] = {}
        selected_radios: list[dict[str, str]] = []
        selectable_screens: list[int] = []
        trend_pens: list[dict[str, str]] = []
        password_groups: list[int] = []
        tab_names: list[str] = []
        cancel_hwnd = 0

        def _read_combo_hwnd(h: int) -> str:
            if not h:
                return ""
            cur = self._send_msg_timeout(h, self.CB_GETCURSEL, 0, 0)
            if cur >= 0:
                tl = self._send_msg_timeout(h, self.CB_GETLBTEXTLEN, cur, 0)
                if tl >= 0:
                    bf = ctypes.create_unicode_buffer(max(1, tl) + 2)
                    self._send_msg_timeout(h, self.CB_GETLBTEXT, cur, ctypes.addressof(bf))
                    if bf.value.strip():
                        return bf.value.strip()
            txt_h = self._get_hwnd_text(h).strip()
            if txt_h:
                return txt_h
            for ch_h, ch_cls, _cid in self._enum_child_hwnds(h):
                if "edit" in ch_cls.lower():
                    et = self._get_hwnd_text(ch_h).strip()
                    if et:
                        return et
            return ""

        def _read_listbox_screens_hwnd(h: int) -> None:
            LB_GETCOUNT = 0x018B
            LB_GETTEXT = 0x0189
            LB_GETTEXTLEN = 0x018A
            cnt_lb = self._send_msg_timeout(h, LB_GETCOUNT, 0, 0)
            for idx_lb in range(max(0, cnt_lb)):
                tlen_lb = self._send_msg_timeout(h, LB_GETTEXTLEN, idx_lb, 0)
                if tlen_lb >= 0:
                    bf_lb = ctypes.create_unicode_buffer(max(1, tlen_lb) + 2)
                    self._send_msg_timeout(h, LB_GETTEXT, idx_lb, ctypes.addressof(bf_lb))
                    raw_lc = bf_lb.value.strip()
                    tok_l = raw_lc.split("-", 1)[0].strip().lstrip("#")
                    if tok_l.isdigit() and int(tok_l) not in selectable_screens:
                        selectable_screens.append(int(tok_l))

        # Fast path (~100 ms/tab vs ~1,400 ms/tab via UIA COM): query .NET WinForms WM_GETCONTROLNAME directly!
        used_fast_winforms = False
        tab_ctrl_hwnd = 0
        if self._kernel32 and "windowsforms10" in (dlg_info.class_name or "").lower():
            wm_getctrlname = int(self._user32.RegisterWindowMessageW("WM_GETCONTROLNAME") or 0)
            pid_dw = ctypes.c_uint32(0)
            self._user32.GetWindowThreadProcessId(dh, ctypes.byref(pid_dw))
            if wm_getctrlname and pid_dw.value:
                k32 = ctypes.WinDLL("kernel32", use_last_error=True)
                k32.OpenProcess.argtypes = [ctypes.c_uint32, ctypes.c_bool, ctypes.c_uint32]
                k32.OpenProcess.restype = ctypes.c_void_p
                k32.VirtualAllocEx.argtypes = [ctypes.c_void_p, ctypes.c_void_p, ctypes.c_size_t, ctypes.c_uint32, ctypes.c_uint32]
                k32.VirtualAllocEx.restype = ctypes.c_void_p
                k32.VirtualFreeEx.argtypes = [ctypes.c_void_p, ctypes.c_void_p, ctypes.c_size_t, ctypes.c_uint32]
                k32.ReadProcessMemory.argtypes = [ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_size_t, ctypes.POINTER(ctypes.c_size_t)]
                k32.WriteProcessMemory.argtypes = [ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_size_t, ctypes.POINTER(ctypes.c_size_t)]

                hp = k32.OpenProcess(0x0008 | 0x0010 | 0x0020, False, int(pid_dw.value))
                if hp:
                    mem = k32.VirtualAllocEx(hp, None, 2048, 0x3000, 0x04)
                    if mem:
                        try:
                            name_cache: dict[int, str] = {}
                            parent_cache: dict[int, int] = {}

                            def _ctrl_name(h: int) -> str:
                                if h in name_cache:
                                    return name_cache[h]
                                nlen = self._send_msg_timeout(h, wm_getctrlname, 512, int(mem))
                                val_nm = ""
                                if nlen > 0:
                                    buf_nm = ctypes.create_unicode_buffer(512)
                                    nread = ctypes.c_size_t(0)
                                    k32.ReadProcessMemory(hp, ctypes.c_void_p(int(mem)), buf_nm, 1024, ctypes.byref(nread))
                                    val_nm = buf_nm.value.strip()
                                name_cache[h] = val_nm
                                return val_nm

                            def _scan_visible_winforms() -> int:
                                nonlocal cancel_hwnd, tab_ctrl_hwnd
                                all_children = self._enum_child_hwnds(dh)
                                for ch_h, _cls, _cid in all_children:
                                    parent_cache[ch_h] = int(self._user32.GetParent(ch_h) or 0)

                                def _has_ancestor(h: int, target_aid: str) -> bool:
                                    cur_p = parent_cache.get(h, 0)
                                    hops = 0
                                    while cur_p and cur_p != dh and hops < 12:
                                        if _ctrl_name(cur_p) == target_aid:
                                            return True
                                        cur_p = parent_cache.get(cur_p, int(self._user32.GetParent(cur_p) or 0))
                                        hops += 1
                                    return False

                                def _nearest_prefix_ancestor(h: int, prefixes: tuple[str, ...]) -> str:
                                    cur_p = parent_cache.get(h, 0)
                                    hops = 0
                                    while cur_p and cur_p != dh and hops < 8:
                                        p_nm = _ctrl_name(cur_p)
                                        if p_nm.startswith(prefixes):
                                            return p_nm
                                        cur_p = parent_cache.get(cur_p, int(self._user32.GetParent(cur_p) or 0))
                                        hops += 1
                                    return ""

                                named_vis: list[tuple[int, str, str]] = []
                                for ch_h, ch_cls, _cid in all_children:
                                    nm = _ctrl_name(ch_h)
                                    if not nm:
                                        continue
                                    if nm == "button_Cancel":
                                        cancel_hwnd = ch_h
                                    elif nm == "tabControl_PPG":
                                        tab_ctrl_hwnd = ch_h
                                    if not self._user32.IsWindowVisible(ch_h):
                                        continue
                                    if nm == "checkBox_General_Label":
                                        checkboxes["header_label_enabled"] = self._read_checkbox_state_hwnd(ch_h)
                                    named_vis.append((ch_h, ch_cls, nm))

                                for ch_h, ch_cls, aid in named_vis:
                                    if (
                                        aid != "checkBox_General_Label"
                                        and not checkboxes.get("header_label_enabled", False)
                                        and _has_ancestor(ch_h, "groupBox_General_Label")
                                    ):
                                        continue

                                    if aid == "comboBox_TagSelect":
                                        cont_aid = _nearest_prefix_ancestor(ch_h, ("uiTagControl", "uiVisibilityControl"))
                                        if cont_aid:
                                            role = re.sub(r"^(uiTagControl_?|uiVisibilityControl_?)", "", cont_aid) or cont_aid
                                            tval = _read_combo_hwnd(ch_h)
                                            if tval:
                                                tags[role] = tval
                                        continue

                                    if aid in ("textBox_Main", "richTextBox_Main"):
                                        cont_aid = _nearest_prefix_ancestor(ch_h, ("uiLanguageTextBox", "uiEmbeddedTextBox"))
                                        if cont_aid:
                                            tkey = re.sub(r"^(uiLanguageTextBox_?|uiEmbeddedTextBox_?)", "", cont_aid) or cont_aid
                                            tv = self._get_hwnd_text(ch_h).strip()
                                            if tv:
                                                texts[tkey] = tv
                                        continue

                                    if aid == "textBox_Numeric":
                                        cont_aid = _nearest_prefix_ancestor(ch_h, ("uiNumericTextBox_",))
                                        if cont_aid and "Simulate" not in cont_aid:
                                            nkey = cont_aid.replace("uiNumericTextBox_", "")
                                            nv = self._get_hwnd_text(ch_h).strip()
                                            if nv != "":
                                                numerics[nkey] = nv
                                        continue

                                    if aid.startswith("numericUpDown_") and aid not in ("numericUpDown_ButtonNum",):
                                        nkey = aid.replace("numericUpDown_", "")
                                        for sub_h, sub_cls, _scid in self._enum_child_hwnds(ch_h):
                                            if "edit" in sub_cls.lower():
                                                nv = self._get_hwnd_text(sub_h).strip()
                                                if nv != "":
                                                    numerics[nkey] = nv
                                                break
                                        continue

                                    if aid in (
                                        "textBox_Name",
                                        "textBox_Description",
                                        "textBox_Prefix",
                                        "textBox_Suffix",
                                        "textBox_TextNumber",
                                        "textBox_LogFileName",
                                    ):
                                        tv = self._get_hwnd_text(ch_h).strip()
                                        if tv:
                                            texts[aid.replace("textBox_", "")] = tv
                                        continue

                                    if aid.startswith("radioButton_"):
                                        if aid.startswith(("radioButton_ObjectStyle", "radioButton_Label_", "radioButton_SwitchNo_")):
                                            continue
                                        rb_checked = self._send_msg_timeout(ch_h, self.BM_GETCHECK, 0, 0) == 1
                                        if not rb_checked:
                                            try:
                                                rb_el = self._window_from_handle(ch_h)
                                                rb_checked = bool(rb_el.is_selected())
                                            except Exception:
                                                rb_checked = False
                                        if rb_checked and not any(r["aid"] == aid for r in selected_radios):
                                            selected_radios.append({"aid": aid, "label": self._get_hwnd_text(ch_h).strip()})
                                        continue

                                    if aid.startswith("checkBox_") and not aid.startswith(
                                        ("checkBox_Simulate", "checkBox_Alignment", "checkBox_ONOFF")
                                    ):
                                        m_pw = re.match(r"^checkBox_PasswordGroup_(\d+)$", aid)
                                        is_chk = self._read_checkbox_state_hwnd(ch_h)
                                        if m_pw:
                                            if is_chk and int(m_pw.group(1)) not in password_groups:
                                                password_groups.append(int(m_pw.group(1)))
                                        else:
                                            checkboxes[aid.replace("checkBox_", "")] = is_chk
                                        continue

                                    if (
                                        aid.startswith("comboBox_")
                                        and "combobox" in ch_cls.lower()
                                        and aid not in ("comboBox_TagSelect", "comboBox_Language", "comboBox_Simulate", "comboBox_FontSize")
                                    ):
                                        cv = _read_combo_hwnd(ch_h)
                                        if cv:
                                            combos[aid.replace("comboBox_", "")] = cv
                                        continue

                                    if aid == "listBox_Current":
                                        before_sc = len(selectable_screens)
                                        _read_listbox_screens_hwnd(ch_h)
                                        if len(selectable_screens) == before_sc:
                                            try:
                                                lb_el = self._window_from_handle(ch_h)
                                                for li_c in lb_el.children():
                                                    raw_lc = str(li_c.window_text() or "").strip()
                                                    tok_l = raw_lc.split("-", 1)[0].strip().lstrip("#")
                                                    if tok_l.isdigit() and int(tok_l) not in selectable_screens:
                                                        selectable_screens.append(int(tok_l))
                                            except Exception:
                                                pass
                                        continue

                                return len(named_vis)

                            n_found = _scan_visible_winforms()
                            if n_found > 0:
                                used_fast_winforms = True
                                tab_click_targets: dict[str, tuple[int, int]] = {}
                                if tab_ctrl_hwnd:
                                    try:
                                        tc_el = self._window_from_handle(tab_ctrl_hwnd)
                                        for ti_el in tc_el.children():
                                            if str(ti_el.element_info.control_type or "") == "TabItem":
                                                tn = str(ti_el.window_text() or "").strip()
                                                if tn and tn not in tab_names:
                                                    tab_names.append(tn)
                                                if tn:
                                                    tr_rc = ti_el.rectangle()
                                                    tab_click_targets[tn.lower()] = (
                                                        (int(tr_rc.left) + int(tr_rc.right)) // 2,
                                                        (int(tr_rc.top) + int(tr_rc.bottom)) // 2,
                                                    )
                                    except Exception:
                                        pass

                                if include_tabs and tab_click_targets:
                                    self.bring_to_foreground(dh)
                                    allowed_lower = {t.lower() for t in tab_filter} if tab_filter is not None else None
                                    for extra_tab in ("Pen", "Screen", "Move", "Rotation", "Option", "Password"):
                                        et_low = extra_tab.lower()
                                        if allowed_lower is not None and et_low not in allowed_lower:
                                            continue
                                        if et_low in tab_click_targets:
                                            before_cnt = len(self._enum_child_hwnds(dh))
                                            tx, ty = tab_click_targets[et_low]
                                            self.click_screen(tx, ty)
                                            # Wait deterministically for WinForms TabPage creation & visibility (especially 16-pen Line Trend Graph)
                                            tab_dl = time.time() + (1.2 if extra_tab == "Pen" else 0.5)
                                            time.sleep(0.08)
                                            while time.time() < tab_dl:
                                                tp_ready = False
                                                for tp_h, _tp_cls, _tp_cid in self._enum_child_hwnds(tab_ctrl_hwnd):
                                                    if self._user32.GetParent(tp_h) == tab_ctrl_hwnd and self._user32.IsWindowVisible(tp_h):
                                                        tp_txt = self._get_hwnd_text(tp_h).strip().lower()
                                                        if tp_txt == et_low and len(self._enum_child_hwnds(tp_h)) >= (30 if extra_tab == "Pen" else 1):
                                                            tp_ready = True
                                                            break
                                                if tp_ready:
                                                    break
                                                if extra_tab == "Pen" and len(self._enum_child_hwnds(dh)) > before_cnt + 40:
                                                    time.sleep(0.08)
                                                    break
                                                time.sleep(0.06)
                                            _scan_visible_winforms()
                                            if extra_tab == "Pen":
                                                for p_idx in range(1, 17):
                                                    sfx = f"{p_idx:02d}"
                                                    ptag = tags.get(f"Pen_{sfx}")
                                                    if ptag:
                                                        trend_pens.append(
                                                            {
                                                                "pen": str(p_idx),
                                                                "tag_name": ptag,
                                                                "legend": texts.get(f"Pen_{sfx}", ""),
                                                            }
                                                        )
                        finally:
                            k32.VirtualFreeEx(hp, ctypes.c_void_p(int(mem)), 0, 0x8000)
                    k32.CloseHandle(hp)

        def _read_combo_val(cb_el: Any) -> str:
            h = int(cb_el.handle or 0)
            if h:
                cur = self._send_msg_timeout(h, self.CB_GETCURSEL, 0, 0)
                if cur >= 0:
                    tl = self._send_msg_timeout(h, self.CB_GETLBTEXTLEN, cur, 0)
                    if tl >= 0:
                        bf = ctypes.create_unicode_buffer(max(1, tl) + 2)
                        self._send_msg_timeout(h, self.CB_GETLBTEXT, cur, ctypes.addressof(bf))
                        if bf.value.strip():
                            return bf.value.strip()
                txt_h = self._get_hwnd_text(h).strip()
                if txt_h:
                    return txt_h
                for ch_h, ch_cls, _cid in self._enum_child_hwnds(h):
                    if "edit" in ch_cls.lower():
                        et = self._get_hwnd_text(ch_h).strip()
                        if et:
                            return et
            try:
                return str(cb_el.window_text() or "").strip()
            except Exception:
                return ""

        def _read_cb_checked(el: Any) -> bool:
            h = int(el.handle or 0)
            if h:
                return self._read_checkbox_state_hwnd(h)
            try:
                return int(el.get_toggle_state()) == 1
            except Exception:
                return False

        def _read_rb_checked(el: Any) -> bool:
            h = int(el.handle or 0)
            if h:
                st = self._send_msg_timeout(h, self.BM_GETCHECK, 0, 0)
                if st in (0, 1):
                    return st == 1
            try:
                return bool(el.is_selected())
            except Exception:
                try:
                    return int(el.get_toggle_state()) == 1
                except Exception:
                    return False

        def _scan_current_tab(node: Any, in_label_group: bool = False) -> None:
            try:
                kids = node.children()
            except Exception:
                return
            for c in kids:
                try:
                    aid = str(c.element_info.automation_id or "")
                    ct = str(c.element_info.control_type or "")
                    if ct == "TabItem":
                        tn = str(c.window_text() or "").strip()
                        if tn and tn not in tab_names:
                            tab_names.append(tn)
                    if not c.is_visible():
                        continue
                    next_in_lbl = in_label_group or (aid == "groupBox_General_Label")
                    if aid == "checkBox_General_Label":
                        checkboxes["header_label_enabled"] = _read_cb_checked(c)
                    if next_in_lbl and not checkboxes.get("header_label_enabled", False):
                        if aid == "groupBox_General_Label":
                            # Still check checkBox_General_Label inside groupBox_General_Label
                            for sub in c.children():
                                if str(sub.element_info.automation_id or "") == "checkBox_General_Label":
                                    checkboxes["header_label_enabled"] = _read_cb_checked(sub)
                            if not checkboxes.get("header_label_enabled", False):
                                continue

                    if aid.startswith(("uiTagControl", "uiVisibilityControl")):
                        role = re.sub(r"^(uiTagControl_|uiVisibilityControl_)", "", aid)
                        for sub in c.descendants():
                            if str(sub.element_info.automation_id or "") == "comboBox_TagSelect":
                                tval = _read_combo_val(sub)
                                if tval:
                                    tags[role] = tval
                                break
                        continue

                    if aid.startswith(("uiLanguageTextBox", "uiEmbeddedTextBox")):
                        tkey = re.sub(r"^(uiLanguageTextBox_|uiEmbeddedTextBox_)", "", aid)
                        for sub in c.descendants():
                            s_aid = str(sub.element_info.automation_id or "")
                            if s_aid in ("textBox_Main", "richTextBox_Main") and sub.handle:
                                tv = self._get_hwnd_text(int(sub.handle)).strip()
                                if tv:
                                    texts[tkey] = tv
                                break
                        continue

                    if aid.startswith("uiNumericTextBox_") and "Simulate" not in aid:
                        nkey = aid.replace("uiNumericTextBox_", "")
                        for sub in c.descendants():
                            if str(sub.element_info.automation_id or "") == "textBox_Numeric" and sub.handle:
                                nv = self._get_hwnd_text(int(sub.handle)).strip()
                                if nv != "":
                                    numerics[nkey] = nv
                                break
                        continue

                    if aid.startswith("numericUpDown_") and aid not in ("numericUpDown_ButtonNum",):
                        nkey = aid.replace("numericUpDown_", "")
                        for ch_h, ch_cls, _cid in self._enum_child_hwnds(int(c.handle or 0)):
                            if "edit" in ch_cls.lower():
                                nv = self._get_hwnd_text(ch_h).strip()
                                if nv != "":
                                    numerics[nkey] = nv
                                break
                        continue

                    if aid in ("textBox_Name", "textBox_Description", "textBox_Prefix", "textBox_Suffix", "textBox_TextNumber", "textBox_LogFileName"):
                        if c.handle:
                            tv = self._get_hwnd_text(int(c.handle)).strip()
                            if tv:
                                texts[aid.replace("textBox_", "")] = tv
                        continue

                    if ct == "RadioButton" and aid:
                        if _read_rb_checked(c):
                            lbl_r = str(c.window_text() or "").strip()
                            if not any(r["aid"] == aid for r in selected_radios):
                                selected_radios.append({"aid": aid, "label": lbl_r})
                        continue

                    if ct == "CheckBox" and aid and not aid.startswith(("checkBox_Simulate", "checkBox_Alignment", "checkBox_ONOFF")):
                        m_pw = re.match(r"^checkBox_PasswordGroup_(\d+)$", aid)
                        is_chk = _read_cb_checked(c)
                        if m_pw:
                            if is_chk and int(m_pw.group(1)) not in password_groups:
                                password_groups.append(int(m_pw.group(1)))
                        else:
                            checkboxes[aid.replace("checkBox_", "")] = is_chk
                        continue

                    if ct == "ComboBox" and aid and aid not in ("comboBox_TagSelect", "comboBox_Language", "comboBox_Simulate", "comboBox_FontSize"):
                        cv = _read_combo_val(c)
                        if cv:
                            combos[aid.replace("comboBox_", "")] = cv
                        continue

                    if aid == "listBox_Current":
                        for li_c in c.children():
                            try:
                                if str(li_c.element_info.control_type or "") in ("ListItem", "DataItem"):
                                    raw_lc = str(li_c.window_text() or "").strip()
                                    tok_l = raw_lc.split("-", 1)[0].strip().lstrip("#")
                                    if tok_l.isdigit() and int(tok_l) not in selectable_screens:
                                        selectable_screens.append(int(tok_l))
                            except Exception:
                                continue
                        continue

                    _scan_current_tab(c, next_in_lbl)
                except Exception:
                    continue

        def _click_tab(tab_title: str) -> bool:
            for d in root.descendants():
                try:
                    if (
                        str(d.element_info.control_type or "") == "TabItem"
                        and str(d.window_text() or "").strip().lower() == tab_title.lower()
                    ):
                        r = d.rectangle()
                        self.click_screen((r.left + r.right) // 2, (r.top + r.bottom) // 2)
                        time.sleep(0.12)
                        return True
                except Exception:
                    continue
            return False

        try:
            if not used_fast_winforms:
                root = self._window_from_handle(dh)
                _scan_current_tab(root)
                if include_tabs:
                    allowed_lower_uia = {t.lower() for t in tab_filter} if tab_filter is not None else None
                    for extra_tab in ("Pen", "Screen", "Move", "Rotation", "Option", "Password"):
                        if allowed_lower_uia is not None and extra_tab.lower() not in allowed_lower_uia:
                            continue
                        if any(t.lower() == extra_tab.lower() for t in tab_names):
                            if _click_tab(extra_tab):
                                _scan_current_tab(root)
                                if extra_tab == "Pen":
                                    for p_idx in range(1, 17):
                                        sfx = f"{p_idx:02d}"
                                        ptag = tags.get(f"Pen_{sfx}")
                                        if ptag:
                                            trend_pens.append(
                                                {
                                                    "pen": str(p_idx),
                                                    "tag_name": ptag,
                                                    "legend": texts.get(f"Pen_{sfx}", ""),
                                                }
                                            )

            # Derive high-level summary properties
            radio_aids = {r["aid"] for r in selected_radios}
            mode_val: str | None = None
            for r_aid, m_name in (
                ("radioButton_Toggle", "toggle"),
                ("radioButton_MomentaryON", "momentary_on"),
                ("radioButton_MomentaryOFF", "momentary_off"),
                ("radioButton_SetON", "set_on"),
                ("radioButton_SetOFF", "set_off"),
            ):
                if r_aid in radio_aids:
                    mode_val = m_name
                    break

            target_screen_val: int | str | None = None
            if "radioButton_Goto_OtherScreen" in radio_aids or (
                "Goto_ScreenNumber" in numerics and "screen change" in dlg_info.title.lower()
            ):
                gs = numerics.get("Goto_ScreenNumber", "")
                if gs.isdigit():
                    target_screen_val = int(gs)
            elif "radioButton_Goto_PreviousScreen" in radio_aids:
                target_screen_val = "previous"
            elif "radioButton_Goto_NextScreen" in radio_aids:
                target_screen_val = "next"
            elif "radioButton_Goto_StartupScreen" in radio_aids:
                target_screen_val = "startup"

            popup_screen_val: int | None = None
            if "ScreenNumber" in combos:
                ps_tok = combos["ScreenNumber"].split("-", 1)[0].strip().lstrip("#")
                if ps_tok.isdigit():
                    popup_screen_val = int(ps_tok)

            primary_tag = (
                tags.get("Tag")
                or tags.get("1")
                or tags.get("Entry")
                or tags.get("Display")
                or tags.get("StringTag")
                or tags.get("TagName")
                or tags.get("PushButtonTag")
                or tags.get("ButtonTag")
                or tags.get("SwitchTag")
                or tags.get("SW1")
                or tags.get("Button2")
                or tags.get("Read")
                or tags.get("PV")
                or tags.get("OpenTagName")
                or (trend_pens[0]["tag_name"] if trend_pens else None)
            )

            return {
                "ok": True,
                "dialog_title": dlg_info.title,
                "object_name": texts.get("Name", ""),
                "description": texts.get("Description", ""),
                "locked": bool(checkboxes.get("Lock", False)),
                "primary_tag": primary_tag,
                "tags": tags,
                "mode": mode_val,
                "target_screen": target_screen_val,
                "popup_screen": popup_screen_val,
                "selectable_screens": selectable_screens,
                "trend_pens": trend_pens,
                "texts": texts,
                "numerics": numerics,
                "combos": combos,
                "checkboxes": checkboxes,
                "selected_radios": selected_radios,
                "password_groups": sorted(password_groups),
                "tabs": tab_names,
                "_cancel_hwnd": cancel_hwnd,
            }
        finally:
            root = None
            gc.collect()

    def set_selected_object_geometry_via_property_list(
        self,
        main_handle: int,
        pid: int,
        *,
        left: int | None = None,
        top: int | None = None,
        width: int | None = None,
        height: int | None = None,
    ) -> dict[str, Any]:
        """Set exact 1-pixel Left, Top, Width, Height (any subset or all 4) via EA9's docked WinForms Property List DataGridView (<1s)."""
        from PIL import ImageGrab
        from pywinauto.keyboard import send_keys as pwa_send_keys

        if not self._user32:
            return {"ok": False, "error": "Win32 unavailable"}

        def _locate_plist_and_grid() -> tuple[int, _RECT | None]:
            plist_h = 0
            for c in self._enum_hwnd_controls(main_handle, visible_only=True):
                if c.text.strip() == "Property List" or c.ctrl_id == 661:
                    plist_h = c.hwnd
                    break
            if not plist_h:
                plist_h = self._find_pid_top_hwnd(pid, title="Property List")
            if not plist_h:
                return (0, None)
            prc = _RECT()
            self._user32.GetWindowRect(plist_h, ctypes.byref(prc))
            best_grid: _RECT | None = None
            best_area = 0
            for grid_ctrl in self._enum_hwnd_controls(plist_h, visible_only=True):
                if "windowsforms10.window.8" in grid_ctrl.class_name.lower():
                    gw = grid_ctrl.rect.right - grid_ctrl.rect.left
                    gh = grid_ctrl.rect.bottom - grid_ctrl.rect.top
                    # Inner DataGridView sits below the top object dropdown (top >= prc.top + 80, height > 120 px)
                    # Note: outer host HWND is at prc.top + 67, while inner DataGridView is at prc.top + 130!
                    if gw > 120 and gh > 120 and grid_ctrl.rect.top >= (prc.top + 85):
                        area = gw * gh
                        if best_grid is None or grid_ctrl.rect.top > best_grid.top or (grid_ctrl.rect.top == best_grid.top and area < best_area):
                            best_grid = grid_ctrl.rect
                            best_area = area
            return (plist_h, best_grid)

        plist_hwnd, grid_rc = _locate_plist_and_grid()
        if grid_rc is None and plist_hwnd:
            # Docked Property List pane exists; wait up to 0.5s for WinForms DataGridView to finish painting (NEVER toggle 40437 off!)
            wait_dl = time.time() + 0.5
            while time.time() < wait_dl:
                time.sleep(0.05)
                plist_hwnd, grid_rc = _locate_plist_and_grid()
                if grid_rc is not None:
                    break
        if not plist_hwnd:
            # Only post 40437 when Property List pane itself is actually hidden!
            self.post_menu_command(main_handle, 40437)  # View -> Property List
            deadline = time.time() + 1.5
            while time.time() < deadline:
                time.sleep(0.05)
                plist_hwnd, grid_rc = _locate_plist_and_grid()
                if plist_hwnd and grid_rc is not None:
                    break

        if not plist_hwnd or grid_rc is None:
            return {"ok": False, "error": "EA9 Property List DataGridView not found"}

        self.bring_to_foreground(main_handle)
        scale = self.get_window_dpi_scale(main_handle)
        row_h_phys = 19.0 * scale
        gx0, gy0, gx1, _gy1 = grid_rc.left, grid_rc.top, grid_rc.right, grid_rc.bottom
        gw = max(150, gx1 - gx0)

        row0_y = int(round(gy0 + 0.5 * row_h_phys))
        label_col_x = gx0 + int(gw * 0.14)
        on_btn_x = gx0 + int(gw * 0.57)
        off_btn_x = gx0 + int(gw * 0.84)
        val_col_x = gx0 + int(gw * 0.62)

        # Ensure Edit Mode == ON using PrintWindow on main_handle (also locates exact red OFF button bounds!)
        edit_mode_is_off = True
        pw_png = self._capture_print_window(main_handle)
        if pw_png:
            try:
                from PIL import Image
                mrc = _RECT()
                if self._user32.GetWindowRect(int(main_handle), ctypes.byref(mrc)):
                    pw_img = Image.open(io.BytesIO(pw_png)).convert("RGB")
                    y_lo = max(0, int(round((gy0 - mrc.top) / scale)))
                    y_hi = min(pw_img.height, y_lo + 30)
                    x_lo = max(0, int(round((gx0 + gw * 0.65 - mrc.left) / scale)))
                    x_hi = min(pw_img.width, int(round((gx1 - mrc.left) / scale)))
                    reds = [
                        (xx, yy)
                        for yy in range(y_lo, y_hi)
                        for xx in range(x_lo, x_hi)
                        if pw_img.getpixel((xx, yy))[0] > 195 and pw_img.getpixel((xx, yy))[1] < 50
                    ]
                    edit_mode_is_off = len(reds) >= 12
                    if edit_mode_is_off:
                        rx1 = min(p[0] for p in reds)
                        rx2 = max(p[0] for p in reds)
                        ry1 = min(p[1] for p in reds)
                        ry2 = max(p[1] for p in reds)
                        on_log_x = rx1 - max(12, (rx2 - rx1) // 2) - 2
                        on_log_y = (ry1 + ry2) // 2
                        on_btn_x = int(round(mrc.left + on_log_x * scale))
                        row0_y = int(round(mrc.top + on_log_y * scale))
            except Exception:
                edit_mode_is_off = True
        else:
            try:
                px_off = ImageGrab.grab(
                    bbox=(off_btn_x - 2, row0_y - 2, off_btn_x + 3, row0_y + 3), all_screens=True
                ).getpixel((2, 2))
                edit_mode_is_off = px_off[0] > 185 and px_off[1] < 65 and px_off[2] < 65
            except Exception:
                edit_mode_is_off = True

        if edit_mode_is_off:
            self.click_screen(label_col_x, row0_y)
            time.sleep(0.06)
            self.click_screen(on_btn_x, row0_y)
            time.sleep(0.18)

        def _dismiss_bounds_warning() -> bool:
            """If C-more popped a temporary bounds #32770 warning before all 4 coords updated, dismiss it."""
            warn_h = self._find_pid_top_hwnd(pid, class_name="#32770")
            if warn_h:
                tbuf = ctypes.create_unicode_buffer(256)
                self._user32.GetWindowTextW(warn_h, tbuf, 256)
                if tbuf.value.strip():
                    ok_b = self._user32.GetDlgItem(warn_h, 1) or self._user32.GetDlgItem(warn_h, 2)
                    if ok_b:
                        self._user32.PostMessageW(ok_b, self.BM_CLICK, 0, 0)
                    else:
                        self.close_window(warn_h)
                    time.sleep(0.08)
                    return True
            return False

        def _write_grid_row(row_idx: int, val_int: int) -> bool:
            ry = int(round(gy0 + (row_idx + 0.5) * row_h_phys))
            self.click_screen(val_col_x, ry)
            time.sleep(0.035)
            pwa_send_keys("{F2}{HOME}+{END}" + str(int(val_int)) + "{ENTER}", pause=0.006)
            time.sleep(0.035)
            return _dismiss_bounds_warning()

        # Rows 5, 6, 7, 8 are Left, Top, Width, Height.
        warn_5 = _write_grid_row(5, int(left)) if left is not None else False
        warn_6 = _write_grid_row(6, int(top)) if top is not None else False
        warn_7 = _write_grid_row(7, int(width)) if width is not None else False
        warn_8 = _write_grid_row(8, int(height)) if height is not None else False

        if warn_5 or warn_6 or warn_7 or warn_8:
            if left is not None:
                _write_grid_row(5, int(left))
            if top is not None:
                _write_grid_row(6, int(top))
            if width is not None:
                _write_grid_row(7, int(width))
            if height is not None:
                _write_grid_row(8, int(height))

        out_res: dict[str, Any] = {"ok": True}
        if left is not None:
            out_res["left"] = int(left)
        if top is not None:
            out_res["top"] = int(top)
        if width is not None:
            out_res["width"] = int(width)
        if height is not None:
            out_res["height"] = int(height)
        return out_res

    def read_selected_object_geometry_via_property_list(
        self,
        main_handle: int,
        pid: int,
    ) -> dict[str, Any]:
        """Read exact 1-pixel Left, Top, Width, Height of the currently selected object from EA9's docked Property List while preserving clipboard."""
        if not self._user32:
            return {"ok": False, "error": "Win32 unavailable"}
        try:
            import win32clipboard
            from PIL import Image
            from pywinauto.keyboard import send_keys as pwa_send_keys
        except Exception as exc:
            return {"ok": False, "error": str(exc)}

        plist_h = 0
        for c in self._enum_hwnd_controls(main_handle, visible_only=True):
            if c.text.strip() == "Property List" or c.ctrl_id == 661:
                plist_h = c.hwnd
                break
        if not plist_h:
            self.post_menu_command(main_handle, 40437)
            time.sleep(0.35)
            for c in self._enum_hwnd_controls(main_handle, visible_only=True):
                if c.text.strip() == "Property List" or c.ctrl_id == 661:
                    plist_h = c.hwnd
                    break
        if not plist_h:
            return {"ok": False, "error": "Property List pane not found"}

        prc = _RECT()
        self._user32.GetWindowRect(plist_h, ctypes.byref(prc))
        grids = [
            gc
            for gc in self._enum_hwnd_controls(plist_h, visible_only=True)
            if "windowsforms10.window.8" in gc.class_name.lower()
            and (gc.rect.right - gc.rect.left) > 120
            and (gc.rect.bottom - gc.rect.top) > 120
            and gc.rect.top >= (prc.top + 85)
        ]
        if not grids:
            return {"ok": False, "error": "Property List DataGridView not found"}
        grids.sort(key=lambda g: (-g.rect.top, (g.rect.right - g.rect.left) * (g.rect.bottom - g.rect.top)))
        grc = grids[0].rect
        gw = max(150, grc.right - grc.left)
        scale = self.get_window_dpi_scale(main_handle)
        row_h = 19.0 * scale

        self.bring_to_foreground(main_handle)
        pw_png = self._capture_print_window(main_handle)
        if pw_png:
            mrc = _RECT()
            if self._user32.GetWindowRect(int(main_handle), ctypes.byref(mrc)):
                pw_img = Image.open(io.BytesIO(pw_png)).convert("RGB")
                y_lo = max(0, int(round((grc.top - mrc.top) / scale)))
                x_lo = max(0, int(round((grc.left + gw * 0.65 - mrc.left) / scale)))
                x_hi = min(pw_img.width, int(round((grc.right - mrc.left) / scale)))
                reds = [
                    (xx, yy)
                    for yy in range(y_lo, min(pw_img.height, y_lo + 30))
                    for xx in range(x_lo, x_hi)
                    if pw_img.getpixel((xx, yy))[0] > 195 and pw_img.getpixel((xx, yy))[1] < 50
                ]
                if len(reds) >= 12:
                    rx1, rx2 = min(p[0] for p in reds), max(p[0] for p in reds)
                    ry1, ry2 = min(p[1] for p in reds), max(p[1] for p in reds)
                    row0_y = int(round(mrc.top + ((ry1 + ry2) // 2) * scale))
                    on_x = int(round(mrc.left + (rx1 - max(12, (rx2 - rx1) // 2) - 2) * scale))
                    self.click_screen(grc.left + int(gw * 0.14), row0_y)
                    time.sleep(0.05)
                    self.click_screen(on_x, row0_y)
                    time.sleep(0.18)

        def _clip_read() -> str | None:
            for _ in range(10):
                try:
                    win32clipboard.OpenClipboard()
                    try:
                        if win32clipboard.IsClipboardFormatAvailable(win32clipboard.CF_UNICODETEXT):
                            return str(win32clipboard.GetClipboardData(win32clipboard.CF_UNICODETEXT))
                        return None
                    finally:
                        win32clipboard.CloseClipboard()
                except Exception:
                    time.sleep(0.015)
            return None

        def _clip_write(val_s: str | None) -> None:
            for _ in range(10):
                try:
                    win32clipboard.OpenClipboard()
                    try:
                        win32clipboard.EmptyClipboard()
                        if val_s is not None:
                            win32clipboard.SetClipboardText(val_s, win32clipboard.CF_UNICODETEXT)
                    finally:
                        win32clipboard.CloseClipboard()
                    return
                except Exception:
                    time.sleep(0.015)

        saved_clip = _clip_read()
        val_x = grc.left + int(gw * 0.62)
        coords: dict[str, int] = {}
        try:
            for idx_r, key_nm in ((5, "left"), (6, "top"), (7, "width"), (8, "height")):
                _clip_write(None)
                ry = int(round(grc.top + (idx_r + 0.5) * row_h))
                self.click_screen(val_x, ry)
                time.sleep(0.025)
                pwa_send_keys("{F2}{HOME}+{END}^c{ESC}", pause=0.006)
                time.sleep(0.025)
                raw_txt = (_clip_read() or "").strip()
                if raw_txt.lstrip("-").isdigit():
                    coords[key_nm] = int(raw_txt)
        finally:
            _clip_write(saved_clip)

        if len(coords) < 4:
            return {"ok": False, "error": f"Incomplete geometry readback: {coords}"}
        return {
            "ok": True,
            "x": coords["left"],
            "y": coords["top"],
            "left": coords["left"],
            "top": coords["top"],
            "width": coords["width"],
            "height": coords["height"],
            "right": coords["left"] + coords["width"],
            "bottom": coords["top"] + coords["height"],
        }

    def close_floating_property_panes(self, main_handle: int, pid: int) -> list[str]:
        """Close floating undocked 'Property List' / 'Property' windows while leaving docked WS_CHILD panes intact."""
        closed: list[str] = []
        if not self._user32:
            return closed
        for ttl in ("Property List", "Property"):
            h = self._find_pid_top_hwnd(pid, title=ttl)
            if h:
                style = int(self._user32.GetWindowLongW(h, self.GWL_STYLE))
                if not (style & self.WS_CHILD):
                    self.close_window(h)
                    closed.append(ttl)
        if closed:
            time.sleep(0.06)
        return closed

    def read_dialog_message_text(self, dialog_handle: int) -> str:
        """Extract visible Static/Text message lines from a #32770 or WinForms error/warning dialog."""
        if self._user32 and dialog_handle:
            parts: list[str] = []
            ttl = self._get_hwnd_text(dialog_handle).strip()
            if ttl:
                parts.append(ttl)
            for c in self._enum_hwnd_controls(dialog_handle, visible_only=True):
                low = c.class_name.lower()
                if low == "static" or ".static." in low:
                    txt = c.text.strip()
                    if txt and txt not in parts:
                        parts.append(txt)
            if len(parts) > 1:
                return " | ".join(parts)
        try:
            dlg = self._window_from_handle(dialog_handle)
            parts = [str(dlg.window_text() or "").strip()]
            for d in dlg.descendants():
                try:
                    if str(d.element_info.control_type or "") == "Text":
                        txt = str(d.window_text() or "").strip()
                        if txt and txt not in parts:
                            parts.append(txt)
                except Exception:
                    continue
            return " | ".join(p for p in parts if p)
        except Exception:
            return ""

    def set_grid_options(
        self,
        main_handle: int,
        *,
        snap_to_grid: bool | None = None,
        display_grid: bool | None = None,
    ) -> dict[str, Any]:
        """Idempotently set View -> Snap Objects to Grid (40194) and Display Grid (40193) via EA9's MFC View Toolbar (cid=269)."""
        if not self._user32 or not main_handle:
            return {"snap_to_grid": snap_to_grid, "display_grid": display_grid}

        class _POINT(ctypes.Structure):
            _fields_ = [("x", ctypes.c_long), ("y", ctypes.c_long)]

        def _locate_view_toolbar() -> int:
            for ch_h, ch_cls, ch_cid in self._enum_child_hwnds(main_handle):
                if ch_cid == 269 and "toolbar" in ch_cls.lower() and self._user32.IsWindowVisible(ch_h):
                    return ch_h
            return 0

        tb_h = _locate_view_toolbar()
        if not tb_h:
            self.post_menu_command(main_handle, 40201)  # View -> Toolbar -> View
            time.sleep(0.20)
            tb_h = _locate_view_toolbar()

        def _read_toolbar_269_states() -> tuple[bool, bool] | None:
            if not tb_h:
                return None
            saved_pt = _POINT()
            has_pt = bool(self._user32.GetCursorPos(ctypes.byref(saved_pt)))
            rc_tb = _RECT()
            if not self._user32.GetWindowRect(tb_h, ctypes.byref(rc_tb)):
                return None
            moved = False
            if (
                has_pt
                and (rc_tb.left - 8 <= saved_pt.x <= rc_tb.right + 8)
                and (rc_tb.top - 8 <= saved_pt.y <= rc_tb.bottom + 8)
            ):
                self._user32.SetCursorPos(max(0, rc_tb.left - 30), max(0, rc_tb.top - 30))
                moved = True
                time.sleep(0.06)
            try:
                pw_bytes = self._capture_print_window(main_handle)
                if not pw_bytes:
                    return None
                from PIL import Image

                mrc = _RECT()
                if not self._user32.GetWindowRect(int(main_handle), ctypes.byref(mrc)):
                    return None
                scale = self.get_window_dpi_scale(main_handle)
                lx0 = int(round((rc_tb.left - mrc.left) / scale))
                ly0 = int(round((rc_tb.top - mrc.top) / scale))
                im = Image.open(io.BytesIO(pw_bytes)).convert("RGB")
                if lx0 + 80 >= im.width or ly0 + 10 >= im.height:
                    return None
                r1, _g1, b1 = im.getpixel((lx0 + 40, ly0 + 4))
                r2, _g2, b2 = im.getpixel((lx0 + 67, ly0 + 4))
                disp_on = r1 >= 220 and (r1 - b1) >= 40
                snap_on = r2 >= 220 and (r2 - b2) >= 40
                return (disp_on, snap_on)
            except Exception:
                return None
            finally:
                if moved and has_pt:
                    self._user32.SetCursorPos(saved_pt.x, saved_pt.y)

        cur_states = _read_toolbar_269_states()
        if cur_states is not None:
            before_disp, before_snap = cur_states
            cur_disp, cur_snap = cur_states
            toggled: list[str] = []
            if display_grid is not None and cur_disp != bool(display_grid):
                self.post_menu_command(main_handle, 40193)
                toggled.append("display_grid")
                time.sleep(0.14)
                refreshed = _read_toolbar_269_states()
                if refreshed is not None:
                    cur_disp, cur_snap = refreshed
            if snap_to_grid is not None and cur_snap != bool(snap_to_grid):
                self.post_menu_command(main_handle, 40194)
                toggled.append("snap_to_grid")
                time.sleep(0.14)
                refreshed = _read_toolbar_269_states()
                if refreshed is not None:
                    cur_disp, cur_snap = refreshed
            final_states = _read_toolbar_269_states() or (cur_disp, cur_snap)
            after_dict = {"display_grid": bool(final_states[0]), "snap_to_grid": bool(final_states[1])}
            return {
                "snap_to_grid": after_dict["snap_to_grid"],
                "display_grid": after_dict["display_grid"],
                "before": {"display_grid": bool(before_disp), "snap_to_grid": bool(before_snap)},
                "after": after_dict,
                "toggled": toggled,
            }

        hmenu = int(self._user32.GetMenu(int(main_handle)) or 0)
        for want, cmd_id in ((snap_to_grid, 40194), (display_grid, 40193)):
            if want is None or not hmenu:
                continue
            state = int(self._user32.GetMenuState(hmenu, cmd_id, 0))
            is_checked = bool(state & self.MF_CHECKED)
            if is_checked != bool(want):
                self.post_menu_command(main_handle, cmd_id)
                time.sleep(0.10)
        s_snap = bool(int(self._user32.GetMenuState(hmenu, 40194, 0)) & self.MF_CHECKED) if hmenu else bool(snap_to_grid)
        s_grid = bool(int(self._user32.GetMenuState(hmenu, 40193, 0)) & self.MF_CHECKED) if hmenu else bool(display_grid)
        return {"snap_to_grid": s_snap, "display_grid": s_grid}

    def _capture_print_window(self, handle: int) -> bytes | None:
        """Capture exact unoccluded window pixels via Win32 PrintWindow and crop for 250% HiDPI."""
        if sys.platform != "win32" or not self._user32:
            return None
        try:
            import win32gui
            import win32ui
            from PIL import Image

            rect = _RECT()
            if not self._user32.GetWindowRect(int(handle), ctypes.byref(rect)):
                return None
            w = rect.right - rect.left
            h = rect.bottom - rect.top
            if w <= 0 or h <= 0:
                return None

            scale = self.get_window_dpi_scale(handle)
            hwnd_dc = win32gui.GetWindowDC(int(handle))
            mfc_dc = win32ui.CreateDCFromHandle(hwnd_dc)
            save_dc = mfc_dc.CreateCompatibleDC()
            bmp = win32ui.CreateBitmap()
            bmp.CreateCompatibleBitmap(mfc_dc, w, h)
            save_dc.SelectObject(bmp)
            try:
                ok = self._user32.PrintWindow(int(handle), save_dc.GetSafeHdc(), self.PW_RENDERFULLCONTENT)
                if not ok:
                    ok = self._user32.PrintWindow(int(handle), save_dc.GetSafeHdc(), 0)
                if not ok:
                    return None
                bmpinfo = bmp.GetInfo()
                bmpstr = bmp.GetBitmapBits(True)
                img = Image.frombuffer(
                    "RGB",
                    (bmpinfo["bmWidth"], bmpinfo["bmHeight"]),
                    bmpstr,
                    "raw",
                    "BGRX",
                    0,
                    1,
                )
                if scale > 1.01:
                    lw = max(1, min(img.width, int(round(w / scale))))
                    lh = max(1, min(img.height, int(round(h / scale))))
                    img = img.crop((0, 0, lw, lh))
                bbox = img.getbbox()
                if bbox and (bbox[2] < img.width or bbox[3] < img.height):
                    img = img.crop((0, 0, bbox[2], bbox[3]))
                buf = io.BytesIO()
                img.save(buf, format="PNG")
                return buf.getvalue()
            finally:
                win32gui.DeleteObject(bmp.GetHandle())
                save_dc.DeleteDC()
                mfc_dc.DeleteDC()
                win32gui.ReleaseDC(int(handle), hwnd_dc)
        except Exception:
            return None

    def capture_screenshot(self, handle: int | None = None, output_path: str | None = None) -> bytes:
        """Capture unoccluded PNG screenshot via PrintWindow (with foreground + ImageGrab fallback)."""
        data: bytes | None = None
        if handle is not None:
            data = self._capture_print_window(handle)
            if data is None:
                self.bring_to_foreground(handle)
                time.sleep(0.2)
                from PIL import ImageGrab
                w = self._window_from_handle(handle)
                r = w.rectangle()
                img = ImageGrab.grab(bbox=(r.left, r.top, r.right, r.bottom), all_screens=True)
                buf = io.BytesIO()
                img.save(buf, format="PNG")
                data = buf.getvalue()
        else:
            from PIL import ImageGrab
            img = ImageGrab.grab(all_screens=True)
            buf = io.BytesIO()
            img.save(buf, format="PNG")
            data = buf.getvalue()

        if output_path:
            out = Path(output_path)
            out.parent.mkdir(parents=True, exist_ok=True)
            out.write_bytes(data)
        return data

    # =========================================================================
    # V2.0 Property List Screen-Object Discovery & Selection + EA-Run Simulator
    # =========================================================================

    def _locate_property_list_combo(self, main_handle: int, pid: int) -> int:
        """Locate the top WinForms object-selector ComboBox inside docked Property List (aid=661)."""
        if not self._user32:
            return 0

        def _find_cb() -> int:
            plist_h = 0
            for c in self._enum_hwnd_controls(main_handle, visible_only=True):
                if c.text.strip() == "Property List" or c.ctrl_id == 661:
                    plist_h = c.hwnd
                    break
            if not plist_h:
                plist_h = self._find_pid_top_hwnd(pid, title="Property List")
            if not plist_h:
                return 0
            combos = [
                gc
                for gc in self._enum_hwnd_controls(plist_h, visible_only=True)
                if ".combobox." in gc.class_name.lower() or gc.class_name.lower() == "combobox"
            ]
            combos.sort(key=lambda c: c.rect.top)
            return combos[0].hwnd if combos else 0

        cb_h = _find_cb()
        if not cb_h:
            self.post_menu_command(main_handle, 40437)  # View -> Property List
            dl = time.time() + 1.5
            while time.time() < dl:
                time.sleep(0.06)
                cb_h = _find_cb()
                if cb_h:
                    break
        return cb_h

    def list_property_list_objects(self, main_handle: int, pid: int) -> list[dict[str, Any]]:
        """Read all items '<ObjectName>|<ObjectType>' from EA9's docked Property List ComboBox."""
        cb_h = self._locate_property_list_combo(main_handle, pid)
        if not cb_h or not self._user32:
            return []
        cnt = self._send_msg_timeout(cb_h, self.CB_GETCOUNT, 0, 0)
        cur_sel = self._send_msg_timeout(cb_h, self.CB_GETCURSEL, 0, 0)
        items: list[dict[str, Any]] = []
        for i in range(max(0, cnt)):
            tlen = self._send_msg_timeout(cb_h, self.CB_GETLBTEXTLEN, i, 0)
            if tlen < 0:
                continue
            buf = ctypes.create_unicode_buffer(tlen + 2)
            self._send_msg_timeout(cb_h, self.CB_GETLBTEXT, i, ctypes.addressof(buf))
            raw = buf.value
            if "|" in raw:
                oname, otype = raw.split("|", 1)
            else:
                oname, otype = raw, ""
            items.append(
                {
                    "combo_index": i,
                    "name": oname.strip(),
                    "object_type": otype.strip(),
                    "raw": raw,
                    "is_screen": otype.strip().lower() == "screen" or i == 0,
                    "selected": i == cur_sel,
                }
            )
        return items

    def select_property_list_object(self, main_handle: int, pid: int, object_name: str) -> dict[str, Any]:
        """Select an existing object on the active screen by name via Property List ComboBox."""
        cb_h = self._locate_property_list_combo(main_handle, pid)
        if not cb_h or not self._user32:
            return {"ok": False, "error": "Property List object selector ComboBox not found."}
        items = self.list_property_list_objects(main_handle, pid)
        needle = object_name.strip().lower()
        target = next((it for it in items if not it["is_screen"] and it["name"].lower() == needle), None)
        if target is None:
            target = next((it for it in items if not it["is_screen"] and needle in it["raw"].lower()), None)
        if target is None:
            return {
                "ok": False,
                "error": f"Object {object_name!r} not found on active screen.",
                "available_objects": [it["name"] for it in items if not it["is_screen"]],
            }
        idx = int(target["combo_index"])
        self.bring_to_foreground(main_handle)
        self._send_msg_timeout(cb_h, self.CB_SETCURSEL, idx, 0)
        parent_h = int(self._user32.GetParent(cb_h) or 0)
        cid = int(self._user32.GetDlgCtrlID(cb_h) or 0)
        if parent_h:
            wparam = ((self.CBN_SELCHANGE & 0xFFFF) << 16) | (cid & 0xFFFF)
            self._send_msg_timeout(parent_h, self.WM_COMMAND, wparam, cb_h)
        cur_after = self._send_msg_timeout(cb_h, self.CB_GETCURSEL, 0, 0)
        if cur_after != idx:
            self._select_combo_hwnd_text(cb_h, target["raw"])
        # Click the closed WinForms ComboBox + press DOWN/UP or ENTER if WinForms needs SelectedIndexChanged!
        rc_cb = _RECT()
        if self._user32.GetWindowRect(cb_h, ctypes.byref(rc_cb)):
            from pywinauto.keyboard import send_keys as pwa_send_keys
            self.click_screen(rc_cb.right - 14, (rc_cb.top + rc_cb.bottom) // 2)
            time.sleep(0.06)
            self._send_msg_timeout(cb_h, self.CB_SETCURSEL, idx, 0)
            pwa_send_keys("{ENTER}", pause=0.01)
        time.sleep(0.10)
        return {"ok": True, "selected": target}

    def read_win32_listview_table(self, lv_handle: int, pid: int, *, ncols: int = 7) -> list[list[str]]:
        """Read rows x ncols strings from a 32-bit EA-PGM.exe Win32 SysListView32 via cross-process LVM_GETITEMTEXTW (<2 ms)."""
        if not self._user32 or not self._kernel32 or not lv_handle:
            return []
        import struct

        cnt = self._send_msg_timeout(lv_handle, self.LVM_GETITEMCOUNT, 0, 0)
        if cnt <= 0:
            return []

        k32 = ctypes.WinDLL("kernel32", use_last_error=True)
        k32.OpenProcess.argtypes = [ctypes.c_uint32, ctypes.c_bool, ctypes.c_uint32]
        k32.OpenProcess.restype = ctypes.c_void_p
        k32.VirtualAllocEx.argtypes = [ctypes.c_void_p, ctypes.c_void_p, ctypes.c_size_t, ctypes.c_uint32, ctypes.c_uint32]
        k32.VirtualAllocEx.restype = ctypes.c_void_p
        k32.VirtualFreeEx.argtypes = [ctypes.c_void_p, ctypes.c_void_p, ctypes.c_size_t, ctypes.c_uint32]
        k32.WriteProcessMemory.argtypes = [ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_size_t, ctypes.POINTER(ctypes.c_size_t)]
        k32.ReadProcessMemory.argtypes = [ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_size_t, ctypes.POINTER(ctypes.c_size_t)]

        hp = k32.OpenProcess(0x0008 | 0x0010 | 0x0020, False, int(pid))
        if not hp:
            return []
        try:
            mem = k32.VirtualAllocEx(hp, None, 4096, 0x3000, 0x04)
            if not mem:
                return []
            try:
                str_ptr = int(mem) + 128
                rows: list[list[str]] = []
                written = ctypes.c_size_t(0)
                for r in range(cnt):
                    cells: list[str] = []
                    for c in range(ncols):
                        lvitem32 = struct.pack("<IIIIIII", 0x0001, r, c, 0, 0, str_ptr & 0xFFFFFFFF, 512) + b"\x00" * 36
                        buf = ctypes.create_string_buffer(lvitem32)
                        k32.WriteProcessMemory(hp, ctypes.c_void_p(int(mem)), buf, len(lvitem32), ctypes.byref(written))
                        self._send_msg_timeout(lv_handle, 0x1073, r, int(mem))  # LVM_GETITEMTEXTW
                        out_buf = ctypes.create_unicode_buffer(512)
                        k32.ReadProcessMemory(hp, ctypes.c_void_p(str_ptr), out_buf, 1024, ctypes.byref(written))
                        cells.append(out_buf.value)
                    rows.append(cells)
                return rows
            finally:
                k32.VirtualFreeEx(hp, ctypes.c_void_p(int(mem)), 0, 0x8000)
        finally:
            k32.CloseHandle(hp)

    def get_win32_listview_item_screen_center(
        self,
        lv_handle: int,
        pid: int,
        row_index: int,
        *,
        x_offset: int | None = None,
    ) -> tuple[int, int] | None:
        """Return physical screen (x, y) inside row_index of a 32-bit SysListView32 via VirtualAllocEx + LVM_GETITEMRECT (<2 ms)."""
        if not self._user32 or not lv_handle or row_index < 0:
            return None
        import struct

        class _PT(ctypes.Structure):
            _fields_ = [("x", ctypes.c_long), ("y", ctypes.c_long)]

        self._send_msg_timeout(lv_handle, self.LVM_ENSUREVISIBLE, int(row_index), 0)
        time.sleep(0.04)

        k32 = ctypes.WinDLL("kernel32", use_last_error=True)
        k32.OpenProcess.argtypes = [ctypes.c_uint32, ctypes.c_bool, ctypes.c_uint32]
        k32.OpenProcess.restype = ctypes.c_void_p
        k32.VirtualAllocEx.argtypes = [ctypes.c_void_p, ctypes.c_void_p, ctypes.c_size_t, ctypes.c_uint32, ctypes.c_uint32]
        k32.VirtualAllocEx.restype = ctypes.c_void_p
        k32.VirtualFreeEx.argtypes = [ctypes.c_void_p, ctypes.c_void_p, ctypes.c_size_t, ctypes.c_uint32]
        k32.WriteProcessMemory.argtypes = [ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_size_t, ctypes.POINTER(ctypes.c_size_t)]
        k32.ReadProcessMemory.argtypes = [ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_size_t, ctypes.POINTER(ctypes.c_size_t)]

        hp = k32.OpenProcess(0x0008 | 0x0010 | 0x0020, False, int(pid))
        if not hp:
            return None
        try:
            mem = k32.VirtualAllocEx(hp, None, 64, 0x3000, 0x04)
            if not mem:
                return None
            try:
                written = ctypes.c_size_t(0)
                rc_in = ctypes.create_string_buffer(struct.pack("<iiii", 0, 0, 0, 0))  # LVIR_BOUNDS = 0
                k32.WriteProcessMemory(hp, ctypes.c_void_p(int(mem)), rc_in, 16, ctypes.byref(written))
                ok = self._send_msg_timeout(lv_handle, 0x100E, int(row_index), int(mem))  # LVM_GETITEMRECT
                if not ok:
                    return None
                rc_out = ctypes.create_string_buffer(16)
                k32.ReadProcessMemory(hp, ctypes.c_void_p(int(mem)), rc_out, 16, ctypes.byref(written))
                left, top, right, bottom = struct.unpack("<iiii", rc_out.raw)
                dx = (
                    min(max(12, right - left - 16), int(x_offset))
                    if x_offset is not None
                    else min(48, max(12, (right - left) // 6))
                )
                pt = _PT(left + dx, (top + bottom) // 2)
                self._user32.ClientToScreen(int(lv_handle), ctypes.byref(pt))
                return (int(pt.x), int(pt.y))
            finally:
                k32.VirtualFreeEx(hp, ctypes.c_void_p(int(mem)), 0, 0x8000)
        finally:
            k32.CloseHandle(hp)

    def select_multiple_objects_via_layer_list(
        self,
        main_handle: int,
        pid: int,
        object_names: list[str],
    ) -> dict[str, Any]:
        """Multi-select named objects on the active screen via EA9's Object Layer List (cid=40464), immune to canvas scrolling or pane occlusion."""
        if not self._user32 or not main_handle:
            return {"ok": False, "error": "Win32 unavailable"}
        items = self.list_property_list_objects(main_handle, pid)
        non_screen = [it for it in items if not it["is_screen"]]
        row_targets: list[tuple[str, int]] = []
        for req_nm in object_names:
            needle = req_nm.strip().lower()
            match = next((it for it in non_screen if it["name"].lower() == needle), None) or next(
                (it for it in non_screen if needle in it["raw"].lower()), None
            )
            if match is None:
                return {
                    "ok": False,
                    "error": f"Object {req_nm!r} not found on active screen.",
                    "available_objects": [it["name"] for it in non_screen],
                }
            row_targets.append((match["name"], max(0, int(match["combo_index"]) - 1)))

        def _locate_layer_listview() -> int:
            best_lv = 0
            for ch_h, ch_cls, ch_cid in self._enum_child_hwnds(main_handle):
                if ch_cid == 40464 and ch_cls == "SysListView32" and self._user32.IsWindowVisible(ch_h):
                    cnt = self._send_msg_timeout(ch_h, self.LVM_GETITEMCOUNT, 0, 0)
                    if cnt >= len(non_screen) > 0:
                        return ch_h
                    if cnt > 0 and not best_lv:
                        best_lv = ch_h
            return best_lv

        oll_lv = _locate_layer_listview()
        if not oll_lv:
            self.post_menu_command(main_handle, 40497)  # View -> Window -> Object Layer List
            deadline = time.time() + 1.2
            while time.time() < deadline:
                time.sleep(0.06)
                oll_lv = _locate_layer_listview()
                if oll_lv:
                    break
        if not oll_lv:
            return {"ok": False, "fallback_canvas": True, "error": "Object Layer List SysListView32 (40464) not visible."}

        scale = self.get_window_dpi_scale(main_handle)
        # Offset past Eye (0..30 logical px) and Lock (30..60 logical px) icon columns into Object Type / Object Name!
        safe_x_off = int(round(160 * scale))
        self.bring_to_foreground(main_handle)
        selected: list[str] = []
        max_items_q = max(60, len(non_screen) + 12)
        for idx_s, (resolved_name, r_idx) in enumerate(row_targets):
            self._send_msg_timeout(oll_lv, self.LVM_ENSUREVISIBLE, int(r_idx), 0)
            time.sleep(0.04)
            lv_items = [
                it
                for it in self.inspect_controls(oll_lv, max_depth=1, max_controls=max_items_q)
                if it.get("control_type") == "ListItem"
            ]
            if r_idx >= len(lv_items):
                return {"ok": False, "fallback_canvas": True, "error": f"Object Layer List row {r_idx} out of range ({len(lv_items)})"}
            r_rc = lv_items[r_idx]["rect"]
            click_x = min(int(r_rc["right"]) - 16, int(r_rc["left"]) + safe_x_off)
            click_y = (int(r_rc["top"]) + int(r_rc["bottom"])) // 2
            if idx_s == 0:
                self.click_screen(click_x, click_y)
            else:
                self._user32.keybd_event(0x11, 0, 0, 0)  # VK_CONTROL down
                try:
                    time.sleep(0.03)
                    self.click_screen(click_x, click_y)
                finally:
                    self._user32.keybd_event(0x11, 0, 0x0002, 0)  # VK_CONTROL up
            selected.append(resolved_name)
            time.sleep(0.06)
        return {"ok": True, "method": "object_layer_list_40464", "selected": selected}

    def list_navigation_screens_detailed(self, main_handle: int, pid: int) -> list[dict[str, Any]]:
        """Read detailed screen table (number, name, background_screen, is_startup, memory_size, modified) from SysListView32 cid=106 (<2 ms)."""
        for ch_h, ch_cls, ch_cid in self._enum_child_hwnds(main_handle):
            if ch_cls == "SysListView32" and ch_cid == 106:
                rows = self.read_win32_listview_table(ch_h, pid, ncols=7)
                if rows:
                    out: list[dict[str, Any]] = []
                    for idx, cells in enumerate(rows):
                        raw_num = cells[0].strip() if len(cells) > 0 else ""
                        if not raw_num.lstrip("#").isdigit():
                            continue
                        snum = int(raw_num.lstrip("#"))
                        sname = cells[1].strip() if len(cells) > 1 else ""
                        bg_num_s = cells[2].strip() if len(cells) > 2 else ""
                        bg_name = cells[3].strip() if len(cells) > 3 else ""
                        startup_s = cells[4].strip() if len(cells) > 4 else ""
                        mem_s = cells[5].strip() if len(cells) > 5 else ""
                        mod_s = cells[6].strip() if len(cells) > 6 else ""
                        out.append(
                            {
                                "screen_number": snum,
                                "name": sname,
                                "raw": f"{snum} - {sname}",
                                "index": idx,
                                "background_screen": int(bg_num_s) if bg_num_s.isdigit() else None,
                                "background_screen_name": bg_name or None,
                                "is_startup": "startup" in startup_s.lower(),
                                "memory_size": mem_s or None,
                                "modified": mod_s or None,
                            }
                        )
                    if out:
                        return out
        return self.list_navigation_screens(main_handle, pid)

    def list_navigation_screens(self, main_handle: int, pid: int) -> list[dict[str, Any]]:
        """Read all screens ('1 - Main Screen', ...) from EA9's Navigation pane SysListView32 (aid=105)."""
        self.close_floating_property_panes(main_handle, pid)
        top_children = self.inspect_controls(main_handle, max_depth=1, max_controls=60)
        nav = next(
            (c for c in top_children if c.get("automation_id") in ("102", "103") or c.get("name") == "Navigation"),
            None,
        )
        if nav is None:
            self.post_menu_command(main_handle, 40213)  # View -> Navigation
            time.sleep(0.25)
            top_children = self.inspect_controls(main_handle, max_depth=1, max_controls=60)
            nav = next(
                (c for c in top_children if c.get("automation_id") in ("102", "103") or c.get("name") == "Navigation"),
                None,
            )
        if nav is None or not nav.get("handle"):
            return []
        nav_controls = self.inspect_controls(int(nav["handle"]), max_depth=4, max_controls=80)
        lv = next(
            (
                c
                for c in nav_controls
                if c.get("automation_id") == "105"
                or (c.get("class_name") == "SysListView32" and c.get("control_type") == "List")
            ),
            None,
        )
        if lv is None or not lv.get("handle"):
            return []
        lv_w = self._window_from_handle(int(lv["handle"]))
        screens: list[dict[str, Any]] = []
        for idx, it in enumerate(lv_w.children()):
            if str(it.element_info.control_type or "") != "ListItem":
                continue
            raw = str(it.window_text() or "").strip()
            m = re.match(r"^#?(\d+)\s*-\s*(.*)$", raw)
            if m:
                snum = int(m.group(1))
                sname = m.group(2).strip()
            else:
                snum = idx + 1
                sname = raw
            screens.append({"screen_number": snum, "name": sname, "raw": raw, "index": idx})
        return screens

    def find_simulator_windows(self) -> dict[str, WindowInfo | None]:
        """Locate both EA-Run.exe windows: 'display' (class='EA9-Run') and 'control' (title='Simulation', class='#32770')."""
        pids = self._find_pids_by_exe("EA-Run.exe")
        out: dict[str, WindowInfo | None] = {"display": None, "control": None}
        if not pids or not self._user32:
            return out
        WNDENUMPROC = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)

        def _cb(hwnd: int, _lp: int) -> bool:
            h = int(hwnd)
            if not self._user32.IsWindowVisible(h):
                return True
            wpid = ctypes.c_ulong(0)
            self._user32.GetWindowThreadProcessId(h, ctypes.byref(wpid))
            if int(wpid.value) not in pids:
                return True
            wi = self._window_info_from_hwnd(h, pid=int(wpid.value), process_name="EA-Run.exe")
            if wi.class_name == "EA9-Run" or "c-more simulation" in wi.title.lower():
                out["display"] = wi
            elif wi.class_name == "#32770" and wi.title.strip().lower() == "simulation":
                out["control"] = wi
            return True

        self._user32.EnumWindows(WNDENUMPROC(_cb), 0)
        return out

    def simulator_action(
        self,
        action: str,
        *,
        tag_name: str | None = None,
        value: str | int | float | None = None,
        screen_number: int | None = None,
        x: int | None = None,
        y: int | None = None,
        pin: str | None = None,
    ) -> dict[str, Any]:
        """Interact with live EA-Run.exe Simulator: status, get_tags, set_tag, switch_screen, enter_password, ack_alarm, tap, stop."""
        from pywinauto.keyboard import send_keys as pwa_send_keys

        act = action.strip().lower()
        wins = self.find_simulator_windows()
        disp = wins["display"]
        ctrl_w = wins["control"]

        if act == "stop":
            pids = self._find_pids_by_exe("EA-Run.exe")
            if disp:
                self.close_window(disp.handle)
            if ctrl_w:
                self.close_window(ctrl_w.handle)
            time.sleep(0.35)
            still = self._find_pids_by_exe("EA-Run.exe")
            if still:
                subprocess.run(["taskkill", "/IM", "EA-Run.exe", "/F"], capture_output=True)
            return {"ok": True, "action": "stop", "stopped_pids": sorted(pids)}

        if disp is None and ctrl_w is None:
            raise UIAutomationError("EA-Run.exe Simulator is not running. Call cmore_launch_simulator first.")

        if disp is not None and ctrl_w is not None and act in ("status", "get_tags", "set_tag", "switch_screen"):
            t_res = self.tile_simulator_windows()
            if t_res.get("tiled"):
                wins = self.find_simulator_windows()
                disp = wins["display"]
                ctrl_w = wins["control"]

        class _PT(ctypes.Structure):
            _fields_ = [("x", ctypes.c_long), ("y", ctypes.c_long)]

        def _list_sim_screens() -> tuple[int, list[dict[str, Any]]]:
            if not ctrl_w or not self._user32:
                return (0, [])
            lb = int(self._user32.GetDlgItem(ctrl_w.handle, 1008) or 0)
            if not lb:
                return (0, [])
            cnt = self._send_msg_timeout(lb, 0x018B, 0, 0)  # LB_GETCOUNT
            cur = self._send_msg_timeout(lb, 0x0188, 0, 0)  # LB_GETCURSEL
            slist: list[dict[str, Any]] = []
            for i in range(max(0, cnt)):
                tl = self._send_msg_timeout(lb, 0x018A, i, 0)  # LB_GETTEXTLEN
                bf = ctypes.create_unicode_buffer(max(1, tl) + 2)
                self._send_msg_timeout(lb, 0x0189, i, ctypes.addressof(bf))  # LB_GETTEXT
                raw = bf.value
                m = re.match(r"^\s*#?(\d+)[\s:\-]*(.*)$", raw)
                snum = int(m.group(1)) if m else (i + 1)
                sname = m.group(2).strip() if m else raw.strip()
                slist.append({"index": i, "screen_number": snum, "name": sname, "raw": raw, "selected": i == cur})
            return (lb, slist)

        def _read_sim_tags() -> tuple[int, list[tuple[Any, dict[str, Any]]]]:
            if not ctrl_w or not self._user32:
                return (0, [])
            lv = int(self._user32.GetDlgItem(ctrl_w.handle, 1005) or 0)
            if not lv:
                return (0, [])
            lvw = self._window_from_handle(lv)
            rows = [
                d
                for d in lvw.children()
                if str(d.element_info.control_type or "") in ("DataItem", "ListItem")
            ]
            parsed: list[tuple[Any, dict[str, Any]]] = []
            for r_idx, r_el in enumerate(rows):
                cells = [str(c.window_text() or "") for c in r_el.children()]
                t_name = cells[0] if len(cells) > 0 else str(r_el.window_text() or "")
                t_addr = cells[1] if len(cells) > 1 else ""
                t_type = cells[2] if len(cells) > 2 else ""
                t_val = cells[3] if len(cells) > 3 else ""
                parsed.append(
                    (
                        r_el,
                        {
                            "index": r_idx,
                            "tag_name": t_name,
                            "address": t_addr,
                            "data_type": t_type,
                            "value": t_val,
                        },
                    )
                )
            return (lv, parsed)

        if act == "status":
            _lb, slist = _list_sim_screens()
            _lv, tlist = _read_sim_tags()
            return {
                "ok": True,
                "running": True,
                "display_window": disp.to_dict() if disp else None,
                "control_window": ctrl_w.to_dict() if ctrl_w else None,
                "screen_count": len(slist),
                "screens": slist,
                "tag_count": len(tlist),
            }

        if act == "get_tags":
            _lv, tlist = _read_sim_tags()
            items = [rec for _el, rec in tlist]
            if tag_name:
                needle = tag_name.strip().lower()
                items = [r for r in items if needle in r["tag_name"].lower()]
            return {"ok": True, "count": len(items), "tags": items}

        if act == "set_tag":
            if not tag_name or value is None:
                raise ValueError("set_tag requires tag_name and value.")
            if not ctrl_w or not self._user32:
                raise UIAutomationError("Simulation '#32770' control window not found.")
            lv, tlist = _read_sim_tags()
            needle = tag_name.strip().lower()
            match = next(((el, rec) for el, rec in tlist if rec["tag_name"].strip().lower() == needle), None)
            if match is None:
                match = next(((el, rec) for el, rec in tlist if needle in rec["tag_name"].strip().lower()), None)
            if match is None:
                raise UIAutomationError(
                    f"Tag {tag_name!r} not found in Simulation Tag List. Available: {[r['tag_name'] for _, r in tlist[:25]]}"
                )
            row_el, rec = match
            is_discrete = "discrete" in rec["data_type"].lower()
            val_str = str(value)
            want_on = val_str.strip().lower() in ("1", "on", "true", "yes")

            def _matches_expected(actual_val: str) -> bool:
                av = actual_val.strip()
                if is_discrete:
                    return (av.upper() == "ON") == want_on
                try:
                    return abs(float(av) - float(val_str.strip())) < 1e-4
                except Exception:
                    return av == val_str.strip()

            if _matches_expected(rec["value"]):
                return {"ok": True, "action": "set_tag", "already_set": True, "before": rec, "after": rec}

            def _value_cell_click_xy(r_element: Any) -> tuple[int, int]:
                # Scroll horizontal scrollbar of SysListView32 right if Value column is clipped, and stay left of vertical scrollbar!
                self._send_msg_timeout(lv, 0x1014, 400, 0)  # LVM_SCROLL dx=+400 so Value col is visible
                time.sleep(0.05)
                cli = _RECT()
                self._user32.GetClientRect(lv, ctypes.byref(cli))
                pt_tl = _PT(cli.left, cli.top)
                pt_br = _PT(cli.right, cli.bottom)
                self._user32.ClientToScreen(lv, ctypes.byref(pt_tl))
                self._user32.ClientToScreen(lv, ctypes.byref(pt_br))
                kids = r_element.children()
                if len(kids) >= 4:
                    vr = kids[3].rectangle()
                    cx = max(pt_tl.x + 12, min((vr.left + vr.right) // 2, pt_br.x - 16))
                    cy = (vr.top + vr.bottom) // 2
                    return (cx, cy)
                rr_local = r_element.rectangle()
                cx = max(pt_tl.x + 12, min(rr_local.right - 20, pt_br.x - 18))
                return (cx, (rr_local.top + rr_local.bottom) // 2)

            updated = rec
            for _attempt in range(2):
                self._send_msg_timeout(lv, self.LVM_ENSUREVISIBLE, int(rec["index"]), 0)
                time.sleep(0.10)
                self.bring_to_foreground(ctrl_w.handle)
                time.sleep(0.05)
                _, fresh_list = _read_sim_tags()
                if int(rec["index"]) < len(fresh_list):
                    row_el = fresh_list[int(rec["index"])][0]
                cx, cy = _value_cell_click_xy(row_el)
                self.click_screen(cx, cy, double=True)
                time.sleep(0.18)

                # Check if Discrete already toggled on double-click before sending keys!
                if is_discrete:
                    _, mid_list = _read_sim_tags()
                    mid_rec = next(
                        (r for _, r in mid_list if r["tag_name"].strip().lower() == rec["tag_name"].strip().lower()),
                        rec,
                    )
                    if _matches_expected(mid_rec["value"]):
                        updated = mid_rec
                        break

                # Locate visible Edit box (cid=1007 in ctrl_w or in-place child Edit of SysListView32)
                ed_hwnd = int(self._user32.GetDlgItem(ctrl_w.handle, 1007) or 0)
                if not (ed_hwnd and self._user32.IsWindowVisible(ed_hwnd)):
                    ed_hwnd = 0
                    for ch_h, ch_cls, _cid in self._enum_child_hwnds(ctrl_w.handle):
                        if ch_cls.lower() == "edit" and self._user32.IsWindowVisible(ch_h):
                            ed_hwnd = ch_h
                            break
                target_txt = ("1" if want_on else "0") if is_discrete else val_str
                if ed_hwnd:
                    self._send_msg_timeout(ed_hwnd, self.WM_SETTEXT, 0, target_txt)
                    erc = _RECT()
                    if self._user32.GetWindowRect(ed_hwnd, ctypes.byref(erc)):
                        self.click_screen((erc.left + erc.right) // 2, (erc.top + erc.bottom) // 2)
                        time.sleep(0.04)
                    pwa_send_keys("{HOME}+{END}" + escape_pywinauto_keys(target_txt) + "{ENTER}", pause=0.02)
                else:
                    pwa_send_keys("{HOME}+{END}" + escape_pywinauto_keys(target_txt) + "{ENTER}", pause=0.02)
                time.sleep(0.20)
                # Reset horizontal scroll so Tag Name column stays readable in screenshots
                self._send_msg_timeout(lv, 0x1014, -400, 0)
                _, after_list = _read_sim_tags()
                updated = next(
                    (r for _, r in after_list if r["tag_name"].strip().lower() == rec["tag_name"].strip().lower()),
                    rec,
                )
                if _matches_expected(updated["value"]):
                    break

            self._send_msg_timeout(lv, 0x1014, -400, 0)
            ok_set = _matches_expected(updated["value"])
            res_out: dict[str, Any] = {"ok": ok_set, "action": "set_tag", "before": rec, "after": updated}
            if not ok_set:
                res_out["error"] = f"Simulation tag {rec['tag_name']!r} remained {updated['value']!r} (requested {val_str!r})."
            return res_out

        if act == "switch_screen":
            if screen_number is None:
                raise ValueError("switch_screen requires screen_number.")
            lb, slist = _list_sim_screens()
            if not lb or not ctrl_w or not self._user32:
                raise UIAutomationError("Simulation Screen List (cid=1008) not found.")
            target = next((s for s in slist if s["screen_number"] == int(screen_number)), None)
            if target is None and 1 <= int(screen_number) <= len(slist):
                target = slist[int(screen_number) - 1]
            if target is None:
                raise UIAutomationError(f"Screen #{screen_number} not found in Simulation Screen List: {slist}")
            idx = int(target["index"])
            self.bring_to_foreground(ctrl_w.handle)
            self._send_msg_timeout(lb, 0x0197, idx, 0)  # LB_SETTOPINDEX
            time.sleep(0.06)
            # Use UIA ListItem rectangle (cross-process safe, unlike pointer-based LB_GETITEMRECT!)
            clicked_item = False
            try:
                w_lb = self._window_from_handle(lb)
                lb_items = [d for d in w_lb.children() if str(d.element_info.control_type or "") in ("ListItem", "DataItem", "")]
                if idx < len(lb_items):
                    ir = lb_items[idx].rectangle()
                    self.click_screen((ir.left + ir.right) // 2, (ir.top + ir.bottom) // 2, double=True)
                    clicked_item = True
            except Exception:
                pass
            if not clicked_item:
                self._send_msg_timeout(lb, 0x0186, idx, 0)  # LB_SETCURSEL
                for notif in (1, 2):  # LBN_SELCHANGE, LBN_DBLCLK
                    wp = ((notif & 0xFFFF) << 16) | (1008 & 0xFFFF)
                    self._send_msg_timeout(ctrl_w.handle, self.WM_COMMAND, wp, lb)
            time.sleep(0.35)
            _lb2, after_slist = _list_sim_screens()
            after_target = next((s for s in after_slist if s["screen_number"] == target["screen_number"]), None)
            pw_modal = self.get_active_dialog(disp.handle, disp.pid) if disp else None
            pw_blocked = pw_modal is not None and pw_modal.handle != ctrl_w.handle
            switched = bool(after_target and after_target.get("selected"))
            out_sw: dict[str, Any] = {
                "ok": switched,
                "action": "switch_screen",
                "selected_screen": after_target or target,
                "password_prompt_open": pw_blocked,
            }
            if not switched:
                out_sw["error"] = (
                    f"Screen #{screen_number} requires runtime password entry in EA-Run.exe."
                    if pw_blocked
                    else f"Simulation Screen List did not switch to screen #{screen_number}."
                )
            return out_sw

        if act == "tap":
            if x is None or y is None:
                raise ValueError("tap requires logical panel coordinates x and y.")
            if disp is None or not self._user32:
                raise UIAutomationError("C-more Simulation touch display window ('EA9-Run') not found.")
            view_c = next(
                (
                    c
                    for c in self._enum_hwnd_controls(disp.handle, visible_only=True)
                    if c.ctrl_id == 59648 or "afxframeorview" in c.class_name.lower()
                ),
                None,
            )
            rc = view_c.rect if view_c else _RECT(
                disp.rect["left"], disp.rect["top"], disp.rect["right"], disp.rect["bottom"]
            )
            scale = self.get_window_dpi_scale(disp.handle)
            px = min(rc.right - 4, int(round(rc.left + int(x) * scale)))
            py = min(rc.bottom - 4, int(round(rc.top + int(y) * scale)))
            self.bring_to_foreground(disp.handle)
            self.click_screen(px, py)
            time.sleep(0.15)
            return {"ok": True, "action": "tap", "logical_xy": [int(x), int(y)], "physical_xy": [px, py]}

        if act == "enter_password":
            if not self._user32:
                raise UIAutomationError("Win32 unavailable.")
            sim_pids = self._find_pids_by_exe("EA-Run.exe")
            pw_win: WindowInfo | None = None
            WNDENUMPROC = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)

            def _find_pw(hwnd: int, _lp: int) -> bool:
                nonlocal pw_win
                h = int(hwnd)
                if not self._user32.IsWindowVisible(h):
                    return True
                wp = ctypes.c_ulong(0)
                self._user32.GetWindowThreadProcessId(h, ctypes.byref(wp))
                if int(wp.value) in sim_pids:
                    wi = self._window_info_from_hwnd(h, pid=int(wp.value), process_name="EA-Run.exe")
                    if "security code" in wi.title.lower() or "password" in wi.title.lower():
                        pw_win = wi
                        return False
                return True

            self._user32.EnumWindows(WNDENUMPROC(_find_pw), 0)
            if pw_win is None and disp is not None:
                cand_d = self.get_active_dialog(disp.handle, disp.pid)
                if cand_d is not None and (ctrl_w is None or cand_d.handle != ctrl_w.handle):
                    pw_win = cand_d
            if pw_win is None:
                return {
                    "ok": False,
                    "action": "enter_password",
                    "password_prompt_open": False,
                    "error": "No 'Enter Security Code' password keypad is currently open in EA-Run.exe.",
                }

            # Verified fractional touch button coordinates on EA-Run.exe 'Enter Security Code' (#32770):
            key_coords: dict[str, tuple[float, float]] = {
                "7": (0.130, 0.380),
                "8": (0.320, 0.380),
                "9": (0.510, 0.380),
                "ESC": (0.825, 0.380),
                "4": (0.130, 0.535),
                "5": (0.320, 0.535),
                "6": (0.510, 0.535),
                "BS": (0.825, 0.535),
                "1": (0.130, 0.690),
                "2": (0.320, 0.690),
                "3": (0.510, 0.690),
                "CLR": (0.825, 0.690),
                "-": (0.130, 0.850),
                "0": (0.320, 0.850),
                "ENT": (0.825, 0.850),
            }
            rc_pw = pw_win.rect
            pw_w = max(50, rc_pw["right"] - rc_pw["left"])
            pw_h = max(50, rc_pw["bottom"] - rc_pw["top"])

            def _tap_pw_key(k: str) -> None:
                fx, fy = key_coords[k]
                kx = rc_pw["left"] + int(round(fx * pw_w))
                ky = rc_pw["top"] + int(round(fy * pw_h))
                self.click_screen(kx, ky)
                time.sleep(0.08)

            self.bring_to_foreground(pw_win.handle)
            time.sleep(0.06)
            pin_clean = str(pin if pin is not None else (value if value is not None else "")).strip()
            if not pin_clean or pin_clean.upper() in ("ESC", "CANCEL"):
                _tap_pw_key("ESC")
                time.sleep(0.25)
                return {"ok": True, "action": "enter_password", "cancelled": True}

            _tap_pw_key("CLR")
            pressed_keys: list[str] = ["CLR"]
            for ch in pin_clean:
                if ch not in key_coords:
                    raise ValueError(f"Unsupported character {ch!r} in simulator security PIN (allowed: 0-9, '-').")
                _tap_pw_key(ch)
                pressed_keys.append(ch)
            _tap_pw_key("ENT")
            pressed_keys.append("ENT")
            time.sleep(0.35)

            # Check if 'Enter Security Code' closed or popped an 'Incorrect Password' message box
            still_pw: WindowInfo | None = None
            pw_win = None
            self._user32.EnumWindows(WNDENUMPROC(_find_pw), 0)
            still_pw = pw_win
            err_popup = self.get_active_dialog(disp.handle, disp.pid) if disp else None
            if err_popup and (ctrl_w is None or err_popup.handle != ctrl_w.handle) and (still_pw is None or err_popup.handle != still_pw.handle):
                for bn in ("OK", "Close", "Yes"):
                    try:
                        self.click_control(err_popup.handle, ControlSpec(name=bn, control_type="Button"))
                        break
                    except Exception:
                        continue
                time.sleep(0.20)
                pw_win = None
                self._user32.EnumWindows(WNDENUMPROC(_find_pw), 0)
                still_pw = pw_win

            unlocked = still_pw is None
            _lb_p, after_slist = _list_sim_screens()
            cur_scr = next((s for s in after_slist if s.get("selected")), None)
            out_pw: dict[str, Any] = {
                "ok": unlocked,
                "action": "enter_password",
                "unlocked": unlocked,
                "password_prompt_open": not unlocked,
                "pressed_keys": pressed_keys,
                "selected_screen": cur_scr,
            }
            if not unlocked:
                out_pw["error"] = "PIN rejected by EA-Run.exe ('Enter Security Code' keypad remained open)."
            return out_pw

        if act == "ack_alarm":
            if disp is None or not self._user32:
                raise UIAutomationError("C-more Simulation touch display window ('EA9-Run') not found.")
            acked_items: list[str] = []
            # 1) Dismiss any active popup MessageBox / Alarm Confirmation dialog in EA-Run.exe
            sim_dlg = self.get_active_dialog(disp.handle, disp.pid)
            if sim_dlg is not None and (ctrl_w is None or sim_dlg.handle != ctrl_w.handle) and "security code" not in sim_dlg.title.lower():
                for bn in ("Confirm", "Acknowledge", "OK", "Close", "Yes"):
                    try:
                        self.click_control(sim_dlg.handle, ControlSpec(name=bn, control_type="Button"))
                        acked_items.append(f"dialog:{sim_dlg.title}:{bn}")
                        time.sleep(0.20)
                        break
                    except Exception:
                        continue
                if not acked_items:
                    self.close_window(sim_dlg.handle)
                    acked_items.append(f"dialog:{sim_dlg.title}:WM_CLOSE")
                    time.sleep(0.20)

            # 2) Tap explicit (x, y) alarm confirm button or bottom-right EA9 system alarm bar confirm icon
            view_c = next(
                (
                    c
                    for c in self._enum_hwnd_controls(disp.handle, visible_only=True)
                    if c.ctrl_id == 59648 or "afxframeorview" in c.class_name.lower()
                ),
                None,
            )
            rc = view_c.rect if view_c else _RECT(
                disp.rect["left"], disp.rect["top"], disp.rect["right"], disp.rect["bottom"]
            )
            scale = self.get_window_dpi_scale(disp.handle)
            self.bring_to_foreground(disp.handle)
            if x is not None and y is not None:
                px = min(rc.right - 4, int(round(rc.left + int(x) * scale)))
                py = min(rc.bottom - 4, int(round(rc.top + int(y) * scale)))
                self.click_screen(px, py)
                acked_items.append(f"tap_logical:[{int(x)},{int(y)}]")
            else:
                # Tap bottom-right EA9 runtime alarm banner confirm touch zone
                px = max(rc.left + 8, rc.right - int(round(18 * scale)))
                py = max(rc.top + 8, rc.bottom - int(round(12 * scale)))
                self.click_screen(px, py)
                acked_items.append("tap_alarm_banner_confirm")
            time.sleep(0.18)
            return {"ok": True, "action": "ack_alarm", "acknowledged": acked_items}

        raise ValueError(
            f"Unknown simulator_control action {action!r}. Supported: status, get_tags, set_tag, switch_screen, enter_password, ack_alarm, tap, stop."
        )


class MockUIABackend(UIABackend):
    """Deterministic in-memory mock backend for offline C-more EA9 v6.8 unit testing."""

    def __init__(self) -> None:
        self.main_window: WindowInfo | None = WindowInfo(
            pid=6810,
            handle=100100,
            title="C-more Programming Software (Ver6.81) - [demo_ea9.eap9 - #1 Main Screen]",
            class_name="Afx:00400000:8:00010003:00000000:00070C53",
            process_name="EA-PGM.exe",
            rect={"left": 0, "top": 0, "right": 1920, "bottom": 1080},
        )
        self.simulator_window: WindowInfo | None = None
        self.active_dialog: WindowInfo | None = None
        self.pending_object_cmd: int | None = None
        self.simulate_drop_opens_dialog: bool = True
        self.maximized_handles: list[int] = []
        self.closed_handles: list[int] = []
        self.command_log: list[tuple[int, int]] = []
        self.keys_log: list[tuple[int, str]] = []
        self.clicks_log: list[dict[str, Any]] = []
        self.combo_log: list[dict[str, Any]] = []
        self.launched_processes: list[tuple[str, list[str]]] = []

    def find_cmore_window(self) -> WindowInfo | None:
        return self.main_window

    def find_simulator_window(self) -> WindowInfo | None:
        return self.simulator_window

    def launch_process(self, exe_path: str, args: list[str] | None = None, wait_seconds: float = 0.0) -> int:
        self.launched_processes.append((exe_path, list(args or [])))
        if "ea-run" in Path(exe_path).name.lower():
            self.simulator_window = WindowInfo(
                pid=6811,
                handle=200200,
                title="C-more EA9 Project Simulator",
                class_name="Afx:Sim",
                process_name="EA-Run.exe",
                rect={"left": 100, "top": 100, "right": 900, "bottom": 700},
            )
            return 6811
        return 6810

    def maximize_window(self, handle: int) -> bool:
        self.maximized_handles.append(handle)
        return True

    def bring_to_foreground(self, handle: int) -> bool:
        return True

    def close_window(self, handle: int) -> bool:
        self.closed_handles.append(handle)
        if self.active_dialog and self.active_dialog.handle == handle:
            self.active_dialog = None
        return True

    def post_menu_command(self, handle: int, command_id: int) -> bool:
        self.command_log.append((handle, command_id))
        if command_id == 40325:  # EA9 v6.8 Simulation
            self.simulator_window = WindowInfo(
                pid=6811,
                handle=200200,
                title="C-more EA9 Project Simulator",
                class_name="Afx:Sim",
                process_name="EA-Run.exe",
            )
        elif command_id == 40371:  # Export Tag DB
            self.active_dialog = WindowInfo(
                pid=6810,
                handle=100501,
                title="Export Tag Name Database",
                class_name="WindowsForms10.Window.8.app.0.33c0d9d",
            )
        elif command_id in (40366, 40298, 40367, 40369, 40442):  # Import Tag/Msg/Addr/Lang/Event DB -> opens #32770 Open dialog first in EA9!
            self.active_dialog = WindowInfo(
                pid=6810,
                handle=100502,
                title="Open",
                class_name="#32770",
            )
        elif command_id == 40320:  # PLC <-> Panel
            self.active_dialog = WindowInfo(
                pid=6810,
                handle=100503,
                title="PLC <-> Panel",
                class_name="WindowsForms10.Window.8.app.0.33c0d9d",
            )
        elif command_id == 40223:  # Screen Option
            self.active_dialog = WindowInfo(
                pid=6810,
                handle=100504,
                title="Screen Option",
                class_name="#32770",
            )
        elif command_id == 40218:  # Rename Screen
            self.active_dialog = WindowInfo(
                pid=6810,
                handle=100505,
                title="Rename Screen",
                class_name="#32770",
            )
        elif command_id == 40404:  # Panel Manager
            self.active_dialog = WindowInfo(
                pid=6810,
                handle=100510,
                title="Panel Manager",
                class_name="#32770",
            )
        elif command_id == 40406:  # Configure Password
            self.active_dialog = WindowInfo(
                pid=6810,
                handle=100511,
                title="Configure Password",
                class_name="WindowsForms10.Window.8.app.0.3ce0bb8",
            )
        elif command_id == 40407:  # Language
            self.active_dialog = WindowInfo(
                pid=6810,
                handle=100512,
                title="Language",
                class_name="WindowsForms10.Window.8.app.0.3ce0bb8",
            )
        elif command_id == 40248:  # Clock Source
            self.active_dialog = WindowInfo(
                pid=6810,
                handle=100513,
                title="Clock Source",
                class_name="WindowsForms10.Window.8.app.0.3ce0bb8",
            )
        elif command_id == 40408:  # Alarm Log Protection
            self.active_dialog = WindowInfo(
                pid=6810,
                handle=100514,
                title="Alarm Log Protection",
                class_name="WindowsForms10.Window.8.app.0.3ce0bb8",
            )
        elif command_id == 40551:  # Auto Save and Backup
            self.active_dialog = WindowInfo(
                pid=6810,
                handle=100515,
                title="Auto Save and Backup",
                class_name="WindowsForms10.Window.8.app.0.3ce0bb8",
            )
        elif command_id == 40401:  # Recipe Database
            self.active_dialog = WindowInfo(
                pid=6810,
                handle=100516,
                title="Recipe Database",
                class_name="WindowsForms10.Window.8.app.0.3ce0bb8",
            )
        elif command_id == 40179:  # Edit Object
            self.active_dialog = WindowInfo(
                pid=6810,
                handle=100520,
                title="Pushbutton",
                class_name="WindowsForms10.Window.8.app.0.3ce0bb8",
            )
        elif command_id == 40396:  # Tag Name Database
            self.active_dialog = WindowInfo(
                pid=6810,
                handle=100521,
                title="Tag Name Database",
                class_name="WindowsForms10.Window.8.app.0.3ce0bb8",
            )
        elif command_id == 40409:  # Panel Network
            self.active_dialog = WindowInfo(
                pid=6810,
                handle=100522,
                title="Panel Network",
                class_name="WindowsForms10.Window.8.app.0.3ce0bb8",
            )
        elif command_id == 40292:  # Save Project As Protected Copy -> warning #32770 first!
            self.active_dialog = WindowInfo(
                pid=6810,
                handle=100523,
                title="C-more Programming Software (Ver6.81)",
                class_name="#32770",
            )
        elif command_id == 40403 and self.main_window:  # Define Keypad
            self.main_window.title = "C-more Programming Software (Ver6.81) - [demo_ea9.eap9 - #11000 EA9 System Default 0]"
        elif command_id == 40363 and self.main_window:  # Close Project
            self.main_window.title = "C-more Programming Software (Ver6.81)"
        elif command_id == 57665:  # Exit
            self.main_window = None
        elif 50001 <= command_id <= 50300:
            self.pending_object_cmd = command_id
        return True

    def send_keys(self, handle: int, keys: str, focus_first: bool = True) -> None:
        self.keys_log.append((handle, keys))

    def get_active_dialog(self, main_handle: int, pid: int) -> WindowInfo | None:
        if self.active_dialog and _is_transient_class(self.active_dialog.class_name):
            return None
        if self.active_dialog and self.active_dialog.class_name == "#32770" and not self.active_dialog.title.strip():
            return None
        return self.active_dialog

    def inspect_controls(
        self,
        handle: int,
        *,
        max_depth: int = 4,
        max_controls: int = 120,
        control_type_filter: str | None = None,
    ) -> list[dict[str, Any]]:
        if handle == 100510:  # Panel Manager
            return [
                {"depth": 2, "control_type": "TreeItem", "name": "Panel(EA9-T10CL)", "automation_id": "", "class_name": "", "handle": 0, "is_visible": True, "is_enabled": True, "center_x": 520, "center_y": 320, "rel_center_x": 80, "rel_center_y": 60, "rect": {"left": 480, "top": 310, "right": 600, "bottom": 330}},
                {"depth": 2, "control_type": "TreeItem", "name": "Ethernet", "automation_id": "", "class_name": "", "handle": 0, "is_visible": True, "is_enabled": True, "center_x": 520, "center_y": 350, "rel_center_x": 80, "rel_center_y": 90, "rect": {"left": 480, "top": 340, "right": 600, "bottom": 360}},
                {"depth": 3, "control_type": "TreeItem", "name": "DEV001", "automation_id": "", "class_name": "", "handle": 0, "is_visible": True, "is_enabled": True, "center_x": 540, "center_y": 380, "rel_center_x": 100, "rel_center_y": 120, "rect": {"left": 500, "top": 370, "right": 600, "bottom": 390}},
                {"depth": 2, "control_type": "TreeItem", "name": "COM Port1", "automation_id": "", "class_name": "", "handle": 0, "is_visible": True, "is_enabled": True, "center_x": 520, "center_y": 410, "rel_center_x": 80, "rel_center_y": 150, "rect": {"left": 480, "top": 400, "right": 600, "bottom": 420}},
            ]
        if handle == 100504:  # Screen Option
            return [
                {
                    "depth": 1,
                    "control_type": "Text",
                    "name": "...",
                    "automation_id": "1316",
                    "class_name": "Static",
                    "handle": 101316,
                    "is_visible": True,
                    "is_enabled": True,
                    "center_x": 820,
                    "center_y": 420,
                    "rel_center_x": 120,
                    "rel_center_y": 120,
                    "rect": {"left": 800, "top": 405, "right": 840, "bottom": 435},
                },
                {
                    "depth": 1,
                    "control_type": "CheckBox",
                    "name": "Use Background Screen",
                    "automation_id": "1291",
                    "class_name": "Button",
                    "handle": 101291,
                    "is_visible": True,
                    "is_enabled": True,
                    "center_x": 760,
                    "center_y": 460,
                    "rel_center_x": 60,
                    "rel_center_y": 160,
                    "rect": {"left": 700, "top": 445, "right": 820, "bottom": 475},
                },
            ]
        if handle == 100102:  # Navigation pane (aid=102 in EA9!)
            return [
                {
                    "depth": 1,
                    "control_type": "Pane",
                    "name": "Screen List",
                    "automation_id": "122",
                    "class_name": "AfxWnd100u",
                    "handle": 100122,
                    "is_visible": True,
                    "is_enabled": True,
                    "center_x": 240,
                    "center_y": 600,
                    "rel_center_x": 240,
                    "rel_center_y": 400,
                    "rect": {"left": 10, "top": 200, "right": 480, "bottom": 900},
                },
                {
                    "depth": 2,
                    "control_type": "List",
                    "name": "",
                    "automation_id": "105",
                    "class_name": "SysListView32",
                    "handle": 100105,
                    "is_visible": True,
                    "is_enabled": True,
                    "center_x": 240,
                    "center_y": 600,
                    "rel_center_x": 240,
                    "rel_center_y": 400,
                    "rect": {"left": 10, "top": 240, "right": 480, "bottom": 900},
                },
            ]
        return [
            {
                "depth": 1,
                "control_type": "Pane",
                "name": "Workspace",
                "automation_id": "59648",
                "class_name": "MDIClient",
                "handle": 100101,
                "is_visible": True,
                "is_enabled": True,
                "center_x": 1100,
                "center_y": 540,
                "rel_center_x": 1100,
                "rel_center_y": 540,
                "rect": {"left": 500, "top": 120, "right": 1700, "bottom": 960},
            },
            {
                "depth": 1,
                "control_type": "Pane",
                "name": "Navigation",
                "automation_id": "102",
                "class_name": "Afx:00400000:8:00010003:00100051:00000000",
                "handle": 100102,
                "is_visible": True,
                "is_enabled": True,
                "center_x": 240,
                "center_y": 400,
                "rel_center_x": 240,
                "rel_center_y": 400,
                "rect": {"left": 0, "top": 120, "right": 490, "bottom": 680},
            },
            {
                "depth": 1,
                "control_type": "Pane",
                "name": "Property List",
                "automation_id": "661",
                "class_name": "#32770",
                "handle": 100661,
                "is_visible": True,
                "is_enabled": True,
                "center_x": 240,
                "center_y": 860,
                "rel_center_x": 240,
                "rel_center_y": 860,
                "rect": {"left": 0, "top": 690, "right": 490, "bottom": 1040},
            },
            {
                "depth": 1,
                "control_type": "Pane",
                "name": "Object List",
                "automation_id": "5007",
                "class_name": "Afx:00400000:8:00010003:00100051:00000000",
                "handle": 105007,
                "is_visible": True,
                "is_enabled": True,
                "center_x": 1810,
                "center_y": 400,
                "rel_center_x": 1810,
                "rel_center_y": 400,
                "rect": {"left": 1705, "top": 120, "right": 1915, "bottom": 680},
            },
        ]

    def click_control(self, handle: int, spec: ControlSpec) -> dict[str, Any]:
        self.clicks_log.append({"type": "control", "handle": handle, "spec": spec})
        btn_low = (spec.name or "").strip().lower()
        aid_low = (spec.automation_id or "").strip().lower()
        if (
            self.active_dialog is not None
            and self.active_dialog.handle == 100523
            and btn_low in ("yes", "&yes")
        ):
            self.active_dialog = WindowInfo(
                pid=6810,
                handle=100524,
                title="Save Copy As",
                class_name="#32770",
            )
            return {"clicked": True, "method": "mock", "name": spec.name or ""}
        if (
            self.active_dialog is not None
            and self.active_dialog.handle == handle
            and (btn_low in ("ok", "cancel", "close", "yes", "import") or aid_low in ("button_ok", "button_cancel", "button_import"))
        ):
            self.active_dialog = None
        return {"clicked": True, "method": "mock", "name": spec.name or spec.automation_id or ""}

    def set_control_text(self, handle: int, spec: ControlSpec, text: str) -> dict[str, Any]:
        return {"set": True, "method": "mock", "text": text}

    def select_combo(
        self, handle: int, spec: ControlSpec, *, item_text: str | None = None, index: int | None = None
    ) -> dict[str, Any]:
        entry = {"handle": handle, "spec": spec, "item_text": item_text, "index": index}
        self.combo_log.append(entry)
        return {"selected": True, "method": "mock_cb_setcursel", "index": index or 0, "text": item_text or ""}

    def set_tag_combo(self, handle: int, spec: ControlSpec, tag_name: str) -> dict[str, Any]:
        self.combo_log.append({"handle": handle, "spec": spec, "tag_name": tag_name})
        return {"set": True, "method": "mock_tag_combo", "tag_name": tag_name}

    def click_screen(self, x: int, y: int, *, double: bool = False, right: bool = False) -> None:
        self.clicks_log.append({"type": "screen", "x": x, "y": y, "double": double, "right": right})
        if double and self.main_window and getattr(self, "_pending_nav_screen", None) is not None:
            snum = int(self._pending_nav_screen)
            self.main_window.title = f"C-more Programming Software (Ver6.81) - [demo_ea9.eap9 - #{snum} Screen {snum}]"
            self._pending_nav_screen = None
        if self.pending_object_cmd is not None and self.simulate_drop_opens_dialog and self.active_dialog is None:
            self.active_dialog = WindowInfo(
                pid=6810,
                handle=100777,
                title="Pushbutton",
                class_name="WindowsForms10.Window.8.app.0.33c0d9d",
            )
            self.pending_object_cmd = None

    def drag_drop_screen(self, x1: int, y1: int, x2: int, y2: int) -> None:
        self.clicks_log.append({"type": "drag", "x1": x1, "y1": y1, "x2": x2, "y2": y2})
        if self.simulate_drop_opens_dialog and self.active_dialog is None:
            self.active_dialog = WindowInfo(
                pid=6810,
                handle=100777,
                title="Pushbutton",
                class_name="WindowsForms10.Window.8.app.0.33c0d9d",
            )

    def ensure_listview_item_visible(
        self,
        lv_handle: int,
        *,
        name: str | None = None,
        name_prefix: str | None = None,
        index: int | None = None,
    ) -> dict[str, Any] | None:
        label = name or name_prefix or f"item_{index or 0}"
        if name_prefix:
            m = re.match(r"^#?(\d+)\s*-", name_prefix.strip())
            if m:
                self._pending_nav_screen = int(m.group(1))
        return {
            "index": index or 0,
            "name": label,
            "center_x": 240,
            "center_y": 420,
            "rect": {"left": 180, "top": 400, "right": 300, "bottom": 440},
        }

    def complete_file_dialog(
        self, dialog_handle: int, file_path: str, *, mode: str = "open", timeout: float = 10.0
    ) -> dict[str, Any]:
        # In EA9 v6.8, completing the Open dialog for Import Tag DB (100502) opens the WinForms Import dialog!
        if self.active_dialog and self.active_dialog.handle == 100502:
            self.active_dialog = WindowInfo(
                pid=6810,
                handle=100506,
                title="Import Tag Name Database from Excel/CSV File",
                class_name="WindowsForms10.Window.8.app.0.33c0d9d",
            )
        elif self.active_dialog and self.active_dialog.handle == dialog_handle:
            if mode == "save" and file_path:
                out_p = Path(file_path)
                out_p.parent.mkdir(parents=True, exist_ok=True)
                out_p.write_bytes(b"MOCK_PROTECTED_EAP9")
            self.active_dialog = None
        return {"ok": True, "mode": mode, "file_path": file_path}

    def complete_winforms_tag_export_dialog(
        self,
        dialog_handle: int,
        folder: str,
        filename_stem: str,
        *,
        fmt: str = "CSV",
        with_internal: bool = True,
        with_unused: bool = False,
    ) -> dict[str, Any]:
        out = Path(folder) / f"{filename_stem}.CSV"
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(
            '"ProtocolID","DeviceName","TagName","DataType","DataCount","Retentive","Address","ArrayStart","ArrayEnd"\r\n'
            '0,"<INTERNAL>","C0","Discrete",1,0,"",0,0\r\n',
            encoding="utf-8",
        )
        if self.active_dialog and self.active_dialog.handle == dialog_handle:
            self.active_dialog = None
        return {"ok": True, "folder": folder, "filename_stem": filename_stem, "format": fmt.upper()}

    def complete_winforms_tag_import_dialog(
        self,
        dialog_handle: int,
        *,
        device_name: str | None = None,
        use_file_devices: bool = False,
    ) -> dict[str, Any]:
        if self.active_dialog and self.active_dialog.handle == dialog_handle:
            self.active_dialog = None
        return {"ok": True, "selected_device": "<FROM_CSV>" if use_file_devices else device_name}

    def get_window_dpi_scale(self, handle: int) -> float:
        return 2.5

    def configure_ea9_object_dialog(self, dialog_handle: int, spec: dict[str, Any]) -> dict[str, Any]:
        applied = [f"{k}:{v}" for k, v in spec.items() if v is not None and k not in ("index",)]
        return {"ok": True, "applied": applied}

    def read_ea9_object_dialog(
        self,
        dialog_handle: int,
        *,
        include_tabs: bool = True,
        tab_filter: set[str] | None = None,
    ) -> dict[str, Any]:
        return {
            "ok": True,
            "dialog_title": self.active_dialog.title if self.active_dialog else "Pushbutton",
            "object_name": "PushButton1",
            "description": "",
            "locked": False,
            "primary_tag": "C0",
            "tags": {"Tag": "C0"},
            "mode": "momentary_on",
            "target_screen": None,
            "popup_screen": None,
            "selectable_screens": [],
            "trend_pens": [],
            "texts": {"Name": "PushButton1", "OFFText": "START", "ONText": "RUNNING"},
            "numerics": {},
            "combos": {},
            "checkboxes": {"Lock": False},
            "selected_radios": [{"aid": "radioButton_MomentaryON", "label": "Momentary ON"}],
            "password_groups": [],
            "tabs": ["General", "Option", "Password"],
        }

    def set_grid_options(
        self,
        main_handle: int,
        *,
        snap_to_grid: bool | None = None,
        display_grid: bool | None = None,
    ) -> dict[str, Any]:
        after_dict = {
            "display_grid": False if display_grid is None else bool(display_grid),
            "snap_to_grid": False if snap_to_grid is None else bool(snap_to_grid),
        }
        return {
            "snap_to_grid": after_dict["snap_to_grid"],
            "display_grid": after_dict["display_grid"],
            "before": {"display_grid": False, "snap_to_grid": False},
            "after": after_dict,
            "toggled": [],
        }

    def pick_ea9_color_swatch(self, main_handle: int, pid: int, swatch_index: int) -> bool:
        self.clicks_log.append({"type": "color_swatch", "swatch_index": int(swatch_index)})
        return True

    def set_selected_object_geometry_via_property_list(
        self,
        main_handle: int,
        pid: int,
        *,
        left: int | None = None,
        top: int | None = None,
        width: int | None = None,
        height: int | None = None,
    ) -> dict[str, Any]:
        self.combo_log.append({"property_list_geom": [left, top, width, height]})
        out: dict[str, Any] = {"ok": True}
        if left is not None:
            out["left"] = left
        if top is not None:
            out["top"] = top
        if width is not None:
            out["width"] = width
        if height is not None:
            out["height"] = height
        return out

    def read_selected_object_geometry_via_property_list(
        self,
        main_handle: int,
        pid: int,
    ) -> dict[str, Any]:
        return {
            "ok": True,
            "x": 20,
            "y": 60,
            "left": 20,
            "top": 60,
            "width": 120,
            "height": 64,
            "right": 140,
            "bottom": 124,
        }

    def list_navigation_screens_detailed(self, main_handle: int, pid: int) -> list[dict[str, Any]]:
        return [
            {
                "screen_number": 1,
                "name": "Main Screen",
                "raw": "1 - Main Screen",
                "index": 0,
                "background_screen": None,
                "background_screen_name": None,
                "is_startup": True,
                "memory_size": "1.2 KB",
                "modified": "2026-12-27",
            },
            {
                "screen_number": 2,
                "name": "Alarms",
                "raw": "2 - Alarms",
                "index": 1,
                "background_screen": 1,
                "background_screen_name": "Main Screen",
                "is_startup": False,
                "memory_size": "0.9 KB",
                "modified": "2026-12-27",
            },
        ]

    def close_floating_property_panes(self, main_handle: int, pid: int) -> list[str]:
        return []

    def read_dialog_message_text(self, dialog_handle: int) -> str:
        return self.active_dialog.title if self.active_dialog else ""

    def capture_screenshot(self, handle: int | None = None, output_path: str | None = None) -> bytes:
        from PIL import Image
        img = Image.new("RGB", (320, 240), color=(0, 0, 170))
        buf = io.BytesIO()
        img.save(buf, format="PNG")
        data = buf.getvalue()
        if output_path:
            out = Path(output_path)
            out.parent.mkdir(parents=True, exist_ok=True)
            out.write_bytes(data)
        return data

    # V2.0 Mock helpers for offline unit testing
    def list_property_list_objects(self, main_handle: int, pid: int) -> list[dict[str, Any]]:
        return [
            {"combo_index": 0, "name": "Main Screen", "object_type": "Screen", "raw": "Main Screen|Screen", "is_screen": True, "selected": False},
            {"combo_index": 1, "name": "PushButton1", "object_type": "Pushbutton", "raw": "PushButton1|Pushbutton", "is_screen": False, "selected": True},
            {"combo_index": 2, "name": "NumericDisplay1", "object_type": "Numeric Display", "raw": "NumericDisplay1|Numeric Display", "is_screen": False, "selected": False},
        ]

    def select_property_list_object(self, main_handle: int, pid: int, object_name: str) -> dict[str, Any]:
        for it in self.list_property_list_objects(main_handle, pid):
            if not it["is_screen"] and it["name"].lower() == object_name.strip().lower():
                return {"ok": True, "selected": it}
        return {"ok": False, "error": f"Object {object_name!r} not found"}

    def select_multiple_objects_via_layer_list(
        self,
        main_handle: int,
        pid: int,
        object_names: list[str],
    ) -> dict[str, Any]:
        avail = {it["name"].lower(): it["name"] for it in self.list_property_list_objects(main_handle, pid) if not it["is_screen"]}
        selected: list[str] = []
        for nm in object_names:
            key = nm.strip().lower()
            if key not in avail:
                return {"ok": False, "error": f"Object {nm!r} not found on active screen.", "available_objects": list(avail.values())}
            selected.append(avail[key])
        return {"ok": True, "method": "object_layer_list_40464", "selected": selected}

    def list_navigation_screens(self, main_handle: int, pid: int) -> list[dict[str, Any]]:
        return [
            {"screen_number": 1, "name": "Main Screen", "raw": "1 - Main Screen", "index": 0},
            {"screen_number": 2, "name": "Alarms", "raw": "2 - Alarms", "index": 1},
        ]

    def simulator_action(
        self,
        action: str,
        *,
        tag_name: str | None = None,
        value: str | int | float | None = None,
        screen_number: int | None = None,
        x: int | None = None,
        y: int | None = None,
        pin: str | None = None,
    ) -> dict[str, Any]:
        act = action.strip().lower()
        if act == "stop":
            self.simulator_window = None
            return {"ok": True, "action": "stop", "stopped_pids": [6811]}
        if act == "get_tags":
            return {"ok": True, "count": 1, "tags": [{"index": 0, "tag_name": tag_name or "C0", "address": "", "data_type": "Discrete", "value": "0"}]}
        if act == "set_tag":
            return {"ok": True, "action": "set_tag", "before": {"tag_name": tag_name, "value": "0"}, "after": {"tag_name": tag_name, "value": str(value)}}
        if act == "switch_screen":
            return {"ok": True, "action": "switch_screen", "selected_screen": {"screen_number": screen_number, "name": "Alarms"}}
        if act == "enter_password":
            return {"ok": True, "action": "enter_password", "unlocked": True, "password_prompt_open": False, "pressed_keys": ["CLR", *(list(str(pin or "1111"))), "ENT"]}
        if act == "ack_alarm":
            return {"ok": True, "action": "ack_alarm", "acknowledged": ["tap_alarm_banner_confirm"]}
        if act == "tap":
            return {"ok": True, "action": "tap", "logical_xy": [x, y], "physical_xy": [x, y]}
        return {"ok": True, "running": self.simulator_window is not None, "screen_count": 2, "tag_count": 1}
