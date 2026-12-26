"""Configuration and Windows 11 auto-discovery for C-more Programming Software Ver 6.8 (EA9 Series)."""

from __future__ import annotations

import ctypes
import os
import platform as _platform
import sys
from pathlib import Path
from typing import Any

from pydantic import BaseModel, Field


class CmoreEA9Installation(BaseModel):
    """Discovered paths and runtime info for C-more EA9 Ver 6.8 on Windows 11."""

    platform: str = Field(default_factory=_platform.system)
    os_release: str = Field(default_factory=_platform.release)
    is_windows: bool = Field(default_factory=lambda: sys.platform == "win32")
    install_dir: str | None = None
    ea_pgm_exe: str | None = None
    ea_pgm_version: str | None = None
    ea_run_exe: str | None = None
    ea_run_version: str | None = None
    ea_recovery_exe: str | None = None
    projects_dir: str | None = None
    virtualstore_dir: str | None = None
    virtualstore_projects_dir: str | None = None
    driver_dir: str | None = None
    device_ini: str | None = None
    hmi_type_ini: str | None = None
    ea_ini: str | None = None
    object_list_dir: str | None = None
    help_chm: str | None = None
    docs_pdf: str | None = None
    firmware_dir: str | None = None
    process_elevated: bool | None = None
    discovery_notes: list[str] = Field(default_factory=list)


class ServerConfig(BaseModel):
    """Top-level configuration for the C-more EA9 Ver 6.8 Programmer MCP server."""

    target_version: str = "6.8"
    ea_pgm_exe: str | None = None
    ea_run_exe: str | None = None
    install_dir: str | None = None
    projects_dir: str | None = None
    default_panel_ip: str | None = None
    default_plc_ip: str | None = None
    backup_root: str | None = None
    audit_log_path: str | None = None
    require_live_panel_confirmation: bool = True
    auto_backup_before_write: bool = True
    read_only_mode: bool = False
    uia_timeout_seconds: float = 15.0
    uia_backend: str = "auto"

    @classmethod
    def from_env(cls) -> ServerConfig:
        """Load server configuration from environment variables (CMORE_EA9_* with CMORE_* fallback)."""

        def _env_str(*names: str) -> str | None:
            for name in names:
                val = os.environ.get(name)
                if val and val.strip():
                    return val.strip()
            return None

        def _env_bool(names: tuple[str, ...], default: bool) -> bool:
            for name in names:
                raw = os.environ.get(name)
                if raw is not None:
                    return raw.strip().lower() in {"1", "true", "yes", "on"}
            return default

        def _env_float(names: tuple[str, ...], default: float) -> float:
            for name in names:
                raw = os.environ.get(name)
                if raw is not None:
                    try:
                        return float(raw.strip())
                    except ValueError:
                        continue
            return default

        home_cfg = Path.home() / ".cmore-ea9-programmer-mcp"
        return cls(
            target_version=_env_str("CMORE_EA9_TARGET_VERSION", "CMORE_TARGET_VERSION") or "6.8",
            ea_pgm_exe=_env_str("CMORE_EA9_EXE_PATH", "CMORE_EXE_PATH"),
            ea_run_exe=_env_str("CMORE_EA9_SIM_EXE_PATH", "CMORE_SIM_EXE_PATH"),
            install_dir=_env_str("CMORE_EA9_INSTALL_DIR", "CMORE_INSTALL_DIR"),
            projects_dir=_env_str("CMORE_EA9_PROJECTS_DIR", "CMORE_PROJECTS_DIR"),
            default_panel_ip=_env_str("CMORE_EA9_PANEL_IP", "CMORE_PANEL_IP"),
            default_plc_ip=_env_str("BRX_PLC_IP", "CMORE_EA9_PLC_IP", "CMORE_PLC_IP"),
            backup_root=_env_str("CMORE_EA9_BACKUP_DIR", "CMORE_BACKUP_DIR") or str(home_cfg / "backups"),
            audit_log_path=_env_str("CMORE_EA9_AUDIT_LOG", "CMORE_AUDIT_LOG") or str(home_cfg / "audit.jsonl"),
            require_live_panel_confirmation=_env_bool(
                ("CMORE_EA9_REQUIRE_CONFIRM", "CMORE_REQUIRE_CONFIRM"), True
            ),
            auto_backup_before_write=_env_bool(
                ("CMORE_EA9_AUTO_BACKUP", "CMORE_AUTO_BACKUP"), True
            ),
            read_only_mode=_env_bool(("CMORE_EA9_READONLY", "CMORE_READONLY"), False),
            uia_timeout_seconds=_env_float(("CMORE_EA9_UIA_TIMEOUT", "CMORE_UIA_TIMEOUT"), 15.0),
            uia_backend=_env_str("CMORE_EA9_UIA_BACKEND", "CMORE_UIA_BACKEND") or "auto",
        )


def is_process_elevated() -> bool | None:
    """Return True if running elevated (Administrator) on Windows, else False/None."""
    if sys.platform != "win32":
        return None
    try:
        return bool(ctypes.windll.shell32.IsUserAnAdmin())  # type: ignore[attr-defined]
    except Exception:
        return None


def get_windows_file_version(exe_path: Path) -> str | None:
    """Read PE FileVersion from a Windows executable using version.dll."""
    if sys.platform != "win32" or not exe_path.is_file():
        return None
    try:
        version_dll = ctypes.WinDLL("version", use_last_error=True)
        path_str = str(exe_path)
        size = version_dll.GetFileVersionInfoSizeW(path_str, None)
        if not size:
            return None
        buf = ctypes.create_string_buffer(size)
        if not version_dll.GetFileVersionInfoW(path_str, 0, size, buf):
            return None
        val_ptr = ctypes.c_void_p()
        val_len = ctypes.c_uint()
        if not version_dll.VerQueryValueW(
            buf, "\\", ctypes.byref(val_ptr), ctypes.byref(val_len)
        ):
            return None

        class VSFixedFileInfo(ctypes.Structure):
            _fields_ = [
                ("dwSignature", ctypes.c_uint32),
                ("dwStrucVersion", ctypes.c_uint32),
                ("dwFileVersionMS", ctypes.c_uint32),
                ("dwFileVersionLS", ctypes.c_uint32),
                ("dwProductVersionMS", ctypes.c_uint32),
                ("dwProductVersionLS", ctypes.c_uint32),
                ("dwFileFlagsMask", ctypes.c_uint32),
                ("dwFileFlags", ctypes.c_uint32),
                ("dwFileOS", ctypes.c_uint32),
                ("dwFileType", ctypes.c_uint32),
                ("dwFileSubtype", ctypes.c_uint32),
                ("dwFileDateMS", ctypes.c_uint32),
                ("dwFileDateLS", ctypes.c_uint32),
            ]

        info = ctypes.cast(val_ptr, ctypes.POINTER(VSFixedFileInfo)).contents
        major = (info.dwFileVersionMS >> 16) & 0xFFFF
        minor = info.dwFileVersionMS & 0xFFFF
        build = (info.dwFileVersionLS >> 16) & 0xFFFF
        rev = info.dwFileVersionLS & 0xFFFF
        return f"{major}.{minor}.{build}.{rev}"
    except Exception:
        return None


def discover_cmore_installation(config: ServerConfig | None = None) -> CmoreEA9Installation:
    """Locate C-more Programming Software Ver 6.8 (EA9 Series, C-more_EA9_V6) executables and folders."""
    cfg = config or ServerConfig.from_env()
    inst = CmoreEA9Installation(process_elevated=is_process_elevated())
    notes: list[str] = []

    candidate_dirs: list[Path] = []
    if cfg.ea_pgm_exe:
        candidate_dirs.append(Path(cfg.ea_pgm_exe).parent)
    if cfg.install_dir:
        candidate_dirs.append(Path(cfg.install_dir))

    pf86 = os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")
    pf = os.environ.get("ProgramFiles", r"C:\Program Files")
    candidate_dirs.extend(
        [
            Path(pf86) / "AutomationDirect" / "C-more_EA9_V6",
            Path(pf) / "AutomationDirect" / "C-more_EA9_V6",
            Path(r"C:\AutomationDirect\C-more_EA9_V6"),
            Path(r"C:\C-more_EA9_V6"),
        ]
    )

    # Also check any other C-more_EA9* folder under AutomationDirect
    for root_ad in (Path(pf86) / "AutomationDirect", Path(pf) / "AutomationDirect"):
        if root_ad.is_dir():
            for sub in sorted(root_ad.glob("C-more_EA9*"), reverse=True):
                if sub not in candidate_dirs:
                    candidate_dirs.append(sub)

    install_dir: Path | None = None
    for cand in candidate_dirs:
        exe_cand = cand / "EA-PGM.exe"
        if exe_cand.is_file():
            # Never accidentally pick an EA7 v2.78 folder unless explicitly configured
            ver_cand = get_windows_file_version(exe_cand)
            if ver_cand and ver_cand.startswith("2.") and cand.name.lower() == "c-more":
                continue
            install_dir = cand
            break

    if install_dir:
        inst.install_dir = str(install_dir)
        ea_pgm = install_dir / "EA-PGM.exe"
        inst.ea_pgm_exe = str(ea_pgm)
        inst.ea_pgm_version = get_windows_file_version(ea_pgm)
        if inst.ea_pgm_version and not inst.ea_pgm_version.startswith("6.8"):
            notes.append(
                f"Detected EA-PGM.exe version {inst.ea_pgm_version}; "
                f"target version family is {cfg.target_version} (EA9 Ver 6.8x)."
            )

        ea_run = install_dir / "EA-Run.exe"
        if ea_run.is_file():
            inst.ea_run_exe = str(ea_run)
            inst.ea_run_version = get_windows_file_version(ea_run)

        for rec_name in ("EA9-Recovery.exe", "EA-Recovery.exe"):
            ea_rec = install_dir / rec_name
            if ea_rec.is_file():
                inst.ea_recovery_exe = str(ea_rec)
                break

        proj_dir = install_dir / "Project"
        if proj_dir.is_dir():
            inst.projects_dir = str(proj_dir)

        drv_dir = install_dir / "Driver"
        if drv_dir.is_dir():
            inst.driver_dir = str(drv_dir)
            if (drv_dir / "DEVICE.INI").is_file():
                inst.device_ini = str(drv_dir / "DEVICE.INI")

        if (install_dir / "HMIType.ini").is_file():
            inst.hmi_type_ini = str(install_dir / "HMIType.ini")
        if (install_dir / "EA_.ini").is_file():
            inst.ea_ini = str(install_dir / "EA_.ini")

        obj_dir = install_dir / "ObjectList"
        if obj_dir.is_dir():
            inst.object_list_dir = str(obj_dir)

        if (install_dir / "EA-HELP.chm").is_file():
            inst.help_chm = str(install_dir / "EA-HELP.chm")
        if (install_dir / "EA-DOCS.pdf").is_file():
            inst.docs_pdf = str(install_dir / "EA-DOCS.pdf")
        if (install_dir / "Firmware").is_dir():
            inst.firmware_dir = str(install_dir / "Firmware")
    else:
        notes.append(
            "EA-PGM.exe (Ver 6.8 / EA9) not found in default AutomationDirect C-more_EA9_V6 paths. "
            "Set CMORE_EA9_EXE_PATH or CMORE_EA9_INSTALL_DIR."
        )

    # Check Windows UAC VirtualStore where standard-user C-more EA9 V6 writes projects/logs under Program Files
    local_app = os.environ.get("LOCALAPPDATA")
    if local_app:
        vs_base = (
            Path(local_app)
            / "VirtualStore"
            / "Program Files (x86)"
            / "AutomationDirect"
            / "C-more_EA9_V6"
        )
        if vs_base.is_dir():
            inst.virtualstore_dir = str(vs_base)
            vs_proj = vs_base / "Project"
            if vs_proj.is_dir():
                inst.virtualstore_projects_dir = str(vs_proj)
                notes.append(
                    "Detected Windows UAC VirtualStore C-more_EA9_V6 Project directory; "
                    "standard-user saves under Program Files redirect here."
                )

    if cfg.projects_dir and Path(cfg.projects_dir).is_dir():
        inst.projects_dir = cfg.projects_dir

    inst.discovery_notes = notes
    return inst


def list_cmore_projects(
    config: ServerConfig | None = None,
    extra_dirs: list[str] | None = None,
    include_ea7_legacy: bool = True,
) -> list[dict[str, Any]]:
    """List C-more EA9 (.eap9) and convertible legacy EA7 (.eap) project files."""
    inst = discover_cmore_installation(config)
    search_dirs: list[tuple[str, Path]] = []

    if extra_dirs:
        for d in extra_dirs:
            p = Path(d)
            if p.is_dir():
                search_dirs.append(("custom", p))
    if inst.virtualstore_projects_dir:
        search_dirs.append(("virtualstore", Path(inst.virtualstore_projects_dir)))
    if inst.projects_dir:
        search_dirs.append(("program_files", Path(inst.projects_dir)))

    for doc_root in (Path(r"C:\Users\Public\Documents"), Path.home() / "Documents"):
        if doc_root.is_dir():
            for sub in ("C-more EA9", "C-more_EA9_V6", "AutomationDirect"):
                sp = doc_root / sub
                if sp.is_dir():
                    search_dirs.append(("documents", sp))
            search_dirs.append(("documents_root", doc_root))

    exts = (".eap9", ".eap") if include_ea7_legacy else (".eap9",)
    seen: set[str] = set()
    results: list[dict[str, Any]] = []
    for source, root in search_dirs:
        patterns = [f"*{ext}" for ext in exts] if source == "documents_root" else [f"**/*{ext}" for ext in exts]
        for pattern in patterns:
            try:
                for fp in sorted(root.glob(pattern)):
                    if not fp.is_file():
                        continue
                    key = str(fp.resolve()).lower()
                    if key in seen:
                        continue
                    seen.add(key)
                    st = fp.stat()
                    results.append(
                        {
                            "name": fp.name,
                            "path": str(fp),
                            "format": "EA9" if fp.suffix.lower() == ".eap9" else "EA7_Legacy",
                            "source": source,
                            "size_bytes": st.st_size,
                            "modified_epoch": st.st_mtime,
                            "is_sample": fp.name.lower().startswith("sample"),
                        }
                    )
            except OSError:
                continue
    return results
