"""Domain knowledge base for AutomationDirect C-more Programming Software Ver 6.8 (EA9 Series Panels).

Verified directly against C-more_EA9_V6 (EA-PGM.exe v6.81.0.0, HMIType.ini, EA_.ini, Driver\\DEVICE.INI,
and PE RT_MENU resources).
"""

from __future__ import annotations

import configparser
from pathlib import Path
from typing import Any

# =============================================================================
# C-more EA9 Panel Models & Screen Resolutions (Verified from HMIType.ini & EA_.ini)
# =============================================================================

CMORE_PANEL_MODELS: dict[str, dict[str, Any]] = {
    "EA9-T6CL-R": {
        "series": "EA9",
        "hmi_type_id": 101,
        "size_inches": 5.7,
        "display": "TFT Color LED (64K colors, Base Features)",
        "width": 320,
        "height": 240,
        "selectable_resolutions": ["320x240"],
        "ethernet": True,
        "ethernet_ports": 1,
        "usb": True,
        "serial_ports": 3,
        "sd_card": True,
        "hdmi": False,
        "audio": False,
    },
    "EA9-T6CL": {
        "series": "EA9",
        "hmi_type_id": 102,
        "size_inches": 5.7,
        "display": "TFT Color LED (64K colors, Full Features)",
        "width": 320,
        "height": 240,
        "selectable_resolutions": ["320x240"],
        "ethernet": True,
        "ethernet_ports": 1,
        "usb": True,
        "serial_ports": 3,
        "sd_card": True,
        "hdmi": False,
        "audio": True,
    },
    "EA9-T7CL-R": {
        "series": "EA9",
        "hmi_type_id": 107,
        "size_inches": 7.0,
        "display": "WVGA Widescreen TFT Color LED (64K colors, Base Features)",
        "width": 800,
        "height": 480,
        "selectable_resolutions": ["800x480", "400x240"],
        "ethernet": True,
        "ethernet_ports": 1,
        "usb": True,
        "serial_ports": 3,
        "sd_card": True,
        "hdmi": False,
        "audio": False,
    },
    "EA9-T7CL": {
        "series": "EA9",
        "hmi_type_id": 108,
        "size_inches": 7.0,
        "display": "WVGA Widescreen TFT Color LED (64K colors, Full Features)",
        "width": 800,
        "height": 480,
        "selectable_resolutions": ["800x480", "400x240"],
        "ethernet": True,
        "ethernet_ports": 1,
        "usb": True,
        "serial_ports": 3,
        "sd_card": True,
        "hdmi": False,
        "audio": True,
    },
    "EA9-T8CL": {
        "series": "EA9",
        "hmi_type_id": 103,
        "size_inches": 8.4,
        "display": "SVGA TFT Color LED (64K colors, Full Features)",
        "width": 800,
        "height": 600,
        "selectable_resolutions": ["800x600", "640x480"],
        "ethernet": True,
        "ethernet_ports": 1,
        "usb": True,
        "serial_ports": 3,
        "sd_card": True,
        "hdmi": False,
        "audio": True,
    },
    "EA9-T10CL": {
        "series": "EA9",
        "hmi_type_id": 104,
        "size_inches": 10.4,
        "display": "SVGA TFT Color LED (64K colors, Full Features)",
        "width": 800,
        "height": 600,
        "selectable_resolutions": ["800x600", "640x480"],
        "ethernet": True,
        "ethernet_ports": 1,
        "usb": True,
        "serial_ports": 3,
        "sd_card": True,
        "hdmi": False,
        "audio": True,
    },
    "EA9-T10WCL": {
        "series": "EA9",
        "hmi_type_id": 109,
        "size_inches": 10.1,
        "display": "WSVGA Widescreen TFT Color LED (64K colors, Full Features)",
        "width": 1024,
        "height": 600,
        "selectable_resolutions": ["1024x600"],
        "ethernet": True,
        "ethernet_ports": 2,
        "usb": True,
        "serial_ports": 3,
        "sd_card": True,
        "hdmi": False,
        "audio": True,
    },
    "EA9-T12CL": {
        "series": "EA9",
        "hmi_type_id": 105,
        "size_inches": 12.1,
        "display": "SVGA TFT Color LED (64K colors, Full Features)",
        "width": 800,
        "height": 600,
        "selectable_resolutions": ["800x600"],
        "ethernet": True,
        "ethernet_ports": 2,
        "usb": True,
        "serial_ports": 3,
        "sd_card": True,
        "hdmi": False,
        "audio": True,
    },
    "EA9-T15CL-R": {
        "series": "EA9",
        "hmi_type_id": 110,
        "size_inches": 15.0,
        "display": "XGA TFT Color LED (64K colors, Base Features)",
        "width": 1024,
        "height": 768,
        "selectable_resolutions": ["1024x768", "640x480"],
        "ethernet": True,
        "ethernet_ports": 1,
        "usb": True,
        "serial_ports": 3,
        "sd_card": True,
        "hdmi": False,
        "audio": False,
    },
    "EA9-T15CL": {
        "series": "EA9",
        "hmi_type_id": 106,
        "size_inches": 15.0,
        "display": "XGA TFT Color LED (64K colors, Full Features)",
        "width": 1024,
        "height": 768,
        "selectable_resolutions": ["1024x768", "640x480"],
        "ethernet": True,
        "ethernet_ports": 2,
        "usb": True,
        "serial_ports": 3,
        "sd_card": True,
        "hdmi": False,
        "audio": True,
    },
    "EA9-RHMI": {
        "series": "EA9",
        "hmi_type_id": 100,
        "size_inches": 0.0,
        "display": "Headless HDMI Remote HMI (HD 1280x720 / XGA 1024x768 / SD 720x480 / VGA 640x480)",
        "width": 1280,
        "height": 720,
        "selectable_resolutions": ["1280x720", "1024x768", "720x480", "640x480"],
        "ethernet": True,
        "ethernet_ports": 1,
        "usb": True,
        "serial_ports": 2,
        "sd_card": True,
        "hdmi": True,
        "audio": True,
    },
}

# =============================================================================
# C-more EA9 v6.8 PLC Protocols (Verified from Driver\DEVICE.INI)
# =============================================================================

CMORE_PROTOCOLS: dict[int, dict[str, Any]] = {
    0: {
        "protocol_id": 0,
        "name": "Internal",
        "driver": "INTERNAL",
        "transport": "Internal",
        "default_port": None,
        "notes": "C-more internal tags (DeviceName='<INTERNAL>').",
    },
    2510: {
        "protocol_id": 2510,
        "name": "AutomationDirect Do-more Ethernet",
        "driver": "ADC_MX_Ethernet",
        "transport": "Ethernet",
        "default_port": 28784,
        "notes": "Native Do-more / BRX Ethernet protocol (UDP 28784). Recommended for BRX PLCs.",
    },
    2511: {
        "protocol_id": 2511,
        "name": "AutomationDirect Do-more Symbolic Ethernet",
        "driver": "ADC_MX_Ethernet",
        "transport": "Ethernet",
        "default_port": 28784,
        "notes": "Do-more / BRX Symbolic / Heap-item Ethernet protocol supported in EA9 v6.8.",
    },
    2500: {
        "protocol_id": 2500,
        "name": "AutomationDirect Do-more Serial",
        "driver": "ADC_MX_Serial",
        "transport": "Serial",
        "default_port": None,
        "notes": "Native Do-more / BRX Serial protocol (RS-232/RS-485).",
    },
    2501: {
        "protocol_id": 2501,
        "name": "AutomationDirect Do-more Symbolic Serial",
        "driver": "ADC_MX_Serial",
        "transport": "Serial",
        "default_port": None,
        "notes": "Do-more / BRX Symbolic Serial protocol supported in EA9 v6.8.",
    },
    212: {
        "protocol_id": 212,
        "name": "AutomationDirect Productivity Series Ethernet",
        "driver": "Borg_Modbus_TCP",
        "transport": "Ethernet",
        "default_port": 502,
        "notes": "AutomationDirect Productivity1000/2000/3000 Tag/Modbus TCP driver.",
    },
    201: {
        "protocol_id": 201,
        "name": "AutomationDirect Productivity Series Serial",
        "driver": "Borg_Modbus_RTU",
        "transport": "Serial",
        "default_port": None,
        "notes": "AutomationDirect Productivity Series Serial driver.",
    },
    211: {
        "protocol_id": 211,
        "name": "Modbus TCP/IP",
        "driver": "Modbus_TCP",
        "transport": "Ethernet",
        "default_port": 502,
        "notes": "Standard Modbus TCP/IP (1-origin addressing: 0xxxx, 1xxxx, 3xxxx, 4xxxx).",
    },
    200: {
        "protocol_id": 200,
        "name": "Modbus RTU",
        "driver": "Modbus_RTU",
        "transport": "Serial",
        "default_port": None,
        "notes": "Standard Modbus RTU over RS-232/RS-485 (also used for CLICK serial).",
    },
    111: {
        "protocol_id": 111,
        "name": "AutomationDirect ECOM Ethernet",
        "driver": "DirectLogic_ECOM",
        "transport": "Ethernet",
        "default_port": 28784,
        "notes": "DirectLOGIC / Do-more DL-memory ECOM Ethernet.",
    },
    113: {
        "protocol_id": 113,
        "name": "AutomationDirect CLICK Ethernet",
        "driver": "Modbus_TCP",
        "transport": "Ethernet",
        "default_port": 502,
        "notes": "Native CLICK Ethernet driver (DL Modbus Click Ethernet; supports X001, Y001, C1, DS1, DD1, DF1, TXT1).",
    },
    107: {
        "protocol_id": 107,
        "name": "AutomationDirect CLICK Serial",
        "driver": "Modbus_RTU",
        "transport": "Serial",
        "default_port": None,
        "notes": "Native CLICK Serial RS-232/RS-485 driver (DL Modbus Click; supports X001, Y001, C1, DS1, DD1, DF1, TXT1).",
    },
    100: {
        "protocol_id": 100,
        "name": "AutomationDirect K-Sequence",
        "driver": "DirectLogic_KSeq",
        "transport": "Serial",
        "default_port": None,
        "notes": "DirectLOGIC K-Sequence serial protocol.",
    },
    101: {
        "protocol_id": 101,
        "name": "AutomationDirect DirectNET",
        "driver": "DirectLogic_CCM2",
        "transport": "Serial",
        "default_port": None,
        "notes": "DirectLOGIC DirectNET serial protocol.",
    },
    409: {
        "protocol_id": 409,
        "name": "Allen-Bradley EtherNet/IP Client (ControlLogix/CompactLogix Tag-Based)",
        "driver": "EIP_TagBase",
        "transport": "Ethernet",
        "default_port": 44818,
        "notes": "ControlLogix / CompactLogix native tag-based EtherNet/IP (supports L5K/L5X import).",
    },
    407: {
        "protocol_id": 407,
        "name": "Allen-Bradley EtherNet/IP Client (SLC/MicroLogix)",
        "driver": "EIP_Pccc",
        "transport": "Ethernet",
        "default_port": 44818,
        "notes": "MicroLogix 1100/1400 & SLC 5/05 PCCC over EtherNet/IP.",
    },
    415: {
        "protocol_id": 415,
        "name": "Allen-Bradley Micro800 EtherNet/IP Tag-Based",
        "driver": "Micro800_Tagbase_Ethernet",
        "transport": "Ethernet",
        "default_port": 44818,
        "notes": "Allen-Bradley Micro800 Series Ethernet tag-based driver (new in EA9 V6).",
    },
    413: {
        "protocol_id": 413,
        "name": "Allen-Bradley Micro800 Serial Tag-Based",
        "driver": "Micro800_Tagbase_Serial",
        "transport": "Serial",
        "default_port": None,
        "notes": "Allen-Bradley Micro800 Series Serial tag-based driver (new in EA9 V6).",
    },
    1000: {
        "protocol_id": 1000,
        "name": "Generic EtherNet/IP",
        "driver": "EthernetIP",
        "transport": "Ethernet",
        "default_port": 44818,
        "notes": "Generic EtherNet/IP implicit/explicit messaging.",
    },
    902: {
        "protocol_id": 902,
        "name": "Siemens S7 Ethernet (ISO over TCP)",
        "driver": "SiemensEthernet",
        "transport": "Ethernet",
        "default_port": 102,
        "notes": "Siemens S7-200/300/400/1200 Ethernet.",
    },
    611: {
        "protocol_id": 611,
        "name": "GE SRTP Ethernet",
        "driver": "GE_SRTPEthernet",
        "transport": "Ethernet",
        "default_port": 18245,
        "notes": "GE Fanuc 90-30 / Rx3i SRTP Ethernet.",
    },
    707: {
        "protocol_id": 707,
        "name": "Mitsubishi Q/QnA Ethernet",
        "driver": "NPLC_MelsecQnAEther",
        "transport": "Ethernet",
        "default_port": 5007,
        "notes": "Mitsubishi MELSEC Q/QnA Ethernet.",
    },
    803: {
        "protocol_id": 803,
        "name": "Omron FINS Ethernet",
        "driver": "NPLC_SysmacEther",
        "transport": "Ethernet",
        "default_port": 9600,
        "notes": "Omron CS/CJ/CP FINS Ethernet.",
    },
}

# =============================================================================
# C-more EA9 v6.8 Tag Name Database Data Types (Verified from live EA-PGM.exe 6.81 CSV export)
# =============================================================================

CMORE_DATA_TYPES: dict[str, dict[str, Any]] = {
    "Discrete": {"bits": 1, "signed": False, "category": "bit", "default_count": 1},
    "BCD_int_16": {"bits": 16, "signed": False, "category": "integer", "default_count": 1},
    "BCD_int_32": {"bits": 32, "signed": False, "category": "integer", "default_count": 1},
    "Unsigned_int_16": {"bits": 16, "signed": False, "category": "integer", "default_count": 1},
    "Unsigned_int_32": {"bits": 32, "signed": False, "category": "integer", "default_count": 1},
    "Signed_int_16": {"bits": 16, "signed": True, "category": "integer", "default_count": 1},
    "Signed_int_32": {"bits": 32, "signed": True, "category": "integer", "default_count": 1},
    "Floating_PT_32": {"bits": 32, "signed": True, "category": "float", "default_count": 1},
    "ASCII_String": {"bits": 8, "signed": False, "category": "string", "default_count": 16},
}

_DATA_TYPE_ALIASES: dict[str, str] = {
    "discrete": "Discrete",
    "bool": "Discrete",
    "boolean": "Discrete",
    "bit": "Discrete",
    "bcd_int_16": "BCD_int_16",
    "bcd16": "BCD_int_16",
    "bcd_16": "BCD_int_16",
    "bcd_int_32": "BCD_int_32",
    "bcd32": "BCD_int_32",
    "bcd_32": "BCD_int_32",
    "unsigned_int_16": "Unsigned_int_16",
    "uint16": "Unsigned_int_16",
    "uint_16": "Unsigned_int_16",
    "u16": "Unsigned_int_16",
    "word": "Unsigned_int_16",
    "uint": "Unsigned_int_16",
    "unsigned_int_32": "Unsigned_int_32",
    "uint32": "Unsigned_int_32",
    "uint_32": "Unsigned_int_32",
    "u32": "Unsigned_int_32",
    "udint": "Unsigned_int_32",
    "dword": "Unsigned_int_32",
    "signed_int_16": "Signed_int_16",
    "int16": "Signed_int_16",
    "int_16": "Signed_int_16",
    "s16": "Signed_int_16",
    "int": "Signed_int_16",
    "short": "Signed_int_16",
    "signed_int_32": "Signed_int_32",
    "int32": "Signed_int_32",
    "int_32": "Signed_int_32",
    "s32": "Signed_int_32",
    "dint": "Signed_int_32",
    "sdword": "Signed_int_32",
    "long": "Signed_int_32",
    "floating_pt_32": "Floating_PT_32",
    "float_pt_32": "Floating_PT_32",
    "float32": "Floating_PT_32",
    "float_32": "Floating_PT_32",
    "f32": "Floating_PT_32",
    "float": "Floating_PT_32",
    "real": "Floating_PT_32",
    "ascii_string": "ASCII_String",
    "asciistring": "ASCII_String",
    "string": "ASCII_String",
    "str": "ASCII_String",
    "ascii": "ASCII_String",
    "text": "ASCII_String",
}


def normalize_cmore_data_type(raw_type: Any) -> str:
    """Normalize case-insensitive C-more EA9 DataType names and common PLC type aliases to canonical EA9 CSV spelling."""
    if raw_type is None:
        return "Discrete"
    s = str(raw_type).strip()
    if not s:
        return "Discrete"
    if s in CMORE_DATA_TYPES:
        return s
    key = s.lower().replace("-", "_").replace(" ", "_")
    return _DATA_TYPE_ALIASES.get(key, s)

DOMORE_BLOCK_TO_CMORE_TYPE: dict[str, str] = {
    "X": "Discrete",
    "Y": "Discrete",
    "C": "Discrete",
    "ST": "Discrete",
    "MI": "Discrete",
    "MC": "Discrete",
    "DLX": "Discrete",
    "DLY": "Discrete",
    "DLC": "Discrete",
    "GX": "Discrete",
    "GY": "Discrete",
    "V": "Unsigned_int_16",
    "N": "Signed_int_16",
    "WX": "Signed_int_16",
    "WY": "Signed_int_16",
    "MHR": "Signed_int_16",
    "MIR": "Signed_int_16",
    "DLV": "Unsigned_int_16",
    "D": "Signed_int_32",
    "DST": "Signed_int_32",
    "SDT": "Signed_int_32",
    "R": "Floating_PT_32",
    "RX": "Floating_PT_32",
    "RY": "Floating_PT_32",
    "SS": "ASCII_String",
    "SL": "ASCII_String",
}

# =============================================================================
# C-more EA9 v6.8 HMI Object Types & Direct Win32 Creation Command IDs
# Verified from C-more_EA9_V6\EA_.ini [CTRLTOOLBOX*] (IDs 50001..50255)!
# =============================================================================

CMORE_HMI_OBJECTS: dict[str, dict[str, Any]] = {
    # Shape (50001..50005)
    "Line": {"dll": "EALine.dll", "category": "Shape", "cmd_id": 50001, "default_w": 120, "default_h": 4},
    "Rectangle": {"dll": "EARectangle.dll", "category": "Shape", "cmd_id": 50002, "default_w": 120, "default_h": 80},
    "Circle": {"dll": "EACircle.dll", "category": "Shape", "cmd_id": 50003, "default_w": 80, "default_h": 80},
    "Triangle": {"dll": "EATriangle.dll", "category": "Shape", "cmd_id": 50004, "default_w": 80, "default_h": 80},
    "Frame": {"dll": "EAFrame.dll", "category": "Shape", "cmd_id": 50005, "default_w": 200, "default_h": 140},
    # Button (50010..50030)
    "Pushbutton": {"dll": "EAPushButton.dll", "category": "Button", "cmd_id": 50010, "default_w": 120, "default_h": 80},
    "Switch": {"dll": "EASwitch.dll", "category": "Button", "cmd_id": 50011, "default_w": 120, "default_h": 120},
    "Radio Button": {"dll": "EARadioButton.dll", "category": "Button", "cmd_id": 50012, "default_w": 200, "default_h": 100},
    "Indicator Button": {"dll": "EAIndicatorButton.dll", "category": "Button", "cmd_id": 50020, "default_w": 120, "default_h": 80},
    "Step Switch": {"dll": "EAStepSwitch.dll", "category": "Button", "cmd_id": 50021, "default_w": 120, "default_h": 80},
    "Tri-State Switch": {"dll": "EATriStateSwitch.dll", "category": "Button", "cmd_id": 50022, "default_w": 120, "default_h": 80},
    "Key Button": {"dll": "EAKeyButton.dll", "category": "Button", "cmd_id": 50030, "default_w": 120, "default_h": 80},
    # Indicator (50040..50060)
    "Indicator Light": {"dll": "EAIndicatorLight.dll", "category": "Indicator", "cmd_id": 50040, "default_w": 120, "default_h": 80},
    "Valve Indicator": {"dll": "EAValveIndicator.dll", "category": "Indicator", "cmd_id": 50041, "default_w": 55, "default_h": 55},
    "Numeric Display": {"dll": "EANumericDisplay.dll", "category": "Indicator", "cmd_id": 50050, "default_w": 120, "default_h": 80},
    "Multi-State Text Indicator": {"dll": "EAMultiStateIndicator.dll", "category": "Indicator", "cmd_id": 50060, "default_w": 120, "default_h": 80},
    # Entry (50070..50090)
    "Numeric Entry": {"dll": "EANumericEntry.dll", "category": "Entry", "cmd_id": 50070, "default_w": 120, "default_h": 80},
    "Increment/Decrement Value": {"dll": "EAIncDecValue.dll", "category": "Entry", "cmd_id": 50071, "default_w": 120, "default_h": 80},
    "Thumbwheel": {"dll": "EAThumbwheel.dll", "category": "Entry", "cmd_id": 50080, "default_w": 120, "default_h": 80},
    "Slider": {"dll": "EASlider.dll", "category": "Entry", "cmd_id": 50090, "default_w": 160, "default_h": 200},
    # Meter/Graph (50101..50131)
    "Line Trend Graph": {"dll": "EALineTrendGraph.dll", "category": "Meter/Graph", "cmd_id": 50101, "default_w": 320, "default_h": 200},
    "Analog Meter": {"dll": "EAAnalogMeter.dll", "category": "Meter/Graph", "cmd_id": 50110, "default_w": 200, "default_h": 120},
    "Bar/Circle Meter": {"dll": "EABarMeter.dll", "category": "Meter/Graph", "cmd_id": 50120, "default_w": 120, "default_h": 120},
    "PID Faceplate Bar Meter": {"dll": "EAPIDBarMeter.dll", "category": "Meter/Graph", "cmd_id": 50130, "default_w": 200, "default_h": 240},
    "PID Faceplate Trend Graph": {"dll": "EAPIDTrendGraph.dll", "category": "Meter/Graph", "cmd_id": 50131, "default_w": 320, "default_h": 200},
    # Bitmap & QR (50140..50155)
    "Bitmap Button": {"dll": "EABitmapButton.dll", "category": "Bitmap", "cmd_id": 50140, "default_w": 120, "default_h": 80},
    "Static Bitmap": {"dll": "EAStaticBitmap.dll", "category": "Bitmap", "cmd_id": 50150, "default_w": 120, "default_h": 80},
    "Dynamic Bitmap": {"dll": "EADynamicBitmap.dll", "category": "Bitmap", "cmd_id": 50151, "default_w": 120, "default_h": 80},
    "Multi-State Bitmap": {"dll": "EAMultiStateBitmap.dll", "category": "Bitmap", "cmd_id": 50152, "default_w": 120, "default_h": 80},
    "Animation Bitmap": {"dll": "EAAnimationBitmap.dll", "category": "Bitmap", "cmd_id": 50153, "default_w": 120, "default_h": 80},
    "QR": {"dll": "EAQR.dll", "category": "Bitmap", "cmd_id": 50155, "default_w": 120, "default_h": 80},
    # Recipe (50170..50171)
    "Recipe": {"dll": "EARecipe.dll", "category": "Recipe", "cmd_id": 50170, "default_w": 120, "default_h": 80},
    "Call Recipe": {"dll": "EACallRecipe.dll", "category": "Recipe", "cmd_id": 50171, "default_w": 120, "default_h": 80},
    # Alarm (50180..50182)
    "Call Alarm Screen": {"dll": "EAAlarmHistory.dll", "category": "Alarm", "cmd_id": 50180, "default_w": 120, "default_h": 80},
    "Alarm Message": {"dll": "EAAlarmMessage.dll", "category": "Alarm", "cmd_id": 50181, "default_w": 320, "default_h": 200},
    "Alarm List": {"dll": "EAAlarmMessage2.dll", "category": "Alarm", "cmd_id": 50182, "default_w": 320, "default_h": 200},
    # Text (50190..50220)
    "Static Text": {"dll": "EAStaticText.dll", "category": "Text", "cmd_id": 50190, "default_w": 120, "default_h": 80},
    "Triggered Text": {"dll": "EATriggeredText.dll", "category": "Text", "cmd_id": 50200, "default_w": 120, "default_h": 80},
    "Lookup Text": {"dll": "EALookupText.dll", "category": "Text", "cmd_id": 50201, "default_w": 120, "default_h": 80},
    "Dynamic Text": {"dll": "EADynamicText.dll", "category": "Text", "cmd_id": 50202, "default_w": 120, "default_h": 80},
    "Bitmap Text": {"dll": "EAImageText.dll", "category": "Text", "cmd_id": 50210, "default_w": 120, "default_h": 80},
    "Text Entry": {"dll": "EATextEntry.dll", "category": "Text", "cmd_id": 50220, "default_w": 120, "default_h": 80},
    # Clock (50230..50231; note EACalender 50232 in EA_.ini is an unshipped stub in Ver 6.81, so Calendar maps to EADigitalClock 50231 in Date mode!)
    "Analog Clock": {"dll": "EAAnalogClock.dll", "category": "Clock", "cmd_id": 50230, "default_w": 120, "default_h": 80},
    "Digital Clock": {"dll": "EADigitalClock.dll", "category": "Clock", "cmd_id": 50231, "default_w": 120, "default_h": 80},
    "Calendar": {"dll": "EADigitalClock.dll", "category": "Clock", "cmd_id": 50231, "default_w": 120, "default_h": 80, "preset_clock_mode": "date"},
    # Control / Screen Navigation (50240..50242)
    "Screen Change Pushbutton": {"dll": "EAChangeScreen.dll", "category": "Screen", "cmd_id": 50240, "default_w": 120, "default_h": 80},
    "Screen Selector": {"dll": "EAScreenSelector.dll", "category": "Screen", "cmd_id": 50241, "default_w": 120, "default_h": 80},
    "Popup Window Frame": {"dll": "EAShowPopupWindow.dll", "category": "Screen", "cmd_id": 50242, "default_w": 120, "default_h": 80},
    # System (50250..50255)
    "Increment/Decrement Hour": {"dll": "EAIncDecHour.dll", "category": "System", "cmd_id": 50250, "default_w": 120, "default_h": 80},
    "Activate Screen Saver": {"dll": "EAActiveScreenSaver.dll", "category": "System", "cmd_id": 50251, "default_w": 120, "default_h": 80},
    "Adjust Display": {"dll": "EAAdjustContrast.dll", "category": "System", "cmd_id": 50252, "default_w": 120, "default_h": 80},
    "Set Language": {"dll": "EASetLanguage.dll", "category": "System", "cmd_id": 50254, "default_w": 120, "default_h": 80},
    "Volume Control": {"dll": "EAVolumeControl.dll", "category": "System", "cmd_id": 50255, "default_w": 120, "default_h": 80},
}

# =============================================================================
# Verified Win32 WM_COMMAND Menu IDs for EA-PGM.exe Ver 6.8 (PE MENU 129)
# Note key differences vs EA7 v2.78:
#   - file.simulation      : 40325 (was 40324 in v2.78!)
#   - tool.tag_cross_ref   : 40395 (was 40396 in v2.78!)
#   - database.tag_name    : 40396 (was 40397 in v2.78!)
#   - database.message     : 40397 (was 40398 in v2.78!)
#   - database.event_mgr   : 40398 (was 40399 in v2.78!)
#   - database.log_manager : 40635 (new in EA9 v6.8!)
#   - tool.runtime_memory  : 40552 (replaces 40443 project_memory!)
# =============================================================================

CMORE_MENU_COMMANDS: dict[str, int] = {
    # File
    "file.start_project": 40290,
    "file.open_project": 40362,
    "file.close_project": 40363,
    "file.read_from_panel": 40445,
    "file.save_project": 40364,
    "file.save_project_as": 40365,
    "file.save_project_protected": 40292,
    "file.import.tag_database": 40366,
    "file.import.message_database": 40298,
    "file.import.address_book": 40367,
    "file.import.language_edit": 40369,
    "file.import.event_manager": 40442,
    "file.import.project_data": 40297,
    "file.import.library": 40370,
    "file.import.recipe_sheet": 40440,
    "file.export.tag_database": 40371,
    "file.export.message_database": 40372,
    "file.export.address_book": 40374,
    "file.export.language_edit": 40376,
    "file.export.event_manager": 40439,
    "file.export.screen_image": 40296,
    "file.export.library": 40377,
    "file.export.recipe_sheet": 40441,
    "file.simulation": 40325,
    "file.project_transfer": 40302,
    "file.project_information": 40419,
    "file.auto_save_and_backup": 40551,
    "file.exit": 57665,
    # Edit
    "edit.undo": 57643,
    "edit.redo": 57644,
    "edit.cut": 57635,
    "edit.copy": 57634,
    "edit.paste": 57637,
    "edit.duplicate": 40647,
    "edit.select_all": 57642,
    "edit.delete": 40011,
    "edit.edit_object": 40179,
    "edit.align.left": 40183,
    "edit.align.vertical_center": 40184,
    "edit.align.right": 40185,
    "edit.align.top": 40186,
    "edit.align.horizontal_center": 40187,
    "edit.align.bottom": 40188,
    "edit.align.same_size": 40189,
    "edit.align.same_height": 40190,
    "edit.align.same_width": 40191,
    "edit.align.distribute_horizontally": 40590,
    "edit.align.distribute_vertically": 40591,
    "edit.nudge.up": 11050,
    "edit.nudge.down": 11051,
    "edit.nudge.left": 11052,
    "edit.nudge.right": 11053,
    "edit.order.bring_to_front": 40305,
    "edit.order.send_to_back": 40306,
    "edit.order.bring_forward": 40350,
    "edit.order.send_backward": 40351,
    "edit.group": 40352,
    "edit.ungroup": 40353,
    "edit.hide": 40516,
    "edit.show": 40517,
    "edit.lock": 40518,
    "edit.unlock": 40519,
    # View
    "view.grid_size": 40196,
    "view.display_grid": 40193,
    "view.snap_to_grid": 40194,
    "view.zoom": 40195,
    "view.window.navigation": 40213,
    "view.window.object_list": 40214,
    "view.window.parts_list": 40282,
    "view.window.object_layer_list": 40497,
    "view.window.come_from_screen_list": 40584,
    "view.window.go_to_screen_list": 40585,
    "view.window.screen_flow": 40586,
    "view.window.property_window": 40257,
    "view.window.property_list": 40437,
    # Tool
    "tool.tag_cross_reference": 40395,
    "tool.log_list": 40636,
    "tool.log_viewer": 40698,
    "tool.runtime_memory": 40552,
    "tool.project_memory": 40552,  # Backwards-compatible alias -> Runtime Memory
    "tool.screen_library": 40251,
    "tool.object_library": 40252,
    "tool.graphic_library": 40253,
    "tool.sound_library": 40254,
    "tool.option": 40446,
    # Screen
    "screen.new": 40173,
    "screen.delete": 40219,
    "screen.rename": 40218,
    "screen.copy": 40359,
    "screen.paste": 40360,
    "screen.duplicate": 40340,
    "screen.go_back": 40571,
    "screen.go_forward": 40570,
    "screen.go_startup": 40572,
    "screen.option": 40223,
    # Database
    "database.tag_name": 40396,
    "database.message": 40397,
    "database.event_manager": 40398,
    "database.address_book": 40414,
    "database.recipe": 40401,
    "database.log_manager": 40635,
    "database.define_keypad": 40403,
    # Setup
    "setup.panel_manager": 40404,
    "setup.configure_password": 40406,
    "setup.language": 40407,
    "setup.clock_source": 40248,
    "setup.plc_to_panel": 40320,
    "setup.alarm_log_protection": 40408,
    "setup.panel_network": 40409,
    "setup.touch_panel_network": 40409,  # Backwards-compatible alias
    # Panel (Live EA9 HMI Panel Operations — safety-gated!)
    "panel.information": 40423,
    "panel.change_ip_name": 40520,
    "panel.display_screen": 40235,
    "panel.adjust_clock": 40238,
    "panel.reboot": 40236,
    "panel.memory_clear": 40237,
    "panel.factory_reset": 40528,
    "panel.reset_web_server": 40700,
    "panel.update_firmware": 40244,
    "panel.web_server": 40530,
    "panel.ftp_server": 40532,
    # Window
    "window.reset_layout": 40541,
}

CMORE_SHORTCUTS: dict[str, str] = {
    "Open Project": "Ctrl+O",
    "Save Project": "Ctrl+S",
    "Duplicate Object": "Ctrl+D",
    "Project Transfer": "Ctrl+T",
    "New Screen": "Ctrl+N",
    "Edit Selected Object": "Ctrl+E",
    "Property List": "F4",
    "Undo": "Ctrl+Z",
    "Redo": "Ctrl+Y",
    "Select All": "Ctrl+A",
    "Delete": "Del",
}

# Verified C-more 128-swatch palette indices (16 cols x 8 rows, 0..127 — identical indices across EA7 & EA9!)
# Verified directly from PrintWindow of C-more EA9 v6.81's 128-swatch 16x8 Color Picker:
# Row 0 (  0.. 15): 16 greyscale steps from Black (0: #000000) -> Silver (12: #C6C3C6) -> White (15: #FFFFFF)
# Row 1 ( 16.. 31): Pure Blue (16: #0000F7) -> Sky/Cyan (23: #00F3F7) -> Bright Green (31: #00F300)
# Row 2 ( 32.. 47): Medium/DOS Blue (34: #0000C6) -> Teal (40: #00C3C6) -> Green (45: #00C300)
# Row 3 ( 48.. 63): Navy/Dark Blue (54: #000094) -> Dark Teal (55: #009294) -> Forest Green (60: #009200)
# Row 4 ( 64.. 79): Magenta (64: #F700F7) -> Deep Navy (70: #000063) -> Dark Green (76: #006100)
# Row 5 ( 80.. 95): Dark Red/Maroon (86: #940000) -> Olive/Khaki (93: #C6C394)
# Row 6 ( 96..111): Crimson (101: #C60000) -> Orange (105: #F76100) -> Pale Yellow/Tan (110: #F7F394, 111: #F7F3C6)
# Row 7 (112..127): Bright Red (112: #F70000) -> Amber/Orange (119: #F79200) -> Bright Yellow (127: #F7F300)
CMORE_NAMED_COLORS: dict[str, int] = {
    "black": 0,
    "dark_grey": 7,
    "dark_gray": 7,
    "grey": 10,
    "gray": 10,
    "button_grey": 10,
    "button_gray": 10,
    "silver": 12,
    "panel_grey": 12,
    "off_white": 14,
    "white": 15,
    "blue": 16,
    "bright_blue": 16,
    "cyan": 23,
    "green": 31,
    "bright_green": 31,
    "dos_blue": 34,
    "teal": 40,
    "navy": 54,
    "dark_blue": 54,
    "magenta": 64,
    "maroon": 86,
    "orange": 105,
    "pale_yellow": 110,
    "tan": 111,
    "red": 112,
    "bright_red": 112,
    "amber": 119,
    "yellow": 127,
    "bright_yellow": 127,
}

_SWATCH_RGB_ANCHORS: list[tuple[int, tuple[int, int, int]]] = [
    (0, (0, 0, 0)),
    (4, (66, 65, 66)),
    (7, (115, 113, 115)),
    (10, (165, 162, 165)),
    (12, (198, 195, 198)),
    (14, (231, 227, 231)),
    (15, (255, 255, 255)),
    (16, (0, 0, 247)),
    (22, (0, 146, 247)),
    (23, (0, 243, 247)),
    (31, (0, 243, 0)),
    (34, (0, 0, 198)),
    (40, (0, 195, 198)),
    (45, (0, 195, 0)),
    (54, (0, 0, 148)),
    (60, (0, 146, 0)),
    (64, (247, 0, 247)),
    (70, (0, 0, 99)),
    (86, (148, 0, 0)),
    (93, (198, 195, 148)),
    (101, (198, 0, 0)),
    (105, (247, 97, 0)),
    (110, (247, 243, 148)),
    (111, (247, 243, 198)),
    (112, (247, 0, 0)),
    (119, (247, 146, 0)),
    (125, (247, 243, 49)),
    (127, (247, 243, 0)),
]


def resolve_cmore_color_index(color: int | str | None) -> int | None:
    """Resolve an integer swatch (0..127), named color ('dos_blue', 'red'), or '#RRGGBB' hex to 0..127."""
    if color is None or isinstance(color, bool):
        return None
    if isinstance(color, int):
        if 0 <= color <= 127:
            return color
        raise ValueError(f"C-more EA9 color swatch index must be 0..127 (got {color}).")
    raw = str(color).strip()
    if not raw:
        return None
    if raw.isdigit():
        val = int(raw)
        if 0 <= val <= 127:
            return val
        raise ValueError(f"C-more EA9 color swatch index must be 0..127 (got {val}).")
    norm = raw.lower().replace("-", "_").replace(" ", "_")
    if norm in CMORE_NAMED_COLORS:
        return CMORE_NAMED_COLORS[norm]
    hex_str = raw.lstrip("#")
    if len(hex_str) == 6:
        try:
            r = int(hex_str[0:2], 16)
            g = int(hex_str[2:4], 16)
            b = int(hex_str[4:6], 16)
            best_idx = min(
                _SWATCH_RGB_ANCHORS,
                key=lambda item: (item[1][0] - r) ** 2 + (item[1][1] - g) ** 2 + (item[1][2] - b) ** 2,
            )[0]
            return best_idx
        except ValueError:
            pass
    raise ValueError(
        f"Unrecognized C-more color {color!r}. Pass swatch int 0..127, hex '#RRGGBB', "
        f"or named color ({', '.join(sorted(CMORE_NAMED_COLORS))})."
    )


def parse_device_ini(device_ini_path: str | Path) -> dict[int, str]:
    """Parse C-more_EA9_V6 Driver\\DEVICE.INI [Names] section into {protocol_id: driver_name}."""
    p = Path(device_ini_path)
    if not p.is_file():
        return {}
    parser = configparser.ConfigParser(strict=False, interpolation=None)
    parser.read(p, encoding="latin-1")
    out: dict[int, str] = {}
    if parser.has_section("Names"):
        for k, v in parser.items("Names"):
            try:
                out[int(k.strip())] = v.strip()
            except ValueError:
                continue
    return out


def search_hmi_objects(query: str = "", category: str = "") -> list[dict[str, Any]]:
    """Search the 53 C-more EA9 v6.8 HMI object types by name, DLL, or category."""
    q = query.strip().lower()
    cat = category.strip().lower()
    results: list[dict[str, Any]] = []
    for name, info in CMORE_HMI_OBJECTS.items():
        if cat and info["category"].lower() != cat:
            continue
        if q and q not in name.lower() and q not in info["dll"].lower() and q not in info["category"].lower():
            continue
        results.append({"name": name, **info})
    return results


# C-more EA9 HMI object types whose WinForms property dialog requires a Tag Name before OK succeeds
TAG_REQUIRED_HMI_OBJECTS: set[str] = {
    "Pushbutton",
    "Indicator Button",
    "Bitmap Button",
    "Radio Button",
    "Switch",
    "Tri-State Switch",
    "Step Switch",
    "Indicator Light",
    "Multi-State Text Indicator",
    "Valve Indicator",
    "Numeric Display",
    "Numeric Entry",
    "Increment/Decrement Value",
    "Increment/Decrement Hour",
    "Text Entry",
    "Thumbwheel",
    "Slider",
    "Bar/Circle Meter",
    "Analog Meter",
    "Line Trend Graph",
    "PID Faceplate Bar Meter",
    "PID Faceplate Trend Graph",
    "Dynamic Text",
    "Lookup Text",
    "Triggered Text",
    "Bitmap Text",
    "Dynamic Bitmap",
    "Multi-State Bitmap",
    "Animation Bitmap",
}

# Includes backwards-compatible aliases from EA7 v2.78 ('Multi-State Indicator', 'Bar Meter', 'Alarm History', etc.)
_HMI_OBJECT_ALIASES: dict[str, str] = {
    "pushbutton": "Pushbutton",
    "push_button": "Pushbutton",
    "button": "Pushbutton",
    "indicatorlight": "Indicator Light",
    "indicator_light": "Indicator Light",
    "pilotlight": "Indicator Light",
    "pilot_light": "Indicator Light",
    "numericentry": "Numeric Entry",
    "numeric_entry": "Numeric Entry",
    "numericdisplay": "Numeric Display",
    "numeric_display": "Numeric Display",
    "statictext": "Static Text",
    "static_text": "Static Text",
    "dynamictext": "Dynamic Text",
    "dynamic_text": "Dynamic Text",
    "lookuptext": "Lookup Text",
    "lookup_text": "Lookup Text",
    "textentry": "Text Entry",
    "text_entry": "Text Entry",
    "imagetext": "Bitmap Text",
    "image_text": "Bitmap Text",
    "bitmaptext": "Bitmap Text",
    "bitmap_text": "Bitmap Text",
    "screenchangepushbutton": "Screen Change Pushbutton",
    "screen_change_pushbutton": "Screen Change Pushbutton",
    "screenchangebutton": "Screen Change Pushbutton",
    "screen_change_button": "Screen Change Pushbutton",
    "changescreenpushbutton": "Screen Change Pushbutton",
    "change_screen_pushbutton": "Screen Change Pushbutton",
    "showpopupwindow": "Popup Window Frame",
    "show_popup_window": "Popup Window Frame",
    "popupwindow": "Popup Window Frame",
    "popup_window_frame": "Popup Window Frame",
    "multistateindicator": "Multi-State Text Indicator",
    "multi_state_indicator": "Multi-State Text Indicator",
    "multistatetextindicator": "Multi-State Text Indicator",
    "multi_state_text_indicator": "Multi-State Text Indicator",
    "barmeter": "Bar/Circle Meter",
    "bar_meter": "Bar/Circle Meter",
    "barcirclemeter": "Bar/Circle Meter",
    "bar_circle_meter": "Bar/Circle Meter",
    "pidbarmeter": "PID Faceplate Bar Meter",
    "pid_bar_meter": "PID Faceplate Bar Meter",
    "pidtrendgraph": "PID Faceplate Trend Graph",
    "pid_trend_graph": "PID Faceplate Trend Graph",
    "analogmeter": "Analog Meter",
    "analog_meter": "Analog Meter",
    "linetrendgraph": "Line Trend Graph",
    "line_trend_graph": "Line Trend Graph",
    "alarmhistory": "Call Alarm Screen",
    "alarm_history": "Call Alarm Screen",
    "callalarmscreen": "Call Alarm Screen",
    "alarmlist": "Alarm List",
    "alarm_list": "Alarm List",
    "adjustcontrast": "Adjust Display",
    "adjust_contrast": "Adjust Display",
    "adjustdisplay": "Adjust Display",
    "adjust_display": "Adjust Display",
    "qrcode": "QR",
    "qr_code": "QR",
    "calender": "Calendar",
    "rect": "Rectangle",
}


def resolve_hmi_object_type(raw_type: Any, *, index: int | None = None) -> str:
    """Resolve and validate an HMI object_type against the 53 C-more EA9 v6.8 objects (fail-fast pre-GUI)."""
    prefix = f"Object[{index}]: " if index is not None else ""
    if raw_type is None or not str(raw_type).strip():
        raise ValueError(
            f"{prefix}Missing required 'object_type' (or alias 'type'). "
            f"Valid examples: 'Pushbutton', 'Numeric Entry', 'Numeric Display', 'Static Text', "
            f"'Dynamic Text', 'Indicator Light', 'Rectangle', 'Screen Change Pushbutton', 'Alarm List', 'QR'."
        )
    s = str(raw_type).strip()
    for canonical in CMORE_HMI_OBJECTS:
        if canonical.lower() == s.lower():
            return canonical
    norm = s.lower().replace("-", "_").replace(" ", "_")
    compact = norm.replace("_", "")
    if norm in _HMI_OBJECT_ALIASES:
        return _HMI_OBJECT_ALIASES[norm]
    if compact in _HMI_OBJECT_ALIASES:
        return _HMI_OBJECT_ALIASES[compact]
    for canonical in CMORE_HMI_OBJECTS:
        if canonical.lower().replace("-", "").replace(" ", "").replace("/", "") == compact.replace("/", ""):
            return canonical
    suggestions = [c for c in CMORE_HMI_OBJECTS if s.lower() in c.lower()][:5]
    hint = f" Did you mean: {', '.join(repr(x) for x in suggestions)}?" if suggestions else ""
    raise ValueError(
        f"{prefix}Unrecognized C-more EA9 object_type {raw_type!r}.{hint} "
        f"Call cmore_lookup_hmi_objects() to list all {len(CMORE_HMI_OBJECTS)} supported object types."
    )
