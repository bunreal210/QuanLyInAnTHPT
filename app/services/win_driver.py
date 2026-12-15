import base64
import ctypes
import logging
import os
from ctypes import wintypes
from typing import Any, Callable, Dict, List, Optional, Tuple

import pymupdf
from PIL import Image

from app.db.models import normalize_paper_name

logger = logging.getLogger("print_manager.win_driver")

# ==============================================================================
# WIN32 CONSTANTS & STRUCTURES (64-bit safe ctypes)
# ==============================================================================
DM_UPDATE = 1
DM_COPY = 2
DM_PROMPT = 4
DM_MODIFY = 8

DM_IN_BUFFER = DM_MODIFY
DM_IN_PROMPT = DM_PROMPT
DM_OUT_BUFFER = DM_COPY

DM_ORIENTATION = 0x00000001
DM_PAPERSIZE = 0x00000002
DM_PAPERLENGTH = 0x00000004
DM_PAPERWIDTH = 0x00000008
DM_SCALE = 0x00000010
DM_COPIES = 0x00000100
DM_DEFAULTSOURCE = 0x00000200
DM_PRINTQUALITY = 0x00000400
DM_COLOR = 0x00000800
DM_DUPLEX = 0x00001000
DM_YRESOLUTION = 0x00002000
DM_COLLATE = 0x00008000
DM_FORMNAME = 0x00010000
DM_MEDIATYPE = 0x02000000

DC_FIELDS = 1
DC_PAPERS = 2
DC_PAPERSIZE = 3
DC_MINEXTENT = 4
DC_MAXEXTENT = 5
DC_BINS = 6
DC_DUPLEX = 7
DC_SIZE = 8
DC_EXTRA = 9
DC_VERSION = 10
DC_DRIVER = 11
DC_BINNAMES = 12
DC_ENUMRESOLUTIONS = 13
DC_FILEDEPENDENCIES = 14
DC_TRUETYPE = 15
DC_PAPERNAMES = 16
DC_ORIENTATION = 17
DC_COPIES = 18
DC_COLLATE = 22
DC_STAPLE = 30
DC_COLORDEVICE = 32
DC_MEDIATYPENAMES = 34
DC_MEDIATYPES = 35

DMDUP_SIMPLEX = 1
DMDUP_VERTICAL = 2    # 2 mat lat canh dai
DMDUP_HORIZONTAL = 3  # 2 mat lat canh ngan

DMCOLOR_MONOCHROME = 1
DMCOLOR_COLOR = 2

DMORIENT_PORTRAIT = 1
DMORIENT_LANDSCAPE = 2

DMCOLLATE_FALSE = 0
DMCOLLATE_TRUE = 1

LOGPIXELSX = 88
LOGPIXELSY = 90
HORZRES = 8
VERTRES = 10
PHYSICALWIDTH = 110
PHYSICALHEIGHT = 111
PHYSICALOFFSETX = 112
PHYSICALOFFSETY = 113

HALFTONE = 4
DIB_RGB_COLORS = 0
SRCCOPY = 0x00CC0020
BI_RGB = 0

IDOK = 1

PRINTER_STATUS_FLAGS = [
    (0x00000001, "Tạm dừng"),
    (0x00000002, "Lỗi"),
    (0x00000004, "Đang xóa lệnh"),
    (0x00000008, "Kẹt giấy"),
    (0x00000010, "Hết giấy"),
    (0x00000020, "Chờ nạp giấy thủ công"),
    (0x00000040, "Sự cố khay giấy"),
    (0x00000080, "Ngoại tuyến (Offline)"),
    (0x00000100, "Đang truyền dữ liệu"),
    (0x00000200, "Đang bận"),
    (0x00000400, "Đang in"),
    (0x00000800, "Khay ra đầy"),
    (0x00001000, "Không khả dụng"),
    (0x00002000, "Đang chờ"),
    (0x00004000, "Đang xử lý"),
    (0x00008000, "Đang khởi động"),
    (0x00010000, "Đang làm nóng"),
    (0x00020000, "Sắp hết mực"),
    (0x00040000, "Hết mực"),
    (0x00080000, "Trang bị lỗi"),
    (0x00100000, "Lỗi người dùng"),
    (0x00200000, "Hết bộ nhớ"),
    (0x00400000, "Cửa máy đang mở"),
]


class POINT(ctypes.Structure):
    _fields_ = [
        ("x", wintypes.LONG),
        ("y", wintypes.LONG),
    ]


class DEVMODEW(ctypes.Structure):
    _fields_ = [
        ("dmDeviceName", wintypes.WCHAR * 32),
        ("dmSpecVersion", wintypes.WORD),
        ("dmDriverVersion", wintypes.WORD),
        ("dmSize", wintypes.WORD),
        ("dmDriverExtra", wintypes.WORD),
        ("dmFields", wintypes.DWORD),
        ("dmOrientation", ctypes.c_short),
        ("dmPaperSize", ctypes.c_short),
        ("dmPaperLength", ctypes.c_short),
        ("dmPaperWidth", ctypes.c_short),
        ("dmScale", ctypes.c_short),
        ("dmCopies", ctypes.c_short),
        ("dmDefaultSource", ctypes.c_short),
        ("dmPrintQuality", ctypes.c_short),
        ("dmColor", ctypes.c_short),
        ("dmDuplex", ctypes.c_short),
        ("dmYResolution", ctypes.c_short),
        ("dmTTOption", ctypes.c_short),
        ("dmCollate", ctypes.c_short),
        ("dmFormName", wintypes.WCHAR * 32),
        ("dmLogPixels", wintypes.WORD),
        ("dmBitsPerPel", wintypes.DWORD),
        ("dmPelsWidth", wintypes.DWORD),
        ("dmPelsHeight", wintypes.DWORD),
        ("dmDisplayFlags", wintypes.DWORD),
        ("dmDisplayFrequency", wintypes.DWORD),
        ("dmICMMethod", wintypes.DWORD),
        ("dmICMIntent", wintypes.DWORD),
        ("dmMediaType", wintypes.DWORD),
        ("dmDitherType", wintypes.DWORD),
        ("dmReserved1", wintypes.DWORD),
        ("dmReserved2", wintypes.DWORD),
        ("dmPanningWidth", wintypes.DWORD),
        ("dmPanningHeight", wintypes.DWORD),
    ]


class DOCINFOW(ctypes.Structure):
    _fields_ = [
        ("cbSize", ctypes.c_int),
        ("lpszDocName", wintypes.LPCWSTR),
        ("lpszOutput", wintypes.LPCWSTR),
        ("lpszDatatype", wintypes.LPCWSTR),
        ("fwType", wintypes.DWORD),
    ]


class BITMAPINFOHEADER(ctypes.Structure):
    _fields_ = [
        ("biSize", wintypes.DWORD),
        ("biWidth", wintypes.LONG),
        ("biHeight", wintypes.LONG),
        ("biPlanes", wintypes.WORD),
        ("biBitCount", wintypes.WORD),
        ("biCompression", wintypes.DWORD),
        ("biSizeImage", wintypes.DWORD),
        ("biXPelsPerMeter", wintypes.LONG),
        ("biYPelsPerMeter", wintypes.LONG),
        ("biClrUsed", wintypes.DWORD),
        ("biClrImportant", wintypes.DWORD),
    ]


class BITMAPINFO(ctypes.Structure):
    _fields_ = [
        ("bmiHeader", BITMAPINFOHEADER),
        ("bmiColors", wintypes.DWORD * 3),
    ]


# Lazy-initialized DLL bindings with strict 64-bit argtypes/restype
_WINSPOOL = None
_GDI32 = None


def _get_winspool():
    global _WINSPOOL
    if _WINSPOOL is None:
        ws = ctypes.WinDLL("winspool.drv", use_last_error=True)
        ws.OpenPrinterW.argtypes = [wintypes.LPCWSTR, ctypes.POINTER(wintypes.HANDLE), ctypes.c_void_p]
        ws.OpenPrinterW.restype = wintypes.BOOL
        ws.ClosePrinter.argtypes = [wintypes.HANDLE]
        ws.ClosePrinter.restype = wintypes.BOOL
        ws.DocumentPropertiesW.argtypes = [
            wintypes.HWND, wintypes.HANDLE, wintypes.LPCWSTR,
            ctypes.c_void_p, ctypes.c_void_p, wintypes.DWORD
        ]
        ws.DocumentPropertiesW.restype = ctypes.c_long
        ws.DeviceCapabilitiesW.argtypes = [
            wintypes.LPCWSTR, wintypes.LPCWSTR, wintypes.WORD,
            ctypes.c_void_p, ctypes.c_void_p
        ]
        ws.DeviceCapabilitiesW.restype = wintypes.DWORD
        _WINSPOOL = ws
    return _WINSPOOL


def _get_gdi32():
    global _GDI32
    if _GDI32 is None:
        g = ctypes.WinDLL("gdi32.dll", use_last_error=True)
        g.CreateDCW.argtypes = [wintypes.LPCWSTR, wintypes.LPCWSTR, wintypes.LPCWSTR, ctypes.c_void_p]
        g.CreateDCW.restype = wintypes.HDC
        g.DeleteDC.argtypes = [wintypes.HDC]
        g.DeleteDC.restype = wintypes.BOOL
        g.GetDeviceCaps.argtypes = [wintypes.HDC, ctypes.c_int]
        g.GetDeviceCaps.restype = ctypes.c_int
        g.StartDocW.argtypes = [wintypes.HDC, ctypes.POINTER(DOCINFOW)]
        g.StartDocW.restype = ctypes.c_int
        g.EndDoc.argtypes = [wintypes.HDC]
        g.EndDoc.restype = ctypes.c_int
        g.AbortDoc.argtypes = [wintypes.HDC]
        g.AbortDoc.restype = ctypes.c_int
        g.StartPage.argtypes = [wintypes.HDC]
        g.StartPage.restype = ctypes.c_int
        g.EndPage.argtypes = [wintypes.HDC]
        g.EndPage.restype = ctypes.c_int
        g.SetStretchBltMode.argtypes = [wintypes.HDC, ctypes.c_int]
        g.SetStretchBltMode.restype = ctypes.c_int
        g.StretchDIBits.argtypes = [
            wintypes.HDC, ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int,
            ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int,
            ctypes.c_void_p, ctypes.POINTER(BITMAPINFO), wintypes.UINT, wintypes.DWORD
        ]
        g.StretchDIBits.restype = ctypes.c_int
        _GDI32 = g
    return _GDI32


# ==============================================================================
# CAPABILITIES DISCOVERY & STATUS
# ==============================================================================
_CAPS_CACHE: Dict[str, Dict[str, Any]] = {}


def invalidate_caps_cache(printer_name: str = None):
    if printer_name:
        _CAPS_CACHE.pop(printer_name, None)
    else:
        _CAPS_CACHE.clear()


def get_printer_status_text(status_code: int) -> str:
    if not status_code:
        return "Sẵn sàng"
    msgs = [label for flag, label in PRINTER_STATUS_FLAGS if status_code & flag]
    return ", ".join(msgs) if msgs else f"Mã trạng thái {status_code}"


def _dc_query_dword(printer_name: str, port_name: str, cap: int, default: int = 0) -> int:
    try:
        ws = _get_winspool()
        val = ws.DeviceCapabilitiesW(printer_name, port_name or None, cap, None, None)
        if val == 0xFFFFFFFF:
            return default
        return int(val)
    except Exception:
        return default


def _dc_query_word_array(printer_name: str, port_name: str, cap: int) -> List[int]:
    try:
        ws = _get_winspool()
        cnt = ws.DeviceCapabilitiesW(printer_name, port_name or None, cap, None, None)
        if cnt == 0xFFFFFFFF or cnt == 0 or cnt > 4096:
            return []
        buf = (ctypes.c_short * cnt)()
        got = ws.DeviceCapabilitiesW(printer_name, port_name or None, cap, buf, None)
        if got == 0xFFFFFFFF:
            return []
        return [int(buf[i]) for i in range(min(cnt, got))]
    except Exception:
        return []


def _dc_query_dword_array(printer_name: str, port_name: str, cap: int) -> List[int]:
    try:
        ws = _get_winspool()
        cnt = ws.DeviceCapabilitiesW(printer_name, port_name or None, cap, None, None)
        if cnt == 0xFFFFFFFF or cnt == 0 or cnt > 4096:
            return []
        buf = (wintypes.DWORD * cnt)()
        got = ws.DeviceCapabilitiesW(printer_name, port_name or None, cap, buf, None)
        if got == 0xFFFFFFFF:
            return []
        return [int(buf[i]) for i in range(min(cnt, got))]
    except Exception:
        return []


def _dc_query_string_array(printer_name: str, port_name: str, cap: int, chars_per_item: int) -> List[str]:
    try:
        ws = _get_winspool()
        cnt = ws.DeviceCapabilitiesW(printer_name, port_name or None, cap, None, None)
        if cnt == 0xFFFFFFFF or cnt == 0 or cnt > 4096:
            return []
        buf = (ctypes.c_wchar * (cnt * chars_per_item))()
        got = ws.DeviceCapabilitiesW(printer_name, port_name or None, cap, buf, None)
        if got == 0xFFFFFFFF:
            return []
        out = []
        base_addr = ctypes.addressof(buf)
        for i in range(min(cnt, got)):
            s = ctypes.wstring_at(base_addr + i * chars_per_item * 2, chars_per_item)
            out.append(s.split("\x00", 1)[0].strip())
        return out
    except Exception:
        return []


def _dc_query_points(printer_name: str, port_name: str, cap: int) -> List[Tuple[float, float]]:
    try:
        ws = _get_winspool()
        cnt = ws.DeviceCapabilitiesW(printer_name, port_name or None, cap, None, None)
        if cnt == 0xFFFFFFFF or cnt == 0 or cnt > 4096:
            return []
        buf = (POINT * cnt)()
        got = ws.DeviceCapabilitiesW(printer_name, port_name or None, cap, buf, None)
        if got == 0xFFFFFFFF:
            return []
        return [(round(buf[i].x / 10.0, 1), round(buf[i].y / 10.0, 1)) for i in range(min(cnt, got))]
    except Exception:
        return []


def _dc_query_resolutions(printer_name: str, port_name: str) -> List[Dict[str, int]]:
    try:
        ws = _get_winspool()
        cnt = ws.DeviceCapabilitiesW(printer_name, port_name or None, DC_ENUMRESOLUTIONS, None, None)
        if cnt == 0xFFFFFFFF or cnt == 0 or cnt > 256:
            return []
        buf = (wintypes.LONG * (cnt * 2))()
        got = ws.DeviceCapabilitiesW(printer_name, port_name or None, DC_ENUMRESOLUTIONS, buf, None)
        if got == 0xFFFFFFFF:
            return []
        out = []
        seen = set()
        for i in range(min(cnt, got)):
            x = int(buf[i * 2])
            y = int(buf[i * 2 + 1])
            if x > 0 and (x, y) not in seen:
                seen.add((x, y))
                out.append({"xdpi": x, "ydpi": y, "label": f"{x} x {y} dpi" if x != y else f"{x} dpi"})
        return out
    except Exception:
        return []


def get_default_devmode_bytes(printer_name: str) -> Optional[bytes]:
    """Lay full binary DEVMODEW (bao gom ca dmDriverExtra rieng cua hang) tu driver Windows"""
    if not printer_name:
        return None
    ws = _get_winspool()
    h = wintypes.HANDLE()
    if not ws.OpenPrinterW(printer_name, ctypes.byref(h), None):
        return None
    try:
        sz = ws.DocumentPropertiesW(0, h, printer_name, None, None, 0)
        if sz <= 0:
            return None
        buf = ctypes.create_string_buffer(sz)
        ret = ws.DocumentPropertiesW(0, h, printer_name, buf, None, DM_OUT_BUFFER)
        if ret == IDOK:
            return buf.raw
        return None
    except Exception as e:
        logger.warning(f"Loi lay DEVMODE mac dinh cho {printer_name}: {e}")
        return None
    finally:
        ws.ClosePrinter(h)


def get_printer_capabilities(printer_name: str, force_refresh: bool = False) -> Dict[str, Any]:
    """
    Doc toan bo nang luc phan cung thuc te tu Driver may in Windows:
    - Kho giay (papers), Khay giay (bins), Chat lieu giay (media_types), Do phan giai (resolutions)
    - Ho tro in 2 mat, in mau, dap ghim (staple), chia tap (collate), max copies
    - Trang thai may in va cong ket noi (Port / DriverName)
    """
    if not printer_name:
        return {}
    if not force_refresh and printer_name in _CAPS_CACHE:
        return _CAPS_CACHE[printer_name]

    driver_name = ""
    port_name = ""
    status_code = 0
    jobs_count = 0
    comment = ""
    location = ""

    try:
        import win32print
        h = win32print.OpenPrinter(printer_name)
        try:
            info = win32print.GetPrinter(h, 2)
            driver_name = info.get("pDriverName") or ""
            port_name = info.get("pPortName") or ""
            status_code = int(info.get("Status") or 0)
            jobs_count = int(info.get("cJobs") or 0)
            comment = info.get("pComment") or ""
            location = info.get("pLocation") or ""
        finally:
            win32print.ClosePrinter(h)
    except Exception as e:
        logger.warning(f"Khong doc duoc GetPrinter(2) cho {printer_name}: {e}")

    paper_codes = _dc_query_word_array(printer_name, port_name, DC_PAPERS)
    paper_names = _dc_query_string_array(printer_name, port_name, DC_PAPERNAMES, 64)
    paper_sizes = _dc_query_points(printer_name, port_name, DC_PAPERSIZE)

    papers = []
    for idx, code in enumerate(paper_codes):
        name = paper_names[idx] if idx < len(paper_names) else f"Paper #{code}"
        w_mm, h_mm = paper_sizes[idx] if idx < len(paper_sizes) else (0.0, 0.0)
        papers.append({
            "code": code,
            "name": name,
            "canonical": normalize_paper_name(name),
            "width_mm": w_mm,
            "height_mm": h_mm,
        })

    bin_codes = _dc_query_word_array(printer_name, port_name, DC_BINS)
    bin_names = _dc_query_string_array(printer_name, port_name, DC_BINNAMES, 24)
    bins = []
    for idx, code in enumerate(bin_codes):
        name = bin_names[idx] if idx < len(bin_names) else f"Tray #{code}"
        bins.append({"code": code, "name": name})

    media_codes = _dc_query_dword_array(printer_name, port_name, DC_MEDIATYPES)
    media_names = _dc_query_string_array(printer_name, port_name, DC_MEDIATYPENAMES, 64)
    media_types = []
    for idx, code in enumerate(media_codes):
        name = media_names[idx] if idx < len(media_names) else f"Media #{code}"
        media_types.append({"code": code, "name": name})

    resolutions = _dc_query_resolutions(printer_name, port_name)
    duplex_supported = _dc_query_dword(printer_name, port_name, DC_DUPLEX, 0) > 0
    color_supported = _dc_query_dword(printer_name, port_name, DC_COLORDEVICE, 0) > 0
    staple_supported = _dc_query_dword(printer_name, port_name, DC_STAPLE, 0) > 0
    collate_supported = _dc_query_dword(printer_name, port_name, DC_COLLATE, 0) > 0
    max_copies = max(1, _dc_query_dword(printer_name, port_name, DC_COPIES, 1))
    dm_extra_size = _dc_query_dword(printer_name, port_name, DC_EXTRA, 0)

    default_dm = get_default_devmode_bytes(printer_name)
    default_parsed = parse_devmode_bytes(default_dm, {"papers": papers, "bins": bins, "media_types": media_types}) if default_dm else {}

    caps = {
        "printer_name": printer_name,
        "driver_name": driver_name,
        "port_name": port_name,
        "status_code": status_code,
        "status_text": get_printer_status_text(status_code),
        "jobs_count": jobs_count,
        "comment": comment,
        "location": location,
        "papers": papers,
        "bins": bins,
        "media_types": media_types,
        "resolutions": resolutions,
        "duplex_supported": duplex_supported,
        "color_supported": color_supported,
        "staple_supported": staple_supported,
        "collate_supported": collate_supported,
        "max_copies": max_copies,
        "dm_extra_size": dm_extra_size,
        "default_devmode_bytes": default_dm,
        "default_parsed": default_parsed,
    }
    _CAPS_CACHE[printer_name] = caps
    return caps


# ==============================================================================
# DEVMODE PARSE / UPDATE / SERIALIZE / NATIVE PREFERENCES MODAL
# ==============================================================================
def serialize_devmode(dm_bytes: Optional[bytes]) -> str:
    if not dm_bytes:
        return ""
    return base64.b64encode(dm_bytes).decode("ascii")


def deserialize_devmode(b64_str: Optional[str]) -> Optional[bytes]:
    if not b64_str:
        return None
    try:
        return base64.b64decode(b64_str.encode("ascii"))
    except Exception:
        return None


def parse_devmode_bytes(dm_bytes: Optional[bytes], caps: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
    """Doc toan bo thong so tu cau truc nhi phan DEVMODEW"""
    if not dm_bytes or len(dm_bytes) < ctypes.sizeof(DEVMODEW):
        return {}

    dm = DEVMODEW.from_buffer_copy(dm_bytes[:ctypes.sizeof(DEVMODEW)])

    duplex_map = {DMDUP_SIMPLEX: 0, DMDUP_VERTICAL: 1, DMDUP_HORIZONTAL: 2}
    duplex_val = duplex_map.get(int(dm.dmDuplex), 1)
    color_val = 1 if int(dm.dmColor) == DMCOLOR_COLOR else 0
    orientation_val = "landscape" if int(dm.dmOrientation) == DMORIENT_LANDSCAPE else "portrait"
    collate_val = (int(dm.dmCollate) == DMCOLLATE_TRUE)
    paper_code = int(dm.dmPaperSize)
    tray_code = int(dm.dmDefaultSource)
    media_code = int(dm.dmMediaType)
    dpi_val = int(dm.dmPrintQuality) if int(dm.dmPrintQuality) > 0 else 0

    paper_name = str(dm.dmFormName or "").strip()
    bin_name = ""
    media_name = ""
    if caps:
        for p in caps.get("papers", []):
            if p["code"] == paper_code:
                paper_name = p["name"]
                break
        for b in caps.get("bins", []):
            if b["code"] == tray_code:
                bin_name = b["name"]
                break
        for m in caps.get("media_types", []):
            if m["code"] == media_code:
                media_name = m["name"]
                break

    if not paper_name:
        paper_name = {8: "A3", 9: "A4", 11: "A5", 1: "Letter", 5: "Legal", 12: "B4", 13: "B5"}.get(paper_code, "A4")

    return {
        "device_name": str(dm.dmDeviceName or "").strip(),
        "dm_size": int(dm.dmSize),
        "driver_extra_size": int(dm.dmDriverExtra),
        "total_bytes": len(dm_bytes),
        "orientation": orientation_val,
        "paper_code": paper_code,
        "paper_name": paper_name,
        "canonical_paper": normalize_paper_name(paper_name),
        "scale": int(dm.dmScale) if int(dm.dmScale) > 0 else 100,
        "copies": max(1, int(dm.dmCopies or 1)),
        "tray_code": tray_code,
        "bin_name": bin_name,
        "resolution_dpi": dpi_val,
        "y_resolution": int(dm.dmYResolution) if int(dm.dmYResolution) > 0 else dpi_val,
        "color": color_val,
        "duplex": duplex_val,
        "collate": collate_val,
        "media_type": media_code,
        "media_type_name": media_name,
        "fields": int(dm.dmFields),
    }


def _ensure_valid_devmode_for_printer(printer_name: str, dm_bytes: Optional[bytes]) -> Optional[bytes]:
    """Kiem tra dm_bytes co khop kich thuoc driver cua may in nay khong; neu khong thi lay mac dinh."""
    default_dm = get_default_devmode_bytes(printer_name)
    if not default_dm:
        return dm_bytes
    if not dm_bytes or len(dm_bytes) < ctypes.sizeof(DEVMODEW):
        return default_dm
    if len(dm_bytes) != len(default_dm):
        return default_dm
    dm = DEVMODEW.from_buffer_copy(dm_bytes[:ctypes.sizeof(DEVMODEW)])
    dm_def = DEVMODEW.from_buffer_copy(default_dm[:ctypes.sizeof(DEVMODEW)])
    if dm.dmSize != dm_def.dmSize or dm.dmDriverExtra != dm_def.dmDriverExtra:
        return default_dm
    return dm_bytes


def has_custom_driver_extra(printer_name: str, dm_bytes: Optional[bytes]) -> bool:
    """Kiem tra xem nguoi dung co thay doi thiet lap rieng cua driver (Finisher/Ghim/Watermark...) khong"""
    if not printer_name or not dm_bytes:
        return False
    default_dm = get_default_devmode_bytes(printer_name)
    if not default_dm or len(dm_bytes) != len(default_dm):
        return False
    dm = DEVMODEW.from_buffer_copy(dm_bytes[:ctypes.sizeof(DEVMODEW)])
    offset = int(dm.dmSize)
    if offset <= 0 or offset >= len(dm_bytes):
        return False
    return dm_bytes[offset:] != default_dm[offset:]


def update_devmode_bytes(
    printer_name: str,
    base_dm_bytes: Optional[bytes],
    overrides: Optional[Dict[str, Any]] = None
) -> Optional[bytes]:
    """
    Cap nhat cac truong cong khai trong DEVMODE ma VAN GIU NGUYEN 100% vung dmDriverExtra
    cua hang (bo dap ghim, duc lo, gap sach, khay ra, ma nguoi dung...).
    Sau do goi DocumentPropertiesW(DM_IN_BUFFER | DM_OUT_BUFFER) de driver kiem tra hop le.
    """
    if not printer_name:
        return None
    valid_dm = _ensure_valid_devmode_for_printer(printer_name, base_dm_bytes)
    if not valid_dm:
        return None

    buf = ctypes.create_string_buffer(valid_dm, len(valid_dm))
    if overrides:
        dm = DEVMODEW.from_buffer(buf)
        if "orientation" in overrides and overrides["orientation"] in ("portrait", "landscape"):
            dm.dmOrientation = DMORIENT_LANDSCAPE if overrides["orientation"] == "landscape" else DMORIENT_PORTRAIT
            dm.dmFields |= DM_ORIENTATION

        if "paper_code" in overrides and overrides["paper_code"]:
            dm.dmPaperSize = int(overrides["paper_code"])
            dm.dmFields |= DM_PAPERSIZE

        if "form_name" in overrides and overrides["form_name"]:
            dm.dmFormName = str(overrides["form_name"])[:31]
            dm.dmFields |= DM_FORMNAME

        if "copies" in overrides and overrides["copies"]:
            dm.dmCopies = max(1, int(overrides["copies"]))
            dm.dmFields |= DM_COPIES

        if "tray_code" in overrides and overrides["tray_code"] is not None and int(overrides["tray_code"]) > 0:
            dm.dmDefaultSource = int(overrides["tray_code"])
            dm.dmFields |= DM_DEFAULTSOURCE

        if "resolution_dpi" in overrides and overrides["resolution_dpi"] and int(overrides["resolution_dpi"]) > 0:
            dpi = int(overrides["resolution_dpi"])
            dm.dmPrintQuality = dpi
            dm.dmYResolution = dpi
            dm.dmFields |= DM_PRINTQUALITY | DM_YRESOLUTION

        if "color" in overrides and overrides["color"] is not None:
            dm.dmColor = DMCOLOR_COLOR if int(overrides["color"]) == 1 else DMCOLOR_MONOCHROME
            dm.dmFields |= DM_COLOR

        if "duplex" in overrides and overrides["duplex"] is not None:
            d_val = int(overrides["duplex"])
            dm.dmDuplex = DMDUP_VERTICAL if d_val == 1 else (DMDUP_HORIZONTAL if d_val == 2 else DMDUP_SIMPLEX)
            dm.dmFields |= DM_DUPLEX

        if "collate" in overrides and overrides["collate"] is not None:
            dm.dmCollate = DMCOLLATE_TRUE if overrides["collate"] else DMCOLLATE_FALSE
            dm.dmFields |= DM_COLLATE

        if "media_type" in overrides and overrides["media_type"] is not None and int(overrides["media_type"]) > 0:
            dm.dmMediaType = int(overrides["media_type"])
            dm.dmFields |= DM_MEDIATYPE

        if "scale" in overrides and overrides["scale"] and int(overrides["scale"]) > 0:
            dm.dmScale = int(overrides["scale"])
            dm.dmFields |= DM_SCALE

    ws = _get_winspool()
    h = wintypes.HANDLE()
    if not ws.OpenPrinterW(printer_name, ctypes.byref(h), None):
        return buf.raw
    try:
        out_buf = ctypes.create_string_buffer(len(valid_dm))
        ret = ws.DocumentPropertiesW(0, h, printer_name, out_buf, buf, DM_IN_BUFFER | DM_OUT_BUFFER)
        if ret == IDOK:
            return out_buf.raw
        return buf.raw
    except Exception as e:
        logger.warning(f"Loi reconcile DEVMODE qua DocumentPropertiesW cho {printer_name}: {e}")
        return buf.raw
    finally:
        ws.ClosePrinter(h)


def format_driver_summary(printer_name: str, dm_bytes: Optional[bytes], caps: Optional[Dict[str, Any]] = None) -> str:
    """Tao chuoi mo ta ngan gon tinh trang Driver DEVMODE hien tai"""
    if not dm_bytes:
        return "Mặc định Driver"
    parsed = parse_devmode_bytes(dm_bytes, caps)
    parts = [
        parsed.get("canonical_paper") or parsed.get("paper_name") or "A4",
        "Màu" if parsed.get("color") == 1 else "Đen trắng",
        "2 mặt dài" if parsed.get("duplex") == 1 else ("2 mặt ngắn" if parsed.get("duplex") == 2 else "1 mặt"),
    ]
    if parsed.get("bin_name"):
        parts.append(f"Khay: {parsed['bin_name']}")
    if parsed.get("media_type_name"):
        parts.append(parsed["media_type_name"])
    if parsed.get("resolution_dpi"):
        parts.append(f"{parsed['resolution_dpi']} dpi")
    if has_custom_driver_extra(printer_name, dm_bytes):
        parts.append("✨ Finisher/Driver nâng cao")
    return " | ".join(parts)


def open_driver_preferences_modal(
    printer_name: str,
    parent_hwnd: int = 0,
    current_dm_bytes: Optional[bytes] = None
) -> Optional[Dict[str, Any]]:
    """
    Mo hop thoai Printing Preferences CHINH CHU cua Driver may in Windows (Ricoh/Konica/Canon/HP...),
    cho phep nguoi dung tuy chon sau moi tinh nang phan cung (dap ghim, duc lo, gap sach, khay giay,
    chat lieu giay, tiet kiem muc, ma nguoi dung...) va THU HOI LAI TOAN BO DEVMODE nhi phan
    sau khi bam OK!
    """
    if not printer_name:
        return None
    caps = get_printer_capabilities(printer_name)
    in_bytes = _ensure_valid_devmode_for_printer(printer_name, current_dm_bytes)
    if not in_bytes:
        return None

    ws = _get_winspool()
    h = wintypes.HANDLE()
    if not ws.OpenPrinterW(printer_name, ctypes.byref(h), None):
        return None
    try:
        in_buf = ctypes.create_string_buffer(in_bytes, len(in_bytes))
        out_buf = ctypes.create_string_buffer(len(in_bytes))
        ret = ws.DocumentPropertiesW(
            parent_hwnd or 0,
            h,
            printer_name,
            out_buf,
            in_buf,
            DM_IN_BUFFER | DM_IN_PROMPT | DM_OUT_BUFFER
        )
        if ret != IDOK:
            return None

        new_bytes = out_buf.raw
        parsed = parse_devmode_bytes(new_bytes, caps)
        custom_extra = has_custom_driver_extra(printer_name, new_bytes)
        return {
            "devmode_bytes": new_bytes,
            "devmode_b64": serialize_devmode(new_bytes),
            "parsed": parsed,
            "driver_extra_modified": custom_extra,
            "summary": format_driver_summary(printer_name, new_bytes, caps),
        }
    except Exception as e:
        logger.error(f"Loi mo Driver Printing Preferences cho {printer_name}: {e}")
        return None
    finally:
        ws.ClosePrinter(h)


def open_printer_device_settings(printer_name: str) -> bool:
    """Mo Printer Properties (tab Device Settings / Ports / Sharing) cua Windows"""
    if not printer_name:
        return False
    import subprocess
    try:
        subprocess.Popen(["rundll32.exe", "printui.dll,PrintUIEntry", "/p", "/n", printer_name])
        return True
    except Exception as e:
        logger.error(f"Loi mo Printer Properties: {e}")
        return False


def open_printer_queue(printer_name: str) -> bool:
    """Mo cua so Hang doi lenh in Windows (Print Queue) de theo doi / tam dung / huy lenh"""
    if not printer_name:
        return False
    import subprocess
    try:
        subprocess.Popen(["rundll32.exe", "printui.dll,PrintUIEntry", "/o", "/n", printer_name])
        return True
    except Exception as e:
        logger.error(f"Loi mo Print Queue: {e}")
        return False


# ==============================================================================
# NATIVE WINDOWS GDI PDF PRINT ENGINE (100% DRIVER DEVMODE ENFORCEMENT)
# ==============================================================================
def print_pdf_via_gdi(
    printer_name: str,
    pdf_path: str,
    devmode_bytes: Optional[bytes] = None,
    overrides: Optional[Dict[str, Any]] = None,
    doc_title: str = "QuanLyInAn Document",
    scale_mode: str = "fit",
    scale_percent: int = 100,
    orientation_mode: str = "auto",
    render_dpi: int = 300,
    copies: int = 1,
    collate: bool = True,
    output_file: Optional[str] = None,
    is_cancelled: Optional[Callable[[], bool]] = None,
    on_page_progress: Optional[Callable[[int, int], None]] = None
) -> Dict[str, Any]:
    """
    In truc tiep file PDF qua Windows GDI Spooler (CreateDCW + StartDocW + StretchDIBits)
    kem theo TOAN BO cau truc nhi phan DEVMODEW (bao gom dmDriverExtra cua hang).
    Dieu nay dam bao 100% cac tuy chon cua driver Windows (khay giay, chat lieu giay,
    dap ghim Finisher, duc lo, booklet, in 2 mat, mau sac, do phan giai DPI) deu duoc thuc thi chuan xac.
    """
    if not printer_name:
        return {"success": False, "engine": "gdi", "error": "Chưa chọn máy in."}
    if not pdf_path or not os.path.exists(pdf_path):
        return {"success": False, "engine": "gdi", "error": f"Không tìm thấy file PDF cần in: {pdf_path}"}

    caps = get_printer_capabilities(printer_name)
    max_hw_copies = max(1, int(caps.get("max_copies", 1)))
    copies = max(1, int(copies or 1))

    # Neu phan cung ho tro so ban nay -> giao cho Driver xu ly dmCopies + dmCollate
    # (Rat quan trong de bo dap ghim Finisher bam tung bo rieng biet thay vi bam chung!)
    hw_copies = copies if max_hw_copies >= copies else 1
    sw_loops = 1 if hw_copies == copies else copies

    merged_overrides = dict(overrides or {})
    merged_overrides["copies"] = hw_copies
    merged_overrides["collate"] = bool(collate)
    if orientation_mode in ("portrait", "landscape"):
        merged_overrides["orientation"] = orientation_mode

    final_dm = update_devmode_bytes(printer_name, devmode_bytes, merged_overrides)
    if not final_dm:
        return {"success": False, "engine": "gdi", "error": f"Không thể khởi tạo cấu hình DEVMODE cho máy in '{printer_name}'."}

    gdi32 = _get_gdi32()
    dm_buf = ctypes.create_string_buffer(final_dm, len(final_dm))
    hdc = gdi32.CreateDCW("WINSPOOL", printer_name, None, dm_buf)
    if not hdc:
        err_code = ctypes.get_last_error()
        return {
            "success": False,
            "engine": "gdi",
            "error": f"Không thể mở kết nối GDI tới máy in '{printer_name}' (Mã lỗi Win32: {err_code})."
        }

    doc_started = False
    pages_sent = 0
    try:
        dpi_x = max(72, gdi32.GetDeviceCaps(hdc, LOGPIXELSX))
        dpi_y = max(72, gdi32.GetDeviceCaps(hdc, LOGPIXELSY))
        horz_res = max(100, gdi32.GetDeviceCaps(hdc, HORZRES))
        vert_res = max(100, gdi32.GetDeviceCaps(hdc, VERTRES))
        phys_w = max(horz_res, gdi32.GetDeviceCaps(hdc, PHYSICALWIDTH))
        phys_h = max(vert_res, gdi32.GetDeviceCaps(hdc, PHYSICALHEIGHT))
        off_x = max(0, gdi32.GetDeviceCaps(hdc, PHYSICALOFFSETX))
        off_y = max(0, gdi32.GetDeviceCaps(hdc, PHYSICALOFFSETY))

        di = DOCINFOW()
        di.cbSize = ctypes.sizeof(DOCINFOW)
        di.lpszDocName = str(doc_title or "QuanLyInAn")[:250]
        di.lpszOutput = os.path.abspath(output_file) if output_file else None
        di.lpszDatatype = None
        di.fwType = 0

        if output_file:
            out_dir = os.path.dirname(os.path.abspath(output_file))
            if out_dir:
                os.makedirs(out_dir, exist_ok=True)

        job_ret = gdi32.StartDocW(hdc, ctypes.byref(di))
        if job_ret <= 0:
            err_code = ctypes.get_last_error()
            return {
                "success": False,
                "engine": "gdi",
                "error": f"StartDocW thất bại cho máy in '{printer_name}' (Mã lỗi Win32: {err_code})."
            }
        doc_started = True

        pdf_doc = pymupdf.open(pdf_path)
        try:
            total_pages = len(pdf_doc)
            if total_pages == 0:
                gdi32.AbortDoc(hdc)
                doc_started = False
                return {"success": False, "engine": "gdi", "error": "File PDF không có trang nào."}

            eff_dpi = max(150, min(int(render_dpi or 300), max(dpi_x, dpi_y), 600))
            base_scale = eff_dpi / 72.0
            sheet_is_landscape = horz_res > vert_res

            total_work = total_pages * sw_loops
            work_idx = 0

            for _loop in range(sw_loops):
                for page_idx in range(total_pages):
                    if is_cancelled and is_cancelled():
                        gdi32.AbortDoc(hdc)
                        doc_started = False
                        return {"success": False, "cancelled": True, "engine": "gdi", "error": "Đã hủy lệnh in."}

                    page = pdf_doc[page_idx]
                    page_is_landscape = page.rect.width > page.rect.height

                    # Tu dong xoay 90 do neu huong trang PDF nguoc voi huong giay may in (tranh cat chu & giu dung chieu duplex/ghim)
                    if orientation_mode == "auto" and (page_is_landscape != sheet_is_landscape):
                        mat = pymupdf.Matrix(base_scale, base_scale).prerotate(90)
                        content_w_pt = page.rect.height
                        content_h_pt = page.rect.width
                    else:
                        mat = pymupdf.Matrix(base_scale, base_scale)
                        content_w_pt = page.rect.width
                        content_h_pt = page.rect.height

                    pix = page.get_pixmap(matrix=mat, colorspace=pymupdf.csRGB, alpha=False)
                    src_w, src_h = pix.width, pix.height
                    img = Image.frombytes("RGB", (src_w, src_h), pix.samples)
                    stride = ((src_w * 3 + 3) // 4) * 4
                    raw_bgr = img.tobytes("raw", "BGR", stride, 1)

                    # Tinh kich thuoc dich tren may in (don vi: pixel thiet bi may in)
                    natural_w_px = content_w_pt / 72.0 * dpi_x
                    natural_h_px = content_h_pt / 72.0 * dpi_y

                    if scale_mode == "actual":
                        dst_w = int(round(natural_w_px))
                        dst_h = int(round(natural_h_px))
                    elif scale_mode == "custom":
                        factor = max(10, min(400, int(scale_percent or 100))) / 100.0
                        dst_w = int(round(natural_w_px * factor))
                        dst_h = int(round(natural_h_px * factor))
                    elif scale_mode == "shrink":
                        fit_ratio = min(horz_res / natural_w_px, vert_res / natural_h_px, 1.0)
                        dst_w = int(round(natural_w_px * fit_ratio))
                        dst_h = int(round(natural_h_px * fit_ratio))
                    else:  # 'fit' (mac dinh: co gian vua vung in duoc)
                        fit_ratio = min(horz_res / natural_w_px, vert_res / natural_h_px)
                        dst_w = int(round(natural_w_px * fit_ratio))
                        dst_h = int(round(natural_h_px * fit_ratio))

                    dst_w = max(1, dst_w)
                    dst_h = max(1, dst_h)
                    # Can giua theo trang giay vat ly (bu tru le cung khong in duoc off_x/off_y)
                    dst_x = max(0, (phys_w - dst_w) // 2 - off_x)
                    dst_y = max(0, (phys_h - dst_h) // 2 - off_y)

                    bmi = BITMAPINFO()
                    bmi.bmiHeader.biSize = ctypes.sizeof(BITMAPINFOHEADER)
                    bmi.bmiHeader.biWidth = src_w
                    bmi.bmiHeader.biHeight = -src_h  # Top-down DIB
                    bmi.bmiHeader.biPlanes = 1
                    bmi.bmiHeader.biBitCount = 24
                    bmi.bmiHeader.biCompression = BI_RGB
                    bmi.bmiHeader.biSizeImage = len(raw_bgr)

                    if gdi32.StartPage(hdc) <= 0:
                        raise RuntimeError(f"StartPage thất bại tại trang {page_idx + 1}")

                    gdi32.SetStretchBltMode(hdc, HALFTONE)
                    drawn = gdi32.StretchDIBits(
                        hdc,
                        dst_x, dst_y, dst_w, dst_h,
                        0, 0, src_w, src_h,
                        raw_bgr,
                        ctypes.byref(bmi),
                        DIB_RGB_COLORS,
                        SRCCOPY
                    )
                    if drawn == 0:
                        gdi32.EndPage(hdc)
                        raise RuntimeError(f"StretchDIBits thất bại tại trang {page_idx + 1}")

                    if gdi32.EndPage(hdc) <= 0:
                        raise RuntimeError(f"EndPage thất bại tại trang {page_idx + 1}")

                    pages_sent += 1
                    work_idx += 1
                    if on_page_progress:
                        on_page_progress(work_idx, total_work)
        finally:
            pdf_doc.close()

        if doc_started:
            gdi32.EndDoc(hdc)
            doc_started = False

        return {
            "success": True,
            "engine": "gdi",
            "pages_sent": pages_sent,
            "copies_hw": hw_copies,
            "driver_extra_used": has_custom_driver_extra(printer_name, final_dm),
            "message": f"Đã gửi {pages_sent} trang x {hw_copies} bản qua Windows Driver GDI tới '{printer_name}'."
        }
    except Exception as e:
        logger.error(f"Loi in qua Windows GDI ({printer_name}): {e}", exc_info=True)
        if doc_started:
            try:
                gdi32.AbortDoc(hdc)
            except Exception:
                pass
        return {
            "success": False,
            "engine": "gdi",
            "error": f"Lỗi Windows GDI khi in tới '{printer_name}': {str(e)}"
        }
    finally:
        gdi32.DeleteDC(hdc)
