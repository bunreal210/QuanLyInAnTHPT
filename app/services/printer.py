import ctypes
import logging
import os
import subprocess
import sys
import time
from ctypes import wintypes
from typing import Any, Callable, Dict, List, Optional

import pymupdf

from app.db.models import normalize_paper_name
from app.services.booklet import split_cover_and_body_pdf
from app.services.win_driver import (
    DEVMODEW,
    format_driver_summary,
    get_printer_capabilities,
    parse_devmode_bytes,
    print_pdf_via_gdi,
    serialize_devmode,
    update_devmode_bytes,
)

logger = logging.getLogger("print_manager.printer")

_CACHED_PRINTERS = None
_CREATE_NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000)


def list_windows_printers(force_refresh: bool = False) -> List[Dict[str, Any]]:
    """
    Lay danh sach tat ca may in dang co tren Windows (co cache de may yeu khong bi do khi quet).
    Uu tien dung win32print, neu chua co se fallback qua PowerShell Get-Printer.
    """
    global _CACHED_PRINTERS
    if not force_refresh and _CACHED_PRINTERS is not None:
        return _CACHED_PRINTERS

    printers = []
    try:
        import win32print
        flags = win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS
        printer_tuples = win32print.EnumPrinters(flags)
        try:
            default_printer = win32print.GetDefaultPrinter()
        except Exception:
            default_printer = ""

        for _flags, _desc, name, comment in printer_tuples:
            is_default = (name == default_printer)
            printers.append({
                "windows_name": name,
                "display_name": name,
                "is_default": is_default,
                "comment": comment or ""
            })
        _CACHED_PRINTERS = printers
        return printers
    except Exception as e:
        logger.warning(f"Loi doc win32print, chuyen sang PowerShell: {e}")

    # Fallback dung PowerShell
    try:
        cmd = [
            "powershell", "-NoProfile", "-Command",
            "Get-Printer | Select-Object -Property Name, Type, Shared | ConvertTo-Json"
        ]
        result = subprocess.run(
            cmd, capture_output=True, text=True, timeout=10,
            creationflags=_CREATE_NO_WINDOW
        )
        if result.returncode == 0 and result.stdout.strip():
            import json
            data = json.loads(result.stdout)
            if isinstance(data, dict):
                data = [data]
            for item in data:
                name = item.get("Name", "")
                if name:
                    printers.append({
                        "windows_name": name,
                        "display_name": name,
                        "is_default": False,
                        "comment": ""
                    })
    except Exception as ps_err:
        logger.error(f"Loi lay danh sach may in qua PowerShell: {ps_err}")

    _CACHED_PRINTERS = printers
    return printers


def build_sumatra_print_settings(
    copies: int = 1,
    duplex: int = 1,  # 0: 1 mat (simplex), 1: 2 mat lat dai (duplexlong), 2: 2 mat lat ngan (duplexshort)
    color: int = 0,   # 0: den trang (monochrome), 1: mau (color)
    paper: str = "A4",
    collate: bool = True,
    bin_name_or_code: Any = None,
    fit: bool = True,
    scale_mode: str = None,  # 'fit', 'shrink', 'noscale'
    orientation: str = None  # 'portrait', 'landscape'
) -> str:
    """
    Tao chuoi -print-settings cho SumatraPDF.
    Vi du: '1x,duplexlong,monochrome,paper=A4,fit,collate,bin=3'
    """
    parts = []
    if copies > 1:
        parts.append(f"{copies}x")
    else:
        parts.append("1x")

    if duplex == 1:
        parts.append("duplexlong")
    elif duplex == 2:
        parts.append("duplexshort")
    else:
        parts.append("simplex")

    if color == 1:
        parts.append("color")
    else:
        parts.append("monochrome")

    if paper:
        norm_p = normalize_paper_name(paper)
        parts.append(f"paper={norm_p}")

    if orientation in ("portrait", "landscape"):
        parts.append(orientation)

    if scale_mode in ("fit", "shrink", "noscale"):
        parts.append(scale_mode)
    elif fit:
        parts.append("fit")

    if bin_name_or_code is not None and str(bin_name_or_code) != "" and str(bin_name_or_code) != "0":
        parts.append(f"bin={bin_name_or_code}")

    if collate:
        parts.append("collate")
    else:
        parts.append("nocollate")

    return ",".join(parts)


def get_printer_tray_code(printer_name: str, tray_target: Any = "tray2") -> Optional[int]:
    """
    Tra ve ma bincode thuc te cua khay giay tren driver may in Windows (Ricoh, Konica, Canon, HP...)
    tray_target co the la: so nguyen (vd 3, 258), 'tray1', 'tray2', 'tray3', 'tray4', 'bypass', 'auto', hoac ten khay.
    """
    if tray_target is None:
        return None
    if isinstance(tray_target, int):
        return tray_target if tray_target > 0 else None

    raw_str = str(tray_target).strip()
    if raw_str.isdigit():
        val = int(raw_str)
        return val if val > 0 else None

    target = raw_str.lower().replace(" ", "").replace("_", "")
    if target in ("", "auto", "none", "0"):
        return None

    try:
        caps = get_printer_capabilities(printer_name)
        bins = caps.get("bins", [])
        # 1. Khop chinh xac ten khay truoc
        for b in bins:
            clean_name = b["name"].lower().replace(" ", "").replace("_", "")
            if clean_name == target:
                return b["code"]

        # 2. Khop theo tu khoa (Tray 1..4, Bypass/Manual, LCT, Auto)
        for b in bins:
            clean_name = b["name"].lower().replace(" ", "").replace("_", "")
            code = b["code"]
            if target in ("tray1", "khay1") and ("tray1" in clean_name or "khay1" in clean_name):
                return code
            elif target in ("tray2", "khay2") and ("tray2" in clean_name or "khay2" in clean_name):
                return code
            elif target in ("tray3", "khay3") and ("tray3" in clean_name or "khay3" in clean_name):
                return code
            elif target in ("tray4", "khay4") and ("tray4" in clean_name or "khay4" in clean_name):
                return code
            elif target in ("bypass", "khaytay", "manual") and (
                "bypass" in clean_name or "khaytay" in clean_name or "manual" in clean_name
            ):
                return code
            elif target == "lct" and "lct" in clean_name:
                return code
    except Exception as e:
        logger.warning(f"Loi lay driver bins cho {printer_name}: {e}")

    # Fallback ma chuan Windows DMBIN
    if target in ("tray2", "khay2"):
        return 2
    elif target in ("tray1", "khay1"):
        return 1
    elif target in ("bypass", "khaytay", "manual"):
        return 4
    return None


def apply_devmode_settings(
    printer_name: str,
    duplex: int = 1,
    color: int = 0,
    paper: str = "A4",
    tray_code: Optional[int] = None,
    base_devmode_bytes: Optional[bytes] = None
) -> Optional[bytes]:
    """
    Cap nhat va xac thuc DEVMODEW day du (kem dmDriverExtra) thong qua win_driver.
    """
    try:
        caps = get_printer_capabilities(printer_name)
        paper_code = None
        norm_paper = normalize_paper_name(paper)
        for p in caps.get("papers", []):
            if p["canonical"].upper() == norm_paper.upper():
                paper_code = p["code"]
                break
        if not paper_code:
            paper_code = {"A3": 8, "A4": 9, "A5": 11, "LETTER": 1, "LEGAL": 5, "B4": 12, "B5": 13}.get(norm_paper.upper(), 9)

        overrides = {
            "duplex": duplex,
            "color": color,
            "paper_code": paper_code,
        }
        if tray_code:
            overrides["tray_code"] = int(tray_code)
        return update_devmode_bytes(printer_name, base_devmode_bytes, overrides)
    except Exception as e:
        logger.warning(f"Khong the tao DEVMODE cho {printer_name}: {e}")
        return None


_CACHED_SUMATRA_PATH = None


def find_or_extract_sumatra(custom_path: str = None) -> str:
    """
    Tim duong dan thuc te cua SumatraPDF.exe theo thu tu uu tien.
    """
    global _CACHED_SUMATRA_PATH
    if custom_path and os.path.exists(custom_path) and os.path.getsize(custom_path) > 100000:
        _CACHED_SUMATRA_PATH = custom_path
        return custom_path
    if not custom_path and _CACHED_SUMATRA_PATH and os.path.exists(_CACHED_SUMATRA_PATH):
        return _CACHED_SUMATRA_PATH

    candidates = []

    if getattr(sys, 'frozen', False):
        bundle_dir = getattr(sys, '_MEIPASS', '')
        if bundle_dir:
            candidates.append(os.path.join(bundle_dir, "tools", "SumatraPDF.exe"))
            candidates.append(os.path.join(bundle_dir, "_internal", "tools", "SumatraPDF.exe"))
            candidates.append(os.path.join(bundle_dir, "SumatraPDF.exe"))
        exe_dir = os.path.dirname(sys.executable)
        candidates.append(os.path.join(exe_dir, "tools", "SumatraPDF.exe"))
        candidates.append(os.path.join(exe_dir, "_internal", "tools", "SumatraPDF.exe"))
        candidates.append(os.path.join(exe_dir, "SumatraPDF.exe"))

    base_dir = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
    candidates.append(os.path.join(base_dir, "tools", "SumatraPDF.exe"))
    candidates.append(os.path.join(base_dir, "SumatraPDF.exe"))

    app_data_dir = os.path.join(os.environ.get("LOCALAPPDATA", "C:\\"), "QuanLyInAnTHPT", "tools")
    try:
        os.makedirs(app_data_dir, exist_ok=True)
    except Exception:
        pass
    appdata_sumatra = os.path.join(app_data_dir, "SumatraPDF.exe")
    candidates.append(appdata_sumatra)

    candidates.append(r"C:\Program Files\SumatraPDF\SumatraPDF.exe")
    candidates.append(r"C:\Program Files (x86)\SumatraPDF\SumatraPDF.exe")

    for p in candidates:
        if p and os.path.exists(p) and os.path.getsize(p) > 100000:
            _CACHED_SUMATRA_PATH = p
            return p

    try:
        import urllib.request, zipfile, io, shutil
        url = "https://www.sumatrapdfreader.org/dl/rel/3.5.2/SumatraPDF-3.5.2-64.zip"
        req = urllib.request.Request(url, headers={'User-Agent': 'Mozilla/5.0'})
        with urllib.request.urlopen(req, timeout=15) as resp:
            z = zipfile.ZipFile(io.BytesIO(resp.read()))
            for name in z.namelist():
                if name.lower().endswith(".exe"):
                    with z.open(name) as src, open(appdata_sumatra, "wb") as dst:
                        shutil.copyfileobj(src, dst)
                    _CACHED_SUMATRA_PATH = appdata_sumatra
                    return appdata_sumatra
    except Exception as e:
        logger.warning(f"Khong the tu dong tai SumatraPDF: {e}")

    return candidates[0] if candidates else ""


def execute_sumatra_print(
    sumatra_exe: str,
    printer_name: str,
    pdf_path: str,
    settings_str: str = ""
) -> Dict[str, Any]:
    """
    Goi SumatraPDF chay ngam de in ra may in chi dinh.
    """
    if not sumatra_exe or not os.path.exists(sumatra_exe) or os.path.getsize(sumatra_exe) < 100000:
        sumatra_exe = find_or_extract_sumatra(sumatra_exe)

    if not os.path.exists(pdf_path):
        return {
            "success": False,
            "error": f"Khong tim thay file PDF can in: {pdf_path}"
        }

    if not os.path.exists(sumatra_exe):
        try:
            import win32api
            win32api.ShellExecute(0, "printto", os.path.abspath(pdf_path), f'"{printer_name}"', ".", 0)
            return {
                "success": True,
                "engine": "shell",
                "command": f"ShellExecute printto {printer_name}",
                "message": f"Da gui lenh in truc tiep qua Windows toi may in: {printer_name}"
            }
        except Exception as shell_err:
            return {
                "success": False,
                "error": f"Khong tim thay SumatraPDF.exe va loi goi Windows Shell: {shell_err}"
            }

    cmd = [sumatra_exe, "-print-to", printer_name]
    if settings_str:
        cmd.extend(["-print-settings", settings_str])
    cmd.extend(["-silent", pdf_path])

    logger.info(f"Thuc thi lenh in SumatraPDF: {' '.join(cmd)}")

    try:
        process = subprocess.run(
            cmd,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            timeout=60,
            creationflags=_CREATE_NO_WINDOW
        )
        if process.returncode == 0:
            return {
                "success": True,
                "engine": "sumatra",
                "command": " ".join(cmd),
                "message": f"Da gui thanh cong lenh in (SumatraPDF) toi may in: {printer_name}"
            }
        else:
            if settings_str:
                logger.warning(f"Lenh in voi settings '{settings_str}' gap ma loi {process.returncode}. Thu fallback...")
                fallback_cmd = [sumatra_exe, "-print-to", printer_name, "-silent", pdf_path]
                try:
                    fb_process = subprocess.run(
                        fallback_cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                        text=True, timeout=60, creationflags=_CREATE_NO_WINDOW
                    )
                    if fb_process.returncode == 0:
                        return {
                            "success": True,
                            "engine": "sumatra",
                            "command": " ".join(fallback_cmd),
                            "message": f"Da gui lenh in (che do fallback) toi may in: {printer_name}"
                        }
                except Exception as fb_err:
                    logger.warning(f"Loi goi fallback Sumatra: {fb_err}")

            try:
                import win32api
                win32api.ShellExecute(0, "printto", os.path.abspath(pdf_path), f'"{printer_name}"', ".", 0)
                return {
                    "success": True,
                    "engine": "shell",
                    "command": f"ShellExecute printto {printer_name}",
                    "message": f"Da gui lenh in truc tiep qua Windows Shell toi may in: {printer_name}"
                }
            except Exception as shell_err:
                logger.warning(f"Loi goi ShellExecute: {shell_err}")

            err = process.stderr.strip() or f"SumatraPDF thoat voi ma loi: {process.returncode}"
            return {
                "success": False,
                "command": " ".join(cmd),
                "error": err
            }
    except subprocess.TimeoutExpired:
        return {
            "success": False,
            "command": " ".join(cmd),
            "error": "Qua thoi gian cho xu ly lenh in (Timeout 60s)"
        }
    except Exception as e:
        return {
            "success": False,
            "command": " ".join(cmd),
            "error": f"Loi he thong khi goi may in: {str(e)}"
        }


def print_pdf_document(
    printer_name: str,
    pdf_path: str,
    engine: str = "gdi",
    devmode_bytes: Optional[bytes] = None,
    paper: str = "A4",
    paper_code: int = 0,
    duplex: int = 1,
    color: int = 0,
    copies: int = 1,
    collate: bool = True,
    tray: Any = "auto",
    tray_code: int = 0,
    cover_mode: int = 0,
    cover_tray_code: int = 0,
    media_type: int = 0,
    resolution_dpi: int = 0,
    orientation: str = "auto",
    scale_mode: str = "fit",
    scale_percent: int = 100,
    render_dpi: int = 300,
    doc_title: str = "QuanLyInAn",
    sumatra_exe: str = "",
    is_cancelled: Optional[Callable[[], bool]] = None,
    on_page_progress: Optional[Callable[[int, int], None]] = None,
) -> Dict[str, Any]:
    """
    Bo dieu phoi in thong nhat ho tro ca Windows GDI (DEVMODE day du + Finisher/Stapler)
    va SumatraPDF, xu ly dong nhat ca in bia rieng (cover_mode 1, 2, 3).
    """
    if not printer_name:
        return {"success": False, "error": "Chưa chọn máy in."}
    if not pdf_path or not os.path.exists(pdf_path):
        return {"success": False, "error": f"Không tìm thấy file PDF: {pdf_path}"}

    caps = get_printer_capabilities(printer_name)
    resolved_paper_code = int(paper_code or 0)
    if not resolved_paper_code:
        norm_p = normalize_paper_name(paper)
        for p in caps.get("papers", []):
            if p["canonical"].upper() == norm_p.upper():
                resolved_paper_code = int(p["code"])
                break
        if not resolved_paper_code:
            resolved_paper_code = {"A3": 8, "A4": 9, "A5": 11, "LETTER": 1, "LEGAL": 5, "B4": 12, "B5": 13}.get(norm_p.upper(), 9)

    resolved_tray_code = int(tray_code or 0) or (get_printer_tray_code(printer_name, tray) or 0)
    resolved_cover_tray = int(cover_tray_code or 0) or (get_printer_tray_code(printer_name, "tray2") or 0)

    # cover_mode == 3: Toan bo tai lieu lay tu khay bia (Tray 2)
    if cover_mode == 3 and resolved_cover_tray > 0:
        resolved_tray_code = resolved_cover_tray

    def _run_single(target_pdf: str, target_duplex: int, target_tray_code: int, sub_title: str) -> Dict[str, Any]:
        if engine == "gdi":
            overrides: Dict[str, Any] = {
                "paper_code": resolved_paper_code,
                "duplex": target_duplex,
                "color": color,
                "copies": copies,
                "collate": collate,
            }
            if target_tray_code > 0:
                overrides["tray_code"] = target_tray_code
            if media_type and int(media_type) > 0:
                overrides["media_type"] = int(media_type)
            if resolution_dpi and int(resolution_dpi) > 0:
                overrides["resolution_dpi"] = int(resolution_dpi)
            if orientation in ("portrait", "landscape"):
                overrides["orientation"] = orientation

            res = print_pdf_via_gdi(
                printer_name=printer_name,
                pdf_path=target_pdf,
                devmode_bytes=devmode_bytes,
                overrides=overrides,
                doc_title=sub_title,
                scale_mode=scale_mode,
                scale_percent=scale_percent,
                orientation_mode=orientation,
                render_dpi=render_dpi,
                copies=copies,
                collate=collate,
                is_cancelled=is_cancelled,
                on_page_progress=on_page_progress,
            )
            return res
        else:
            sum_scale = "fit"
            if scale_mode == "shrink":
                sum_scale = "shrink"
            elif scale_mode in ("actual", "custom"):
                sum_scale = "noscale"
            s_str = build_sumatra_print_settings(
                copies=copies,
                duplex=target_duplex,
                color=color,
                paper=paper,
                collate=collate,
                bin_name_or_code=target_tray_code if target_tray_code > 0 else None,
                fit=(scale_mode == "fit"),
                scale_mode=sum_scale,
                orientation=orientation if orientation in ("portrait", "landscape") else None
            )
            return execute_sumatra_print(sumatra_exe, printer_name, target_pdf, s_str)

    # Tach bia rieng (cover_mode 1: bia truoc, cover_mode 2: bia truoc & sau)
    if cover_mode in (1, 2):
        cov_p = os.path.splitext(pdf_path)[0] + "_cover.pdf"
        bod_p = os.path.splitext(pdf_path)[0] + "_body.pdf"
        c_pdf, b_pdf = split_cover_and_body_pdf(pdf_path, cov_p, bod_p, cover_mode=cover_mode)

        res_cov = {"success": True}
        if c_pdf and os.path.exists(c_pdf):
            cov_dup = 0 if cover_mode in (1, 2) else duplex
            res_cov = _run_single(c_pdf, cov_dup, resolved_cover_tray, f"{doc_title} [Bia]")
            if not res_cov.get("success"):
                return res_cov

        if b_pdf and os.path.exists(b_pdf):
            res_body = _run_single(b_pdf, duplex, resolved_tray_code, f"{doc_title} [Ruot]")
            if res_body.get("success") and res_cov.get("success"):
                res_body["message"] = f"Đã in bìa (Khay {resolved_cover_tray or 'Bìa'}) + ruột thành công tới '{printer_name}'."
            return res_body
        return res_cov

    return _run_single(pdf_path, duplex, resolved_tray_code, doc_title)


def open_windows_print_dialog(
    file_path: str,
    pdf_path: str = None,
    printer_name: str = None,
    prefer_original_app: bool = False,
    settings_str: str = ""
) -> Dict[str, Any]:
    """Mo hop thoai in (Print Dialog) qua SumatraPDF -print-dialog"""
    abs_orig = os.path.abspath(file_path) if file_path and os.path.exists(file_path) else None
    abs_pdf = os.path.abspath(pdf_path) if pdf_path and os.path.exists(pdf_path) else None
    ext = os.path.splitext(file_path)[1].lower() if file_path else ""

    target_pdf = abs_pdf or (abs_orig if ext == ".pdf" else None)
    if not target_pdf or not os.path.exists(target_pdf):
        return {
            "success": False,
            "error": "Không tìm thấy file PDF hợp lệ để mở cửa sổ in."
        }

    sumatra_exe = find_or_extract_sumatra()
    if not sumatra_exe or not os.path.exists(sumatra_exe):
        return {
            "success": False,
            "error": "Không tìm thấy công cụ SumatraPDF.exe để mở cửa sổ in."
        }

    cmd = [sumatra_exe, "-print-dialog"]
    if settings_str:
        cmd.extend(["-print-settings", settings_str])
    cmd.append(target_pdf)

    try:
        logger.info(f"Mo hop thoai in Windows qua SumatraPDF: {' '.join(cmd)}")
        proc = subprocess.Popen(cmd)

        time.sleep(0.3)
        try:
            import win32gui
            import win32process
            import win32con

            def _bring_to_front(hwnd, _):
                if win32gui.IsWindowVisible(hwnd):
                    _, pid = win32process.GetWindowThreadProcessId(hwnd)
                    if pid == proc.pid:
                        win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
                        win32gui.SetForegroundWindow(hwnd)
                        win32gui.BringWindowToTop(hwnd)
                return True

            win32gui.EnumWindows(_bring_to_front, None)
        except Exception:
            pass

        ret = proc.wait(timeout=300)
        if ret == 0:
            return {
                "success": True,
                "command": " ".join(cmd),
                "message": "Đã gửi lệnh in từ cửa sổ Windows Print Dialog thành công."
            }
        else:
            return {
                "success": False,
                "cancelled": True,
                "error": "Người dùng đã đóng hoặc hủy in trong cửa sổ in Windows."
            }
    except subprocess.TimeoutExpired:
        try:
            proc.kill()
        except Exception:
            pass
        return {
            "success": False,
            "cancelled": True,
            "error": "Hết thời gian chờ thao tác trên cửa sổ in Windows (quá 5 phút)."
        }
    except Exception as sum_err:
        logger.warning(f"Loi goi SumatraPDF -print-dialog: {sum_err}")
        return {
            "success": False,
            "error": f"Lỗi mở cửa sổ in Windows: {sum_err}"
        }


def _resolve_vn_font_path() -> Optional[str]:
    win_fonts = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")
    for fname in ("segoeui.ttf", "arial.ttf", "tahoma.ttf"):
        p = os.path.join(win_fonts, fname)
        if os.path.exists(p):
            return p
    return None


def create_sample_test_pdf(output_pdf_path: str, test_title: str = "BẢN IN THỬ NGHIỆM") -> str:
    """
    Tao mot file PDF 2 trang voi font Unicode tieng Viet ro rang de in thu nghiem.
    """
    out_dir = os.path.dirname(os.path.abspath(output_pdf_path))
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

    doc = pymupdf.open()
    font_path = _resolve_vn_font_path()
    fname = "vnfont" if font_path else "helv"

    page1 = doc.new_page(width=595, height=842)
    if font_path:
        page1.insert_font(fontname="vnfont", fontfile=font_path)
    rect1 = pymupdf.Rect(50, 50, 545, 792)

    page1.draw_rect(rect1, color=(0.1, 0.3, 0.7), width=2)
    page1.insert_text(pymupdf.Point(70, 100), "HỆ THỐNG QUẢN LÝ IN ẤN TRƯỜNG THPT", fontsize=17, fontname=fname, color=(0.1, 0.3, 0.7))
    page1.insert_text(pymupdf.Point(70, 130), f"TRANG 1 (MẶT TRƯỚC) - {test_title}", fontsize=13, fontname=fname, color=(0.8, 0.1, 0.1))
    page1.insert_text(pymupdf.Point(70, 170), "Mục tiêu kiểm tra:", fontsize=12, fontname=fname)
    page1.insert_text(pymupdf.Point(90, 200), "1. Khổ giấy & Co giãn (A4 / A3 / A5)", fontsize=11, fontname=fname)
    page1.insert_text(pymupdf.Point(90, 225), "2. In 2 mặt tự động (Trang 2 phải nằm ở mặt sau)", fontsize=11, fontname=fname)
    page1.insert_text(pymupdf.Point(90, 250), "3. Màu sắc (Nếu chọn Đen trắng, các ô màu sẽ ra sắc xám)", fontsize=11, fontname=fname)

    colors = [
        ("ĐỎ", (0.9, 0.1, 0.1), 70),
        ("LỤC", (0.1, 0.7, 0.1), 160),
        ("LAM", (0.1, 0.2, 0.8), 250),
        ("VÀNG", (0.9, 0.8, 0.1), 340),
        ("ĐEN", (0.1, 0.1, 0.1), 430),
    ]
    for label, col, x in colors:
        page1.draw_rect(pymupdf.Rect(x, 280, x + 70, 340), color=col, fill=col)
        page1.insert_text(pymupdf.Point(x + 15, 360), label, fontsize=10, fontname=fname)

    page1.insert_text(pymupdf.Point(70, 420), "=== ĐÂY LÀ TRANG SỐ 1 (MẶT TRƯỚC) ===", fontsize=13, fontname=fname, color=(0.2, 0.2, 0.2))

    page2 = doc.new_page(width=595, height=842)
    if font_path:
        page2.insert_font(fontname="vnfont", fontfile=font_path)
    rect2 = pymupdf.Rect(50, 50, 545, 792)
    page2.draw_rect(rect2, color=(0.7, 0.3, 0.1), width=2)
    page2.insert_text(pymupdf.Point(70, 100), "HỆ THỐNG QUẢN LÝ IN ẤN TRƯỜNG THPT", fontsize=17, fontname=fname, color=(0.7, 0.3, 0.1))
    page2.insert_text(pymupdf.Point(70, 130), "TRANG 2 (MẶT SAU - KIỂM TRA DUPLEX & GHIM)", fontsize=13, fontname=fname, color=(0.1, 0.5, 0.1))

    page2.insert_text(pymupdf.Point(70, 200), "Kiểm tra hướng lật giấy:", fontsize=12, fontname=fname)
    page2.insert_text(pymupdf.Point(90, 230), "- Lật cạnh dài: Chiều chữ trang 2 cùng chiều trang 1 khi lật ngang.", fontsize=11, fontname=fname)
    page2.insert_text(pymupdf.Point(90, 260), "- Lật cạnh ngắn: Dùng cho tài liệu in ngang hoặc sách Booklet.", fontsize=11, fontname=fname)

    page2.insert_text(pymupdf.Point(70, 350), "=== ĐÂY LÀ TRANG SỐ 2 (MẶT SAU) ===", fontsize=13, fontname=fname, color=(0.2, 0.2, 0.2))

    doc.save(output_pdf_path)
    doc.close()
    return output_pdf_path


def open_printer_preferences_dialog(printer_name: str, parent_hwnd: int = 0) -> bool:
    """Mo bang tuy chon driver may in goc"""
    if not printer_name:
        return False
    try:
        subprocess.Popen(["rundll32.exe", "printui.dll,PrintUIEntry", "/e", "/n", printer_name])
        return True
    except Exception as e:
        logger.error(f"Loi goi PrintUIEntry cho {printer_name}: {e}")
        return False


def open_printer_device_settings_dialog(printer_name: str) -> bool:
    """Mo bang thuoc tinh phan cung may in (Printer Properties)"""
    if not printer_name:
        return False
    try:
        subprocess.Popen(["rundll32.exe", "printui.dll,PrintUIEntry", "/p", "/n", printer_name])
        return True
    except Exception as e:
        logger.error(f"Loi goi PrintUIEntry /p cho {printer_name}: {e}")
        return False


# ==============================================================================
# NATIVE WINDOWS PRINT DIALOG (PrintDlgW) WITH FULL DEVMODE SUPPORT
# ==============================================================================
class PRINTDLGW(ctypes.Structure):
    _fields_ = [
        ("lStructSize", wintypes.DWORD),
        ("hwndOwner", wintypes.HWND),
        ("hDevMode", wintypes.HGLOBAL),
        ("hDevNames", wintypes.HGLOBAL),
        ("hDC", wintypes.HDC),
        ("Flags", wintypes.DWORD),
        ("nFromPage", wintypes.WORD),
        ("nToPage", wintypes.WORD),
        ("nMinPage", wintypes.WORD),
        ("nMaxPage", wintypes.WORD),
        ("nCopies", wintypes.WORD),
        ("hInstance", wintypes.HINSTANCE),
        ("lCustData", wintypes.LPARAM),
        ("lpfnPrintHook", wintypes.LPVOID),
        ("lpfnSetupHook", wintypes.LPVOID),
        ("lpPrintTemplateName", wintypes.LPCWSTR),
        ("lpSetupTemplateName", wintypes.LPCWSTR),
        ("hPrintTemplate", wintypes.HGLOBAL),
        ("hSetupTemplate", wintypes.HGLOBAL),
    ]


class DEVNAMES(ctypes.Structure):
    _fields_ = [
        ("wDriverOffset", wintypes.WORD),
        ("wDeviceOffset", wintypes.WORD),
        ("wOutputOffset", wintypes.WORD),
        ("wDefault", wintypes.WORD),
    ]


def _setup_kernel32_comdlg32():
    kernel32 = ctypes.windll.kernel32
    kernel32.GlobalAlloc.argtypes = [wintypes.UINT, ctypes.c_size_t]
    kernel32.GlobalAlloc.restype = wintypes.HGLOBAL
    kernel32.GlobalLock.argtypes = [wintypes.HGLOBAL]
    kernel32.GlobalLock.restype = ctypes.c_void_p
    kernel32.GlobalUnlock.argtypes = [wintypes.HGLOBAL]
    kernel32.GlobalUnlock.restype = wintypes.BOOL
    kernel32.GlobalSize.argtypes = [wintypes.HGLOBAL]
    kernel32.GlobalSize.restype = ctypes.c_size_t
    kernel32.GlobalFree.argtypes = [wintypes.HGLOBAL]
    kernel32.GlobalFree.restype = wintypes.HGLOBAL

    comdlg32 = ctypes.windll.comdlg32
    comdlg32.PrintDlgW.argtypes = [ctypes.POINTER(PRINTDLGW)]
    comdlg32.PrintDlgW.restype = wintypes.BOOL
    return kernel32, comdlg32


def _make_native_devnames(device: str, driver: str = "winspool", output: str = ""):
    kernel32, _ = _setup_kernel32_comdlg32()
    hdr_size = ctypes.sizeof(DEVNAMES)
    w_hdr = hdr_size // 2
    w_drv = w_hdr
    w_dev = w_drv + len(driver) + 1
    w_out = w_dev + len(device) + 1
    total_chars = w_out + len(output) + 1

    size = total_chars * 2
    hMem = kernel32.GlobalAlloc(0x0002, size)
    if not hMem:
        return 0
    p = kernel32.GlobalLock(hMem)
    if not p:
        return 0
    dn = DEVNAMES.from_address(p)
    dn.wDriverOffset = w_drv
    dn.wDeviceOffset = w_dev
    dn.wOutputOffset = w_out
    dn.wDefault = 0

    ctypes.memmove(p + w_drv * 2, ctypes.c_wchar_p(driver), (len(driver) + 1) * 2)
    ctypes.memmove(p + w_dev * 2, ctypes.c_wchar_p(device), (len(device) + 1) * 2)
    ctypes.memmove(p + w_out * 2, ctypes.c_wchar_p(output), (len(output) + 1) * 2)
    kernel32.GlobalUnlock(hMem)
    return hMem


def _make_native_devmode_full(
    printer_name: str,
    copies: int = 1,
    duplex: int = 1,
    color: int = 0,
    paper: str = "A4",
    base_devmode_bytes: Optional[bytes] = None
):
    kernel32, _ = _setup_kernel32_comdlg32()
    dm_bytes = apply_devmode_settings(
        printer_name=printer_name,
        duplex=duplex,
        color=color,
        paper=paper,
        base_devmode_bytes=base_devmode_bytes
    )
    if dm_bytes:
        dm_bytes = update_devmode_bytes(printer_name, dm_bytes, {"copies": max(1, copies)}) or dm_bytes
    if not dm_bytes:
        return 0

    hMem = kernel32.GlobalAlloc(0x0002, len(dm_bytes))
    if not hMem:
        return 0
    p = kernel32.GlobalLock(hMem)
    if not p:
        kernel32.GlobalFree(hMem)
        return 0
    ctypes.memmove(p, dm_bytes, len(dm_bytes))
    kernel32.GlobalUnlock(hMem)
    return hMem


def show_native_windows_print_dialog(
    parent_hwnd: int = 0,
    current_printer: str = None,
    current_copies: int = 1,
    current_duplex: int = 1,
    current_color: int = 0,
    current_paper: str = "A4",
    total_pages: int = 1,
    current_devmode_bytes: Optional[bytes] = None
) -> Optional[Dict[str, Any]]:
    """
    Mo hop thoai in goc (Native Windows Print Dialog - PrintDlgW) voi FULL DEVMODE (ca dmDriverExtra).
    Tra ve day du thong so va devmode_bytes sau khi nguoi dung bam Print.
    """
    kernel32, comdlg32 = _setup_kernel32_comdlg32()

    pd = PRINTDLGW()
    pd.lStructSize = ctypes.sizeof(PRINTDLGW)
    pd.hwndOwner = parent_hwnd or 0
    # PD_ALLPAGES | PD_USEDEVMODECOPIESANDCOLLATE | PD_HIDEPRINTTOFILE | PD_NOSELECTION
    pd.Flags = 0x00000000 | 0x00040000 | 0x00100000 | 0x00000004
    pd.nMinPage = 1
    pd.nMaxPage = max(1, total_pages)
    pd.nFromPage = 1
    pd.nToPage = max(1, total_pages)
    pd.nCopies = max(1, current_copies)

    if current_printer:
        pd.hDevNames = _make_native_devnames(current_printer)
        pd.hDevMode = _make_native_devmode_full(
            current_printer, current_copies, current_duplex, current_color, current_paper,
            base_devmode_bytes=current_devmode_bytes
        )

    ret = comdlg32.PrintDlgW(ctypes.byref(pd))
    if not ret:
        if pd.hDevNames:
            kernel32.GlobalFree(pd.hDevNames)
        if pd.hDevMode:
            kernel32.GlobalFree(pd.hDevMode)
        return None

    chosen_printer = current_printer or ""
    if pd.hDevNames:
        pNames = kernel32.GlobalLock(pd.hDevNames)
        if pNames:
            dn = DEVNAMES.from_address(pNames)
            chosen_printer = ctypes.wstring_at(pNames + dn.wDeviceOffset * 2)
            kernel32.GlobalUnlock(pd.hDevNames)

    caps = get_printer_capabilities(chosen_printer) if chosen_printer else {}
    devmode_bytes_out = None
    chosen_copies = max(1, int(pd.nCopies or 1))
    parsed: Dict[str, Any] = {}

    if pd.hDevMode:
        pMode = kernel32.GlobalLock(pd.hDevMode)
        if pMode:
            dm_head = DEVMODEW.from_address(pMode)
            expected_size = int(dm_head.dmSize) + int(dm_head.dmDriverExtra)
            alloc_size = int(kernel32.GlobalSize(pd.hDevMode))
            copy_size = min(expected_size, alloc_size) if expected_size > 0 else alloc_size
            if copy_size >= ctypes.sizeof(DEVMODEW):
                devmode_bytes_out = ctypes.string_at(pMode, copy_size)
                parsed = parse_devmode_bytes(devmode_bytes_out, caps)
                if parsed.get("copies"):
                    chosen_copies = int(parsed["copies"])
            kernel32.GlobalUnlock(pd.hDevMode)

    result: Dict[str, Any] = {
        "printer_name": chosen_printer,
        "copies": chosen_copies,
        "duplex": parsed.get("duplex", current_duplex),
        "color": parsed.get("color", current_color),
        "paper": parsed.get("canonical_paper", current_paper),
        "paper_name": parsed.get("paper_name", current_paper),
        "paper_code": parsed.get("paper_code", 0),
        "tray_code": parsed.get("tray_code", 0),
        "bin_name": parsed.get("bin_name", ""),
        "media_type": parsed.get("media_type", 0),
        "media_type_name": parsed.get("media_type_name", ""),
        "resolution_dpi": parsed.get("resolution_dpi", 0),
        "orientation": parsed.get("orientation", "auto"),
        "collate": parsed.get("collate", True),
        "devmode_bytes": devmode_bytes_out,
        "devmode_b64": serialize_devmode(devmode_bytes_out),
        "driver_summary": format_driver_summary(chosen_printer, devmode_bytes_out, caps) if devmode_bytes_out else "",
    }

    if pd.Flags & 0x00000002:  # PD_PAGENUMS
        from_p = max(1, int(pd.nFromPage))
        to_p = min(max(1, total_pages), int(pd.nToPage))
        result["page_range"] = f"{from_p}-{to_p}"
    else:
        result["page_range"] = ""

    if pd.hDevNames:
        kernel32.GlobalFree(pd.hDevNames)
    if pd.hDevMode:
        kernel32.GlobalFree(pd.hDevMode)

    return result
