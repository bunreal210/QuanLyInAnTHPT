import hashlib
import os
import sys
import subprocess
import logging
import time
from typing import Tuple, List, Optional
from PIL import Image, ImageOps
import pymupdf  # PyMuPDF

import tempfile

logger = logging.getLogger("print_manager.converter")
_CREATE_NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000)

TEMP_PDF_DIR = os.path.join(tempfile.gettempdir(), "QuanLyInAn", "temp_pdf")
try:
    os.makedirs(TEMP_PDF_DIR, exist_ok=True)
except Exception:
    pass


def build_temp_pdf_path(input_path: str) -> str:
    """Tao ten file PDF tam on dinh dua tren duong dan, thoi gian sua va kich thuoc file goc"""
    abs_p = os.path.abspath(input_path)
    base_name = os.path.splitext(os.path.basename(abs_p))[0]
    try:
        st = os.stat(abs_p)
        sig = f"{abs_p}|{st.st_mtime_ns}|{st.st_size}"
    except Exception:
        sig = abs_p
    digest = hashlib.md5(sig.encode("utf-8", errors="ignore")).hexdigest()[:12]
    return os.path.join(TEMP_PDF_DIR, f"{base_name}_{digest}.pdf")

def clean_old_temp_files(max_age_hours: int = 12):
    """Tu dong don dep cac file rac tam thoi cu de giai phong dung luong o dia cho may yeu"""
    try:
        if not os.path.exists(TEMP_PDF_DIR):
            return
        now = time.time()
        for f in os.listdir(TEMP_PDF_DIR):
            fpath = os.path.join(TEMP_PDF_DIR, f)
            if os.path.isfile(fpath):
                if now - os.path.getmtime(fpath) > max_age_hours * 3600:
                    try:
                        os.remove(fpath)
                    except Exception:
                        pass
    except Exception as e:
        logger.warning(f"Loi don dep file temp: {e}")

# Tim kiem duong dan LibreOffice neu co tren may
def find_libreoffice_path() -> Optional[str]:
    possible_paths = [
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ]
    for p in possible_paths:
        if os.path.exists(p):
            return p
    return None

def convert_word_to_pdf_com(input_path: str, output_pdf_path: str) -> bool:
    """Chuyen doi Word (.doc, .docx) sang PDF bang Microsoft Office COM"""
    import win32com.client
    import pythoncom

    pythoncom.CoInitialize()
    word = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        # Vo hieu hoa macro tu file la (bao ve khoi ma doc USB)
        # msoAutomationSecurityForceDisable = 3
        try:
            word.AutomationSecurity = 3
        except Exception:
            pass

        doc = word.Documents.Open(os.path.abspath(input_path), ReadOnly=True)
        # wdExportFormatPDF = 17
        doc.ExportAsFixedFormat(
            OutputFileName=os.path.abspath(output_pdf_path),
            ExportFormat=17,
            OpenAfterExport=False,
            OptimizeFor=0  # wdExportOptimizeForPrint = 0
        )
        doc.Close(SaveChanges=False)
        return True
    except Exception as e:
        logger.error(f"Loi chuyen Word qua COM: {e}")
        return False
    finally:
        if word:
            try:
                word.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()

def convert_excel_to_pdf_com(input_path: str, output_pdf_path: str) -> bool:
    """Chuyen doi Excel (.xls, .xlsx) sang PDF bang Microsoft Office COM"""
    import win32com.client
    import pythoncom

    pythoncom.CoInitialize()
    excel = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        try:
            excel.AutomationSecurity = 3
        except Exception:
            pass

        wb = excel.Workbooks.Open(os.path.abspath(input_path), ReadOnly=True)
        # xlTypePDF = 0
        wb.ExportAsFixedFormat(0, os.path.abspath(output_pdf_path))
        wb.Close(SaveChanges=False)
        return True
    except Exception as e:
        logger.error(f"Loi chuyen Excel qua COM: {e}")
        return False
    finally:
        if excel:
            try:
                excel.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()

def convert_powerpoint_to_pdf_com(input_path: str, output_pdf_path: str) -> bool:
    """Chuyen doi PowerPoint (.ppt, .pptx) sang PDF bang Microsoft Office COM"""
    import win32com.client
    import pythoncom

    pythoncom.CoInitialize()
    powerpoint = None
    try:
        powerpoint = win32com.client.DispatchEx("PowerPoint.Application")
        # With PowerPoint, setting AutomationSecurity must be done carefully
        presentation = powerpoint.Presentations.Open(
            os.path.abspath(input_path),
            ReadOnly=True,
            Untitled=False,
            WithWindow=False
        )
        # ppFixedFormatTypePDF = 2
        presentation.ExportAsFixedFormat(
            Path=os.path.abspath(output_pdf_path),
            FixedFormatType=2,
            PrintRange=None
        )
        presentation.Close()
        return True
    except Exception as e:
        logger.error(f"Loi chuyen PowerPoint qua COM: {e}")
        return False
    finally:
        if powerpoint:
            try:
                powerpoint.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()

def convert_office_via_libreoffice(input_path: str, output_pdf_path: str, soffice_path: str = None) -> bool:
    """Phuong an du phong: Chuyen doi Office sang PDF qua LibreOffice Headless"""
    if not soffice_path:
        soffice_path = find_libreoffice_path()

    if not soffice_path or not os.path.exists(soffice_path):
        return False

    out_dir = os.path.dirname(output_pdf_path)
    cmd = [
        soffice_path,
        "--headless",
        "--convert-to", "pdf",
        "--outdir", out_dir,
        os.path.abspath(input_path)
    ]
    try:
        res = subprocess.run(cmd, capture_output=True, timeout=60, creationflags=_CREATE_NO_WINDOW)
        # Libreoffice se dat ten file giong file goc nhung duoi .pdf
        base_name = os.path.splitext(os.path.basename(input_path))[0] + ".pdf"
        generated_pdf = os.path.join(out_dir, base_name)
        if os.path.exists(generated_pdf):
            if generated_pdf != output_pdf_path:
                if os.path.exists(output_pdf_path):
                    os.remove(output_pdf_path)
                os.rename(generated_pdf, output_pdf_path)
            return True
        return False
    except Exception as e:
        logger.error(f"Loi chuyen LibreOffice: {e}")
        return False

def convert_image_to_pdf(input_path: str, output_pdf_path: str, paper: str = "A4") -> bool:
    """Chuyen doi anh (.jpg, .png, .bmp, .tiff) sang PDF chuan kho giay, tu dong xoay EXIF & huong anh"""
    try:
        from app.services.booklet import PAPER_DIMENSIONS
        from app.db.models import normalize_paper_name

        paper_key = normalize_paper_name(paper).upper()
        base_w, base_h = PAPER_DIMENSIONS.get(paper_key, (595.0, 842.0))

        with Image.open(input_path) as raw_img:
            img = ImageOps.exif_transpose(raw_img)
            img_w, img_h = img.size
            is_landscape = img_w > img_h
            page_w = base_h if is_landscape else base_w
            page_h = base_w if is_landscape else base_h

            # Neu anh da duoc exif_transpose xoay hoac anh dinh dang la, luu tam dang RGB de PyMuPDF chen chinh xac
            temp_img_path = None
            if img is not raw_img or img.mode not in ("RGB", "RGBA", "L"):
                rgb_img = img.convert("RGB")
                temp_img_path = output_pdf_path + ".img_tmp.jpg"
                rgb_img.save(temp_img_path, format="JPEG", quality=95)

        doc = pymupdf.open()
        page = doc.new_page(width=page_w, height=page_h)

        margin = 16
        max_w = page_w - (2 * margin)
        max_h = page_h - (2 * margin)

        ratio = min(max_w / max(1, img_w), max_h / max(1, img_h))
        target_w = img_w * ratio
        target_h = img_h * ratio

        x0 = margin + (max_w - target_w) / 2
        y0 = margin + (max_h - target_h) / 2
        rect = pymupdf.Rect(x0, y0, x0 + target_w, y0 + target_h)

        page.insert_image(rect, filename=temp_img_path or input_path)
        out_dir = os.path.dirname(os.path.abspath(output_pdf_path))
        if out_dir:
            os.makedirs(out_dir, exist_ok=True)
        doc.save(output_pdf_path)
        doc.close()

        if temp_img_path and os.path.exists(temp_img_path):
            try:
                os.remove(temp_img_path)
            except Exception:
                pass
        return True
    except Exception as e:
        logger.error(f"Loi chuyen anh sang PDF: {e}")
        return False

def convert_to_pdf(input_path: str, custom_output_path: str = None) -> Tuple[bool, str, str]:
    """
    Ham tong hop chuyen doi bat ky dinh dang nao sang PDF.
    Tra ve: (ThanhCong, DuongDanPDF, ThongBaoLoi)
    """
    if not os.path.exists(input_path):
        return False, "", "File không tồn tại hoặc đã bị xóa."

    ext = os.path.splitext(input_path)[1].lower()
    if not custom_output_path:
        out_pdf = build_temp_pdf_path(input_path)
    else:
        out_pdf = custom_output_path

    # Neu da la file PDF
    if ext == ".pdf":
        return True, input_path, ""

    # Dinh dang anh
    if ext in [".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff", ".webp"]:
        success = convert_image_to_pdf(input_path, out_pdf)
        if success:
            return True, out_pdf, ""
        return False, "", "Không thể chuyển đổi file ảnh sang PDF."

    # Dinh dang Word
    if ext in [".doc", ".docx"]:
        success = convert_word_to_pdf_com(input_path, out_pdf)
        if not success:
            logger.info("Chuyen thu sang LibreOffice...")
            success = convert_office_via_libreoffice(input_path, out_pdf)
        if success:
            return True, out_pdf, ""
        return False, "", "Không thể chuyển file Word sang PDF. Vui lòng kiểm tra xem máy có cài Microsoft Office hoặc LibreOffice không."

    # Dinh dang Excel
    if ext in [".xls", ".xlsx"]:
        success = convert_excel_to_pdf_com(input_path, out_pdf)
        if not success:
            success = convert_office_via_libreoffice(input_path, out_pdf)
        if success:
            return True, out_pdf, ""
        return False, "", "Không thể chuyển file Excel sang PDF."

    # Dinh dang PowerPoint
    if ext in [".ppt", ".pptx"]:
        success = convert_powerpoint_to_pdf_com(input_path, out_pdf)
        if not success:
            success = convert_office_via_libreoffice(input_path, out_pdf)
        if success:
            return True, out_pdf, ""
        return False, "", "Không thể chuyển file PowerPoint sang PDF."

    return False, "", f"Định dạng file '{ext}' chưa được hỗ trợ."

def count_pages(pdf_path: str) -> int:
    """Dem tong so trang cua file PDF"""
    try:
        doc = pymupdf.open(pdf_path)
        count = len(doc)
        doc.close()
        return count
    except Exception as e:
        logger.error(f"Loi dem trang PDF: {e}")
        return 1

def render_page_thumbnail(pdf_path: str, page_number_1based: int = 1, output_png_path: str = None, dpi: int = 120) -> Optional[str]:
    """Render 1 trang PDF thanh anh PNG de hien thi xem truoc tren giao dien"""
    try:
        doc = pymupdf.open(pdf_path)
        if page_number_1based < 1 or page_number_1based > len(doc):
            page_number_1based = 1
        page = doc[page_number_1based - 1]
        pix = page.get_pixmap(dpi=dpi)

        if not output_png_path:
            output_png_path = os.path.join(TEMP_PDF_DIR, f"preview_{page_number_1based}_{abs(hash(pdf_path)) % 1000000}_{dpi}.png")

        pix.save(output_png_path)
        doc.close()
        return output_png_path
    except Exception as e:
        logger.error(f"Loi render preview PDF: {e}")
        return None

def render_page_pixmap_data(pdf_path: str, page_number_1based: int = 1, dpi: int = 120) -> Optional[tuple]:
    """
    Render 1 trang PDF truc tiep tra ve (samples_bytes, width, height, stride, alpha) trong RAM.
    Hoan toan khong ghi file xuong o dia, giup toc do xem truoc sieu toc va muot ma.
    """
    try:
        doc = pymupdf.open(pdf_path)
        if page_number_1based < 1 or page_number_1based > len(doc):
            page_number_1based = 1
        page = doc[page_number_1based - 1]
        pix = page.get_pixmap(dpi=dpi)
        samples = bytes(pix.samples)
        w, h, s, a = pix.width, pix.height, pix.stride, pix.alpha
        doc.close()
        return (samples, w, h, s, a)
    except Exception as e:
        logger.error(f"Loi render preview PDF data: {e}")
        return None

class WordBatchConverter:
    """Giu phien lam viec Word COM mo san de chuyen doi nhieu file Word cuc nhanh, khong bat tat Word lien tuc"""
    def __init__(self):
        self.word = None
        self._pythoncom = None

    def __enter__(self):
        try:
            import win32com.client
            import pythoncom
            self._pythoncom = pythoncom
            self._pythoncom.CoInitialize()
            self.word = win32com.client.DispatchEx("Word.Application")
            self.word.Visible = False
            self.word.DisplayAlerts = 0
            try:
                self.word.AutomationSecurity = 3
            except Exception:
                pass
        except Exception as e:
            logger.warning(f"Khong the khoi dong phien Word COM: {e}")
            self.word = None
        return self

    def convert(self, input_path: str, output_pdf_path: str) -> bool:
        if not self.word:
            return convert_word_to_pdf_com(input_path, output_pdf_path)
        try:
            doc = self.word.Documents.Open(os.path.abspath(input_path), ReadOnly=True)
            doc.ExportAsFixedFormat(
                OutputFileName=os.path.abspath(output_pdf_path),
                ExportFormat=17,
                OpenAfterExport=False,
                OptimizeFor=0
            )
            doc.Close(SaveChanges=False)
            return True
        except Exception as e:
            logger.error(f"Loi chuyen Word trong batch session: {e}")
            # Fallback sang convert don le hoac LibreOffice
            if convert_office_via_libreoffice(input_path, output_pdf_path):
                return True
            return False

    def __exit__(self, exc_type, exc_val, exc_tb):
        if self.word:
            try:
                self.word.Quit()
            except Exception:
                pass
            self.word = None
        if self._pythoncom:
            try:
                self._pythoncom.CoUninitialize()
            except Exception:
                pass

class ExcelBatchConverter:
    """Giu phien lam viec Excel COM mo san de chuyen doi nhieu file Excel lien tiep"""
    def __init__(self):
        self.excel = None
        self._pythoncom = None

    def __enter__(self):
        try:
            import win32com.client
            import pythoncom
            self._pythoncom = pythoncom
            self._pythoncom.CoInitialize()
            self.excel = win32com.client.DispatchEx("Excel.Application")
            self.excel.Visible = False
            self.excel.DisplayAlerts = False
            try:
                self.excel.AutomationSecurity = 3
            except Exception:
                pass
        except Exception as e:
            logger.warning(f"Khong the khoi dong phien Excel COM: {e}")
            self.excel = None
        return self

    def convert(self, input_path: str, output_pdf_path: str) -> bool:
        if not self.excel:
            return convert_excel_to_pdf_com(input_path, output_pdf_path)
        try:
            wb = self.excel.Workbooks.Open(os.path.abspath(input_path), ReadOnly=True)
            wb.ExportAsFixedFormat(0, os.path.abspath(output_pdf_path))
            wb.Close(SaveChanges=False)
            return True
        except Exception as e:
            logger.error(f"Loi chuyen Excel trong batch session: {e}")
            if convert_office_via_libreoffice(input_path, output_pdf_path):
                return True
            return False

    def __exit__(self, exc_type, exc_val, exc_tb):
        if self.excel:
            try:
                self.excel.Quit()
            except Exception:
                pass
            self.excel = None
        if self._pythoncom:
            try:
                self._pythoncom.CoUninitialize()
            except Exception:
                pass

def parse_page_ranges_strict(range_str: str, total_pages: int) -> Tuple[List[int], Optional[str]]:
    """
    Phan tich cu phap khoang trang in co kiem tra loi chat che.
    Tra ve (danh_sach_trang_1based, thong_bao_loi_hoac_None).
    """
    if total_pages <= 0:
        total_pages = 1
    if not range_str or not range_str.strip():
        return list(range(1, total_pages + 1)), None

    selected_pages = set()
    parts = range_str.replace(";", ",").split(",")
    for raw_part in parts:
        part = raw_part.strip()
        if not part:
            continue
        if "-" in part:
            sub = part.split("-")
            if len(sub) != 2 or not sub[0].strip().isdigit() or not sub[1].strip().isdigit():
                return [], f"Cú pháp khoảng trang không hợp lệ: '{part}' (ví dụ đúng: 1-3, 5)"
            start = int(sub[0].strip())
            end = int(sub[1].strip())
            if start <= 0 or end <= 0 or start > end:
                return [], f"Khoảng trang không hợp lệ: '{part}' (trang đầu phải <= trang cuối và >= 1)"
            if start > total_pages or end > total_pages:
                return [], f"Khoảng trang '{part}' vượt quá tổng số trang của tài liệu ({total_pages} trang)"
            for p in range(start, end + 1):
                selected_pages.add(p)
        else:
            if not part.isdigit():
                return [], f"Số trang không hợp lệ: '{part}'"
            p = int(part)
            if p < 1 or p > total_pages:
                return [], f"Trang {p} nằm ngoài phạm vi tài liệu (1 - {total_pages})"
            selected_pages.add(p)

    result = sorted(selected_pages)
    if not result:
        return [], "Không có trang hợp lệ nào được chọn."
    return result, None


def parse_page_ranges(range_str: str, total_pages: int) -> List[int]:
    """
    Phan tich cu phap khoang trang in (vd: '1-3, 5, 8-10') thanh danh sach so trang 1-based hop le.
    Neu de trong hoac khong hop le, tra ve tat ca cac trang tu 1 den total_pages.
    """
    pages, err = parse_page_ranges_strict(range_str, total_pages)
    if err or not pages:
        return list(range(1, max(1, total_pages) + 1))
    return pages

def extract_pages_to_new_pdf(src_pdf: str, target_pdf: str, pages_1based: List[int]) -> str:
    """Tach chi cac trang duoc chon ra file PDF moi de in"""
    src_doc = pymupdf.open(src_pdf)
    out_doc = pymupdf.open()
    for p in pages_1based:
        if 1 <= p <= len(src_doc):
            out_doc.insert_pdf(src_doc, from_page=p-1, to_page=p-1)
    out_doc.save(target_pdf)
    out_doc.close()
    src_doc.close()
    return target_pdf
