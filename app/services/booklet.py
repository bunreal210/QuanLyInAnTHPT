import os
import math
import logging
from typing import Tuple, Optional
import pymupdf  # PyMuPDF

logger = logging.getLogger("print_manager.booklet")

PAPER_DIMENSIONS = {
    "A4": (595.0, 842.0),
    "A3": (842.0, 1191.0),
    "A5": (420.0, 595.0),
    "LETTER": (612.0, 792.0)
}

def detect_pdf_paper_size(input_pdf_path: str) -> str:
    """
    Tu dong phat hien kho giay cua file PDF (A4, A3, A5, Letter).
    Dua tren kich thuoc cua trang dau tien.
    """
    if not input_pdf_path or not os.path.exists(input_pdf_path):
        return "A4"
    try:
        doc = pymupdf.open(input_pdf_path)
        if len(doc) == 0:
            doc.close()
            return "A4"
        rect = doc[0].rect
        doc.close()
        w, h = min(rect.width, rect.height), max(rect.width, rect.height)
        if 575 <= w <= 615 and 820 <= h <= 860:
            return "A4"
        elif 820 <= w <= 860 and 1170 <= h <= 1210:
            return "A3"
        elif 405 <= w <= 435 and 575 <= h <= 615:
            return "A5"
        elif 595 <= w <= 625 and 775 <= h <= 810:
            return "Letter"
        return f"{int(w)}x{int(h)}"
    except Exception as e:
        logger.warning(f"Loi doc kho giay PDF: {e}")
        return "A4"

def scale_pdf_to_target_paper(input_pdf_path: str, output_pdf_path: str, target_paper: str = "A4") -> str:
    """
    Co gian toan bo cac trang trong file PDF vua van kho giay in ra (Fit to printable area).
    Vi du: File goc A4 -> In ra giay A3 (phong to vector ro net)
           File goc A3 -> In ra giay A4 (thu nho chuan xac)
    """
    if not os.path.exists(input_pdf_path):
        raise FileNotFoundError(f"Khong tim thay file PDF: {input_pdf_path}")

    paper_key = target_paper.upper()
    target_w, target_h = PAPER_DIMENSIONS.get(paper_key, (595.0, 842.0))

    src_doc = pymupdf.open(input_pdf_path)
    src_page_count = len(src_doc)
    if src_page_count == 0:
        src_doc.close()
        raise ValueError("File PDF khong co trang nao!")

    out_doc = pymupdf.open()
    for src_page in src_doc:
        is_landscape = src_page.rect.width > src_page.rect.height
        w = target_h if is_landscape else target_w
        h = target_w if is_landscape else target_h

        page = out_doc.new_page(width=w, height=h)
        target_rect = pymupdf.Rect(0, 0, w, h)
        page.show_pdf_page(target_rect, src_doc, src_page.number)

    os.makedirs(os.path.dirname(output_pdf_path), exist_ok=True)
    out_doc.save(output_pdf_path)
    out_doc.close()
    src_doc.close()

    logger.info(f"Da co gian PDF {src_page_count} trang sang kho {target_paper}: {output_pdf_path}")
    return output_pdf_path

def create_2up_pdf(input_pdf_path: str, output_pdf_path: str, target_paper: str = "A4") -> str:
    """
    Ghep 2 trang tai lieu goc vao 1 mat giay (2-Up / In 2 trang vao 1 mat).
    Giup tiet kiem 50% giay in khi in 1 mat, hoac 75% giay khi ket hop in 2 mat (4 trang tren 1 to).
    - Giay in nam ngang (Landscape).
    - Nua trai: Trang 1, Nua phai: Trang 2.
    - Duong phan cach nhe o giua to giay.
    """
    if not os.path.exists(input_pdf_path):
        raise FileNotFoundError(f"Khong tim thay file PDF: {input_pdf_path}")

    src_doc = pymupdf.open(input_pdf_path)
    src_page_count = len(src_doc)
    if src_page_count == 0:
        src_doc.close()
        raise ValueError("File PDF khong co trang nao!")

    paper_key = target_paper.upper()
    if paper_key == "A3":
        sheet_w, sheet_h = 1191.0, 842.0
    elif paper_key == "A5":
        sheet_w, sheet_h = 595.0, 420.0
    else:  # A4 mac dinh
        sheet_w, sheet_h = 842.0, 595.0

    half_w = sheet_w / 2.0
    # Tao le an toan 10pt de chu khong bi sat mep hoac mep gap
    margin = 8.0
    rect_left = pymupdf.Rect(margin, margin, half_w - margin, sheet_h - margin)
    rect_right = pymupdf.Rect(half_w + margin, margin, sheet_w - margin, sheet_h - margin)

    out_doc = pymupdf.open()
    total_sheets = math.ceil(src_page_count / 2.0)

    for s in range(total_sheets):
        page = out_doc.new_page(width=sheet_w, height=sheet_h)
        p1 = s * 2
        p2 = s * 2 + 1

        if p1 < src_page_count:
            page.show_pdf_page(rect_left, src_doc, p1)
        if p2 < src_page_count:
            page.show_pdf_page(rect_right, src_doc, p2)

        # Duong ke phan cach nhe o giua trang
        page.draw_line(pymupdf.Point(half_w, margin), pymupdf.Point(half_w, sheet_h - margin), color=(0.85, 0.85, 0.85), width=0.5)

    os.makedirs(os.path.dirname(output_pdf_path), exist_ok=True)
    out_doc.save(output_pdf_path)
    out_doc.close()
    src_doc.close()

    logger.info(f"Da ghep 2-up thanh cong {src_page_count} trang goc thanh {total_sheets} trang in: {output_pdf_path}")
    return output_pdf_path

def split_cover_and_body_pdf(
    input_pdf_path: str,
    cover_pdf_path: str,
    body_pdf_path: str,
    cover_mode: int = 1
) -> Tuple[Optional[str], Optional[str]]:
    """
    Tach file PDF thanh file Bia va file Ruot de in tren cac khay giay khac nhau (Khay 2 cho bia, Khay 1 cho ruot):
    - cover_mode = 1: Bia truoc (Trang 1) lay tu Khay 2, Ruot (Trang 2 -> het) lay tu Khay 1
    - cover_mode = 2: Bia truoc & Bia sau (Trang dau va Trang cuoi) lay tu Khay 2, Ruot lay tu Khay 1
    Tra ve: (cover_pdf_path, body_pdf_path)
    """
    if not os.path.exists(input_pdf_path):
        raise FileNotFoundError(f"Khong tim thay file PDF: {input_pdf_path}")

    src_doc = pymupdf.open(input_pdf_path)
    total_pages = len(src_doc)
    if total_pages == 0:
        src_doc.close()
        return None, None

    os.makedirs(os.path.dirname(cover_pdf_path), exist_ok=True)
    os.makedirs(os.path.dirname(body_pdf_path), exist_ok=True)

    if total_pages == 1:
        # Chi co 1 trang -> toan bo la bia
        src_doc.save(cover_pdf_path)
        src_doc.close()
        return cover_pdf_path, None

    if cover_mode == 1:
        # Trang 1 la bia
        cover_doc = pymupdf.open()
        cover_doc.insert_pdf(src_doc, from_page=0, to_page=0)
        cover_doc.save(cover_pdf_path)
        cover_doc.close()

        body_doc = pymupdf.open()
        body_doc.insert_pdf(src_doc, from_page=1, to_page=total_pages - 1)
        body_doc.save(body_pdf_path)
        body_doc.close()
        src_doc.close()
        return cover_pdf_path, body_pdf_path

    elif cover_mode == 2:
        # Trang dau va trang cuoi la bia
        cover_doc = pymupdf.open()
        cover_doc.insert_pdf(src_doc, from_page=0, to_page=0)
        cover_doc.insert_pdf(src_doc, from_page=total_pages - 1, to_page=total_pages - 1)
        cover_doc.save(cover_pdf_path)
        cover_doc.close()

        if total_pages > 2:
            body_doc = pymupdf.open()
            body_doc.insert_pdf(src_doc, from_page=1, to_page=total_pages - 2)
            body_doc.save(body_pdf_path)
            body_doc.close()
            ret_body = body_pdf_path
        else:
            ret_body = None

        src_doc.close()
        return cover_pdf_path, ret_body

    src_doc.close()
    return None, input_pdf_path

def create_booklet_pdf(input_pdf_path: str, output_pdf_path: str, target_paper: str = "A4") -> str:
    """
    Bien doi file PDF bat ky thanh file PDF dang Booklet (in kieu sach / tap gap doi).
    
    Quy tac:
    - So trang phai la boi so cua 4 (neu thieu thi bo sung trang trang vao cuoi).
    - Moi to giay se chua 4 trang goc (2 trang o mat truoc, 2 trang o mat sau).
    - Sau khi in 2 mat (lat canh ngan - duplex short), gap doi to giay lai se thanh quyen sach theo dung thu tu 1, 2, 3...
    
    Vi du tap 8 trang:
    - To 1 Mat truoc: [Trang 8] [Trang 1]
    - To 1 Mat sau:   [Trang 2] [Trang 7]
    - To 2 Mat truoc: [Trang 6] [Trang 3]
    - To 2 Mat sau:   [Trang 4] [Trang 5]
    """
    if not os.path.exists(input_pdf_path):
        raise FileNotFoundError(f"Khong tim thay file PDF: {input_pdf_path}")

    src_doc = pymupdf.open(input_pdf_path)
    src_page_count = len(src_doc)
    if src_page_count == 0:
        src_doc.close()
        raise ValueError("File PDF khong co trang nao!")

    # 1. Tinh so trang can bo sung de tong so trang la boi so cua 4
    total_pages = math.ceil(src_page_count / 4.0) * 4
    blank_pages_needed = total_pages - src_page_count

    # Kich thuoc to giay in booklet (A4 nam ngang hoac A3 nam ngang)
    # A4: 595 x 842 points -> A4 Landscape: 842 x 595 (moi trang con la A5: 421 x 595)
    # A3: 842 x 1191 points -> A3 Landscape: 1191 x 842 (moi trang con la A4: 595 x 842)
    if target_paper.upper() == "A3":
        sheet_w, sheet_h = 1191, 842
    else:  # Mac dinh A4
        sheet_w, sheet_h = 842, 595

    half_w = sheet_w / 2.0
    rect_left = pymupdf.Rect(0, 0, half_w, sheet_h)
    rect_right = pymupdf.Rect(half_w, 0, sheet_w, sheet_h)

    out_doc = pymupdf.open()

    # So to giay booklet
    sheets_count = total_pages // 4

    for sheet_idx in range(sheets_count):
        # 1. Mat truoc (Front page)
        front_left_page_num = total_pages - (2 * sheet_idx)      # 8, 6, ...
        front_right_page_num = (2 * sheet_idx) + 1               # 1, 3, ...

        page_front = out_doc.new_page(width=sheet_w, height=sheet_h)
        _place_subpage(out_doc, page_front, src_doc, front_left_page_num, rect_left, src_page_count)
        _place_subpage(out_doc, page_front, src_doc, front_right_page_num, rect_right, src_page_count)

        # Duong ke gap o giua mat truoc (mo nhat de huong dan gap)
        page_front.draw_line(pymupdf.Point(half_w, 0), pymupdf.Point(half_w, sheet_h), color=(0.85, 0.85, 0.85), width=0.5)

        # 2. Mat sau (Back page)
        back_left_page_num = (2 * sheet_idx) + 2                 # 2, 4, ...
        back_right_page_num = total_pages - (2 * sheet_idx) - 1  # 7, 5, ...

        page_back = out_doc.new_page(width=sheet_w, height=sheet_h)
        _place_subpage(out_doc, page_back, src_doc, back_left_page_num, rect_left, src_page_count)
        _place_subpage(out_doc, page_back, src_doc, back_right_page_num, rect_right, src_page_count)

        # Duong ke gap o giua mat sau
        page_back.draw_line(pymupdf.Point(half_w, 0), pymupdf.Point(half_w, sheet_h), color=(0.85, 0.85, 0.85), width=0.5)

    os.makedirs(os.path.dirname(output_pdf_path), exist_ok=True)
    out_doc.save(output_pdf_path)
    out_doc.close()
    src_doc.close()

    logger.info(f"Da tao thanh cong Booklet PDF {total_pages} trang ({sheets_count} to 2 mat): {output_pdf_path}")
    return output_pdf_path

def _place_subpage(out_doc, target_page, src_doc, page_num_1based, target_rect, src_max_pages):
    """Ve noi dung trang nguon vao nua to giay (neu trang thieu thi de trang)"""
    if 1 <= page_num_1based <= src_max_pages:
        src_page = src_doc[page_num_1based - 1]
        target_page.show_pdf_page(target_rect, src_doc, page_num_1based - 1)
    else:
        # Trang trang (blank padding)
        pass
