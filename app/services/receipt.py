import os
from datetime import datetime
from typing import Any, Dict, List, Optional, Tuple

import pymupdf

from app.services.paper_stats import resolve_job_paper_breakdown


def number_to_vietnamese_words(n: int) -> str:
    """Chuyen so tien thanh chu tieng Viet chuan xac (ho tro moi quy mo so va so am)"""
    try:
        n = int(round(n))
    except Exception:
        n = 0

    if n == 0:
        return "Không đồng"

    prefix = ""
    if n < 0:
        prefix = "Âm "
        n = abs(n)

    units = ["không", "một", "hai", "ba", "bốn", "năm", "sáu", "bảy", "tám", "chín"]

    def read_three_digits(num: int, has_higher: bool) -> str:
        h = num // 100
        t = (num % 100) // 10
        u = num % 10
        res = []
        if h > 0 or has_higher:
            res.append(f"{units[h]} trăm")
        if t > 1:
            res.append(f"{units[t]} mươi")
        elif t == 1:
            res.append("mười")
        elif t == 0 and u > 0 and (h > 0 or has_higher):
            res.append("lẻ")

        if t > 1 and u == 1:
            res.append("mốt")
        elif t > 0 and u == 5:
            res.append("lăm")
        elif u > 0:
            res.append(units[u])
        return " ".join(res)

    scales = ["", "nghìn", "triệu", "tỷ"]
    parts = []
    scale_idx = 0
    temp = n
    while temp > 0:
        chunk = temp % 1000
        if scale_idx == 0:
            scale_str = ""
        elif scale_idx % 3 == 0:
            scale_str = " ".join(["tỷ"] * (scale_idx // 3))
        else:
            base_scale = scales[scale_idx % 3]
            ty_repeat = " ".join(["tỷ"] * (scale_idx // 3))
            scale_str = f"{base_scale} {ty_repeat}".strip()

        if chunk > 0:
            chunk_str = read_three_digits(chunk, temp >= 1000)
            parts.append(f"{chunk_str} {scale_str}".strip())
        elif scale_idx > 0 and scale_idx % 3 == 0 and temp >= 1000:
            parts.append("tỷ")

        temp //= 1000
        scale_idx += 1

    words = " ".join(reversed(parts)).strip()
    if not words:
        return "Không đồng"
    if prefix:
        return f"{prefix}{words} đồng"
    return words[0].upper() + words[1:] + " đồng"


def _resolve_receipt_fonts() -> Tuple[Optional[str], Optional[str]]:
    win_fonts = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")
    candidates = [
        ("arial.ttf", "arialbd.ttf"),
        ("tahoma.ttf", "tahomabd.ttf"),
        ("segoeui.ttf", "segoeuib.ttf"),
    ]
    for reg, bold in candidates:
        p_reg = os.path.join(win_fonts, reg)
        p_bold = os.path.join(win_fonts, bold)
        if os.path.exists(p_reg):
            return p_reg, (p_bold if os.path.exists(p_bold) else p_reg)
    return None, None


def generate_receipt_pdf(
    requester_name: str,
    requester_type: str,
    department_or_grade: str,
    jobs: List[Dict[str, Any]],
    output_pdf_path: str,
    school_name: str = "TRƯỜNG THPT BẮC ĐÔNG QUAN"
) -> str:
    """
    Tao file PDF Phieu thu tien / Bien nhan in an chuan dep theo phong cach van ban hanh chinh truong hoc.
    Ho tro phan trang tu dong neu danh sach co nhieu luot in (> 22 dong) va font Unicode day du.
    """
    out_dir = os.path.dirname(os.path.abspath(output_pdf_path))
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

    doc = pymupdf.open()
    reg_font_path, bold_font_path = _resolve_receipt_fonts()
    fn_reg = "vn" if reg_font_path else "helv"
    fn_bold = "vnb" if bold_font_path else "helv"

    col_x = [35, 58, 132, 276, 304, 332, 364, 416, 456, 494, 560]
    headers = ["STT", "Thời gian", "Tên tài liệu / Đề thi", "Tr.", "Bản", "A3", "A4 thường", "A4 bìa", "Tổng tờ", "Thành tiền"]

    def _new_page() -> pymupdf.Page:
        p = doc.new_page(width=595, height=842)
        if reg_font_path:
            p.insert_font(fontname="vn", fontfile=reg_font_path)
        if bold_font_path:
            p.insert_font(fontname="vnb", fontfile=bold_font_path)
        return p

    def _draw_table_header(p: pymupdf.Page, y_pos: float) -> float:
        p.draw_rect(pymupdf.Rect(col_x[0], y_pos, col_x[-1], y_pos + 22), color=(0.2, 0.4, 0.8), fill=(0.92, 0.95, 0.99))
        for i, h in enumerate(headers):
            p.insert_text(pymupdf.Point(col_x[i] + 3, y_pos + 14.5), h, fontsize=8, fontname=fn_bold, color=(0.1, 0.2, 0.5))
        return y_pos + 22

    # Trang 1: Header + Thong tin doi tuong
    page = _new_page()
    page.insert_text(pymupdf.Point(50, 50), "SỞ GIÁO DỤC VÀ ĐÀO TẠO", fontsize=10, fontname=fn_reg, color=(0.2, 0.2, 0.2))
    page.insert_text(pymupdf.Point(50, 65), school_name.upper(), fontsize=11, fontname=fn_bold, color=(0.1, 0.3, 0.7))
    page.draw_line(pymupdf.Point(50, 72), pymupdf.Point(235, 72), color=(0.1, 0.3, 0.7), width=1)

    page.insert_text(pymupdf.Point(340, 50), "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", fontsize=10, fontname=fn_bold, color=(0.2, 0.2, 0.2))
    page.insert_text(pymupdf.Point(375, 65), "Độc lập - Tự do - Hạnh phúc", fontsize=10, fontname=fn_reg, color=(0.2, 0.2, 0.2))
    page.draw_line(pymupdf.Point(365, 72), pymupdf.Point(525, 72), color=(0.4, 0.4, 0.4), width=1)

    page.insert_text(pymupdf.Point(105, 115), "BẢNG KÊ & PHIẾU XÁC NHẬN THANH TOÁN IN ẤN", fontsize=14, fontname=fn_bold, color=(0.1, 0.2, 0.6))
    now_str = datetime.now().strftime("Ngày %d tháng %m năm %Y - %H:%M")
    page.insert_text(pymupdf.Point(205, 133), f"({now_str})", fontsize=9, fontname=fn_reg, color=(0.45, 0.45, 0.45))

    y = 160.0
    type_vn = "Giáo viên" if requester_type == "teacher" else ("Lớp" if requester_type == "class" else "Khác")
    page.insert_text(pymupdf.Point(50, y), f"Đối tượng thanh toán: {requester_name} ({type_vn})", fontsize=10.5, fontname=fn_bold)
    if department_or_grade:
        page.insert_text(pymupdf.Point(355, y), f"Tổ / Khối: {department_or_grade}", fontsize=10.5, fontname=fn_reg)

    y += 20
    page.insert_text(pymupdf.Point(50, y), "Bộ phận thực hiện: Văn phòng In ấn - Thiết bị nhà trường", fontsize=10, fontname=fn_reg, color=(0.3, 0.3, 0.3))

    y += 25
    y = _draw_table_header(page, y)

    total_a3 = 0
    total_a4_regular = 0
    total_a4_cover = 0
    total_sheets = 0
    total_amount = 0.0
    row_height = 18.0
    max_y_content = 770.0

    for idx, job in enumerate(jobs):
        if y + row_height > max_y_content:
            page = _new_page()
            page.insert_text(
                pymupdf.Point(35, 42),
                f"Bảng kê thanh toán (tiếp theo) - {requester_name}",
                fontsize=10, fontname=fn_bold, color=(0.2, 0.3, 0.6)
            )
            y = _draw_table_header(page, 56.0)

        dt_str = str(job.get("created_at", ""))[:16]
        title = str(job.get("title", ""))[:26]
        pages = int(job.get("pages", 1) or 1)
        copies = int(job.get("copies", 1) or 1)
        sheets = int(job.get("sheets", 1) or 1)
        a3_val, a4_reg_val, a4_cov_val = resolve_job_paper_breakdown(job)
        amount = float(job.get("amount", 0.0) or 0.0)

        total_a3 += a3_val
        total_a4_regular += a4_reg_val
        total_a4_cover += a4_cov_val
        total_sheets += sheets
        total_amount += amount

        bg_color = (0.98, 0.98, 0.99) if idx % 2 == 1 else (1.0, 1.0, 1.0)
        page.draw_rect(pymupdf.Rect(col_x[0], y, col_x[-1], y + row_height), color=(0.85, 0.85, 0.85), fill=bg_color)

        page.insert_text(pymupdf.Point(col_x[0] + 3, y + 12.5), str(idx + 1), fontsize=7.5, fontname=fn_reg)
        page.insert_text(pymupdf.Point(col_x[1] + 2, y + 12.5), dt_str, fontsize=7.5, fontname=fn_reg)
        page.insert_text(pymupdf.Point(col_x[2] + 3, y + 12.5), title, fontsize=7.5, fontname=fn_reg)
        page.insert_text(pymupdf.Point(col_x[3] + 5, y + 12.5), str(pages), fontsize=7.5, fontname=fn_reg)
        page.insert_text(pymupdf.Point(col_x[4] + 5, y + 12.5), str(copies), fontsize=7.5, fontname=fn_reg)
        page.insert_text(pymupdf.Point(col_x[5] + 4, y + 12.5), f"{a3_val:,}", fontsize=7.5, fontname=fn_reg)
        page.insert_text(pymupdf.Point(col_x[6] + 6, y + 12.5), f"{a4_reg_val:,}", fontsize=7.5, fontname=fn_reg)
        page.insert_text(pymupdf.Point(col_x[7] + 6, y + 12.5), f"{a4_cov_val:,}", fontsize=7.5, fontname=fn_reg)
        page.insert_text(pymupdf.Point(col_x[8] + 5, y + 12.5), f"{sheets:,}", fontsize=7.5, fontname=fn_reg)
        page.insert_text(pymupdf.Point(col_x[9] + 3, y + 12.5), f"{amount:,.0f} đ", fontsize=7.5, fontname=fn_reg, color=(0.1, 0.1, 0.1))

        y += row_height

    # Neu phan Tong cong + Chi tiet giay + Chu ky khong du cho (~155pt) o trang cuoi -> sang trang moi
    if y + 155 > 805:
        page = _new_page()
        y = 60.0

    # Dong tong cong
    page.draw_rect(pymupdf.Rect(col_x[0], y, col_x[-1], y + 22), color=(0.2, 0.4, 0.8), fill=(0.94, 0.97, 1.0))
    page.insert_text(pymupdf.Point(col_x[0] + 6, y + 14.5), f"TỔNG CỘNG ({len(jobs)} lượt):", fontsize=8.5, fontname=fn_bold, color=(0.1, 0.2, 0.6))
    page.insert_text(pymupdf.Point(col_x[5] + 3, y + 14.5), f"{total_a3:,}", fontsize=8, fontname=fn_bold, color=(0.7, 0.35, 0.05))
    page.insert_text(pymupdf.Point(col_x[6] + 4, y + 14.5), f"{total_a4_regular:,}", fontsize=8, fontname=fn_bold, color=(0.1, 0.2, 0.6))
    page.insert_text(pymupdf.Point(col_x[7] + 4, y + 14.5), f"{total_a4_cover:,}", fontsize=8, fontname=fn_bold, color=(0.45, 0.18, 0.7))
    page.insert_text(pymupdf.Point(col_x[8] + 3, y + 14.5), f"{total_sheets:,}", fontsize=8, fontname=fn_bold, color=(0.1, 0.2, 0.6))
    page.insert_text(pymupdf.Point(col_x[9] + 2, y + 14.5), f"{total_amount:,.0f} đ", fontsize=8.5, fontname=fn_bold, color=(0.8, 0.1, 0.1))

    y += 36
    page.insert_text(
        pymupdf.Point(35, y),
        f"Chi tiết giấy in: A3: {total_a3:,} tờ  |  A4 thường: {total_a4_regular:,} tờ  |  A4 bìa: {total_a4_cover:,} tờ  |  Tổng cộng: {total_sheets:,} tờ",
        fontsize=9, fontname=fn_bold, color=(0.1, 0.25, 0.55)
    )

    y += 18
    words = number_to_vietnamese_words(int(round(total_amount)))
    page.insert_text(pymupdf.Point(35, y), f"Số tiền viết bằng chữ: {words}", fontsize=9.5, fontname=fn_bold, color=(0.2, 0.2, 0.2))

    y += 40
    page.insert_text(pymupdf.Point(75, y), "NGƯỜI NỘP TIỀN", fontsize=10, fontname=fn_bold, color=(0.1, 0.1, 0.1))
    page.insert_text(pymupdf.Point(70, y + 14), "(Ký và ghi rõ họ tên)", fontsize=8, fontname=fn_reg, color=(0.5, 0.5, 0.5))

    page.insert_text(pymupdf.Point(235, y), "NGƯỜI LẬP PHIẾU", fontsize=10, fontname=fn_bold, color=(0.1, 0.1, 0.1))
    page.insert_text(pymupdf.Point(230, y + 14), "(Ký và ghi rõ họ tên)", fontsize=8, fontname=fn_reg, color=(0.5, 0.5, 0.5))

    page.insert_text(pymupdf.Point(390, y), "PHỤ TRÁCH THỦ QUỸ / IN ẤN", fontsize=10, fontname=fn_bold, color=(0.1, 0.1, 0.1))
    page.insert_text(pymupdf.Point(418, y + 14), "(Xác nhận đã thu)", fontsize=8, fontname=fn_reg, color=(0.5, 0.5, 0.5))

    doc.save(output_pdf_path)
    doc.close()
    return output_pdf_path
