import logging
import os
import threading
from typing import Tuple

from app.db.connection import get_connection
from app.db.models import (
    get_setting,
    mark_sync_queue_failed,
    mark_sync_queue_synced,
)
from app.services.paper_stats import format_cover_mode_vn, resolve_job_paper_breakdown

logger = logging.getLogger("print_manager.excel")

_EXCEL_EXPORT_LOCK = threading.Lock()
_PENDING_ASYNC_EXPORT = False
_ASYNC_EXPORT_RUNNING = False
_ASYNC_STATE_LOCK = threading.Lock()


def get_excel_file_path() -> str:
    """Lay duong dan file Excel tong hop tu settings"""
    path = get_setting("excel_path", "D:\\DeDaIn\\TongHopInAn.xlsx")
    drive = os.path.splitdrive(path)[0]
    if drive and not os.path.exists(drive + "\\"):
        from app.services.storage import get_storage_base_dir
        path = os.path.join(get_storage_base_dir(), "TongHopInAn.xlsx")
    try:
        parent = os.path.dirname(os.path.abspath(path))
        if parent:
            os.makedirs(parent, exist_ok=True)
    except Exception:
        from app.db.connection import get_app_dir
        path = os.path.join(get_app_dir(), "DeDaIn", "TongHopInAn.xlsx")
        os.makedirs(os.path.dirname(path), exist_ok=True)
    return path


def is_file_locked(filepath: str) -> bool:
    """Kiem tra xem file Excel co dang bi chuong trinh khac (nhu Excel) mo khoa hay khong"""
    if not os.path.exists(filepath):
        return False
    try:
        with open(filepath, 'a+b'):
            pass
        return False
    except IOError:
        return True


def export_full_excel(output_path: str = None) -> Tuple[bool, str]:
    """
    Xuat hoan toan moi hoac lam moi toan bo file Excel tong hop tu SQLite.
    Co khoa dong bo thread-safe, cong thuc loai tru luot huy/loi va loc lop chinh xac.
    """
    with _EXCEL_EXPORT_LOCK:
        is_default_target = output_path is None
        if not output_path:
            output_path = get_excel_file_path()

        out_dir = os.path.dirname(os.path.abspath(output_path))
        if out_dir:
            os.makedirs(out_dir, exist_ok=True)

        if is_file_locked(output_path):
            msg = "File Excel đang được mở bởi Microsoft Excel hoặc chương trình khác. Vui lòng đóng file rồi thử lại."
            if is_default_target:
                try:
                    mark_sync_queue_failed(msg)
                except Exception:
                    pass
            return False, msg

        import openpyxl
        from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
        from openpyxl.utils import get_column_letter

        wb = openpyxl.Workbook()
        wb.remove(wb.active)

        header_font = Font(name="Segoe UI", size=11, bold=True, color="FFFFFF")
        header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
        sub_fill = PatternFill(start_color="2F5597", end_color="2F5597", fill_type="solid")
        thin_border = Border(
            left=Side(style='thin', color='D9D9D9'),
            right=Side(style='thin', color='D9D9D9'),
            top=Side(style='thin', color='D9D9D9'),
            bottom=Side(style='thin', color='D9D9D9')
        )

        conn = get_connection()
        try:
            cur = conn.cursor()

            # ==================== SHEET 1: NHẬT KÝ IN ====================
            ws_log = wb.create_sheet(title="Nhật ký in")
            headers_log = [
                "Mã in", "Ngày giờ", "Máy tính", "Người yêu cầu", "Loại", "Lớp liên quan",
                "Tên đề / Tài liệu", "Định dạng", "Số trang", "Khoảng trang", "Số bản",
                "Tờ A3", "Tờ A4 thường", "Tờ A4 bìa", "Tổng số tờ", "Máy in", "Khổ giấy",
                "Chế độ bìa", "Chế độ mặt", "Màu sắc", "Đơn giá (đ)", "Thành tiền (đ)",
                "Miễn phí", "Lý do", "Trạng thái", "Thanh toán", "Ghi chú", "Đường dẫn file"
            ]
            ws_log.append(headers_log)

            for col_idx in range(1, len(headers_log) + 1):
                cell = ws_log.cell(row=1, column=col_idx)
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = Alignment(horizontal="center", vertical="center")

            cur.execute("""
                SELECT j.id, j.created_at, j.machine_name, r.name, r.type, j.related_classes,
                       j.title, j.file_type, j.pages, j.page_range, j.copies,
                       j.sheets_a3, j.sheets_a4_regular, j.sheets_a4_cover, j.sheets,
                       j.printer_name, j.paper, j.cover_mode, j.duplex, j.color,
                       j.unit_price, j.amount, j.is_free, j.override_reason,
                       j.status, j.paid_status, j.note, j.saved_path,
                       j.layout_mode, j.media_type
                FROM print_jobs j
                LEFT JOIN requesters r ON j.requester_id = r.id
                ORDER BY j.id ASC
            """)
            jobs = cur.fetchall()

            type_vn = {"teacher": "Giáo viên", "class": "Lớp", "other": "Khác"}
            duplex_vn = {0: "1 mặt", 1: "2 mặt (dài)", 2: "2 mặt (ngắn)", 3: "Booklet"}
            paid_vn = {"unpaid": "Chưa thu", "paid": "Đã thu"}

            idx_a3_col = headers_log.index("Tờ A3") + 1
            idx_a4_reg_col = headers_log.index("Tờ A4 thường") + 1
            idx_a4_cov_col = headers_log.index("Tờ A4 bìa") + 1
            idx_sheets_col = headers_log.index("Tổng số tờ") + 1
            idx_unit_price_col = headers_log.index("Đơn giá (đ)") + 1
            idx_amount_col = headers_log.index("Thành tiền (đ)") + 1

            for row_idx, job in enumerate(jobs, start=2):
                req_type = type_vn.get(job[4], job[4] or "")
                a3_val, a4_reg_val, a4_cov_val = resolve_job_paper_breakdown({
                    "sheets_a3": job[11],
                    "sheets_a4_regular": job[12],
                    "sheets_a4_cover": job[13],
                    "sheets": job[14],
                    "paper": job[16],
                    "cover_mode": job[17],
                    "duplex": job[18],
                    "pages": job[8],
                    "copies": job[10],
                    "layout_mode": job[28],
                    "media_type": job[29],
                })
                cover_text = format_cover_mode_vn(job[17])
                dup_mode = duplex_vn.get(job[18], "1 mặt")
                color_mode = "Màu" if job[19] == 1 else "Đen trắng"
                paid_text = paid_vn.get(job[25], job[25] or "")

                row_data = [
                    job[0], job[1], job[2], job[3] or "Khác", req_type, job[5] or "",
                    job[6], job[7], job[8], job[9] or "Tất cả", job[10],
                    a3_val, a4_reg_val, a4_cov_val, job[14], job[15] or "", job[16],
                    cover_text, dup_mode, color_mode, job[20], job[21],
                    "Có" if job[22] else "Không", job[23] or "",
                    job[24], paid_text, job[26] or "", job[27] or ""
                ]
                ws_log.append(row_data)

                for c_num in (idx_a3_col, idx_a4_reg_col, idx_a4_cov_col, idx_sheets_col):
                    ws_log.cell(row=row_idx, column=c_num).number_format = '#,##0'
                ws_log.cell(row=row_idx, column=idx_unit_price_col).number_format = '#,##0 "đ"'
                ws_log.cell(row=row_idx, column=idx_amount_col).number_format = '#,##0 "đ"'
                for c_idx in range(1, len(row_data) + 1):
                    ws_log.cell(row=row_idx, column=c_idx).border = thin_border

            ws_log.freeze_panes = "A2"
            ws_log.auto_filter.ref = f"A1:{get_column_letter(len(headers_log))}{max(len(jobs) + 1, 1)}"

            has_jobs = len(jobs) > 0
            last_row = len(jobs) + 1

            col_req = get_column_letter(headers_log.index("Người yêu cầu") + 1)
            col_type = get_column_letter(headers_log.index("Loại") + 1)
            col_rel = get_column_letter(headers_log.index("Lớp liên quan") + 1)
            col_a3 = get_column_letter(idx_a3_col)
            col_a4_reg = get_column_letter(idx_a4_reg_col)
            col_a4_cov = get_column_letter(idx_a4_cov_col)
            col_sheets = get_column_letter(idx_sheets_col)
            col_amt = get_column_letter(idx_amount_col)
            col_stat = get_column_letter(headers_log.index("Trạng thái") + 1)

            total_font = Font(name="Segoe UI", size=11, bold=True, color="1F4E79")
            total_fill = PatternFill(start_color="E8EEF5", end_color="E8EEF5", fill_type="solid")

            # ==================== SHEET 2: TỔNG HỢP GIÁO VIÊN ====================
            ws_teacher = wb.create_sheet(title="Tổng hợp Giáo viên")
            headers_teacher = [
                "Mã GV", "Họ và tên giáo viên", "Tổ chuyên môn", "Tổng lượt in",
                "Tờ A3", "Tờ A4 thường", "Tờ A4 bìa", "Tổng số tờ in", "Thành tiền (đ)", "Ghi chú"
            ]
            ws_teacher.append(headers_teacher)
            for col_idx in range(1, len(headers_teacher) + 1):
                cell = ws_teacher.cell(row=1, column=col_idx)
                cell.font = header_font
                cell.fill = sub_fill
                cell.alignment = Alignment(horizontal="center", vertical="center")

            cur.execute("SELECT id, name, department, note FROM requesters WHERE type = 'teacher' AND active = 1 ORDER BY name ASC")
            teachers = cur.fetchall()

            rng_req = f"'Nhật ký in'!${col_req}$2:${col_req}${last_row}"
            rng_type = f"'Nhật ký in'!${col_type}$2:${col_type}${last_row}"
            rng_rel = f"'Nhật ký in'!${col_rel}$2:${col_rel}${last_row}"
            rng_stat = f"'Nhật ký in'!${col_stat}$2:${col_stat}${last_row}"
            rng_a3 = f"'Nhật ký in'!${col_a3}$2:${col_a3}${last_row}"
            rng_a4_reg = f"'Nhật ký in'!${col_a4_reg}$2:${col_a4_reg}${last_row}"
            rng_a4_cov = f"'Nhật ký in'!${col_a4_cov}$2:${col_a4_cov}${last_row}"
            rng_sheets = f"'Nhật ký in'!${col_sheets}$2:${col_sheets}${last_row}"
            rng_amt = f"'Nhật ký in'!${col_amt}$2:${col_amt}${last_row}"

            for idx, t in enumerate(teachers, start=2):
                t_name = t[1]
                if has_jobs:
                    formula_count = (
                        f'=COUNTIFS({rng_req}, B{idx}, {rng_stat}, "<>cancelled", {rng_stat}, "<>error")'
                    )
                    formula_a3 = (
                        f'=SUMIFS({rng_a3}, {rng_req}, B{idx}, {rng_stat}, "<>cancelled", {rng_stat}, "<>error")'
                    )
                    formula_a4_reg = (
                        f'=SUMIFS({rng_a4_reg}, {rng_req}, B{idx}, {rng_stat}, "<>cancelled", {rng_stat}, "<>error")'
                    )
                    formula_a4_cov = (
                        f'=SUMIFS({rng_a4_cov}, {rng_req}, B{idx}, {rng_stat}, "<>cancelled", {rng_stat}, "<>error")'
                    )
                    formula_sheets = (
                        f'=SUMIFS({rng_sheets}, {rng_req}, B{idx}, {rng_stat}, "<>cancelled", {rng_stat}, "<>error")'
                    )
                    formula_amount = (
                        f'=SUMIFS({rng_amt}, {rng_req}, B{idx}, {rng_stat}, "<>cancelled", {rng_stat}, "<>error")'
                    )
                else:
                    formula_count = 0
                    formula_a3 = 0
                    formula_a4_reg = 0
                    formula_a4_cov = 0
                    formula_sheets = 0
                    formula_amount = 0

                ws_teacher.append([
                    t[0], t_name, t[2] or "", formula_count,
                    formula_a3, formula_a4_reg, formula_a4_cov, formula_sheets,
                    formula_amount, t[3] or ""
                ])
                for c_num in (4, 5, 6, 7, 8):
                    ws_teacher.cell(row=idx, column=c_num).number_format = '#,##0'
                ws_teacher.cell(row=idx, column=9).number_format = '#,##0 "đ"'
                for c_idx in range(1, len(headers_teacher) + 1):
                    ws_teacher.cell(row=idx, column=c_idx).border = thin_border

            last_teacher_row = max(len(teachers) + 1, 1)
            t_tot_row = last_teacher_row + 1
            if teachers:
                ws_teacher.append([
                    "", "TỔNG CỘNG", "",
                    f"=SUM(D2:D{last_teacher_row})",
                    f"=SUM(E2:E{last_teacher_row})",
                    f"=SUM(F2:F{last_teacher_row})",
                    f"=SUM(G2:G{last_teacher_row})",
                    f"=SUM(H2:H{last_teacher_row})",
                    f"=SUM(I2:I{last_teacher_row})",
                    ""
                ])
            else:
                ws_teacher.append(["", "TỔNG CỘNG", "", 0, 0, 0, 0, 0, 0, ""])
            for c_idx in range(1, len(headers_teacher) + 1):
                cell = ws_teacher.cell(row=t_tot_row, column=c_idx)
                cell.font = total_font
                cell.fill = total_fill
                cell.border = thin_border
            for c_num in (4, 5, 6, 7, 8):
                ws_teacher.cell(row=t_tot_row, column=c_num).number_format = '#,##0'
            ws_teacher.cell(row=t_tot_row, column=9).number_format = '#,##0 "đ"'

            ws_teacher.freeze_panes = "A2"
            ws_teacher.auto_filter.ref = f"A1:{get_column_letter(len(headers_teacher))}{last_teacher_row}"

            # ==================== SHEET 3: TỔNG HỢP 42 LỚP ====================
            ws_class = wb.create_sheet(title="Tổng hợp 42 Lớp")
            headers_class = [
                "Khối", "Lớp", "Tổng lượt in",
                "Tờ A3", "Tờ A4 thường", "Tờ A4 bìa", "Tổng số tờ in", "Thành tiền (đ)"
            ]
            ws_class.append(headers_class)
            for col_idx in range(1, len(headers_class) + 1):
                cell = ws_class.cell(row=1, column=col_idx)
                cell.font = header_font
                cell.fill = sub_fill
                cell.alignment = Alignment(horizontal="center", vertical="center")

            cur.execute("SELECT id, name, grade FROM requesters WHERE type = 'class' AND active = 1 ORDER BY grade ASC, name ASC")
            classes = cur.fetchall()

            for idx, c in enumerate(classes, start=2):
                c_name = c[1]
                if has_jobs:
                    # Khop chinh xac ten lop bang dau phay (tranh '10A1' khop nham '10A10'..'10A14') va khong cong trung
                    match_expr = (
                        f'--((({rng_req}=B{idx}) + '
                        f'ISNUMBER(SEARCH("," & B{idx} & ",", "," & SUBSTITUTE(SUBSTITUTE({rng_rel}, ";", ","), " ", "") & ","))) > 0)'
                    )
                    valid_expr = f'--({rng_stat}<>"cancelled"), --({rng_stat}<>"error")'
                    formula_count = f'=SUMPRODUCT({match_expr}, {valid_expr})'
                    formula_a3 = f'=SUMPRODUCT({match_expr}, {valid_expr}, {rng_a3})'
                    formula_a4_reg = f'=SUMPRODUCT({match_expr}, {valid_expr}, {rng_a4_reg})'
                    formula_a4_cov = f'=SUMPRODUCT({match_expr}, {valid_expr}, {rng_a4_cov})'
                    formula_sheets = f'=SUMPRODUCT({match_expr}, {valid_expr}, {rng_sheets})'
                    formula_amount = f'=SUMPRODUCT({match_expr}, {valid_expr}, {rng_amt})'
                else:
                    formula_count = 0
                    formula_a3 = 0
                    formula_a4_reg = 0
                    formula_a4_cov = 0
                    formula_sheets = 0
                    formula_amount = 0

                ws_class.append([
                    f"Khối {c[2]}" if c[2] else "", c_name, formula_count,
                    formula_a3, formula_a4_reg, formula_a4_cov, formula_sheets, formula_amount
                ])
                for c_num in (3, 4, 5, 6, 7):
                    ws_class.cell(row=idx, column=c_num).number_format = '#,##0'
                ws_class.cell(row=idx, column=8).number_format = '#,##0 "đ"'
                for c_idx in range(1, len(headers_class) + 1):
                    ws_class.cell(row=idx, column=c_idx).border = thin_border

            last_class_row = max(len(classes) + 1, 1)
            c_tot_row = last_class_row + 1
            if classes:
                ws_class.append([
                    "", "TỔNG CỘNG",
                    f"=SUM(C2:C{last_class_row})",
                    f"=SUM(D2:D{last_class_row})",
                    f"=SUM(E2:E{last_class_row})",
                    f"=SUM(F2:F{last_class_row})",
                    f"=SUM(G2:G{last_class_row})",
                    f"=SUM(H2:H{last_class_row})",
                ])
            else:
                ws_class.append(["", "TỔNG CỘNG", 0, 0, 0, 0, 0, 0])
            for c_idx in range(1, len(headers_class) + 1):
                cell = ws_class.cell(row=c_tot_row, column=c_idx)
                cell.font = total_font
                cell.fill = total_fill
                cell.border = thin_border
            for c_num in (3, 4, 5, 6, 7):
                ws_class.cell(row=c_tot_row, column=c_num).number_format = '#,##0'
            ws_class.cell(row=c_tot_row, column=8).number_format = '#,##0 "đ"'

            ws_class.freeze_panes = "A2"

            # ==================== SHEET 4: TỔNG HỢP THEO LOẠI GIẤY ====================
            ws_paper = wb.create_sheet(title="Tổng hợp theo loại giấy")
            headers_paper = ["Loại giấy", "Số tờ đã in", "Tỷ lệ (%)", "Số ram ước tính (500 tờ/ram)"]
            ws_paper.append(headers_paper)
            for col_idx in range(1, len(headers_paper) + 1):
                cell = ws_paper.cell(row=1, column=col_idx)
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = Alignment(horizontal="center", vertical="center")

            if has_jobs:
                p_a3_formula = f'=SUMIFS({rng_a3}, {rng_stat}, "<>cancelled", {rng_stat}, "<>error")'
                p_a4_reg_formula = f'=SUMIFS({rng_a4_reg}, {rng_stat}, "<>cancelled", {rng_stat}, "<>error")'
                p_a4_cov_formula = f'=SUMIFS({rng_a4_cov}, {rng_stat}, "<>cancelled", {rng_stat}, "<>error")'
                p_tot_formula = f'=SUMIFS({rng_sheets}, {rng_stat}, "<>cancelled", {rng_stat}, "<>error")'
            else:
                p_a3_formula = 0
                p_a4_reg_formula = 0
                p_a4_cov_formula = 0
                p_tot_formula = 0

            paper_rows = [
                ("Giấy A3", p_a3_formula, '=IF($B$6>0, B2/$B$6, 0)', '=B2/500'),
                ("Giấy A4 thường", p_a4_reg_formula, '=IF($B$6>0, B3/$B$6, 0)', '=B3/500'),
                ("Giấy A4 bìa", p_a4_cov_formula, '=IF($B$6>0, B4/$B$6, 0)', '=B4/500'),
                ("Khổ giấy khác", '=MAX(0, B6-SUM(B2:B4))', '=IF($B$6>0, B5/$B$6, 0)', '=B5/500'),
                ("TỔNG CỘNG", p_tot_formula, '=IF($B$6>0, SUM(C2:C5), 0)', '=B6/500'),
            ]
            for r_offset, prow in enumerate(paper_rows, start=2):
                ws_paper.append(list(prow))
                ws_paper.cell(row=r_offset, column=2).number_format = '#,##0'
                ws_paper.cell(row=r_offset, column=3).number_format = '0.0%'
                ws_paper.cell(row=r_offset, column=4).number_format = '0.00'
                for c_idx in range(1, len(headers_paper) + 1):
                    cell = ws_paper.cell(row=r_offset, column=c_idx)
                    cell.border = thin_border
                    if r_offset == 6:
                        cell.font = total_font
                        cell.fill = total_fill

            ws_paper.append([])
            ws_paper.cell(row=8, column=1, value="PHÂN BỔ THEO NHÓM ĐỐI TƯỢNG").font = total_font
            headers_group = [
                "Đối tượng", "Số lượt in", "Tờ A3", "Tờ A4 thường", "Tờ A4 bìa", "Tổng số tờ", "Thành tiền (đ)"
            ]
            ws_paper.append(headers_group)
            for col_idx in range(1, len(headers_group) + 1):
                cell = ws_paper.cell(row=9, column=col_idx)
                cell.font = header_font
                cell.fill = sub_fill
                cell.alignment = Alignment(horizontal="center", vertical="center")

            for g_idx, g_label in enumerate(("Giáo viên", "Lớp", "Khác"), start=10):
                if has_jobs:
                    g_row = [
                        g_label,
                        f'=COUNTIFS({rng_type}, A{g_idx}, {rng_stat}, "<>cancelled", {rng_stat}, "<>error")',
                        f'=SUMIFS({rng_a3}, {rng_type}, A{g_idx}, {rng_stat}, "<>cancelled", {rng_stat}, "<>error")',
                        f'=SUMIFS({rng_a4_reg}, {rng_type}, A{g_idx}, {rng_stat}, "<>cancelled", {rng_stat}, "<>error")',
                        f'=SUMIFS({rng_a4_cov}, {rng_type}, A{g_idx}, {rng_stat}, "<>cancelled", {rng_stat}, "<>error")',
                        f'=SUMIFS({rng_sheets}, {rng_type}, A{g_idx}, {rng_stat}, "<>cancelled", {rng_stat}, "<>error")',
                        f'=SUMIFS({rng_amt}, {rng_type}, A{g_idx}, {rng_stat}, "<>cancelled", {rng_stat}, "<>error")',
                    ]
                else:
                    g_row = [g_label, 0, 0, 0, 0, 0, 0]
                ws_paper.append(g_row)
                for c_num in (2, 3, 4, 5, 6):
                    ws_paper.cell(row=g_idx, column=c_num).number_format = '#,##0'
                ws_paper.cell(row=g_idx, column=7).number_format = '#,##0 "đ"'
                for c_idx in range(1, len(headers_group) + 1):
                    ws_paper.cell(row=g_idx, column=c_idx).border = thin_border

            ws_paper.append([
                "TỔNG CỘNG",
                "=SUM(B10:B12)", "=SUM(C10:C12)", "=SUM(D10:D12)",
                "=SUM(E10:E12)", "=SUM(F10:F12)", "=SUM(G10:G12)"
            ])
            for c_idx in range(1, len(headers_group) + 1):
                cell = ws_paper.cell(row=13, column=c_idx)
                cell.font = total_font
                cell.fill = total_fill
                cell.border = thin_border
            for c_num in (2, 3, 4, 5, 6):
                ws_paper.cell(row=13, column=c_num).number_format = '#,##0'
            ws_paper.cell(row=13, column=7).number_format = '#,##0 "đ"'
            ws_paper.freeze_panes = "A2"

            col_widths_log = [
                8, 19, 14, 22, 12, 14, 32, 10, 10, 14, 10,
                11, 14, 12, 12, 22, 10, 16, 14, 12, 14, 16,
                10, 16, 12, 12, 20, 30
            ]
            for col_idx, width in enumerate(col_widths_log, start=1):
                ws_log.column_dimensions[get_column_letter(col_idx)].width = width

            col_widths_teacher = [10, 25, 20, 14, 11, 14, 12, 15, 18, 25]
            for col_idx, width in enumerate(col_widths_teacher, start=1):
                ws_teacher.column_dimensions[get_column_letter(col_idx)].width = width

            col_widths_class = [12, 12, 14, 11, 14, 12, 15, 18]
            for col_idx, width in enumerate(col_widths_class, start=1):
                ws_class.column_dimensions[get_column_letter(col_idx)].width = width

            col_widths_paper = [24, 16, 14, 28, 14, 14, 18]
            for col_idx, width in enumerate(col_widths_paper, start=1):
                ws_paper.column_dimensions[get_column_letter(col_idx)].width = width

            wb.save(output_path)
            if is_default_target:
                try:
                    mark_sync_queue_synced()
                except Exception:
                    pass
            logger.info(f"Da xuat thanh cong file Excel tong hop tai: {output_path}")
            return True, f"Đã xuất thành công file Excel tại: {output_path}"
        except Exception as e:
            logger.error(f"Loi xuat file Excel: {e}")
            if is_default_target:
                try:
                    mark_sync_queue_failed(str(e))
                except Exception:
                    pass
            return False, f"Lỗi xuất file Excel: {str(e)}"
        finally:
            conn.close()


def append_job_to_excel(job_id: int) -> bool:
    """Dong bo file Excel hien tai (neu bi khoa thi giu lai trong sync_queue)"""
    excel_path = get_excel_file_path()
    if is_file_locked(excel_path):
        logger.warning("File Excel dang mo, se dong bo sau qua sync_queue.")
        try:
            mark_sync_queue_failed("File Excel đang mở")
        except Exception:
            pass
        return False

    success, _ = export_full_excel()
    return success


def _async_export_loop():
    global _PENDING_ASYNC_EXPORT, _ASYNC_EXPORT_RUNNING
    while True:
        with _ASYNC_STATE_LOCK:
            if not _PENDING_ASYNC_EXPORT:
                _ASYNC_EXPORT_RUNNING = False
                return
            _PENDING_ASYNC_EXPORT = False
        try:
            append_job_to_excel(0)
        except Exception as e:
            logger.warning(f"Loi export Excel ngam: {e}")


def append_job_to_excel_async(job_id: int):
    """Ghi vao file Excel trong luong rieng co gop yeu cau lien tiep (coalescing)"""
    global _PENDING_ASYNC_EXPORT, _ASYNC_EXPORT_RUNNING
    with _ASYNC_STATE_LOCK:
        _PENDING_ASYNC_EXPORT = True
        if _ASYNC_EXPORT_RUNNING:
            return
        _ASYNC_EXPORT_RUNNING = True
    t = threading.Thread(target=_async_export_loop, daemon=True)
    t.start()
