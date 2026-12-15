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
                "Tổng số tờ", "Máy in", "Khổ giấy", "Chế độ mặt", "Màu sắc", "Đơn giá (đ)",
                "Thành tiền (đ)", "Miễn phí", "Lý do", "Trạng thái", "Thanh toán", "Ghi chú", "Đường dẫn file"
            ]
            ws_log.append(headers_log)

            for col_idx in range(1, len(headers_log) + 1):
                cell = ws_log.cell(row=1, column=col_idx)
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = Alignment(horizontal="center", vertical="center")

            cur.execute("""
                SELECT j.id, j.created_at, j.machine_name, r.name, r.type, j.related_classes,
                       j.title, j.file_type, j.pages, j.page_range, j.copies, j.sheets,
                       j.printer_name, j.paper, j.duplex, j.color, j.unit_price, j.amount,
                       j.is_free, j.override_reason, j.status, j.paid_status, j.note, j.saved_path
                FROM print_jobs j
                LEFT JOIN requesters r ON j.requester_id = r.id
                ORDER BY j.id ASC
            """)
            jobs = cur.fetchall()

            type_vn = {"teacher": "Giáo viên", "class": "Lớp", "other": "Khác"}
            duplex_vn = {0: "1 mặt", 1: "2 mặt (dài)", 2: "2 mặt (ngắn)", 3: "Booklet"}
            paid_vn = {"unpaid": "Chưa thu", "paid": "Đã thu"}

            for row_idx, job in enumerate(jobs, start=2):
                req_type = type_vn.get(job[4], job[4] or "")
                dup_mode = duplex_vn.get(job[14], "1 mặt")
                color_mode = "Màu" if job[15] == 1 else "Đen trắng"
                paid_text = paid_vn.get(job[21], job[21] or "")

                row_data = [
                    job[0], job[1], job[2], job[3] or "Khác", req_type, job[5] or "",
                    job[6], job[7], job[8], job[9] or "Tất cả", job[10],
                    job[11], job[12] or "", job[13], dup_mode, color_mode,
                    job[16], job[17], "Có" if job[18] else "Không", job[19] or "",
                    job[20], paid_text, job[22] or "", job[23] or ""
                ]
                ws_log.append(row_data)

                ws_log.cell(row=row_idx, column=17).number_format = '#,##0 "đ"'
                ws_log.cell(row=row_idx, column=18).number_format = '#,##0 "đ"'
                for c_idx in range(1, len(row_data) + 1):
                    ws_log.cell(row=row_idx, column=c_idx).border = thin_border

            ws_log.freeze_panes = "A2"
            ws_log.auto_filter.ref = f"A1:{get_column_letter(len(headers_log))}{max(len(jobs) + 1, 1)}"

            has_jobs = len(jobs) > 0
            last_row = len(jobs) + 1

            # ==================== SHEET 2: TỔNG HỢP GIÁO VIÊN ====================
            ws_teacher = wb.create_sheet(title="Tổng hợp Giáo viên")
            headers_teacher = ["Mã GV", "Họ và tên giáo viên", "Tổ chuyên môn", "Tổng lượt in", "Tổng số tờ in", "Thành tiền (đ)", "Ghi chú"]
            ws_teacher.append(headers_teacher)
            for col_idx in range(1, len(headers_teacher) + 1):
                cell = ws_teacher.cell(row=1, column=col_idx)
                cell.font = header_font
                cell.fill = sub_fill
                cell.alignment = Alignment(horizontal="center", vertical="center")

            cur.execute("SELECT id, name, department, note FROM requesters WHERE type = 'teacher' AND active = 1 ORDER BY name ASC")
            teachers = cur.fetchall()

            for idx, t in enumerate(teachers, start=2):
                t_name = t[1]
                if has_jobs:
                    formula_count = (
                        f'=COUNTIFS(\'Nhật ký in\'!$D$2:$D${last_row}, B{idx}, '
                        f'\'Nhật ký in\'!$U$2:$U${last_row}, "<>cancelled", '
                        f'\'Nhật ký in\'!$U$2:$U${last_row}, "<>error")'
                    )
                    formula_sheets = (
                        f'=SUMIFS(\'Nhật ký in\'!$L$2:$L${last_row}, \'Nhật ký in\'!$D$2:$D${last_row}, B{idx}, '
                        f'\'Nhật ký in\'!$U$2:$U${last_row}, "<>cancelled", '
                        f'\'Nhật ký in\'!$U$2:$U${last_row}, "<>error")'
                    )
                    formula_amount = (
                        f'=SUMIFS(\'Nhật ký in\'!$R$2:$R${last_row}, \'Nhật ký in\'!$D$2:$D${last_row}, B{idx}, '
                        f'\'Nhật ký in\'!$U$2:$U${last_row}, "<>cancelled", '
                        f'\'Nhật ký in\'!$U$2:$U${last_row}, "<>error")'
                    )
                else:
                    formula_count = 0
                    formula_sheets = 0
                    formula_amount = 0

                ws_teacher.append([t[0], t_name, t[2] or "", formula_count, formula_sheets, formula_amount, t[3] or ""])
                ws_teacher.cell(row=idx, column=6).number_format = '#,##0 "đ"'
                for c_idx in range(1, len(headers_teacher) + 1):
                    ws_teacher.cell(row=idx, column=c_idx).border = thin_border

            ws_teacher.freeze_panes = "A2"
            ws_teacher.auto_filter.ref = f"A1:G{max(len(teachers) + 1, 1)}"

            # ==================== SHEET 3: TỔNG HỢP 42 LỚP ====================
            ws_class = wb.create_sheet(title="Tổng hợp 42 Lớp")
            headers_class = ["Khối", "Lớp", "Tổng lượt in", "Tổng số tờ in", "Thành tiền (đ)"]
            ws_class.append(headers_class)
            for col_idx in range(1, len(headers_class) + 1):
                cell = ws_class.cell(row=1, column=col_idx)
                cell.font = header_font
                cell.fill = sub_fill
                cell.alignment = Alignment(horizontal="center", vertical="center")

            cur.execute("SELECT id, name, grade FROM requesters WHERE type = 'class' AND active = 1 ORDER BY grade ASC, name ASC")
            classes = cur.fetchall()

            rng_req = f"'Nhật ký in'!$D$2:$D${last_row}"
            rng_rel = f"'Nhật ký in'!$F$2:$F${last_row}"
            rng_stat = f"'Nhật ký in'!$U$2:$U${last_row}"
            rng_sheets = f"'Nhật ký in'!$L$2:$L${last_row}"
            rng_amt = f"'Nhật ký in'!$R$2:$R${last_row}"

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
                    formula_sheets = f'=SUMPRODUCT({match_expr}, {valid_expr}, {rng_sheets})'
                    formula_amount = f'=SUMPRODUCT({match_expr}, {valid_expr}, {rng_amt})'
                else:
                    formula_count = 0
                    formula_sheets = 0
                    formula_amount = 0

                ws_class.append([f"Khối {c[2]}" if c[2] else "", c_name, formula_count, formula_sheets, formula_amount])
                ws_class.cell(row=idx, column=5).number_format = '#,##0 "đ"'
                for c_idx in range(1, len(headers_class) + 1):
                    ws_class.cell(row=idx, column=c_idx).border = thin_border

            ws_class.freeze_panes = "A2"

            col_widths_log = [8, 19, 14, 22, 12, 14, 32, 10, 10, 14, 10, 12, 22, 10, 14, 12, 14, 16, 10, 16, 12, 12, 20, 30]
            for col_idx, width in enumerate(col_widths_log, start=1):
                ws_log.column_dimensions[get_column_letter(col_idx)].width = width

            col_widths_teacher = [10, 25, 20, 14, 15, 18, 25]
            for col_idx, width in enumerate(col_widths_teacher, start=1):
                ws_teacher.column_dimensions[get_column_letter(col_idx)].width = width

            col_widths_class = [12, 12, 14, 15, 18]
            for col_idx, width in enumerate(col_widths_class, start=1):
                ws_class.column_dimensions[get_column_letter(col_idx)].width = width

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
