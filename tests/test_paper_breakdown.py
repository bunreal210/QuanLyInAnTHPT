import json
import os
import sys
import unittest

import openpyxl
import pymupdf

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

from tests._test_helpers import IsolatedTestDBMixin
from app.db.connection import get_connection, init_db
from app.db.models import (
    add_requester,
    create_print_job,
    get_print_job_by_id,
    get_requesters,
    update_print_job_status,
)
from app.services.cloud_sync import export_sync_package, import_sync_packages
from app.services.excel_sync import export_full_excel
from app.services.paper_stats import (
    calculate_paper_sheet_breakdown,
    format_cover_mode_vn,
    format_sheet_breakdown_short,
    is_cover_media_type,
    resolve_job_paper_breakdown,
)
from app.services.pricing import calculate_print_cost
from app.services.receipt import generate_receipt_pdf
from app.services.reports import get_dashboard_summary, get_report_by_requesters


class PaperBreakdownTests(unittest.TestCase, IsolatedTestDBMixin):
    @classmethod
    def setUpClass(cls):
        cls.setup_isolated_db()

    @classmethod
    def tearDownClass(cls):
        cls.teardown_isolated_db()

    def setUp(self):
        conn = get_connection()
        try:
            with conn:
                conn.execute("DELETE FROM sync_queue")
                conn.execute("DELETE FROM print_jobs")
        finally:
            conn.close()

    def test_breakdown_and_pricing_all_modes(self):
        # A3: 1 mat, 2 mat, 2-up, booklet
        a3_simplex = calculate_paper_sheet_breakdown(pages_count=5, copies=3, paper="A3", duplex=0)
        self.assertEqual((a3_simplex["sheets_a3"], a3_simplex["sheets_a4_regular"], a3_simplex["sheets_a4_cover"]), (15, 0, 0))

        a3_duplex = calculate_paper_sheet_breakdown(pages_count=5, copies=10, paper="A3 (297 x 420 mm)", duplex=1)
        self.assertEqual((a3_duplex["sheets_a3"], a3_duplex["sheets_a4_regular"], a3_duplex["sheets_a4_cover"]), (30, 0, 0))

        a3_2up = calculate_paper_sheet_breakdown(pages_count=8, copies=2, paper="A3", duplex=1, nup=2)
        self.assertEqual((a3_2up["sheets_a3"], a3_2up["total_sheets"]), (4, 4))

        a3_booklet = calculate_paper_sheet_breakdown(pages_count=12, copies=5, paper="A3", duplex=3, is_booklet=True)
        self.assertEqual((a3_booklet["sheets_a3"], a3_booklet["total_sheets"]), (15, 15))

        # A4 thuong (cover_mode=0)
        a4_reg = calculate_print_cost(pages_count=10, copies=4, paper="A4", duplex=1, color=0, cover_mode=0)
        self.assertEqual(a4_reg["sheets_a3"], 0)
        self.assertEqual(a4_reg["sheets_a4_regular"], 20)
        self.assertEqual(a4_reg["sheets_a4_cover"], 0)
        self.assertEqual(a4_reg["total_sheets"], 20)

        # A4 bia truoc (cover_mode=1): 11 trang, in 2 mat -> 1 bia + ceil(10/2)=5 ruot = 6 to/ban
        a4_cov1 = calculate_print_cost(pages_count=11, copies=10, paper="A4", duplex=1, color=0, cover_mode=1)
        self.assertEqual(a4_cov1["sheets_a4_cover"], 10)
        self.assertEqual(a4_cov1["sheets_a4_regular"], 50)
        self.assertEqual(a4_cov1["total_sheets"], 60)

        # A4 bia truoc & sau (cover_mode=2): 10 trang, in 2 mat -> 2 bia + ceil(8/2)=4 ruot = 6 to/ban
        a4_cov2 = calculate_print_cost(pages_count=10, copies=5, paper="A4", duplex=1, color=0, cover_mode=2)
        self.assertEqual(a4_cov2["sheets_a4_cover"], 10)
        self.assertEqual(a4_cov2["sheets_a4_regular"], 20)
        self.assertEqual(a4_cov2["total_sheets"], 30)

        # A4 toan bo bia (cover_mode=3)
        a4_cov3 = calculate_print_cost(pages_count=4, copies=7, paper="A4", duplex=1, color=0, cover_mode=3)
        self.assertEqual(a4_cov3["sheets_a4_cover"], 14)
        self.assertEqual(a4_cov3["sheets_a4_regular"], 0)
        self.assertEqual(a4_cov3["total_sheets"], 14)

        # File 1 trang voi cover_mode=2 -> 1 to bia, 0 ruot
        a4_one_page = calculate_paper_sheet_breakdown(pages_count=1, copies=3, paper="A4", duplex=1, cover_mode=2)
        self.assertEqual((a4_one_page["sheets_a4_cover"], a4_one_page["sheets_a4_regular"]), (3, 0))

        # Media type giay bia / thick paper khi cover_mode=0
        self.assertTrue(is_cover_media_type("Thick Paper"))
        self.assertTrue(is_cover_media_type("Giấy bìa cứng 180gsm"))
        self.assertFalse(is_cover_media_type("Plain Paper"))
        self.assertFalse(is_cover_media_type("Mặc định Driver"))
        self.assertFalse(is_cover_media_type("0"))

        a4_thick = calculate_print_cost(
            pages_count=2, copies=10, paper="A4", duplex=0, color=0, cover_mode=0, media_type="Thick Paper"
        )
        self.assertEqual((a4_thick["sheets_a4_cover"], a4_thick["sheets_a4_regular"]), (20, 0))

        # A5 khong nam trong 3 cot A3 / A4 thuong / A4 bia
        a5_bd = calculate_paper_sheet_breakdown(pages_count=4, copies=2, paper="A5", duplex=1)
        self.assertEqual((a5_bd["sheets_a3"], a5_bd["sheets_a4_regular"], a5_bd["sheets_a4_cover"]), (0, 0, 0))
        self.assertEqual(a5_bd["sheets_other"], 4)

        # Booklet A4 voi cover_mode=1: 16 trang = 4 to/ban -> 1 bia + 3 ruot
        a4_bk_cov = calculate_paper_sheet_breakdown(pages_count=16, copies=2, paper="A4", duplex=3, is_booklet=True, cover_mode=1)
        self.assertEqual((a4_bk_cov["sheets_a4_cover"], a4_bk_cov["sheets_a4_regular"]), (2, 6))

        self.assertEqual(format_cover_mode_vn(2), "Bìa trước & sau")
        self.assertIn("10 tờ A4 bìa", format_sheet_breakdown_short(0, 50, 10))
        self.assertIn("20 tờ A3", format_sheet_breakdown_short(20, 0, 0))

    def test_migration_backfill_and_create_job_autofill(self):
        gv_id = add_requester("GV Backfill Test", "teacher", "Toán")

        # Gia lap 3 ban ghi cu co 3 cot phan loai = 0
        conn = get_connection()
        try:
            with conn:
                conn.execute(
                    "INSERT INTO print_jobs (requester_id, title, file_type, pages, copies, sheets, paper, duplex, cover_mode, media_type, amount, status) "
                    "VALUES (?, 'Legacy A3', 'pdf', 4, 10, 20, 'A3', 1, 0, '', 14000, 'printed')",
                    (gv_id,),
                )
                conn.execute(
                    "INSERT INTO print_jobs (requester_id, title, file_type, pages, copies, sheets, paper, duplex, cover_mode, media_type, amount, status) "
                    "VALUES (?, 'Legacy A4 Cover', 'pdf', 11, 10, 60, 'A4', 1, 1, '', 21000, 'printed')",
                    (gv_id,),
                )
                conn.execute(
                    "INSERT INTO print_jobs (requester_id, title, file_type, pages, copies, sheets, paper, duplex, cover_mode, media_type, amount, status) "
                    "VALUES (?, 'Legacy A4 Thick', 'pdf', 2, 5, 10, 'A4', 0, 0, 'Giấy bìa', 2500, 'printed')",
                    (gv_id,),
                )
        finally:
            conn.close()

        # Goi init_db() de backfill
        init_db()
        init_db()  # idempotent check

        conn = get_connection()
        try:
            rows = {
                r["title"]: (r["sheets_a3"], r["sheets_a4_regular"], r["sheets_a4_cover"])
                for r in conn.execute("SELECT title, sheets_a3, sheets_a4_regular, sheets_a4_cover FROM print_jobs")
            }
        finally:
            conn.close()

        self.assertEqual(rows["Legacy A3"], (20, 0, 0))
        self.assertEqual(rows["Legacy A4 Cover"], (0, 50, 10))
        self.assertEqual(rows["Legacy A4 Thick"], (0, 0, 10))

        # create_print_job tu tinh neu caller khong truyen 3 cot
        jid = create_print_job({
            "requester_id": gv_id,
            "title": "Auto Fill Job",
            "file_type": "pdf",
            "pages": 10,
            "copies": 3,
            "sheets": 18,
            "paper": "A4",
            "duplex": 1,
            "cover_mode": 2,
            "amount": 6300,
            "status": "printed",
        })
        saved = get_print_job_by_id(jid)
        self.assertEqual((saved["sheets_a3"], saved["sheets_a4_regular"], saved["sheets_a4_cover"]), (0, 12, 6))

    def test_reports_excel_and_receipt_breakdown(self):
        gv_id = add_requester("Cô Hạnh Báo Cáo", "teacher", "Văn")
        c10 = [r for r in get_requesters("class") if r["name"] == "10A3"][0]

        create_print_job({
            "requester_id": gv_id, "related_classes": "10A3",
            "title": "Đề thi A3", "file_type": "pdf",
            "pages": 4, "copies": 10, "sheets": 20, "sheets_a3": 20,
            "sheets_a4_regular": 0, "sheets_a4_cover": 0,
            "paper": "A3", "duplex": 1, "amount": 14000, "status": "printed"
        })
        create_print_job({
            "requester_id": gv_id,
            "title": "Giáo trình có bìa", "file_type": "pdf",
            "pages": 11, "copies": 10, "sheets": 60, "sheets_a3": 0,
            "sheets_a4_regular": 50, "sheets_a4_cover": 10,
            "paper": "A4", "duplex": 1, "cover_mode": 1, "amount": 21000, "status": "printed"
        })
        jid_cancel = create_print_job({
            "requester_id": gv_id,
            "title": "Bản hủy", "file_type": "pdf",
            "pages": 4, "copies": 10, "sheets": 20, "sheets_a3": 20,
            "paper": "A3", "duplex": 1, "amount": 14000, "status": "pending"
        })
        update_print_job_status(jid_cancel, "cancelled")

        create_print_job({
            "requester_id": c10["id"],
            "title": "Phiếu A4 thường", "file_type": "pdf",
            "pages": 2, "copies": 40, "sheets": 40,
            "paper": "A4", "duplex": 1, "amount": 14000, "status": "printed"
        })

        # 1. Dashboard & Reports
        dash = get_dashboard_summary()
        self.assertEqual(dash["today_sheets_a3"], 20)
        self.assertEqual(dash["today_sheets_a4_regular"], 90)
        self.assertEqual(dash["today_sheets_a4_cover"], 10)
        self.assertEqual(dash["today_sheets"], 120)

        rep = get_report_by_requesters("all")
        gv_rep = [r for r in rep if r["id"] == gv_id][0]
        self.assertEqual(gv_rep["total_sheets_a3"], 20)
        self.assertEqual(gv_rep["total_sheets_a4_regular"], 50)
        self.assertEqual(gv_rep["total_sheets_a4_cover"], 10)
        self.assertEqual(gv_rep["total_sheets"], 80)

        # 2. Excel export (4 sheets + formulas)
        excel_path = os.path.join(self._tmp_dir, "Test_PaperBreakdown.xlsx")
        ok, msg = export_full_excel(excel_path)
        self.assertTrue(ok, msg)

        wb = openpyxl.load_workbook(excel_path, data_only=False)
        self.assertEqual(
            wb.sheetnames,
            ["Nhật ký in", "Tổng hợp Giáo viên", "Tổng hợp 42 Lớp", "Tổng hợp theo loại giấy"]
        )

        ws_log = wb["Nhật ký in"]
        log_headers = [ws_log.cell(1, c).value for c in range(1, ws_log.max_column + 1)]
        c_a3 = log_headers.index("Tờ A3") + 1
        c_a4_reg = log_headers.index("Tờ A4 thường") + 1
        c_a4_cov = log_headers.index("Tờ A4 bìa") + 1
        self.assertEqual((ws_log.cell(2, c_a3).value, ws_log.cell(2, c_a4_reg).value, ws_log.cell(2, c_a4_cov).value), (20, 0, 0))
        self.assertEqual((ws_log.cell(3, c_a3).value, ws_log.cell(3, c_a4_reg).value, ws_log.cell(3, c_a4_cov).value), (0, 50, 10))

        ws_t = wb["Tổng hợp Giáo viên"]
        self.assertIn("SUMIFS", str(ws_t.cell(2, 5).value))  # Tờ A3
        self.assertIn("SUMIFS", str(ws_t.cell(2, 6).value))  # Tờ A4 thường
        self.assertIn("SUMIFS", str(ws_t.cell(2, 7).value))  # Tờ A4 bìa
        self.assertEqual(ws_t.cell(ws_t.max_row, 2).value, "TỔNG CỘNG")

        ws_c = wb["Tổng hợp 42 Lớp"]
        self.assertIn("SUMPRODUCT", str(ws_c.cell(2, 4).value))
        self.assertIn("SUMPRODUCT", str(ws_c.cell(2, 5).value))
        self.assertIn("SUMPRODUCT", str(ws_c.cell(2, 6).value))
        self.assertEqual(ws_c.cell(ws_c.max_row, 2).value, "TỔNG CỘNG")

        ws_p = wb["Tổng hợp theo loại giấy"]
        self.assertEqual(ws_p.cell(2, 1).value, "Giấy A3")
        self.assertEqual(ws_p.cell(3, 1).value, "Giấy A4 thường")
        self.assertEqual(ws_p.cell(4, 1).value, "Giấy A4 bìa")
        self.assertIn("SUMIFS", str(ws_p.cell(2, 2).value))
        self.assertIn("SUMIFS", str(ws_p.cell(3, 2).value))
        self.assertIn("SUMIFS", str(ws_p.cell(4, 2).value))
        wb.close()

        # 3. PDF Receipt
        receipt_path = os.path.join(self._tmp_dir, "Test_Receipt_Breakdown.pdf")
        jobs_for_receipt = [
            {"created_at": "2026-12-19 08:00:00", "title": "Đề thi A3", "pages": 4, "copies": 10, "sheets": 20, "sheets_a3": 20, "sheets_a4_regular": 0, "sheets_a4_cover": 0, "amount": 14000},
            {"created_at": "2026-12-19 09:00:00", "title": "Giáo trình bìa", "pages": 11, "copies": 10, "sheets": 60, "paper": "A4", "duplex": 1, "cover_mode": 1, "amount": 21000},
        ]
        generate_receipt_pdf("Cô Hạnh Báo Cáo", "teacher", "Văn", jobs_for_receipt, receipt_path)
        doc = pymupdf.open(receipt_path)
        text = "\n".join(p.get_text() for p in doc).replace("\xa0", " ")
        doc.close()
        self.assertIn("A3", text)
        self.assertIn("A4 thường", text)
        self.assertIn("A4 bìa", text)
        self.assertIn("Chi tiết giấy in: A3: 20 tờ", text)
        self.assertIn("A4 thường: 50 tờ", text)
        self.assertIn("A4 bìa: 10 tờ", text)
        self.assertIn("TỔNG CỘNG (2 lượt):", text)

    def test_cloud_sync_preserves_and_backfills_breakdown(self):
        sync_dir = os.path.join(self._tmp_dir, "cloud_paper_test")
        os.makedirs(sync_dir, exist_ok=True)
        remote_file = os.path.join(sync_dir, "sync_OTHER-PC.json")
        payload = {
            "version": "2.0",
            "machine_name": "OTHER-PC",
            "requesters": [
                {"id": 500, "name": "Thầy Minh Cloud", "type": "teacher", "department": "Hóa", "student_count": 0, "active": 1}
            ],
            "jobs": [
                {
                    "requester_id": 500,
                    "title": "Đề Cloud Cũ Có Bìa",
                    "file_type": "pdf",
                    "pages": 11,
                    "copies": 4,
                    "sheets": 24,
                    "paper": "A4",
                    "duplex": 1,
                    "cover_mode": 1,
                    "amount": 8400,
                    "status": "printed",
                    "paid_status": "unpaid",
                    "created_at": "2026-12-19 07:30:00",
                },
                {
                    "requester_id": 500,
                    "title": "Đề Cloud Mới A3",
                    "file_type": "pdf",
                    "pages": 4,
                    "copies": 5,
                    "sheets": 10,
                    "sheets_a3": 10,
                    "sheets_a4_regular": 0,
                    "sheets_a4_cover": 0,
                    "paper": "A3",
                    "duplex": 1,
                    "amount": 7000,
                    "status": "printed",
                    "paid_status": "unpaid",
                    "created_at": "2026-12-19 07:45:00",
                },
            ],
        }
        with open(remote_file, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False)

        ok, _ = import_sync_packages(sync_dir)
        self.assertTrue(ok)
        ok_exp, _ = export_sync_package(sync_dir)
        self.assertTrue(ok_exp)

        conn = get_connection()
        try:
            rows = {
                r["title"]: (r["sheets_a3"], r["sheets_a4_regular"], r["sheets_a4_cover"])
                for r in conn.execute("SELECT title, sheets_a3, sheets_a4_regular, sheets_a4_cover FROM print_jobs")
            }
        finally:
            conn.close()

        self.assertEqual(rows["Đề Cloud Cũ Có Bìa"], (0, 20, 4))
        self.assertEqual(rows["Đề Cloud Mới A3"], (10, 0, 0))

    def test_ui_history_and_report_paper_columns(self):
        os.environ["QT_QPA_PLATFORM"] = "offscreen"
        from PySide6.QtWidgets import QApplication
        from app.ui.main_window import MainWindow

        gv_id = add_requester("GV UI Paper", "teacher", "Anh")
        create_print_job({
            "requester_id": gv_id, "title": "UI A3 Job", "file_type": "pdf",
            "pages": 4, "copies": 5, "sheets": 10, "paper": "A3", "duplex": 1,
            "amount": 7000, "status": "printed"
        })
        create_print_job({
            "requester_id": gv_id, "title": "UI A4 Cover Job", "file_type": "pdf",
            "pages": 6, "copies": 5, "sheets": 20, "paper": "A4", "duplex": 1,
            "cover_mode": 2, "amount": 7000, "status": "printed"
        })

        app = QApplication.instance() or QApplication([])
        win = MainWindow()
        win.tabs.setCurrentIndex(1)  # Tab Lịch sử in
        app.processEvents()
        win.cb_history_filter.setCurrentText("Toàn bộ")
        win.load_history_data()

        self.assertEqual(win.table_history.columnCount(), 15)
        self.assertIn("A3: 10 tờ", win.lbl_history_summary.text())
        self.assertIn("A4 thường: 10 tờ", win.lbl_history_summary.text())
        self.assertIn("A4 bìa: 10 tờ", win.lbl_history_summary.text())

        # Row 0 is newest ("UI A4 Cover Job"): 0 A3, 10 A4 regular, 10 A4 cover, 20 total
        self.assertEqual(win.table_history.item(0, 8).text(), "0")
        self.assertEqual(win.table_history.item(0, 9).text(), "10")
        self.assertEqual(win.table_history.item(0, 10).text(), "10")
        self.assertEqual(win.table_history.item(0, 11).text(), "20")

        win.tabs.setCurrentIndex(2)  # Tab Báo cáo & Thu tiền
        app.processEvents()
        win.cb_report_time.setCurrentIndex(win.cb_report_time.findData("all"))
        win.load_report_data()

        self.assertEqual(win.table_report.columnCount(), 11)
        self.assertIn("A3: 10", win.lbl_dash_today.text())
        self.assertIn("A4 thường: 10", win.lbl_dash_today.text())
        self.assertIn("A4 bìa: 10", win.lbl_dash_today.text())
        self.assertIn("A3: 10 tờ", win.lbl_report_paper_summary.text())
        self.assertIn("A4 thường: 10 tờ", win.lbl_report_paper_summary.text())
        self.assertIn("A4 bìa: 10 tờ", win.lbl_report_paper_summary.text())
        self.assertEqual(win.table_report.item(0, 5).text(), "10")
        self.assertEqual(win.table_report.item(0, 6).text(), "10")
        self.assertEqual(win.table_report.item(0, 7).text(), "10")
        self.assertEqual(win.table_report.item(0, 8).text(), "30")
        win.close()


if __name__ == "__main__":
    unittest.main()
