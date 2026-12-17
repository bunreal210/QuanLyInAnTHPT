import json
import os
import sys
import tempfile
import unittest

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

import openpyxl
import pymupdf
from PIL import Image

from tests._test_helpers import IsolatedTestDBMixin
from app.db.connection import init_db
from app.db.models import (
    add_price_rule, add_requester, create_preset, create_print_job,
    delete_preset, get_pending_sync_count, get_preset_by_id, get_presets,
    get_price, get_print_job_by_id, get_requesters, normalize_paper_name,
    save_or_update_printer, set_setting, update_class_student_count,
    update_print_job_status
)
from app.services.booklet import scale_pdf_to_target_paper, split_cover_and_body_pdf
from app.services.cloud_sync import import_sync_packages
from app.services.converter import convert_image_to_pdf, parse_page_ranges_strict
from app.services.excel_sync import export_full_excel
from app.services.pricing import calculate_print_cost
from app.services.printer import (
    create_sample_test_pdf, get_printer_tray_code, list_windows_printers
)
from app.services.receipt import generate_receipt_pdf
from app.services.reports import (
    get_dashboard_summary, get_report_by_requesters, mark_jobs_as_paid
)
from app.services.win_driver import (
    deserialize_devmode, get_default_devmode_bytes, get_printer_capabilities,
    parse_devmode_bytes, print_pdf_via_gdi, serialize_devmode,
    update_devmode_bytes
)


class DriverAndUpgradesTests(unittest.TestCase, IsolatedTestDBMixin):
    @classmethod
    def setUpClass(cls):
        cls.setup_isolated_db()
        set_setting("storage_dir", os.path.join(cls._tmp_dir, "DeDaIn"))
        set_setting("excel_path", os.path.join(cls._tmp_dir, "DeDaIn", "TongHopInAn.xlsx"))

    @classmethod
    def tearDownClass(cls):
        cls.teardown_isolated_db()

    def test_win_driver_capabilities_and_devmode_roundtrip(self):
        printers = list_windows_printers()
        self.assertGreater(len(printers), 0)

        for p in printers:
            pname = p["windows_name"]
            caps = get_printer_capabilities(pname)
            self.assertEqual(caps["printer_name"], pname)
            dm = caps.get("default_devmode_bytes") or get_default_devmode_bytes(pname)
            if not dm:
                continue
            parsed = parse_devmode_bytes(dm, caps)
            self.assertGreaterEqual(parsed["total_bytes"], 220)

            # No-op update must preserve exact binary dmDriverExtra bytes
            dm_noop = update_devmode_bytes(pname, dm, {})
            self.assertIsNotNone(dm_noop)
            self.assertEqual(len(dm), len(dm_noop))
            self.assertEqual(dm[parsed["dm_size"]:], dm_noop[parsed["dm_size"]:])

            # Base64 serialization round-trip
            b64 = serialize_devmode(dm)
            self.assertEqual(deserialize_devmode(b64), dm)

        # Verify real driver bincodes on installed Ricoh/Konica if present
        installed_names = {p["windows_name"] for p in printers}
        if "RICOH MP 7503 PCL 6" in installed_names:
            self.assertEqual(get_printer_tray_code("RICOH MP 7503 PCL 6", "tray2"), 3)
        if "KONICA MINOLTA Universal PCL v3.9.13" in installed_names:
            self.assertEqual(get_printer_tray_code("KONICA MINOLTA Universal PCL v3.9.13", "tray2"), 258)

    def test_gdi_print_to_microsoft_pdf_end_to_end(self):
        printers = {p["windows_name"] for p in list_windows_printers()}
        if "Microsoft Print to PDF" not in printers:
            self.skipTest("Microsoft Print to PDF not installed")

        src_pdf = os.path.join(self._tmp_dir, "gdi_src.pdf")
        out_pdf = os.path.join(self._tmp_dir, "gdi_printed_out.pdf")
        create_sample_test_pdf(src_pdf, "GDI E2E")

        dm = get_default_devmode_bytes("Microsoft Print to PDF")
        res = print_pdf_via_gdi(
            printer_name="Microsoft Print to PDF",
            pdf_path=src_pdf,
            devmode_bytes=dm,
            overrides={"color": 1, "orientation": "portrait"},
            doc_title="E2E GDI Test",
            scale_mode="fit",
            render_dpi=150,
            copies=1,
            collate=True,
            output_file=out_pdf,
        )
        self.assertTrue(res["success"], res.get("error"))
        self.assertEqual(res["pages_sent"], 2)
        self.assertTrue(os.path.exists(out_pdf))
        doc = pymupdf.open(out_pdf)
        self.assertEqual(len(doc), 2)
        doc.close()

    def test_normalize_paper_and_printer_pricing(self):
        self.assertEqual(normalize_paper_name("A4 (210 x 297 mm)"), "A4")
        self.assertEqual(normalize_paper_name("A3 (297 x 420 mm)"), "A3")
        self.assertEqual(normalize_paper_name("Letter (8.5\" x 11\")"), "Letter")

        save_or_update_printer("RICOH_TEST", "Ricoh Test", 0, 1, "A4,A3")
        from app.db.models import get_printer_by_windows_name
        pr = get_printer_by_windows_name("RICOH_TEST")
        add_price_rule("A4", 0, 1, 290.0, printer_id=pr["id"], unit_type="sheet")

        cost = calculate_print_cost(pages_count=4, copies=10, printer_id=pr["id"], paper="A4 (210 x 297 mm)", duplex=1, color=0)
        self.assertEqual(cost["unit_price"], 290.0)
        self.assertEqual(cost["total_sheets"], 20)
        self.assertEqual(cost["amount"], 5800.0)

        # Preset with full driver DEVMODE b64
        b64 = serialize_devmode(b"FAKE_DEVMODE_BYTES_12345")
        pid = create_preset({
            "name": "Preset Ricoh Test",
            "printer_name": "RICOH_TEST",
            "paper": "A4",
            "paper_code": 9,
            "tray_code": 3,
            "media_type": 512,
            "resolution_dpi": 600,
            "collate_copies": 1,
            "scale_mode": "fit",
            "scale_percent": 100,
            "devmode_b64": b64,
            "driver_summary": "A4 | Đen trắng | 2 mặt dài",
        })
        loaded = get_preset_by_id(pid)
        self.assertEqual(loaded["devmode_b64"], b64)
        self.assertEqual(loaded["tray_code"], 3)
        self.assertEqual(loaded["resolution_dpi"], 600)

    def test_strict_page_ranges_and_landscape_image(self):
        pages, err = parse_page_ranges_strict("1-2, 4", 5)
        self.assertIsNone(err)
        self.assertEqual(pages, [1, 2, 4])

        bad_pages, bad_err = parse_page_ranges_strict("5-2", 5)
        self.assertEqual(bad_pages, [])
        self.assertIsNotNone(bad_err)

        bad_pages2, bad_err2 = parse_page_ranges_strict("1, 99", 5)
        self.assertEqual(bad_pages2, [])
        self.assertIsNotNone(bad_err2)

        # Landscape image -> landscape PDF page
        img_path = os.path.join(self._tmp_dir, "landscape.png")
        pdf_path = os.path.join(self._tmp_dir, "landscape.pdf")
        Image.new("RGB", (800, 400), (20, 100, 200)).save(img_path)
        self.assertTrue(convert_image_to_pdf(img_path, pdf_path, paper="A4"))
        doc = pymupdf.open(pdf_path)
        self.assertGreater(doc[0].rect.width, doc[0].rect.height)
        doc.close()

        scaled_pdf = os.path.join(self._tmp_dir, "scaled_portrait.pdf")
        scale_pdf_to_target_paper(pdf_path, scaled_pdf, target_paper="A3", orientation="portrait")
        doc2 = pymupdf.open(scaled_pdf)
        self.assertLess(doc2[0].rect.width, doc2[0].rect.height)
        doc2.close()

    def test_multipage_receipt_pdf(self):
        out_pdf = os.path.join(self._tmp_dir, "multipage_receipt.pdf")
        jobs = [
            {
                "created_at": "2026-12-15 08:00:00",
                "title": f"Đề kiểm tra số {i}",
                "pages": 4,
                "copies": 40,
                "sheets": 80,
                "amount": 28000.0,
            }
            for i in range(1, 36)
        ]
        generate_receipt_pdf("Nguyễn Thị Lan", "teacher", "Sinh học", jobs, out_pdf)
        doc = pymupdf.open(out_pdf)
        self.assertGreaterEqual(len(doc), 2)
        full_text = "\n".join(page.get_text() for page in doc).replace("\xa0", " ")
        doc.close()
        self.assertIn("TỔNG CỘNG (35 lượt)", full_text)
        self.assertIn("Chín trăm tám mươi nghìn đồng", full_text)

    def test_excel_exact_class_formula_and_sync_queue(self):
        req_10a1 = [r for r in get_requesters("class") if r["name"] == "10A1"][0]
        req_10a10 = [r for r in get_requesters("class") if r["name"] == "10A10"][0]
        gv_id = add_requester("GV Test Formula", "teacher", "Lý")

        # 10A10 job + cancelled 10A1 job + valid 10A1 related_classes job
        create_print_job({
            "requester_id": req_10a10["id"], "title": "De 10A10", "file_type": "pdf",
            "pages": 2, "copies": 10, "sheets": 10, "amount": 3500.0, "status": "printed"
        })
        jid_cancel = create_print_job({
            "requester_id": req_10a1["id"], "title": "De 10A1 Cancel", "file_type": "pdf",
            "pages": 2, "copies": 10, "sheets": 10, "amount": 3500.0, "status": "pending"
        })
        update_print_job_status(jid_cancel, "cancelled")
        create_print_job({
            "requester_id": gv_id, "related_classes": "10A1, 10A2", "title": "De Chung", "file_type": "pdf",
            "pages": 2, "copies": 10, "sheets": 20, "amount": 7000.0, "status": "printed"
        })

        self.assertGreater(get_pending_sync_count(), 0)
        ok, _ = export_full_excel()
        self.assertTrue(ok)
        self.assertEqual(get_pending_sync_count(), 0)

        from app.services.excel_sync import get_excel_file_path
        wb = openpyxl.load_workbook(get_excel_file_path(), data_only=False)
        ws_class = wb["Tổng hợp 42 Lớp"]
        formulas = [str(ws_class.cell(r, 4).value) for r in range(2, ws_class.max_row + 1)]
        self.assertTrue(any("SUMPRODUCT" in f and '<>"cancelled"' in f and '<>"error"' in f for f in formulas))
        wb.close()

    def test_cloud_sync_id_remap_and_no_duplicates(self):
        sync_dir = os.path.join(self._tmp_dir, "cloud_remote")
        os.makedirs(sync_dir, exist_ok=True)
        remote_file = os.path.join(sync_dir, "sync_REMOTE-PC-99.json")
        payload = {
            "version": "2.0",
            "machine_name": "REMOTE-PC-99",
            "requesters": [
                {"id": 9999, "name": "Cô Mai Remote", "type": "teacher", "department": "Anh", "student_count": 0, "active": 1}
            ],
            "jobs": [
                {
                    "requester_id": 9999,
                    "title": "Đề Anh Remote",
                    "file_type": "pdf",
                    "pages": 4,
                    "copies": 30,
                    "sheets": 60,
                    "amount": 21000.0,
                    "status": "printed",
                    "paid_status": "unpaid",
                    "created_at": "2026-12-15 09:00:00"
                }
            ]
        }
        with open(remote_file, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False)

        ok1, _ = import_sync_packages(sync_dir)
        self.assertTrue(ok1)

        # Update remote paid_status and re-import -> must NOT duplicate requester or job!
        payload["jobs"][0]["paid_status"] = "paid"
        with open(remote_file, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False)
        ok2, _ = import_sync_packages(sync_dir)
        self.assertTrue(ok2)

        teachers = [t for t in get_requesters("teacher") if t["name"] == "Cô Mai Remote"]
        self.assertEqual(len(teachers), 1)
        rep = get_report_by_requesters("all")
        mai_rep = [r for r in rep if r["name"] == "Cô Mai Remote"][0]
        self.assertEqual(mai_rep["job_count"], 1)
        self.assertEqual(mai_rep["debt_amount"], 0.0)

    def test_reports_exclude_error_and_include_class_grade(self):
        c10 = [r for r in get_requesters("class") if r["name"] == "10A2"][0]
        j_ok = create_print_job({
            "requester_id": c10["id"], "title": "OK Job", "file_type": "pdf",
            "pages": 2, "copies": 5, "sheets": 5, "amount": 1750.0, "status": "printed"
        })
        j_err = create_print_job({
            "requester_id": c10["id"], "title": "Err Job", "file_type": "pdf",
            "pages": 2, "copies": 5, "sheets": 5, "amount": 1750.0, "status": "error"
        })
        rep = get_report_by_requesters("all")
        row_10a2 = [r for r in rep if r["id"] == c10["id"]][0]
        self.assertEqual(row_10a2["grade"], 10)
        self.assertEqual(row_10a2["total_sheets"], 5)
        mark_jobs_as_paid(job_ids=[j_ok, j_err])
        self.assertEqual(get_print_job_by_id(j_ok)["paid_status"], "paid")
        self.assertEqual(get_print_job_by_id(j_err)["paid_status"], "unpaid")

    def test_pyside6_ui_offscreen_smoke(self):
        os.environ["QT_QPA_PLATFORM"] = "offscreen"
        from PySide6.QtWidgets import QApplication, QMessageBox
        from app.ui.main_window import MainWindow
        from app.ui.print_config_dialog import PrintConfigDialog

        app = QApplication.instance() or QApplication([])
        # Silence modal info/warning popups during automated smoke test
        orig_info = QMessageBox.information
        orig_warn = QMessageBox.warning
        QMessageBox.information = staticmethod(lambda *a, **kw: QMessageBox.Ok)
        QMessageBox.warning = staticmethod(lambda *a, **kw: QMessageBox.Ok)
        try:
            win = MainWindow()
            win.load_initial_data()

            # Test lazy-tab safety: call mark_history_and_reports_dirty before tabs 1/2 are built
            win.mark_history_and_reports_dirty()

            # Switch through all 6 tabs (triggers lazy building + data loading)
            for idx in range(win.tabs.count()):
                win.tabs.setCurrentIndex(idx)
                app.processEvents()

            # Test previously broken methods
            win.save_general_settings()
            win.txt_new_gv_name.setText("GV UI Smoke")
            win.txt_new_gv_dept.setText("Tin")
            win.add_new_teacher()
            win.table_classes.selectRow(0)
            win.sp_edit_student_count.setValue(46)
            win.save_class_student_count()

            # Test PrintConfigDialog with live printer capabilities
            pname = win.get_selected_printer_name()
            dlg = PrintConfigDialog(win, initial_config=win._get_current_full_config(), printer_name=pname, devmode_bytes=win.current_devmode_bytes)
            cfg = dlg.get_config_from_ui()
            self.assertIn("paper", cfg)
            self.assertIn("print_engine", cfg)
            dlg.close()
            win.close()
        finally:
            QMessageBox.information = orig_info
            QMessageBox.warning = orig_warn


class QuickPresetsTests(unittest.TestCase, IsolatedTestDBMixin):
    @classmethod
    def setUpClass(cls):
        cls.setup_isolated_db()

    @classmethod
    def tearDownClass(cls):
        cls.teardown_isolated_db()

    def test_quick_presets_add_delete_and_no_reseed(self):
        # 1. Default presets are seeded on first init, and deleting one survives init_db()
        initial_presets = get_presets()
        self.assertGreaterEqual(len(initial_presets), 8)
        first_id = initial_presets[0]["id"]
        first_name = initial_presets[0]["name"]

        self.assertTrue(delete_preset(first_id))
        init_db()
        remaining_names = [p["name"] for p in get_presets()]
        self.assertNotIn(first_name, remaining_names)

        # 2. Offscreen PySide6 UI check: dynamic chips, apply, add, delete, dialog sync, empty state
        os.environ["QT_QPA_PLATFORM"] = "offscreen"
        from PySide6.QtWidgets import QApplication, QMessageBox
        from app.ui.main_window import MainWindow
        from app.ui.print_config_dialog import PrintConfigDialog

        app = QApplication.instance() or QApplication([])
        orig_info = QMessageBox.information
        orig_warn = QMessageBox.warning
        orig_question = QMessageBox.question
        QMessageBox.information = staticmethod(lambda *a, **kw: QMessageBox.Ok)
        QMessageBox.warning = staticmethod(lambda *a, **kw: QMessageBox.Ok)
        QMessageBox.question = staticmethod(lambda *a, **kw: QMessageBox.Yes)
        try:
            win = MainWindow()
            win.load_initial_data()
            app.processEvents()

            self.assertEqual(len(win.quick_preset_widgets), len(get_presets()))

            # Create a new custom preset and refresh UI
            custom_id = create_preset({
                "name": "Mẫu Test A3 Màu 1 Mặt",
                "original_paper": "auto",
                "paper": "A3",
                "fit_to_paper": 1,
                "duplex": 0,
                "color": 1,
                "layout_mode": "standard",
                "staple": 0,
                "cover_mode": 0,
                "tray": "auto",
                "copies": 2,
                "orientation": "auto",
            })
            win.refresh_presets_ui(select_preset_id=custom_id)
            app.processEvents()

            widget_entry = next((w for w in win.quick_preset_widgets if w["id"] == custom_id), None)
            self.assertIsNotNone(widget_entry)

            # Clicking apply_btn applies its configuration and syncs cb_presets
            widget_entry["apply_btn"].click()
            app.processEvents()
            self.assertEqual(win.get_selected_paper_canonical(), "A3")
            self.assertEqual(win.cb_duplex.currentData(), 0)
            self.assertEqual(win.cb_color.currentData(), 1)
            self.assertEqual(win.cb_presets.currentData()["id"], custom_id)

            # Deleting via MainWindow.confirm_delete_preset removes from DB, chips, and combo
            self.assertTrue(win.confirm_delete_preset(custom_id, "Mẫu Test A3 Màu 1 Mặt"))
            app.processEvents()
            self.assertIsNone(get_preset_by_id(custom_id))
            self.assertFalse(any(w["id"] == custom_id for w in win.quick_preset_widgets))
            self.assertEqual(win.cb_presets.count(), len(get_presets()) + 1)

            # Deleting via PrintConfigDialog updates MainWindow immediately via presets_changed
            dlg_preset_id = create_preset({
                "name": "Mẫu Test Dialog Delete",
                "paper": "A4",
                "duplex": 1,
                "color": 0,
            })
            win.refresh_presets_ui()
            dlg = PrintConfigDialog(win, initial_config=win._get_current_full_config(), printer_name=win.get_selected_printer_name())
            dlg.presets_changed.connect(win.refresh_presets_ui)
            for i in range(dlg.cb_presets.count()):
                item = dlg.cb_presets.itemData(i)
                if item and item.get("id") == dlg_preset_id:
                    dlg.cb_presets.setCurrentIndex(i)
                    break
            dlg.delete_current_preset()
            app.processEvents()
            self.assertIsNone(get_preset_by_id(dlg_preset_id))
            self.assertFalse(any(w["id"] == dlg_preset_id for w in win.quick_preset_widgets))
            dlg.reject()
            dlg.close()

            # 3. Deleting ALL presets renders empty state cleanly and persists across init_db()
            for p in list(get_presets()):
                win.confirm_delete_preset(p["id"], p["name"])
            app.processEvents()
            self.assertEqual(len(get_presets()), 0)
            self.assertEqual(len(win.quick_preset_widgets), 0)
            self.assertEqual(win.cb_presets.count(), 1)

            init_db()
            self.assertEqual(len(get_presets()), 0)
            win.close()
        finally:
            QMessageBox.information = orig_info
            QMessageBox.warning = orig_warn
            QMessageBox.question = orig_question


if __name__ == "__main__":
    unittest.main()
