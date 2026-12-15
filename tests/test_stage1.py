import os
import sys
import unittest

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

from tests._test_helpers import IsolatedTestDBMixin
from app.services.printer import build_sumatra_print_settings, create_sample_test_pdf, list_windows_printers
from app.db.models import (
    get_requesters, get_presets, save_or_update_printer, get_printer_by_windows_name
)


class Stage1Tests(unittest.TestCase, IsolatedTestDBMixin):
    @classmethod
    def setUpClass(cls):
        cls.setup_isolated_db()

    @classmethod
    def tearDownClass(cls):
        cls.teardown_isolated_db()

    def test_sumatra_settings_string(self):
        settings = build_sumatra_print_settings(
            copies=3, duplex=1, color=0, paper="A4", collate=True
        )
        self.assertEqual(settings, "3x,duplexlong,monochrome,paper=A4,fit,collate")

        settings_color = build_sumatra_print_settings(
            copies=1, duplex=0, color=1, paper="A3", collate=False
        )
        self.assertEqual(settings_color, "1x,simplex,color,paper=A3,fit,nocollate")

    def test_create_sample_pdf(self):
        test_pdf = os.path.join(self._tmp_dir, "unit_test_sample.pdf")
        out = create_sample_test_pdf(test_pdf, "UNIT TEST SAMPLE")
        self.assertTrue(os.path.exists(out))
        self.assertGreater(os.path.getsize(out), 1000)

    def test_list_printers(self):
        printers = list_windows_printers()
        self.assertIsInstance(printers, list)
        self.assertGreater(len(printers), 0)

    def test_db_seeded_data(self):
        classes = get_requesters(requester_type="class")
        self.assertEqual(len(classes), 42)
        presets = get_presets()
        self.assertGreaterEqual(len(presets), 4)

    def test_printer_save_to_db(self):
        save_or_update_printer(
            windows_name="TEST_VIRTUAL_PRINTER",
            display_name="Máy in ảo Test",
            color_supported=1,
            duplex_supported=1,
            papers="A4,A3",
            driver_name="Test Driver",
            port_name="PORT0",
            note="Test Unit"
        )
        p = get_printer_by_windows_name("TEST_VIRTUAL_PRINTER")
        self.assertIsNotNone(p)
        self.assertEqual(p["display_name"], "Máy in ảo Test")
        self.assertEqual(p["color_supported"], 1)
        self.assertEqual(p["driver_name"], "Test Driver")


if __name__ == "__main__":
    unittest.main()
