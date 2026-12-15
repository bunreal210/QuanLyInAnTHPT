import os
from PySide6.QtWidgets import (
    QCheckBox, QComboBox, QGridLayout, QGroupBox, QHBoxLayout,
    QLabel, QMessageBox, QPushButton, QSpinBox, QTextEdit,
    QVBoxLayout, QWidget
)
from PySide6.QtCore import QThread, Signal
from PySide6.QtGui import QFont

from app.db.models import get_printer_by_windows_name, get_setting, save_or_update_printer
from app.services.printer import (
    build_sumatra_print_settings, create_sample_test_pdf,
    find_or_extract_sumatra, list_windows_printers, print_pdf_document
)
from app.services.win_driver import (
    get_printer_capabilities, open_driver_preferences_modal, serialize_devmode
)


class PrintWorker(QThread):
    finished_signal = Signal(dict)

    def __init__(self, engine, sumatra_exe, printer_name, pdf_path, paper, duplex, color, copies, devmode_bytes=None):
        super().__init__()
        self.engine = engine
        self.sumatra_exe = sumatra_exe
        self.printer_name = printer_name
        self.pdf_path = pdf_path
        self.paper = paper
        self.duplex = duplex
        self.color = color
        self.copies = copies
        self.devmode_bytes = devmode_bytes

    def run(self):
        result = print_pdf_document(
            printer_name=self.printer_name,
            pdf_path=self.pdf_path,
            engine=self.engine,
            devmode_bytes=self.devmode_bytes,
            paper=self.paper,
            duplex=self.duplex,
            color=self.color,
            copies=self.copies,
            collate=True,
            doc_title="QuanLyInAn Test Page",
            sumatra_exe=self.sumatra_exe,
        )
        self.finished_signal.emit(result)


class PrinterTestWindow(QWidget):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Công cụ kiểm tra máy in & Driver Windows")
        self.resize(900, 720)
        from app.db.connection import get_app_dir
        self.test_pdf_path = os.path.join(get_app_dir(), "tools", "sample_test.pdf")
        self.current_devmode_bytes = None
        self.current_caps = {}
        self.init_ui()
        self.load_printers()

    def init_ui(self):
        main_layout = QVBoxLayout(self)
        main_layout.setSpacing(12)
        main_layout.setContentsMargins(15, 15, 15, 15)

        header = QLabel("KIỂM TRA TƯƠNG THÍCH MÁY IN & DRIVER WINDOWS (RICOH / KONICA / CANON)")
        header_font = QFont()
        header_font.setBold(True)
        header_font.setPointSize(12)
        header.setFont(header_font)
        header.setStyleSheet("color: #1a56db; margin-bottom: 5px;")
        main_layout.addWidget(header)

        sub_desc = QLabel(
            "Màn hình này đọc trực tiếp thông số từ Driver Windows (DEVMODE, khay giấy, 2 mặt, màu, dập ghim) "
            "và cho phép in thử qua động cơ Windows Driver GDI hoặc SumatraPDF."
        )
        sub_desc.setWordWrap(True)
        sub_desc.setStyleSheet("color: #4b5563; font-size: 10pt;")
        main_layout.addWidget(sub_desc)

        # 1. Chon may in & Thong so phan cung
        printer_box = QGroupBox("1. Danh sách máy in đã cài đặt trên Windows")
        printer_layout = QGridLayout(printer_box)

        printer_layout.addWidget(QLabel("Chọn máy in:"), 0, 0)
        self.cb_printers = QComboBox()
        self.cb_printers.currentIndexChanged.connect(self.on_printer_selected)
        printer_layout.addWidget(self.cb_printers, 0, 1, 1, 2)

        self.btn_refresh_printers = QPushButton("🔄 Làm mới danh sách")
        self.btn_refresh_printers.clicked.connect(lambda: self.load_printers(force=True))
        printer_layout.addWidget(self.btn_refresh_printers, 0, 3)

        printer_layout.addWidget(QLabel("Tên gợi nhớ thân thiện:"), 1, 0)
        self.txt_display_name = QTextEdit()
        self.txt_display_name.setMaximumHeight(32)
        printer_layout.addWidget(self.txt_display_name, 1, 1, 1, 2)

        self.btn_save_printer_info = QPushButton("💾 Lưu cấu hình máy này vào CSDL")
        self.btn_save_printer_info.setStyleSheet("background-color: #2563eb; color: white; font-weight: bold; padding: 6px;")
        self.btn_save_printer_info.clicked.connect(self.save_printer_capabilities)
        printer_layout.addWidget(self.btn_save_printer_info, 1, 3)

        hw_layout = QHBoxLayout()
        self.chk_hw_duplex = QCheckBox("Hỗ trợ 2 mặt (Duplex)")
        self.chk_hw_color = QCheckBox("Hỗ trợ in màu (Color)")
        self.chk_hw_a3 = QCheckBox("Hỗ trợ khổ A3")
        hw_layout.addWidget(self.chk_hw_duplex)
        hw_layout.addWidget(self.chk_hw_color)
        hw_layout.addWidget(self.chk_hw_a3)
        hw_layout.addStretch()
        printer_layout.addLayout(hw_layout, 2, 1, 1, 3)

        self.lbl_driver_info = QLabel("Thông số driver...")
        self.lbl_driver_info.setStyleSheet("color: #334155; font-size: 9pt; background-color: #f8fafc; padding: 6px; border-radius: 4px;")
        self.lbl_driver_info.setWordWrap(True)
        printer_layout.addWidget(self.lbl_driver_info, 3, 0, 1, 4)

        main_layout.addWidget(printer_box)

        # 2. Thong so in thu
        test_box = QGroupBox("2. Thiết lập thông số in thử")
        test_layout = QGridLayout(test_box)

        test_layout.addWidget(QLabel("Khổ giấy:"), 0, 0)
        self.cb_test_paper = QComboBox()
        self.cb_test_paper.addItems(["A4", "A3", "A5", "Letter"])
        test_layout.addWidget(self.cb_test_paper, 0, 1)

        test_layout.addWidget(QLabel("Số mặt in:"), 0, 2)
        self.cb_test_duplex = QComboBox()
        self.cb_test_duplex.addItem("2 mặt - Lật cạnh dài", 1)
        self.cb_test_duplex.addItem("2 mặt - Lật cạnh ngắn", 2)
        self.cb_test_duplex.addItem("1 mặt (Simplex)", 0)
        test_layout.addWidget(self.cb_test_duplex, 0, 3)

        test_layout.addWidget(QLabel("Màu sắc:"), 1, 0)
        self.cb_test_color = QComboBox()
        self.cb_test_color.addItem("Đen trắng (Monochrome)", 0)
        self.cb_test_color.addItem("In màu (Color)", 1)
        test_layout.addWidget(self.cb_test_color, 1, 1)

        test_layout.addWidget(QLabel("Số bản in:"), 1, 2)
        self.sp_copies = QSpinBox()
        self.sp_copies.setRange(1, 5)
        self.sp_copies.setValue(1)
        test_layout.addWidget(self.sp_copies, 1, 3)

        test_layout.addWidget(QLabel("Động cơ in:"), 2, 0)
        self.cb_engine = QComboBox()
        self.cb_engine.addItem("Windows Driver GDI (Full DEVMODE)", "gdi")
        self.cb_engine.addItem("SumatraPDF Silent", "sumatra")
        test_layout.addWidget(self.cb_engine, 2, 1)

        self.btn_driver_prefs = QPushButton("🔧 Tùy chỉnh Driver gốc (Preferences)...")
        self.btn_driver_prefs.setStyleSheet("background-color: #7c3aed; color: white; font-weight: bold; padding: 6px 10px;")
        self.btn_driver_prefs.clicked.connect(self.open_driver_prefs)
        test_layout.addWidget(self.btn_driver_prefs, 2, 2, 1, 2)

        main_layout.addWidget(test_box)

        # 3. Nut hanh dong
        action_layout = QHBoxLayout()
        self.btn_preview_pdf = QPushButton("1. Xem file PDF mẫu")
        self.btn_preview_pdf.setFixedHeight(38)
        self.btn_preview_pdf.clicked.connect(self.preview_sample_pdf)
        action_layout.addWidget(self.btn_preview_pdf)

        self.btn_send_print = QPushButton("2. GỬI LỆNH IN THỬ")
        self.btn_send_print.setFixedHeight(38)
        self.btn_send_print.setStyleSheet("background-color: #059669; color: white; font-weight: bold; font-size: 10pt;")
        self.btn_send_print.clicked.connect(self.send_test_print)
        action_layout.addWidget(self.btn_send_print)

        self.btn_send_dialog = QPushButton("3. MỞ CỬA SỔ IN WINDOWS (Ctrl+P)")
        self.btn_send_dialog.setFixedHeight(38)
        self.btn_send_dialog.setStyleSheet("background-color: #4f46e5; color: white; font-weight: bold; font-size: 10pt;")
        self.btn_send_dialog.clicked.connect(self.send_test_dialog)
        action_layout.addWidget(self.btn_send_dialog)

        main_layout.addLayout(action_layout)

        # 4. Log
        log_box = QGroupBox("3. Nhật ký lệnh in và thông số Driver")
        log_layout = QVBoxLayout(log_box)
        self.txt_log = QTextEdit()
        self.txt_log.setReadOnly(True)
        self.txt_log.setStyleSheet("background-color: #1e1e1e; color: #d4d4d4; font-family: Consolas, monospace; font-size: 10pt;")
        log_layout.addWidget(self.txt_log)
        main_layout.addWidget(log_box)

        self.ensure_sample_pdf()

    def log(self, message: str):
        self.txt_log.append(message)

    def ensure_sample_pdf(self):
        if not os.path.exists(self.test_pdf_path):
            try:
                create_sample_test_pdf(self.test_pdf_path, "KIỂM TRA DRIVER & CẤU HÌNH IN")
                self.log(f"[HỆ THỐNG] Đã tạo file PDF in thử tại: {self.test_pdf_path}")
            except Exception as e:
                self.log(f"[LỖI] Không thể tạo file PDF in thử: {e}")

    def load_printers(self, force: bool = False):
        self.cb_printers.clear()
        printers = list_windows_printers(force_refresh=force)
        if not printers:
            self.log("[CẢNH BÁO] Không tìm thấy máy in nào trên Windows!")
            return

        self.log(f"[HỆ THỐNG] Tìm thấy {len(printers)} máy in trên Windows.")
        default_index = 0
        for idx, p in enumerate(printers):
            win_name = p["windows_name"]
            self.cb_printers.addItem(win_name, p)
            if p.get("is_default"):
                default_index = idx

        self.cb_printers.setCurrentIndex(default_index)
        self.on_printer_selected(default_index)

    def on_printer_selected(self, index):
        if index < 0 or index >= self.cb_printers.count():
            return
        printer_data = self.cb_printers.itemData(index)
        if not printer_data:
            return

        win_name = printer_data["windows_name"]
        self.txt_display_name.setPlainText(win_name)

        caps = get_printer_capabilities(win_name)
        self.current_caps = caps
        self.current_devmode_bytes = caps.get("default_devmode_bytes")

        papers_canon = sorted({p["canonical"] for p in caps.get("papers", []) if p.get("canonical")})
        bins_names = [b["name"] for b in caps.get("bins", [])]
        dm_len = len(self.current_devmode_bytes) if self.current_devmode_bytes else 0

        self.lbl_driver_info.setText(
            f"Driver: {caps.get('driver_name', '-')} | Cổng: {caps.get('port_name', '-')} | "
            f"Trạng thái: {caps.get('status_text', 'Sẵn sàng')} | DEVMODE: {dm_len} bytes\n"
            f"Khay giấy ({len(bins_names)}): {', '.join(bins_names) if bins_names else 'Không có'} | "
            f"Media types: {len(caps.get('media_types', []))} | Dập ghim: {'Có' if caps.get('staple_supported') else 'Không'}"
        )

        saved = get_printer_by_windows_name(win_name)
        if saved:
            self.txt_display_name.setPlainText(saved["display_name"])
            self.chk_hw_color.setChecked(bool(saved["color_supported"]))
            self.chk_hw_duplex.setChecked(bool(saved["duplex_supported"]))
            self.chk_hw_a3.setChecked("A3" in saved.get("papers", "A4,A3"))
            self.log(f"[DB] Đã tải thông số đã lưu của máy: {saved['display_name']}")
        else:
            self.chk_hw_color.setChecked(bool(caps.get("color_supported")))
            self.chk_hw_duplex.setChecked(bool(caps.get("duplex_supported")))
            self.chk_hw_a3.setChecked("A3" in papers_canon)
            self.log(f"[DRIVER] {win_name}: duplex={caps.get('duplex_supported')}, color={caps.get('color_supported')}, bins={bins_names}")

    def open_driver_prefs(self):
        win_name = self.cb_printers.currentText()
        if not win_name:
            return
        res = open_driver_preferences_modal(win_name, int(self.winId()), self.current_devmode_bytes)
        if res:
            self.current_devmode_bytes = res["devmode_bytes"]
            p = res.get("parsed", {})
            self.log(f"[DRIVER PREFS] Đã cập nhật DEVMODE: {res.get('summary')}")
            idx_c = self.cb_test_color.findData(p.get("color", 0))
            if idx_c >= 0:
                self.cb_test_color.setCurrentIndex(idx_c)
            idx_d = self.cb_test_duplex.findData(p.get("duplex", 1))
            if idx_d >= 0:
                self.cb_test_duplex.setCurrentIndex(idx_d)

    def save_printer_capabilities(self):
        win_name = self.cb_printers.currentText()
        if not win_name:
            QMessageBox.warning(self, "Cảnh báo", "Vui lòng chọn máy in trước.")
            return

        display_name = self.txt_display_name.toPlainText().strip() or win_name
        color = 1 if self.chk_hw_color.isChecked() else 0
        duplex = 1 if self.chk_hw_duplex.isChecked() else 0
        papers = "A4,A3" if self.chk_hw_a3.isChecked() else "A4"

        try:
            save_or_update_printer(
                windows_name=win_name,
                display_name=display_name,
                color_supported=color,
                duplex_supported=duplex,
                papers=papers,
                driver_name=self.current_caps.get("driver_name", ""),
                port_name=self.current_caps.get("port_name", ""),
                default_devmode_b64=serialize_devmode(self.current_devmode_bytes),
                note="Đã xác nhận trong màn hình kiểm tra"
            )
            self.log(f"[LƯU THÀNH CÔNG] '{display_name}' (Màu: {color}, 2 mặt: {duplex}, Khổ: {papers})")
            QMessageBox.information(self, "Thành công", f"Đã lưu cấu hình máy in '{display_name}' vào cơ sở dữ liệu.")
        except Exception as e:
            self.log(f"[LỖI] Không thể lưu cấu hình máy in: {e}")
            QMessageBox.critical(self, "Lỗi", f"Không thể lưu: {e}")

    def preview_sample_pdf(self):
        self.ensure_sample_pdf()
        if os.path.exists(self.test_pdf_path):
            os.startfile(self.test_pdf_path)
            self.log(f"[XEM TRƯỚC] Đã mở file PDF kiểm tra: {self.test_pdf_path}")

    def send_test_print(self):
        win_name = self.cb_printers.currentText()
        if not win_name:
            QMessageBox.warning(self, "Cảnh báo", "Vui lòng chọn máy in cần test.")
            return

        self.ensure_sample_pdf()
        sumatra_exe = find_or_extract_sumatra(get_setting("sumatra_path"))
        paper = self.cb_test_paper.currentText()
        duplex = self.cb_test_duplex.currentData()
        color = self.cb_test_color.currentData()
        copies = self.sp_copies.value()
        engine = self.cb_engine.currentData()

        self.log("\n------------------------------------------------------------")
        self.log(f"[BẮT ĐẦU IN THỬ] Máy in: {win_name} | Động cơ: {engine.upper()}")
        self.log(f"[THÔNG SỐ] Khổ: {paper} | {self.cb_test_duplex.currentText()} | {self.cb_test_color.currentText()} | Số bản: {copies}")
        if engine == "sumatra":
            s_str = build_sumatra_print_settings(copies=copies, duplex=duplex, color=color, paper=paper, collate=True)
            self.log(f"[SUMATRA SETTINGS] {s_str}")

        self.btn_send_print.setEnabled(False)
        self.btn_send_print.setText("Đang gửi lệnh in...")

        self.worker = PrintWorker(
            engine, sumatra_exe, win_name, self.test_pdf_path,
            paper, duplex, color, copies, self.current_devmode_bytes
        )
        self.worker.finished_signal.connect(self.on_print_finished)
        self.worker.start()

    def on_print_finished(self, result: dict):
        self.btn_send_print.setEnabled(True)
        self.btn_send_print.setText("2. GỬI LỆNH IN THỬ")

        if result.get("success"):
            self.log(f"[KẾT QUẢ] THÀNH CÔNG! {result.get('message')}")
            QMessageBox.information(
                self, "Lệnh in đã gửi",
                f"{result.get('message')}\n\nVui lòng kiểm tra tờ giấy in ra để xác nhận."
            )
        else:
            self.log(f"[KẾT QUẢ] THẤT BẠI! Lỗi: {result.get('error')}")
            QMessageBox.critical(self, "Lỗi in ấn", f"Không thể gửi lệnh in:\n{result.get('error')}")

    def send_test_dialog(self):
        win_name = self.cb_printers.currentText()
        self.ensure_sample_pdf()
        from app.services.printer import show_native_windows_print_dialog
        res = show_native_windows_print_dialog(
            parent_hwnd=int(self.winId()),
            current_printer=win_name,
            current_copies=self.sp_copies.value(),
            current_duplex=self.cb_test_duplex.currentData(),
            current_color=self.cb_test_color.currentData(),
            current_paper=self.cb_test_paper.currentText(),
            total_pages=2,
            current_devmode_bytes=self.current_devmode_bytes,
        )
        if res:
            self.log(f"[WINDOWS CTRL+P] Đã chọn: {res.get('printer_name')} | {res.get('driver_summary')}")
            if res.get("devmode_bytes"):
                self.current_devmode_bytes = res["devmode_bytes"]
        else:
            self.log("[WINDOWS CTRL+P] Đã đóng / hủy hộp thoại.")
