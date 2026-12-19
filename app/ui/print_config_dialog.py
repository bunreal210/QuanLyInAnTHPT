import logging
from typing import Any, Dict, Optional

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (
    QCheckBox, QComboBox, QDialog, QFrame, QGridLayout, QGroupBox,
    QHBoxLayout, QLabel, QLineEdit, QMessageBox, QPushButton,
    QSpinBox, QTabWidget, QVBoxLayout, QWidget
)

from app.db.models import (
    create_preset, delete_preset, get_preset_by_name, get_presets,
    get_setting, normalize_paper_name, update_preset
)
from app.services.win_driver import (
    deserialize_devmode, format_driver_summary, get_default_devmode_bytes,
    get_printer_capabilities, has_custom_driver_extra,
    open_driver_preferences_modal, open_printer_device_settings,
    open_printer_queue, parse_devmode_bytes, serialize_devmode,
    update_devmode_bytes
)

logger = logging.getLogger("print_manager.ui.config_dialog")


class PrintConfigDialog(QDialog):
    """
    Hop thoai thiet lap cau hinh in an chuyen nghiep (ket noi truc tiep Driver Windows).
    Ho tro day du cac thong so:
    1. Kho giay, Khay nap giay, Chat lieu giay (Media Type), Huong giay, Ty le co gian (Scale).
    2. Mau sac, 2 mat (Long/Short/Simplex), Do phan giai DPI, So ban, Chia tap (Collate), Dong co in (GDI/Sumatra).
    3. Bo cuc dan trang: Chuan, 2-Up, Booklet.
    4. In bia rieng (Khay 2 / tuy chon khay Driver) & Nut mo thang Windows Printing Preferences
       de tuy chinh Finisher / Dap ghim / Duc lo / Gap sach / Ma nguoi dung va luu thang vao Preset!
    """

    config_applied = Signal(dict)
    presets_changed = Signal()

    def __init__(
        self,
        parent=None,
        initial_config: Optional[Dict[str, Any]] = None,
        printer_name: str = "",
        devmode_bytes: Optional[bytes] = None
    ):
        super().__init__(parent)
        self.setWindowTitle("Thiết lập cấu hình in & Tùy biến Driver Windows")
        self.resize(820, 720)
        self.setMinimumSize(740, 620)

        self.current_config = dict(initial_config or {})
        self.printer_name = printer_name or self.current_config.get("printer_name", "")
        self.driver_caps: Dict[str, Any] = {}
        self.devmode_bytes: Optional[bytes] = devmode_bytes

        if not self.devmode_bytes and self.current_config.get("devmode_b64"):
            self.devmode_bytes = deserialize_devmode(self.current_config.get("devmode_b64"))

        self.init_ui()
        self.load_printer_driver_data()
        self.load_presets_to_combo()
        if self.current_config:
            self.apply_config_to_ui(self.current_config)

    def init_ui(self):
        main_layout = QVBoxLayout(self)
        main_layout.setSpacing(10)
        main_layout.setContentsMargins(16, 14, 16, 14)

        # 1. Header & Driver Banner
        drv_box = QGroupBox("Driver máy in Windows đang kết nối")
        drv_box.setStyleSheet("QGroupBox { font-weight: bold; color: #1e3a8a; }")
        drv_vbox = QVBoxLayout(drv_box)
        drv_vbox.setSpacing(8)

        info_row = QHBoxLayout()
        self.lbl_printer_name = QLabel("🖨️ Máy in: (Chưa chọn)")
        self.lbl_printer_name.setStyleSheet("font-size: 11pt; font-weight: bold; color: #0f172a;")
        info_row.addWidget(self.lbl_printer_name, 1)

        self.lbl_driver_badge = QLabel("Mặc định Driver")
        self.lbl_driver_badge.setStyleSheet(
            "background-color: #e2e8f0; color: #334155; font-weight: bold; "
            "padding: 3px 10px; border-radius: 10px; font-size: 9pt;"
        )
        info_row.addWidget(self.lbl_driver_badge)
        drv_vbox.addLayout(info_row)

        self.lbl_driver_caps = QLabel("Đang đọc thông số phần cứng từ driver Windows...")
        self.lbl_driver_caps.setStyleSheet("color: #475569; font-size: 9pt;")
        self.lbl_driver_caps.setWordWrap(True)
        drv_vbox.addWidget(self.lbl_driver_caps)

        drv_btn_row = QHBoxLayout()
        self.btn_native_prefs = QPushButton("🔧 Tùy chỉnh Driver gốc (Windows Preferences)...")
        self.btn_native_prefs.setStyleSheet(
            "background-color: #7c3aed; color: white; font-weight: bold; padding: 6px 12px; border-radius: 5px;"
        )
        self.btn_native_prefs.setToolTip(
            "Mở hộp thoại Printing Preferences của hãng (Ricoh/Konica/Canon...) để chỉnh Dập ghim, Đục lỗ, "
            "Finisher, Khay giấy, Khử nền, Mã người dùng... Toàn bộ cấu hình sẽ được lưu lại!"
        )
        self.btn_native_prefs.clicked.connect(self.open_native_driver_preferences)
        drv_btn_row.addWidget(self.btn_native_prefs)

        self.btn_device_props = QPushButton("🖥️ Thuộc tính phần cứng")
        self.btn_device_props.clicked.connect(self.open_device_properties)
        drv_btn_row.addWidget(self.btn_device_props)

        self.btn_open_queue = QPushButton("📋 Hàng đợi in")
        self.btn_open_queue.clicked.connect(self.open_windows_queue)
        drv_btn_row.addWidget(self.btn_open_queue)

        self.btn_reset_driver = QPushButton("↺ Mặc định Driver")
        self.btn_reset_driver.clicked.connect(self.reset_to_driver_defaults)
        drv_btn_row.addWidget(self.btn_reset_driver)

        drv_vbox.addLayout(drv_btn_row)
        main_layout.addWidget(drv_box)

        # 2. Preset Manager
        grp_preset = QGroupBox("Quản lý Mẫu cấu hình đã cài sẵn (Presets - Lưu cả cấu hình Driver)")
        grp_preset.setStyleSheet("QGroupBox { font-weight: bold; color: #0f766e; }")
        preset_layout = QGridLayout(grp_preset)
        preset_layout.setContentsMargins(10, 12, 10, 10)
        preset_layout.setSpacing(8)

        preset_layout.addWidget(QLabel("Chọn mẫu có sẵn:"), 0, 0)
        self.cb_presets = QComboBox()
        self.cb_presets.currentIndexChanged.connect(self.on_preset_selected)
        preset_layout.addWidget(self.cb_presets, 0, 1, 1, 2)

        self.btn_delete_preset = QPushButton("🗑️ Xóa mẫu")
        self.btn_delete_preset.setStyleSheet("background-color: #fee2e2; color: #b91c1c; font-weight: bold; padding: 4px 10px; border-radius: 4px;")
        self.btn_delete_preset.clicked.connect(self.delete_current_preset)
        preset_layout.addWidget(self.btn_delete_preset, 0, 3)

        preset_layout.addWidget(QLabel("Tên mẫu mới:"), 1, 0)
        self.txt_preset_name = QLineEdit()
        self.txt_preset_name.setPlaceholderText("Nhập tên gợi nhớ (vd: 'Đề thi A4 1 ghim Ricoh', 'Giáo trình bìa khay 2')...")
        preset_layout.addWidget(self.txt_preset_name, 1, 1)

        self.btn_save_preset = QPushButton("💾 Lưu thành Mẫu mới")
        self.btn_save_preset.setStyleSheet("background-color: #0d9488; color: white; font-weight: bold; padding: 5px 12px; border-radius: 4px;")
        self.btn_save_preset.clicked.connect(self.save_new_preset)
        preset_layout.addWidget(self.btn_save_preset, 1, 2)

        self.btn_update_preset = QPushButton("🔄 Cập nhật mẫu đang chọn")
        self.btn_update_preset.setStyleSheet("background-color: #e0f2fe; color: #0369a1; font-weight: bold; padding: 5px 10px; border-radius: 4px;")
        self.btn_update_preset.clicked.connect(self.update_current_preset)
        preset_layout.addWidget(self.btn_update_preset, 1, 3)

        main_layout.addWidget(grp_preset)

        # 3. Tabs
        self.tabs = QTabWidget()
        self.tabs.setStyleSheet("""
            QTabBar::tab { font-weight: bold; padding: 8px 14px; font-size: 9.5pt; }
            QTabBar::tab:selected { color: #1e40af; border-bottom: 2px solid #1e40af; }
        """)

        self.tabs.addTab(self._build_tab_paper_tray(), "1. 📄 Giấy, Khay & Co giãn")
        self.tabs.addTab(self._build_tab_color_duplex(), "2. 🖨️ Màu, 2 Mặt & DPI")
        self.tabs.addTab(self._build_tab_layout(), "3. 📑 Bố cục & Booklet")
        self.tabs.addTab(self._build_tab_cover_finisher(), "4. 📌 Ghim & In bìa riêng")

        main_layout.addWidget(self.tabs, 1)

        # 4. Footer
        footer_layout = QHBoxLayout()
        self.lbl_summary = QLabel("")
        self.lbl_summary.setStyleSheet("color: #1e3a8a; font-weight: bold; font-size: 9pt;")
        self.lbl_summary.setWordWrap(True)
        footer_layout.addWidget(self.lbl_summary, 1)

        self.btn_apply = QPushButton("✅ ÁP DỤNG CẤU HÌNH NÀY")
        self.btn_apply.setFixedHeight(40)
        self.btn_apply.setStyleSheet("""
            QPushButton {
                background-color: #059669;
                color: white;
                font-weight: bold;
                font-size: 10.5pt;
                padding: 0 20px;
                border-radius: 6px;
            }
            QPushButton:hover { background-color: #047857; }
        """)
        self.btn_apply.clicked.connect(self.on_apply_clicked)
        footer_layout.addWidget(self.btn_apply)

        self.btn_cancel = QPushButton("Đóng")
        self.btn_cancel.setFixedHeight(40)
        self.btn_cancel.setStyleSheet("background-color: #f3f4f6; color: #374151; font-weight: bold; padding: 0 16px; border-radius: 6px;")
        self.btn_cancel.clicked.connect(self.reject)
        footer_layout.addWidget(self.btn_cancel)

        main_layout.addLayout(footer_layout)

    # ==================== TAB BUILDERS ====================
    def _build_tab_paper_tray(self) -> QWidget:
        widget = QWidget()
        layout = QVBoxLayout(widget)
        layout.setSpacing(10)
        layout.setContentsMargins(14, 14, 14, 14)

        box = QGroupBox("Khổ giấy, Khay nạp, Chất liệu & Hướng giấy (Đồng bộ Driver)")
        grid = QGridLayout(box)
        grid.setSpacing(10)

        grid.addWidget(QLabel("Khổ file gốc:"), 0, 0)
        self.cb_orig_paper = QComboBox()
        self.cb_orig_paper.addItem("🔍 Tự động phát hiện từ file", "auto")
        self.cb_orig_paper.addItem("A4 (210 x 297 mm)", "A4")
        self.cb_orig_paper.addItem("A3 (297 x 420 mm)", "A3")
        self.cb_orig_paper.addItem("A5 (148 x 210 mm)", "A5")
        self.cb_orig_paper.addItem("Letter (8.5 x 11 inch)", "Letter")
        self.cb_orig_paper.currentIndexChanged.connect(self.update_summary_label)
        grid.addWidget(self.cb_orig_paper, 0, 1)

        grid.addWidget(QLabel("Khổ giấy Driver (Đích):"), 1, 0)
        self.cb_paper = QComboBox()
        self.cb_paper.currentIndexChanged.connect(self.update_summary_label)
        grid.addWidget(self.cb_paper, 1, 1)

        grid.addWidget(QLabel("Khay nạp giấy (Paper Source):"), 2, 0)
        self.cb_tray = QComboBox()
        self.cb_tray.currentIndexChanged.connect(self.update_summary_label)
        grid.addWidget(self.cb_tray, 2, 1)

        grid.addWidget(QLabel("Loại giấy / Chất liệu (Media):"), 3, 0)
        self.cb_media_type = QComboBox()
        self.cb_media_type.currentIndexChanged.connect(self.update_summary_label)
        grid.addWidget(self.cb_media_type, 3, 1)

        grid.addWidget(QLabel("Hướng giấy in:"), 4, 0)
        self.cb_orientation = QComboBox()
        self.cb_orientation.addItem("Tự động theo từng trang file gốc", "auto")
        self.cb_orientation.addItem("Dọc (Portrait)", "portrait")
        self.cb_orientation.addItem("Ngang (Landscape)", "landscape")
        self.cb_orientation.currentIndexChanged.connect(self.update_summary_label)
        grid.addWidget(self.cb_orientation, 4, 1)

        grid.addWidget(QLabel("Tỷ lệ & Co giãn trang:"), 5, 0)
        scale_row = QHBoxLayout()
        self.cb_scale_mode = QComboBox()
        self.cb_scale_mode.addItem("Co giãn vừa vùng in (Fit)", "fit")
        self.cb_scale_mode.addItem("Chỉ thu nhỏ nếu trang quá lớn (Shrink)", "shrink")
        self.cb_scale_mode.addItem("Giữ đúng kích thước 100% (Actual)", "actual")
        self.cb_scale_mode.addItem("Tùy chỉnh tỷ lệ % (Custom)", "custom")
        self.cb_scale_mode.currentIndexChanged.connect(self.on_scale_mode_changed)
        scale_row.addWidget(self.cb_scale_mode, 1)

        self.sp_scale_percent = QSpinBox()
        self.sp_scale_percent.setRange(25, 400)
        self.sp_scale_percent.setValue(100)
        self.sp_scale_percent.setSuffix(" %")
        self.sp_scale_percent.setEnabled(False)
        self.sp_scale_percent.valueChanged.connect(self.update_summary_label)
        scale_row.addWidget(self.sp_scale_percent)
        grid.addLayout(scale_row, 5, 1)

        layout.addWidget(box)
        layout.addStretch()
        return widget

    def _build_tab_color_duplex(self) -> QWidget:
        widget = QWidget()
        layout = QVBoxLayout(widget)
        layout.setSpacing(10)
        layout.setContentsMargins(14, 14, 14, 14)

        box = QGroupBox("Màu sắc, In 2 mặt, Độ phân giải & Động cơ in")
        grid = QGridLayout(box)
        grid.setSpacing(10)

        grid.addWidget(QLabel("Chế độ màu sắc:"), 0, 0)
        self.cb_color = QComboBox()
        self.cb_color.addItem("⚫ Đen trắng (Monochrome - Tiết kiệm mực)", 0)
        self.cb_color.addItem("🎨 In màu (Color - Bìa ảnh, đồ thị)", 1)
        self.cb_color.currentIndexChanged.connect(self.update_summary_label)
        grid.addWidget(self.cb_color, 0, 1)

        grid.addWidget(QLabel("Chế độ mặt in:"), 1, 0)
        self.cb_duplex = QComboBox()
        self.cb_duplex.addItem("📄 2 mặt - Lật cạnh dài (Duplex Long)", 1)
        self.cb_duplex.addItem("📄 1 mặt (Simplex)", 0)
        self.cb_duplex.addItem("📄 2 mặt - Lật cạnh ngắn (Duplex Short)", 2)
        self.cb_duplex.currentIndexChanged.connect(self.update_summary_label)
        grid.addWidget(self.cb_duplex, 1, 1)

        grid.addWidget(QLabel("Độ phân giải (Driver DPI):"), 2, 0)
        self.cb_dpi = QComboBox()
        self.cb_dpi.currentIndexChanged.connect(self.update_summary_label)
        grid.addWidget(self.cb_dpi, 2, 1)

        grid.addWidget(QLabel("Số bản in (Copies) & Chia tập:"), 3, 0)
        copy_row = QHBoxLayout()
        self.sp_copies = QSpinBox()
        self.sp_copies.setRange(1, 2000)
        self.sp_copies.setValue(1)
        self.sp_copies.valueChanged.connect(self.update_summary_label)
        copy_row.addWidget(self.sp_copies, 1)

        self.chk_collate = QCheckBox("Chia theo từng bộ (Collate 1-2-3, 1-2-3)")
        self.chk_collate.setChecked(True)
        self.chk_collate.toggled.connect(self.update_summary_label)
        copy_row.addWidget(self.chk_collate, 2)
        grid.addLayout(copy_row, 3, 1)

        grid.addWidget(QLabel("Động cơ thực thi lệnh in:"), 4, 0)
        self.cb_engine = QComboBox()
        self.cb_engine.addItem("🚀 Windows Driver GDI (Khuyên dùng - Hỗ trợ 100% Finisher/Ghim/DEVMODE)", "gdi")
        self.cb_engine.addItem("📄 SumatraPDF Silent (Dự phòng siêu nhẹ)", "sumatra")
        self.cb_engine.currentIndexChanged.connect(self.update_summary_label)
        grid.addWidget(self.cb_engine, 4, 1)

        layout.addWidget(box)

        self.lbl_hw_warning = QLabel("")
        self.lbl_hw_warning.setWordWrap(True)
        self.lbl_hw_warning.setVisible(False)
        self.lbl_hw_warning.setStyleSheet(
            "background-color: #fef3c7; border: 1px solid #f59e0b; padding: 8px; "
            "border-radius: 6px; color: #92400e;"
        )
        layout.addWidget(self.lbl_hw_warning)
        layout.addStretch()
        return widget

    def _build_tab_layout(self) -> QWidget:
        widget = QWidget()
        layout = QVBoxLayout(widget)
        layout.setSpacing(12)
        layout.setContentsMargins(14, 14, 14, 14)

        box = QGroupBox("Bố cục trang & Đóng sách (2-Up / Booklet)")
        grid = QGridLayout(box)
        grid.setSpacing(10)

        grid.addWidget(QLabel("Bố cục dàn trang:"), 0, 0)
        self.cb_layout_mode = QComboBox()
        self.cb_layout_mode.addItem("📄 Chuẩn (1 trang tài liệu / 1 mặt giấy)", "standard")
        self.cb_layout_mode.addItem("📑 In 2 trang vào 1 mặt (2-Up - Tiết kiệm 50% - 75% giấy)", "2up")
        self.cb_layout_mode.addItem("📖 In Booklet (Sách gập đôi - Tự động dàn trang đóng quyển)", "booklet")
        self.cb_layout_mode.currentIndexChanged.connect(self.on_layout_changed)
        grid.addWidget(self.cb_layout_mode, 0, 1)

        layout.addWidget(box)

        self.lbl_layout_desc = QLabel()
        self.lbl_layout_desc.setWordWrap(True)
        self.lbl_layout_desc.setStyleSheet("background-color: #fefce8; border: 1px solid #fef08a; padding: 12px; border-radius: 6px; color: #854d0e;")
        layout.addWidget(self.lbl_layout_desc)
        self.update_layout_desc()

        layout.addStretch()
        return widget

    def _build_tab_cover_finisher(self) -> QWidget:
        widget = QWidget()
        layout = QVBoxLayout(widget)
        layout.setSpacing(12)
        layout.setContentsMargins(14, 14, 14, 14)

        box = QGroupBox("Tùy chọn bấm ghim & In bìa tách khay")
        grid = QGridLayout(box)
        grid.setSpacing(10)

        grid.addWidget(QLabel("Ghi chú / Chế độ bấm ghim:"), 0, 0)
        self.cb_staple = QComboBox()
        self.cb_staple.addItem("❌ Không bấm ghim (hoặc theo Driver)", 0)
        self.cb_staple.addItem("📌 1 ghim (Góc trên bên trái - Top Left)", 1)
        self.cb_staple.addItem("📌 2 ghim (Dọc mép gáy bên trái - Left Edge)", 2)
        self.cb_staple.addItem("📖 Ghim giữa gáy (Saddle Stitch Booklet)", 3)
        self.cb_staple.currentIndexChanged.connect(self.update_summary_label)
        grid.addWidget(self.cb_staple, 0, 1)

        grid.addWidget(QLabel("Chế độ tách bìa riêng:"), 1, 0)
        self.cb_cover = QComboBox()
        self.cb_cover.addItem("❌ Không in bìa (Giấy thường)", 0)
        self.cb_cover.addItem("🎨 Bìa trước (Khay 2 - A4 bìa) + Ruột thường", 1)
        self.cb_cover.addItem("🎨 Bìa trước & sau (Khay 2 - A4 bìa) + Ruột thường", 2)
        self.cb_cover.addItem("📄 Toàn bộ là giấy bìa (Khay 2 - A4 bìa)", 3)
        self.cb_cover.currentIndexChanged.connect(self.update_summary_label)
        grid.addWidget(self.cb_cover, 1, 1)

        grid.addWidget(QLabel("Khay chứa giấy bìa:"), 2, 0)
        self.cb_cover_tray = QComboBox()
        self.cb_cover_tray.currentIndexChanged.connect(self.update_summary_label)
        grid.addWidget(self.cb_cover_tray, 2, 1)

        layout.addWidget(box)

        fin_hint = QLabel(
            "💡 <b>Mẹo dập ghim & Finisher chuẩn xác trên Ricoh / Konica:</b><br>"
            "• Dập ghim, đục lỗ, chọn khay ra (Shift Tray) là tính năng riêng nằm trong vùng dữ liệu kín của từng hãng máy photocopy.<br>"
            "• Hãy bấm nút <b>'🔧 Tùy chỉnh Driver gốc (Windows Preferences)...'</b> ở phía trên để bật dập ghim / Finisher trực tiếp trong Driver, "
            "sau đó chọn động cơ <b>Windows Driver GDI</b> và lưu thành Mẫu cài sẵn để tái sử dụng 1 chạm!"
        )
        fin_hint.setStyleSheet("background-color: #fdf2f8; border: 1px solid #fbcfe8; padding: 12px; border-radius: 6px; color: #9d174d;")
        fin_hint.setWordWrap(True)
        layout.addWidget(fin_hint)
        layout.addStretch()
        return widget

    # ==================== DRIVER DATA & SYNC ====================
    def load_printer_driver_data(self):
        self.cb_paper.blockSignals(True)
        self.cb_tray.blockSignals(True)
        self.cb_cover_tray.blockSignals(True)
        self.cb_media_type.blockSignals(True)
        self.cb_dpi.blockSignals(True)

        self.cb_paper.clear()
        self.cb_tray.clear()
        self.cb_cover_tray.clear()
        self.cb_media_type.clear()
        self.cb_dpi.clear()

        if self.printer_name:
            self.driver_caps = get_printer_capabilities(self.printer_name)
        else:
            self.driver_caps = {}

        if not self.devmode_bytes and self.printer_name:
            self.devmode_bytes = self.driver_caps.get("default_devmode_bytes") or get_default_devmode_bytes(self.printer_name)

        # Banner info
        if self.printer_name:
            drv_name = self.driver_caps.get("driver_name") or "Windows Driver"
            port_name = self.driver_caps.get("port_name") or "-"
            status_txt = self.driver_caps.get("status_text") or "Sẵn sàng"
            self.lbl_printer_name.setText(f"🖨️ {self.printer_name}")
            dup_txt = "2 mặt ✓" if self.driver_caps.get("duplex_supported") else "1 mặt"
            col_txt = "In màu ✓" if self.driver_caps.get("color_supported") else "Đen trắng"
            stp_txt = "Dập ghim ✓" if self.driver_caps.get("staple_supported") else "Không báo ghim"
            max_c = self.driver_caps.get("max_copies", 1)
            dm_sz = len(self.devmode_bytes) if self.devmode_bytes else 0
            self.lbl_driver_caps.setText(
                f"Trạng thái: {status_txt} | Driver: {drv_name} | Cổng: {port_name} | "
                f"{dup_txt} | {col_txt} | {stp_txt} | Tối đa {max_c} bản | DEVMODE: {dm_sz} bytes"
            )
        else:
            self.lbl_printer_name.setText("🖨️ Chưa chọn máy in")
            self.lbl_driver_caps.setText("Vui lòng chọn máy in để đọc thông số driver.")

        # Papers
        papers = self.driver_caps.get("papers", [])
        if papers:
            for p in papers:
                dim = f" ({p['width_mm']:.0f}x{p['height_mm']:.0f}mm)" if p.get("width_mm") else ""
                self.cb_paper.addItem(f"{p['name']}{dim}", {"code": p["code"], "canonical": p["canonical"], "name": p["name"]})
        else:
            for code, name in [(9, "A4"), (8, "A3"), (11, "A5"), (1, "Letter")]:
                self.cb_paper.addItem(name, {"code": code, "canonical": name, "name": name})

        # Trays
        self.cb_tray.addItem("🔄 Mặc định Driver / Tự động chọn khay", {"code": 0, "key": "auto"})
        self.cb_cover_tray.addItem("🎨 Tự động chọn Khay 2 (Tray 2)", {"code": 0, "key": "tray2"})
        bins = self.driver_caps.get("bins", [])
        if bins:
            for b in bins:
                self.cb_tray.addItem(f"📥 {b['name']} (Mã: {b['code']})", {"code": b["code"], "key": b["name"]})
                self.cb_cover_tray.addItem(f"📥 {b['name']} (Mã: {b['code']})", {"code": b["code"], "key": b["name"]})
        else:
            for key, label in [("tray1", "📥 Khay 1 (Tray 1)"), ("tray2", "📥 Khay 2 (Tray 2)"), ("bypass", "📥 Khay tay (Bypass)")]:
                self.cb_tray.addItem(label, {"code": 0, "key": key})
                self.cb_cover_tray.addItem(label, {"code": 0, "key": key})

        # Preselect Tray 2 for cover tray if found
        for i in range(1, self.cb_cover_tray.count()):
            txt = self.cb_cover_tray.itemText(i).lower()
            if "tray 2" in txt or "tray2" in txt or "khay 2" in txt:
                self.cb_cover_tray.setCurrentIndex(i)
                break

        # Media types
        self.cb_media_type.addItem("📄 Mặc định Driver", 0)
        for m in self.driver_caps.get("media_types", []):
            self.cb_media_type.addItem(f"{m['name']} (Mã: {m['code']})", m["code"])

        # DPI
        self.cb_dpi.addItem("⚙️ Mặc định Driver", 0)
        for r in self.driver_caps.get("resolutions", []):
            self.cb_dpi.addItem(r["label"], r["xdpi"])

        # Engine default
        default_eng = get_setting("print_engine", "gdi")
        idx_e = self.cb_engine.findData(default_eng)
        if idx_e >= 0:
            self.cb_engine.setCurrentIndex(idx_e)

        # Hardware warnings
        warnings = []
        if self.driver_caps:
            if not self.driver_caps.get("color_supported", True):
                warnings.append("Máy in này là máy ĐEN TRẮNG (Driver báo không hỗ trợ in màu).")
            if not self.driver_caps.get("duplex_supported", True):
                warnings.append("Driver báo máy in này không hỗ trợ tự động đảo mặt (Duplex).")
        if warnings:
            self.lbl_hw_warning.setText("⚠️ " + " ".join(warnings))
            self.lbl_hw_warning.setVisible(True)
        else:
            self.lbl_hw_warning.setVisible(False)

        self.cb_paper.blockSignals(False)
        self.cb_tray.blockSignals(False)
        self.cb_cover_tray.blockSignals(False)
        self.cb_media_type.blockSignals(False)
        self.cb_dpi.blockSignals(False)

        self._refresh_driver_badge()
        self.update_summary_label()

    def _refresh_driver_badge(self):
        if self.printer_name and has_custom_driver_extra(self.printer_name, self.devmode_bytes):
            self.lbl_driver_badge.setText("✨ Đã tùy chỉnh nâng cao trong Driver")
            self.lbl_driver_badge.setStyleSheet(
                "background-color: #f3e8ff; color: #6b21a8; border: 1px solid #c084fc; "
                "font-weight: bold; padding: 3px 10px; border-radius: 10px; font-size: 9pt;"
            )
        else:
            self.lbl_driver_badge.setText("Mặc định Driver")
            self.lbl_driver_badge.setStyleSheet(
                "background-color: #e2e8f0; color: #334155; font-weight: bold; "
                "padding: 3px 10px; border-radius: 10px; font-size: 9pt;"
            )

    def _build_overrides_from_ui(self) -> Dict[str, Any]:
        p_data = self.cb_paper.currentData() or {}
        t_data = self.cb_tray.currentData() or {}
        overrides: Dict[str, Any] = {
            "color": self.cb_color.currentData(),
            "duplex": self.cb_duplex.currentData(),
            "copies": self.sp_copies.value(),
            "collate": self.chk_collate.isChecked(),
        }
        if p_data.get("code"):
            overrides["paper_code"] = p_data["code"]
        if t_data.get("code"):
            overrides["tray_code"] = t_data["code"]
        if self.cb_media_type.currentData():
            overrides["media_type"] = self.cb_media_type.currentData()
        if self.cb_dpi.currentData():
            overrides["resolution_dpi"] = self.cb_dpi.currentData()
        orient = self.cb_orientation.currentData()
        if orient in ("portrait", "landscape"):
            overrides["orientation"] = orient
        return overrides

    def open_native_driver_preferences(self):
        if not self.printer_name:
            QMessageBox.warning(self, "Chưa chọn máy in", "Vui lòng chọn máy in trước khi mở Preferences.")
            return

        # Day cac thiet lap hien tai tren UI vao DEVMODE truoc khi mo hop thoai Driver goc
        prepared_dm = update_devmode_bytes(self.printer_name, self.devmode_bytes, self._build_overrides_from_ui())
        res = open_driver_preferences_modal(
            self.printer_name,
            parent_hwnd=int(self.winId()),
            current_dm_bytes=prepared_dm
        )
        if not res:
            return

        self.devmode_bytes = res["devmode_bytes"]
        parsed = res.get("parsed", {})
        self._apply_parsed_devmode_to_ui(parsed)
        self._refresh_driver_badge()
        self.update_summary_label()

        QMessageBox.information(
            self,
            "Đã đồng bộ cấu hình Driver",
            f"Đã ghi nhận toàn bộ tùy chỉnh từ Driver Windows:\n\n{res.get('summary', '')}\n\n"
            f"Bạn có thể bấm 'ÁP DỤNG CẤU HÌNH NÀY' hoặc lưu thành Mẫu cài sẵn."
        )

    def _apply_parsed_devmode_to_ui(self, parsed: Dict[str, Any]):
        if not parsed:
            return
        # Paper by code first, then canonical
        p_code = parsed.get("paper_code", 0)
        p_canon = parsed.get("canonical_paper", "A4")
        self._select_paper_in_combo(p_code, p_canon)

        # Tray by code
        t_code = parsed.get("tray_code", 0)
        self._select_tray_in_combo(self.cb_tray, t_code, None)

        # Media type
        m_code = parsed.get("media_type", 0)
        idx_m = self.cb_media_type.findData(m_code)
        if idx_m >= 0:
            self.cb_media_type.setCurrentIndex(idx_m)

        # DPI
        dpi = parsed.get("resolution_dpi", 0)
        idx_dpi = self.cb_dpi.findData(dpi)
        if idx_dpi >= 0:
            self.cb_dpi.setCurrentIndex(idx_dpi)

        # Color, Duplex, Orientation, Copies, Collate
        idx_c = self.cb_color.findData(parsed.get("color", 0))
        if idx_c >= 0:
            self.cb_color.setCurrentIndex(idx_c)

        idx_d = self.cb_duplex.findData(parsed.get("duplex", 1))
        if idx_d >= 0:
            self.cb_duplex.setCurrentIndex(idx_d)

        orient = parsed.get("orientation")
        if orient in ("portrait", "landscape"):
            idx_o = self.cb_orientation.findData(orient)
            if idx_o >= 0:
                self.cb_orientation.setCurrentIndex(idx_o)

        if parsed.get("copies"):
            self.sp_copies.setValue(max(1, int(parsed["copies"])))
        if "collate" in parsed:
            self.chk_collate.setChecked(bool(parsed["collate"]))

    def open_device_properties(self):
        if self.printer_name:
            open_printer_device_settings(self.printer_name)

    def open_windows_queue(self):
        if self.printer_name:
            open_printer_queue(self.printer_name)

    def reset_to_driver_defaults(self):
        if not self.printer_name:
            return
        self.devmode_bytes = get_default_devmode_bytes(self.printer_name)
        if self.devmode_bytes:
            parsed = parse_devmode_bytes(self.devmode_bytes, self.driver_caps)
            self._apply_parsed_devmode_to_ui(parsed)
        self._refresh_driver_badge()
        self.update_summary_label()

    # ==================== UI EVENT HANDLERS ====================
    def on_scale_mode_changed(self):
        mode = self.cb_scale_mode.currentData()
        self.sp_scale_percent.setEnabled(mode == "custom")
        self.update_summary_label()

    def on_layout_changed(self):
        mode = self.cb_layout_mode.currentData()
        if mode == "booklet":
            idx_d = self.cb_duplex.findData(2)
            if idx_d >= 0:
                self.cb_duplex.setCurrentIndex(idx_d)
        self.update_layout_desc()
        self.update_summary_label()

    def update_layout_desc(self):
        mode = self.cb_layout_mode.currentData()
        if mode == "2up":
            self.lbl_layout_desc.setText(
                "📑 <b>CHẾ ĐỘ IN 2 TRANG VÀO 1 MẶT (2-UP):</b><br>"
                "• Ghép 2 trang tài liệu gốc nằm cạnh nhau trên 1 mặt giấy in ngang (Landscape).<br>"
                "• Kết hợp in 2 mặt để đạt 4 trang tài liệu trên 1 tờ giấy."
            )
        elif mode == "booklet":
            self.lbl_layout_desc.setText(
                "📖 <b>CHẾ ĐỘ IN SÁCH BOOKLET (GẬP ĐÔI):</b><br>"
                "• Tự động tính toán và sắp xếp thứ tự trang đóng quyển (bù trang trắng nếu chưa chia hết cho 4).<br>"
                "• In 2 mặt lật cạnh ngắn rồi gập đôi tập giấy thành quyển sách hoàn chỉnh."
            )
        else:
            self.lbl_layout_desc.setText(
                "📄 <b>CHẾ ĐỘ TIÊU CHUẨN:</b><br>"
                "• Mỗi trang tài liệu gốc chiếm trọn 1 mặt giấy in ra."
            )

    def _select_paper_in_combo(self, paper_code: int = 0, paper_name: str = "A4"):
        if paper_code:
            for i in range(self.cb_paper.count()):
                d = self.cb_paper.itemData(i)
                if isinstance(d, dict) and d.get("code") == paper_code:
                    self.cb_paper.setCurrentIndex(i)
                    return
        norm = normalize_paper_name(paper_name).upper()
        for i in range(self.cb_paper.count()):
            d = self.cb_paper.itemData(i)
            if isinstance(d, dict) and d.get("canonical", "").upper() == norm:
                self.cb_paper.setCurrentIndex(i)
                return
        for i in range(self.cb_paper.count()):
            if norm in self.cb_paper.itemText(i).upper():
                self.cb_paper.setCurrentIndex(i)
                return

    def _select_tray_in_combo(self, combo: QComboBox, tray_code: int = 0, tray_key: Optional[str] = None):
        if tray_code:
            for i in range(combo.count()):
                d = combo.itemData(i)
                if isinstance(d, dict) and d.get("code") == tray_code:
                    combo.setCurrentIndex(i)
                    return
        if tray_key:
            key_clean = str(tray_key).lower().replace(" ", "").replace("_", "")
            for i in range(combo.count()):
                d = combo.itemData(i)
                if isinstance(d, dict):
                    k = str(d.get("key", "")).lower().replace(" ", "").replace("_", "")
                    if k == key_clean or (key_clean != "auto" and key_clean in k):
                        combo.setCurrentIndex(i)
                        return
        combo.setCurrentIndex(0)

    # ==================== PRESET MANAGEMENT ====================
    def load_presets_to_combo(self):
        self.cb_presets.blockSignals(True)
        self.cb_presets.clear()
        self.cb_presets.addItem("-- Chọn mẫu cấu hình đã lưu --", None)
        for p in get_presets():
            self.cb_presets.addItem(p["name"], p)
        self.cb_presets.blockSignals(False)

    def on_preset_selected(self, index):
        p = self.cb_presets.itemData(index)
        if not p:
            return
        self.txt_preset_name.setText(p.get("name", ""))
        self.apply_config_to_ui(p)

    def apply_config_to_ui(self, p: Dict[str, Any]):
        if p.get("devmode_b64") and (not p.get("printer_name") or p.get("printer_name") == self.printer_name):
            dm = deserialize_devmode(p.get("devmode_b64"))
            if dm:
                self.devmode_bytes = dm

        idx_orig = self.cb_orig_paper.findData(p.get("original_paper", "auto"))
        if idx_orig >= 0:
            self.cb_orig_paper.setCurrentIndex(idx_orig)

        self._select_paper_in_combo(int(p.get("paper_code") or 0), p.get("paper", "A4"))
        self._select_tray_in_combo(self.cb_tray, int(p.get("tray_code") or 0), p.get("tray", "auto"))

        if p.get("cover_tray_code"):
            self._select_tray_in_combo(self.cb_cover_tray, int(p.get("cover_tray_code")), None)

        idx_m = self.cb_media_type.findData(int(p.get("media_type") or 0))
        if idx_m >= 0:
            self.cb_media_type.setCurrentIndex(idx_m)

        idx_dpi = self.cb_dpi.findData(int(p.get("resolution_dpi") or 0))
        if idx_dpi >= 0:
            self.cb_dpi.setCurrentIndex(idx_dpi)

        idx_o = self.cb_orientation.findData(p.get("orientation", "auto"))
        if idx_o >= 0:
            self.cb_orientation.setCurrentIndex(idx_o)

        scale_mode = p.get("scale_mode")
        if not scale_mode:
            scale_mode = "fit" if bool(p.get("fit_to_paper", 1)) else "actual"
        idx_sm = self.cb_scale_mode.findData(scale_mode)
        if idx_sm >= 0:
            self.cb_scale_mode.setCurrentIndex(idx_sm)
        self.sp_scale_percent.setValue(max(25, int(p.get("scale_percent") or 100)))
        self.sp_scale_percent.setEnabled(scale_mode == "custom")

        idx_c = self.cb_color.findData(int(p.get("color", 0)))
        if idx_c >= 0:
            self.cb_color.setCurrentIndex(idx_c)

        duplex = int(p.get("duplex", 1))
        idx_d = self.cb_duplex.findData(duplex)
        if idx_d >= 0:
            self.cb_duplex.setCurrentIndex(idx_d)

        self.sp_copies.setValue(max(1, int(p.get("copies") or 1)))
        self.chk_collate.setChecked(bool(p.get("collate_copies", p.get("collate", 1))))

        layout_mode = p.get("layout_mode", "standard")
        if p.get("is_booklet") or duplex == 3:
            layout_mode = "booklet"
        idx_l = self.cb_layout_mode.findData(layout_mode)
        if idx_l >= 0:
            self.cb_layout_mode.setCurrentIndex(idx_l)

        idx_s = self.cb_staple.findData(int(p.get("staple") or 0))
        if idx_s >= 0:
            self.cb_staple.setCurrentIndex(idx_s)

        idx_cv = self.cb_cover.findData(int(p.get("cover_mode") or 0))
        if idx_cv >= 0:
            self.cb_cover.setCurrentIndex(idx_cv)

        if p.get("print_engine"):
            idx_e = self.cb_engine.findData(p.get("print_engine"))
            if idx_e >= 0:
                self.cb_engine.setCurrentIndex(idx_e)

        self._refresh_driver_badge()
        self.update_summary_label()

    def get_config(self) -> Dict[str, Any]:
        return self.get_config_from_ui()

    def get_config_from_ui(self) -> Dict[str, Any]:
        p_data = self.cb_paper.currentData() or {"code": 9, "canonical": "A4", "name": "A4"}
        t_data = self.cb_tray.currentData() or {"code": 0, "key": "auto"}
        ct_data = self.cb_cover_tray.currentData() or {"code": 0, "key": "tray2"}
        scale_mode = self.cb_scale_mode.currentData() or "fit"

        updated_dm = None
        if self.printer_name:
            updated_dm = update_devmode_bytes(self.printer_name, self.devmode_bytes, self._build_overrides_from_ui())
        final_dm = updated_dm or self.devmode_bytes
        dm_b64 = serialize_devmode(final_dm) if final_dm else ""
        drv_sum = format_driver_summary(self.printer_name, final_dm, self.driver_caps) if (self.printer_name and final_dm) else ""

        return {
            "printer_name": self.printer_name,
            "original_paper": self.cb_orig_paper.currentData(),
            "paper": p_data.get("canonical", "A4"),
            "paper_name": p_data.get("name", p_data.get("canonical", "A4")),
            "paper_code": int(p_data.get("code") or 0),
            "fit_to_paper": 1 if scale_mode in ("fit", "shrink") else 0,
            "scale_mode": scale_mode,
            "scale_percent": self.sp_scale_percent.value(),
            "color": self.cb_color.currentData(),
            "duplex": self.cb_duplex.currentData(),
            "copies": self.sp_copies.value(),
            "collate": 1 if self.chk_collate.isChecked() else 0,
            "collate_copies": 1 if self.chk_collate.isChecked() else 0,
            "layout_mode": self.cb_layout_mode.currentData(),
            "is_booklet": (self.cb_layout_mode.currentData() == "booklet"),
            "staple": self.cb_staple.currentData(),
            "cover_mode": self.cb_cover.currentData(),
            "tray": str(t_data.get("key") or "auto"),
            "tray_code": int(t_data.get("code") or 0),
            "cover_tray_code": int(ct_data.get("code") or 0),
            "media_type": int(self.cb_media_type.currentData() or 0),
            "media_type_name": self.cb_media_type.currentText(),
            "resolution_dpi": int(self.cb_dpi.currentData() or 0),
            "orientation": self.cb_orientation.currentData(),
            "print_engine": self.cb_engine.currentData() or "gdi",
            "devmode_bytes": final_dm,
            "devmode_b64": dm_b64,
            "driver_summary": drv_sum,
            "name": self.txt_preset_name.text().strip(),
        }

    def update_summary_label(self):
        p_data = self.cb_paper.currentData() or {}
        target = p_data.get("canonical", "A4") if isinstance(p_data, dict) else "A4"
        orig = self.cb_orig_paper.currentData()
        orig_txt = orig if orig != "auto" else "Auto"
        color_txt = "Màu" if self.cb_color.currentData() == 1 else "Đen trắng"
        d_val = self.cb_duplex.currentData()
        duplex_txt = "2 mặt (dài)" if d_val == 1 else ("2 mặt (ngắn)" if d_val == 2 else "1 mặt")
        l_val = self.cb_layout_mode.currentData()
        layout_txt = "2-Up" if l_val == "2up" else ("Booklet" if l_val == "booklet" else "Chuẩn")
        dpi_val = self.cb_dpi.currentData()
        dpi_txt = f"{dpi_val}dpi" if dpi_val else "DPI mặc định"
        extra_txt = " | ✨ Finisher/Driver" if (self.printer_name and has_custom_driver_extra(self.printer_name, self.devmode_bytes)) else ""
        self.lbl_summary.setText(
            f"🏷️ {orig_txt} → {target} | {color_txt} | {duplex_txt} | {layout_txt} | {dpi_txt}{extra_txt}"
        )

    def _build_preset_db_payload(self, name: str) -> Dict[str, Any]:
        cfg = self.get_config_from_ui()
        cfg["name"] = name
        cfg.pop("devmode_bytes", None)
        cfg.pop("paper_name", None)
        cfg.pop("media_type_name", None)
        cfg.pop("cover_tray_code", None)
        cfg.pop("is_booklet", None)
        cfg.pop("print_engine", None)
        cfg.pop("collate", None)
        return cfg

    def save_new_preset(self):
        name = self.txt_preset_name.text().strip()
        if not name:
            QMessageBox.warning(self, "Thiếu tên mẫu", "Vui lòng nhập tên cho mẫu cấu hình mới!")
            self.txt_preset_name.setFocus()
            return
        if get_preset_by_name(name):
            QMessageBox.warning(
                self, "Tên mẫu đã tồn tại",
                f"Mẫu cấu hình '{name}' đã tồn tại. Vui lòng nhập tên khác!"
            )
            self.txt_preset_name.setFocus()
            return

        payload = self._build_preset_db_payload(name)
        try:
            preset_id = create_preset(payload)
            QMessageBox.information(self, "Thành công", f"Đã lưu thành công mẫu cấu hình:\n'{name}'")
            self.load_presets_to_combo()
            for i in range(self.cb_presets.count()):
                p = self.cb_presets.itemData(i)
                if p and p.get("id") == preset_id:
                    self.cb_presets.setCurrentIndex(i)
                    break
            self.presets_changed.emit()
        except Exception as e:
            QMessageBox.critical(self, "Lỗi lưu mẫu", f"Không thể lưu mẫu cấu hình (có thể trùng tên):\n{e}")

    def update_current_preset(self):
        p = self.cb_presets.currentData()
        if not p or not p.get("id"):
            QMessageBox.warning(self, "Chưa chọn mẫu", "Vui lòng chọn một mẫu trong danh sách để cập nhật!")
            return

        name = self.txt_preset_name.text().strip() or p["name"]
        payload = self._build_preset_db_payload(name)
        try:
            update_preset(p["id"], payload)
            QMessageBox.information(self, "Thành công", f"Đã cập nhật mẫu '{name}' thành công!")
            current_id = p["id"]
            self.load_presets_to_combo()
            for i in range(self.cb_presets.count()):
                item = self.cb_presets.itemData(i)
                if item and item.get("id") == current_id:
                    self.cb_presets.setCurrentIndex(i)
                    break
            self.presets_changed.emit()
        except Exception as e:
            QMessageBox.critical(self, "Lỗi cập nhật", f"Không thể cập nhật mẫu:\n{e}")

    def delete_current_preset(self):
        p = self.cb_presets.currentData()
        if not p or not p.get("id"):
            QMessageBox.warning(self, "Chưa chọn mẫu", "Vui lòng chọn mẫu cần xóa trong danh sách!")
            return

        reply = QMessageBox.question(
            self, "Xác nhận xóa",
            f"Bạn có chắc chắn muốn xóa mẫu cấu hình '{p['name']}' không?",
            QMessageBox.Yes | QMessageBox.No
        )
        if reply == QMessageBox.Yes:
            delete_preset(p["id"])
            self.load_presets_to_combo()
            self.txt_preset_name.clear()
            self.presets_changed.emit()
            QMessageBox.information(self, "Thành công", "Đã xóa mẫu cấu hình.")

    def on_apply_clicked(self):
        cfg = self.get_config_from_ui()
        self.config_applied.emit(cfg)
        self.accept()
