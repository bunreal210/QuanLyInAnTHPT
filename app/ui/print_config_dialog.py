import os
import logging
from typing import Optional, Dict, Any

from PySide6.QtWidgets import (
    QDialog, QWidget, QVBoxLayout, QHBoxLayout, QGridLayout, QLabel,
    QComboBox, QPushButton, QCheckBox, QGroupBox, QTabWidget,
    QLineEdit, QSpinBox, QMessageBox, QFrame
)
from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QFont, QIcon, QColor

from app.db.models import (
    get_presets, create_preset, update_preset, delete_preset, get_preset_by_id
)

logger = logging.getLogger("print_manager.ui.config_dialog")


class PrintConfigDialog(QDialog):
    """
    Hop thoai thiet lap cau hinh in an chuyen nghiep (thay the toan bo Print Dialog cua Windows).
    Gom 6 tinh nang cau hinh cot loi:
    1. Kho in: Kho file goc & Kho giay in ra (+ Tu dong co gian Fit)
    2. Mau sac: In mau / Den trang
    3. Che do in: 1 mat / 2 mat (Lat canh dai / Lat canh ngan)
    4. Bo cuc: 1 trang/mat, In 2 trang vao 1 mat (2-Up), In Booklet (Sach gap doi)
    5. Tuy chon ghim: Khong ghim, 1 ghim goc tren trai, 2 ghim mep gay, Ghim giua gay (Booklet)
    6. Tuy chon in bia: Khong in bia, Bia truoc tu Khay 2 (Tray 2), Bia truoc & sau tu Khay 2, Toan bo tu Khay 2
    Kem chuc nang Luu / Cap nhat / Xoa cau hinh in (Presets).
    """

    config_applied = Signal(dict)

    def __init__(self, parent=None, initial_config: Optional[Dict[str, Any]] = None):
        super().__init__(parent)
        self.setWindowTitle("Thiết lập cấu hình in ấn - Quản lý In ấn THPT")
        self.resize(720, 640)
        self.setMinimumSize(680, 580)

        self.current_config = initial_config or {}
        self.init_ui()
        self.load_presets_to_combo()
        if self.current_config:
            self.apply_config_to_ui(self.current_config)

    def init_ui(self):
        main_layout = QVBoxLayout(self)
        main_layout.setSpacing(12)
        main_layout.setContentsMargins(16, 16, 16, 16)

        # 1. Header Banner
        header_box = QHBoxLayout()
        icon_lbl = QLabel("⚙️")
        icon_lbl.setStyleSheet("font-size: 26pt;")
        header_box.addWidget(icon_lbl)

        title_layout = QVBoxLayout()
        lbl_title = QLabel("BẢNG THIẾT LẬP CẤU HÌNH IN ẤN CHI TIẾT")
        lbl_title.setStyleSheet("font-size: 13pt; font-weight: bold; color: #1e3a8a;")
        lbl_subtitle = QLabel("Tùy biến đầy đủ các thông số in, dập ghim, khay giấy bìa và lưu thành mẫu sẵn dùng một chạm.")
        lbl_subtitle.setStyleSheet("color: #4b5563; font-size: 9.5pt;")
        title_layout.addWidget(lbl_title)
        title_layout.addWidget(lbl_subtitle)
        header_box.addLayout(title_layout, 1)

        main_layout.addLayout(header_box)

        # 2. Khung quan ly mau cau hinh (Preset Manager)
        grp_preset = QGroupBox("Quản lý Mẫu cấu hình đã cài sẵn (Presets)")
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
        self.txt_preset_name.setPlaceholderText("Nhập tên gợi nhớ (vd: 'Đề thi A4 1 ghim', 'Giáo trình bìa khay 2')...")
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

        # 3. Tab Widget chua 5 nhom cau hinh chuyen sau
        self.tabs = QTabWidget()
        self.tabs.setStyleSheet("""
            QTabBar::tab { font-weight: bold; padding: 8px 14px; font-size: 10pt; }
            QTabBar::tab:selected { color: #1e40af; border-bottom: 2px solid #1e40af; }
        """)

        self.tabs.addTab(self._build_tab_paper(), "1. 📄 Khổ in & Co giãn")
        self.tabs.addTab(self._build_tab_color_duplex(), "2. 🖨️ Màu & 2 Mặt")
        self.tabs.addTab(self._build_tab_layout(), "3. 📑 2 Trang/Mặt & Booklet")
        self.tabs.addTab(self._build_tab_finisher(), "4. 📌 Tùy chọn Ghim")
        self.tabs.addTab(self._build_tab_tray_cover(), "5. 🎨 In bìa (Khay 2)")

        main_layout.addWidget(self.tabs, 1)

        # 4. Footer action buttons
        footer_layout = QHBoxLayout()
        self.lbl_summary = QLabel("")
        self.lbl_summary.setStyleSheet("color: #1e3a8a; font-weight: bold; font-size: 9.5pt;")
        footer_layout.addWidget(self.lbl_summary, 1)

        self.btn_apply = QPushButton("✅ ÁP DỤNG CẤU HÌNH NÀY")
        self.btn_apply.setFixedHeight(40)
        self.btn_apply.setStyleSheet("""
            QPushButton {
                background-color: #059669;
                color: white;
                font-weight: bold;
                font-size: 11pt;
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
        self.update_summary_label()

    # ==================== TAB BUILDERS ====================
    def _build_tab_paper(self) -> QWidget:
        widget = QWidget()
        layout = QVBoxLayout(widget)
        layout.setSpacing(12)
        layout.setContentsMargins(14, 14, 14, 14)

        box = QGroupBox("Cấu hình khổ giấy gốc và khổ giấy đích")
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

        grid.addWidget(QLabel("Khổ giấy in ra (Khổ đích):"), 1, 0)
        self.cb_paper = QComboBox()
        self.cb_paper.addItems(["A4", "A3", "A5", "Letter"])
        self.cb_paper.currentIndexChanged.connect(self.update_summary_label)
        grid.addWidget(self.cb_paper, 1, 1)

        self.chk_fit = QCheckBox("Tự động co giãn vừa khổ giấy in ra (Fit to paper size)")
        self.chk_fit.setChecked(True)
        self.chk_fit.setToolTip("Khi file gốc khác khổ giấy in ra (ví dụ A4 lên A3, hoặc A3 xuống A4), hệ thống sẽ tự động phóng to/thu nhỏ vector vừa vặn trang giấy.")
        grid.addWidget(self.chk_fit, 2, 0, 1, 2)

        grid.addWidget(QLabel("Hướng giấy in:"), 3, 0)
        self.cb_orientation = QComboBox()
        self.cb_orientation.addItem("Tự động theo hướng file gốc", "auto")
        self.cb_orientation.addItem("Dọc (Portrait)", "portrait")
        self.cb_orientation.addItem("Ngang (Landscape)", "landscape")
        grid.addWidget(self.cb_orientation, 3, 1)

        layout.addWidget(box)

        lbl_hint = QLabel(
            "💡 <b>Tính năng Co giãn thông minh:</b><br>"
            "• <b>A4 → A3:</b> Phóng to đề thi, tài liệu A4 lên khổ giấy lớn A3 mà không vỡ nét.<br>"
            "• <b>A3 → A4:</b> Thu nhỏ bản vẽ, tài liệu khổ lớn A3 vừa vặn tờ giấy A4 tiêu chuẩn."
        )
        lbl_hint.setStyleSheet("background-color: #f0fdf4; border: 1px solid #bbf7d0; padding: 10px; border-radius: 6px; color: #166534;")
        lbl_hint.setWordWrap(True)
        layout.addWidget(lbl_hint)
        layout.addStretch()
        return widget

    def _build_tab_color_duplex(self) -> QWidget:
        widget = QWidget()
        layout = QVBoxLayout(widget)
        layout.setSpacing(12)
        layout.setContentsMargins(14, 14, 14, 14)

        box = QGroupBox("Màu sắc và Mặt in")
        grid = QGridLayout(box)
        grid.setSpacing(10)

        grid.addWidget(QLabel("Chế độ màu sắc:"), 0, 0)
        self.cb_color = QComboBox()
        self.cb_color.addItem("⚫ Đen trắng (Monochrome - Tiết kiệm mực)", 0)
        self.cb_color.addItem("🎨 In màu (Color - Bìa ảnh, đồ thị rực rỡ)", 1)
        self.cb_color.currentIndexChanged.connect(self.update_summary_label)
        grid.addWidget(self.cb_color, 0, 1)

        grid.addWidget(QLabel("Chế độ mặt in:"), 1, 0)
        self.cb_duplex = QComboBox()
        self.cb_duplex.addItem("📄 2 mặt - Lật cạnh dài (Duplex Long - Đề thi chuẩn dọc)", 1)
        self.cb_duplex.addItem("📄 1 mặt (Simplex - Chỉ in mặt trước)", 0)
        self.cb_duplex.addItem("📄 2 mặt - Lật cạnh ngắn (Duplex Short - Tài liệu xoay ngang)", 2)
        self.cb_duplex.currentIndexChanged.connect(self.update_summary_label)
        grid.addWidget(self.cb_duplex, 1, 1)

        grid.addWidget(QLabel("Số bản in mặc định (Copies):"), 2, 0)
        self.sp_copies = QSpinBox()
        self.sp_copies.setRange(1, 1000)
        self.sp_copies.setValue(1)
        self.sp_copies.valueChanged.connect(self.update_summary_label)
        grid.addWidget(self.sp_copies, 2, 1)

        layout.addWidget(box)

        lbl_desc = QLabel(
            "💡 <b>Hướng dẫn chọn Mặt in:</b><br>"
            "• <b>2 mặt lật cạnh dài:</b> Dùng cho văn bản, tài liệu, đề thi in dọc chuẩn (lật trang từ phải sang trái).<br>"
            "• <b>2 mặt lật cạnh ngắn:</b> Dùng cho tài liệu xoay ngang (Landscape), phiếu bài tập hoặc giấy thi lật ngược lên trên.<br>"
            "• <b>1 mặt:</b> Dùng cho phiếu trả lời trắc nghiệm, thông báo, giấy khen."
        )
        lbl_desc.setStyleSheet("background-color: #eff6ff; border: 1px solid #bfdbfe; padding: 10px; border-radius: 6px; color: #1e40af;")
        lbl_desc.setWordWrap(True)
        layout.addWidget(lbl_desc)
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

    def on_layout_changed(self):
        mode = self.cb_layout_mode.currentData()
        if mode == "booklet":
            # Booklet yeu cau 2 mat lat canh ngan
            for i in range(self.cb_duplex.count()):
                if self.cb_duplex.itemData(i) == 2:
                    self.cb_duplex.setCurrentIndex(i)
                    break
        self.update_layout_desc()
        self.update_summary_label()

    def update_layout_desc(self):
        mode = self.cb_layout_mode.currentData()
        if mode == "2up":
            self.lbl_layout_desc.setText(
                "📑 <b>CHẾ ĐỘ IN 2 TRANG VÀO 1 MẶT (2-UP):</b><br>"
                "• Ghép 2 trang tài liệu gốc nằm cạnh nhau trên 1 mặt giấy in ngang (Landscape).<br>"
                "• Nếu in 2 mặt: Mỗi tờ giấy sẽ chứa tới <b>4 trang tài liệu</b> (2 trang trước, 2 trang sau).<br>"
                "• Giúp tiết kiệm từ 50% đến 75% số lượng giấy in, rất thích hợp in tài liệu ôn tập, đề cương, bài giảng slide."
            )
        elif mode == "booklet":
            self.lbl_layout_desc.setText(
                "📖 <b>CHẾ ĐỘ IN SÁCH BOOKLET (GẬP ĐÔI):</b><br>"
                "• Hệ thống tự động tính toán và xếp lại toàn bộ thứ tự trang (trang đầu + trang cuối trên cùng 1 tờ).<br>"
                "• Tự động bù trang trắng nếu tổng số trang không chia hết cho 4.<br>"
                "• Sau khi máy in xong 2 mặt, bạn chỉ việc gập đôi tập giấy lại sẽ thành quyển sách đọc từ trang 1 đến hết theo đúng thứ tự."
            )
        else:
            self.lbl_layout_desc.setText(
                "📄 <b>CHẾ ĐỘ TIÊU CHUẨN:</b><br>"
                "• Mỗi trang tài liệu gốc chiếm trọn 1 mặt giấy in ra.<br>"
                "• Thích hợp cho đề kiểm tra thường nhật, giáo án, văn bản hành chính."
            )

    def _build_tab_finisher(self) -> QWidget:
        widget = QWidget()
        layout = QVBoxLayout(widget)
        layout.setSpacing(12)
        layout.setContentsMargins(14, 14, 14, 14)

        box = QGroupBox("Tùy chọn bấm ghim (Finisher / Staple)")
        grid = QGridLayout(box)
        grid.setSpacing(10)

        grid.addWidget(QLabel("Chế độ bấm ghim:"), 0, 0)
        self.cb_staple = QComboBox()
        self.cb_staple.addItem("❌ Không bấm ghim", 0)
        self.cb_staple.addItem("📌 1 ghim (Góc trên bên trái - Top Left)", 1)
        self.cb_staple.addItem("📌 2 ghim (Dọc mép gáy bên trái - Left Edge)", 2)
        self.cb_staple.addItem("📖 Ghim giữa gáy (Saddle Stitch - Cho sách Booklet)", 3)
        self.cb_staple.currentIndexChanged.connect(self.update_summary_label)
        grid.addWidget(self.cb_staple, 0, 1)

        layout.addWidget(box)

        lbl_finisher = QLabel(
            "💡 <b>Hướng dẫn sử dụng Bộ dập ghim Finisher trên máy photocopy Ricoh / Konica:</b><br>"
            "• <b>1 ghim (Top Left):</b> Đóng 1 ghim ở góc trên bên trái của tập đề thi, bài kiểm tra (10 - 50 tờ).<br>"
            "• <b>2 ghim (Left Edge):</b> Đóng 2 ghim dọc theo mép gáy bên trái của tài liệu dày, giáo trình, tập đề ôn thi tốt nghiệp.<br>"
            "• <b>Ghim giữa (Saddle Stitch):</b> Dập ghim gáy đôi ở chính giữa gáy sách Booklet trước khi gấp nếp."
        )
        lbl_finisher.setStyleSheet("background-color: #fdf2f8; border: 1px solid #fbcfe8; padding: 12px; border-radius: 6px; color: #9d174d;")
        lbl_finisher.setWordWrap(True)
        layout.addWidget(lbl_finisher)
        layout.addStretch()
        return widget

    def _build_tab_tray_cover(self) -> QWidget:
        widget = QWidget()
        layout = QVBoxLayout(widget)
        layout.setSpacing(12)
        layout.setContentsMargins(14, 14, 14, 14)

        box = QGroupBox("Khay nạp giấy & Tùy chọn in bìa")
        grid = QGridLayout(box)
        grid.setSpacing(10)

        grid.addWidget(QLabel("Khay giấy chính (cho phần ruột):"), 0, 0)
        self.cb_tray = QComboBox()
        self.cb_tray.addItem("🔄 Tự động chọn khay (Auto Tray Select)", "auto")
        self.cb_tray.addItem("📥 Khay 1 (Tray 1 - Giấy trắng thường A4)", "tray1")
        self.cb_tray.addItem("📥 Khay 2 (Tray 2)", "tray2")
        self.cb_tray.addItem("📥 Khay tay (Bypass Tray / Giấy đặc biệt)", "bypass")
        self.cb_tray.currentIndexChanged.connect(self.update_summary_label)
        grid.addWidget(self.cb_tray, 0, 1)

        grid.addWidget(QLabel("Tùy chọn in bìa:"), 1, 0)
        self.cb_cover = QComboBox()
        self.cb_cover.addItem("❌ Không in bìa riêng (Tất cả in cùng 1 khay)", 0)
        self.cb_cover.addItem("🎨 Bìa trước lấy từ Khay 2 (Tray 2 chứa giấy bìa màu / giấy dày)", 1)
        self.cb_cover.addItem("🎨 Cả bìa trước & bìa sau lấy từ Khay 2 (Tray 2)", 2)
        self.cb_cover.addItem("📄 Toàn bộ tài liệu lấy từ Khay 2", 3)
        self.cb_cover.currentIndexChanged.connect(self.update_summary_label)
        grid.addWidget(self.cb_cover, 1, 1)

        layout.addWidget(box)

        lbl_cover_info = QLabel(
            "💡 <b>Cơ chế In bìa tự động từ Khay 2:</b><br>"
            "• Khay 2 trong máy photocopy được quy ước nạp sẵn giấy bìa màu hoặc giấy bìa dày (160 - 250 gsm).<br>"
            "• Khi bạn chọn <b>'Bìa trước lấy từ Khay 2'</b>, ứng dụng sẽ tự động tách Trang 1 gửi lệnh kéo giấy từ Khay 2, "
            "sau đó in các trang ruột còn lại từ Khay 1 (hoặc khay chính) liên tiếp mượt mà mà bạn không cần phải tháo lắp khay giấy thủ công!"
        )
        lbl_cover_info.setStyleSheet("background-color: #faf5ff; border: 1px solid #e9d5ff; padding: 12px; border-radius: 6px; color: #6b21a8;")
        lbl_cover_info.setWordWrap(True)
        layout.addWidget(lbl_cover_info)
        layout.addStretch()
        return widget

    # ==================== PRESET MANAGEMENT ====================
    def load_presets_to_combo(self):
        self.cb_presets.blockSignals(True)
        self.cb_presets.clear()
        self.cb_presets.addItem("-- Chọn mẫu cấu hình đã lưu --", None)
        presets = get_presets()
        for p in presets:
            self.cb_presets.addItem(p['name'], p)
        self.cb_presets.blockSignals(False)

    def on_preset_selected(self, index):
        p = self.cb_presets.itemData(index)
        if not p:
            return
        self.txt_preset_name.setText(p.get('name', ''))
        self.apply_config_to_ui(p)

    def apply_config_to_ui(self, p: Dict[str, Any]):
        # 1. Paper
        orig_p = p.get('original_paper', 'auto')
        idx_orig = self.cb_orig_paper.findData(orig_p)
        if idx_orig >= 0:
            self.cb_orig_paper.setCurrentIndex(idx_orig)

        paper = p.get('paper', 'A4')
        idx_p = self.cb_paper.findText(paper)
        if idx_p >= 0:
            self.cb_paper.setCurrentIndex(idx_p)

        self.chk_fit.setChecked(bool(p.get('fit_to_paper', 1)))

        orient = p.get('orientation', 'auto')
        idx_o = self.cb_orientation.findData(orient)
        if idx_o >= 0:
            self.cb_orientation.setCurrentIndex(idx_o)

        # 2. Color & Duplex
        color = p.get('color', 0)
        idx_c = self.cb_color.findData(color)
        if idx_c >= 0:
            self.cb_color.setCurrentIndex(idx_c)

        duplex = p.get('duplex', 1)
        idx_d = self.cb_duplex.findData(duplex)
        if idx_d >= 0:
            self.cb_duplex.setCurrentIndex(idx_d)

        self.sp_copies.setValue(max(1, p.get('copies', 1)))

        # 3. Layout
        layout_mode = p.get('layout_mode', 'standard')
        if p.get('is_booklet') or duplex == 3:
            layout_mode = 'booklet'
        idx_l = self.cb_layout_mode.findData(layout_mode)
        if idx_l >= 0:
            self.cb_layout_mode.setCurrentIndex(idx_l)

        # 4. Staple
        staple = p.get('staple', 0)
        idx_s = self.cb_staple.findData(staple)
        if idx_s >= 0:
            self.cb_staple.setCurrentIndex(idx_s)

        # 5. Tray & Cover
        tray = p.get('tray', 'auto')
        idx_t = self.cb_tray.findData(tray)
        if idx_t >= 0:
            self.cb_tray.setCurrentIndex(idx_t)

        cover = p.get('cover_mode', 0)
        idx_cv = self.cb_cover.findData(cover)
        if idx_cv >= 0:
            self.cb_cover.setCurrentIndex(idx_cv)

        self.update_summary_label()

    def get_config(self) -> Dict[str, Any]:
        """Lấy cấu hình hiện tại (alias cho get_config_from_ui)"""
        return self.get_config_from_ui()

    def get_config_from_ui(self) -> Dict[str, Any]:
        return {
            "original_paper": self.cb_orig_paper.currentData(),
            "paper": self.cb_paper.currentText(),
            "fit_to_paper": 1 if self.chk_fit.isChecked() else 0,
            "color": self.cb_color.currentData(),
            "duplex": self.cb_duplex.currentData(),
            "copies": self.sp_copies.value(),
            "layout_mode": self.cb_layout_mode.currentData(),
            "is_booklet": (self.cb_layout_mode.currentData() == "booklet"),
            "staple": self.cb_staple.currentData(),
            "tray": self.cb_tray.currentData(),
            "cover_mode": self.cb_cover.currentData(),
            "orientation": self.cb_orientation.currentData(),
            "name": self.txt_preset_name.text().strip()
        }

    def update_summary_label(self):
        c = self.get_config_from_ui()
        orig = c['original_paper'] if c['original_paper'] != 'auto' else 'Gốc (Auto)'
        target = c['paper']
        color_txt = "Màu" if c['color'] == 1 else "Đen trắng"
        duplex_txt = "2 mặt (cạnh dài)" if c['duplex'] == 1 else ("2 mặt (cạnh ngắn)" if c['duplex'] == 2 else "1 mặt")
        layout_txt = "2-Up" if c['layout_mode'] == '2up' else ("Booklet" if c['layout_mode'] == 'booklet' else "Chuẩn")
        staple_txt = "1 ghim góc" if c['staple'] == 1 else ("2 ghim gáy" if c['staple'] == 2 else ("Ghim giữa" if c['staple'] == 3 else "Không ghim"))
        cover_txt = "Bìa Khay 2" if c['cover_mode'] in (1, 2) else "Không bìa riêng"

        summary = f"🏷️ Cấu hình: {orig} → {target} | {color_txt} | {duplex_txt} | {layout_txt} | {staple_txt} | {cover_txt}"
        self.lbl_summary.setText(summary)

    def save_new_preset(self):
        name = self.txt_preset_name.text().strip()
        if not name:
            QMessageBox.warning(self, "Thiếu tên mẫu", "Vui lòng nhập tên cho mẫu cấu hình mới!")
            self.txt_preset_name.setFocus()
            return

        cfg = self.get_config_from_ui()
        cfg['name'] = name
        try:
            preset_id = create_preset(cfg)
            QMessageBox.information(self, "Thành công", f"Đã lưu thành công mẫu cấu hình:\n'{name}'")
            self.load_presets_to_combo()
            # Chon dung preset vua luu
            for i in range(self.cb_presets.count()):
                p = self.cb_presets.itemData(i)
                if p and p.get('id') == preset_id:
                    self.cb_presets.setCurrentIndex(i)
                    break
        except Exception as e:
            QMessageBox.critical(self, "Lỗi lưu mẫu", f"Không thể lưu mẫu cấu hình (có thể trùng tên):\n{e}")

    def update_current_preset(self):
        p = self.cb_presets.currentData()
        if not p or not p.get('id'):
            QMessageBox.warning(self, "Chưa chọn mẫu", "Vui lòng chọn một mẫu trong danh sách để cập nhật!")
            return

        name = self.txt_preset_name.text().strip() or p['name']
        cfg = self.get_config_from_ui()
        cfg['name'] = name
        try:
            update_preset(p['id'], cfg)
            QMessageBox.information(self, "Thành công", f"Đã cập nhật mẫu '{name}' thành công!")
            current_id = p['id']
            self.load_presets_to_combo()
            for i in range(self.cb_presets.count()):
                item = self.cb_presets.itemData(i)
                if item and item.get('id') == current_id:
                    self.cb_presets.setCurrentIndex(i)
                    break
        except Exception as e:
            QMessageBox.critical(self, "Lỗi cập nhật", f"Không thể cập nhật mẫu:\n{e}")

    def delete_current_preset(self):
        p = self.cb_presets.currentData()
        if not p or not p.get('id'):
            QMessageBox.warning(self, "Chưa chọn mẫu", "Vui lòng chọn mẫu cần xóa trong danh sách!")
            return

        reply = QMessageBox.question(
            self, "Xác nhận xóa",
            f"Bạn có chắc chắn muốn xóa mẫu cấu hình '{p['name']}' không?",
            QMessageBox.Yes | QMessageBox.No
        )
        if reply == QMessageBox.Yes:
            delete_preset(p['id'])
            self.load_presets_to_combo()
            self.txt_preset_name.clear()
            QMessageBox.information(self, "Thành công", "Đã xóa mẫu cấu hình.")

    def on_apply_clicked(self):
        cfg = self.get_config_from_ui()
        self.config_applied.emit(cfg)
        self.accept()
