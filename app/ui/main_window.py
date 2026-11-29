import os
import sys
import datetime
import subprocess
from PySide6.QtWidgets import (
    QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, QGridLayout, QLabel,
    QLineEdit, QComboBox, QPushButton, QCheckBox, QGroupBox, QTextEdit,
    QMessageBox, QSpinBox, QFileDialog, QTableWidget, QTableWidgetItem,
    QHeaderView, QTabWidget, QSplitter, QFrame, QScrollArea, QAbstractItemView,
    QProgressBar, QDialog, QMenu
)
from PySide6.QtCore import Qt, QThread, Signal, QSize, QTimer
from PySide6.QtGui import QFont, QIcon, QPixmap, QColor, QImage, QPainter
import logging
logger = logging.getLogger("print_manager.ui")

from app.services.converter import (
    convert_to_pdf, count_pages, render_page_thumbnail, render_page_pixmap_data,
    parse_page_ranges, extract_pages_to_new_pdf,
    WordBatchConverter, ExcelBatchConverter
)
from app.services.booklet import (
    create_booklet_pdf, create_2up_pdf, scale_pdf_to_target_paper,
    split_cover_and_body_pdf, detect_pdf_paper_size
)
from app.services.printer import (
    list_windows_printers, build_sumatra_print_settings, execute_sumatra_print,
    get_printer_tray_code, apply_devmode_settings, find_or_extract_sumatra
)
from app.ui.print_config_dialog import PrintConfigDialog
from app.services.storage import organize_and_save_files
from app.services.pricing import calculate_print_cost
from app.services.excel_sync import export_full_excel, append_job_to_excel, append_job_to_excel_async
from app.services.reports import (
    get_dashboard_summary, get_report_by_requesters, mark_jobs_as_paid,
    get_jobs_for_requester
)
from app.db.connection import get_machine_name, get_connection
from app.db.models import (
    get_requesters, search_requesters, get_recent_requester_ids, get_cached_requesters,
    get_printers, get_presets, get_setting, set_setting,
    create_print_job, update_print_job_status, add_requester,
    create_preset, update_preset, delete_preset, get_preset_by_id, get_preset_by_name,
    get_all_price_rules, update_price_rule_amount, add_price_rule,
    delete_price_rule, reset_default_prices,
    import_classes_from_excel, create_classes_template_excel,
    import_teachers_from_excel, create_teachers_template_excel
)

def play_alert_sound():
    try:
        import winsound
        winsound.MessageBeep(winsound.MB_ICONASTERISK)
    except Exception:
        pass

MODERN_STYLE = """
/* Modern Clean Light Theme for QuanLyInAnTHPT */
QMainWindow {
    background-color: #f8fafc;
}
QWidget#centralWidget {
    background-color: #f8fafc;
}
QScrollArea {
    background-color: #f8fafc;
    border: none;
}
QScrollArea > QWidget {
    background-color: #f8fafc;
}
QScrollArea > QWidget > QWidget {
    background-color: #f8fafc;
}
QWidget {
    font-family: 'Segoe UI', system-ui, -apple-system, sans-serif;
    color: #1e293b;
    font-size: 10pt;
}
QTabWidget::pane {
    border: 1px solid #cbd5e1;
    border-radius: 8px;
    background-color: #ffffff;
    top: -1px;
}
QTabBar::tab {
    background-color: #f1f5f9;
    color: #475569;
    font-weight: 600;
    font-size: 10.5pt;
    padding: 10px 18px;
    margin-right: 4px;
    border-top-left-radius: 8px;
    border-top-right-radius: 8px;
    border: 1px solid #cbd5e1;
    border-bottom: none;
}
QTabBar::tab:hover {
    background-color: #e2e8f0;
    color: #0f172a;
}
QTabBar::tab:selected {
    background-color: #1d4ed8;
    color: #ffffff;
    border-color: #1d4ed8;
}
QGroupBox {
    font-weight: bold;
    font-size: 10pt;
    color: #0f172a;
    border: 1px solid #cbd5e1;
    border-radius: 8px;
    margin-top: 18px;
    padding-top: 20px;
    padding-left: 14px;
    padding-right: 14px;
    padding-bottom: 14px;
    background-color: #ffffff;
}
QGroupBox::title {
    subcontrol-origin: margin;
    subcontrol-position: top left;
    left: 14px;
    padding: 3px 12px;
    background-color: #2563eb;
    color: #ffffff;
    border-radius: 4px;
    font-weight: bold;
    font-size: 9.5pt;
}
QLineEdit, QSpinBox, QComboBox {
    background-color: #ffffff;
    border: 1px solid #cbd5e1;
    border-radius: 6px;
    padding: 6px 10px;
    font-size: 10pt;
    color: #0f172a;
    min-height: 22px;
}
QLineEdit:focus, QSpinBox:focus, QComboBox:focus {
    border: 2px solid #2563eb;
    background-color: #ffffff;
}
QComboBox QAbstractItemView {
    background-color: #ffffff;
    color: #0f172a;
    selection-background-color: #dbeafe;
    selection-color: #1e3a8a;
    border: 1px solid #cbd5e1;
}
QTableWidget {
    background-color: #ffffff;
    alternate-background-color: #f8fafc;
    border: 1px solid #cbd5e1;
    border-radius: 6px;
    gridline-color: #e2e8f0;
    selection-background-color: #dbeafe;
    selection-color: #1e3a8a;
    color: #0f172a;
}
QTableCornerButton::section {
    background-color: #f1f5f9;
    border: 1px solid #cbd5e1;
}
QHeaderView::section {
    background-color: #f1f5f9;
    color: #334155;
    font-weight: bold;
    border: none;
    border-right: 1px solid #e2e8f0;
    border-bottom: 2px solid #cbd5e1;
    padding: 8px;
    height: 28px;
}
QProgressBar {
    border: 1px solid #cbd5e1;
    border-radius: 6px;
    text-align: center;
    background-color: #f1f5f9;
    height: 20px;
    font-size: 9pt;
    font-weight: bold;
    color: #0f172a;
}
QProgressBar::chunk {
    background-color: #2563eb;
    border-radius: 5px;
}
QSplitter::handle {
    background-color: #cbd5e1;
}
QStatusBar {
    background-color: #ffffff;
    border-top: 1px solid #cbd5e1;
    color: #475569;
}
"""

class FullscreenPreviewDialog(QDialog):
    """Cửa sổ xem trước trang in chất lượng cao, phóng to toàn màn hình"""
    def __init__(self, pdf_path: str, initial_page: int = 1, parent=None):
        super().__init__(parent)
        self.setWindowTitle(f"Xem trước chất lượng cao - {os.path.basename(pdf_path)}")
        self.resize(1100, 850)
        self.pdf_path = pdf_path
        self.current_page = initial_page
        self.total_pages = count_pages(pdf_path)
        self.zoom = 1.8
        self.init_ui()
        self.render_page()

    def init_ui(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(12, 12, 12, 12)

        top_bar = QHBoxLayout()
        self.lbl_info = QLabel(f"📄 {os.path.basename(self.pdf_path)}")
        self.lbl_info.setStyleSheet("font-weight: bold; font-size: 11pt; color: #1e3a8a;")
        top_bar.addWidget(self.lbl_info)
        top_bar.addStretch()

        self.btn_prev = QPushButton("◀ Trang trước")
        self.btn_prev.clicked.connect(self.prev_page)
        top_bar.addWidget(self.btn_prev)

        self.lbl_page = QLabel(f"Trang {self.current_page} / {self.total_pages}")
        self.lbl_page.setStyleSheet("font-weight: bold; font-size: 11pt; margin: 0 8px;")
        top_bar.addWidget(self.lbl_page)

        self.btn_next = QPushButton("Trang sau ▶")
        self.btn_next.clicked.connect(self.next_page)
        top_bar.addWidget(self.btn_next)

        top_bar.addSpacing(16)
        self.btn_zoom_in = QPushButton("🔍 +")
        self.btn_zoom_in.clicked.connect(self.zoom_in)
        top_bar.addWidget(self.btn_zoom_in)

        self.btn_zoom_out = QPushButton("🔍 -")
        self.btn_zoom_out.clicked.connect(self.zoom_out)
        top_bar.addWidget(self.btn_zoom_out)

        self.btn_close = QPushButton("✕ Đóng")
        self.btn_close.clicked.connect(self.accept)
        top_bar.addWidget(self.btn_close)

        layout.addLayout(top_bar)

        self.scroll_area = QScrollArea()
        self.scroll_area.setWidgetResizable(True)
        self.scroll_area.setAlignment(Qt.AlignCenter)
        self.scroll_area.setStyleSheet("background-color: #334155; border-radius: 8px;")

        self.lbl_image = QLabel()
        self.lbl_image.setAlignment(Qt.AlignCenter)
        self.scroll_area.setWidget(self.lbl_image)

        layout.addWidget(self.scroll_area)

    def render_page(self):
        dpi = int(120 * self.zoom)
        data = render_page_pixmap_data(self.pdf_path, self.current_page, dpi=dpi)
        if data:
            samples, w, h, s, a = data
            fmt = QImage.Format_RGBA8888 if a else QImage.Format_RGB888
            qimg = QImage(samples, w, h, s, fmt).copy()
            pixmap = QPixmap.fromImage(qimg)
            self.lbl_image.setPixmap(pixmap)
            self.lbl_page.setText(f"Trang {self.current_page} / {self.total_pages}")
        self.btn_prev.setEnabled(self.current_page > 1)
        self.btn_next.setEnabled(self.current_page < self.total_pages)

    def prev_page(self):
        if self.current_page > 1:
            self.current_page -= 1
            self.render_page()

    def next_page(self):
        if self.current_page < self.total_pages:
            self.current_page += 1
            self.render_page()

    def zoom_in(self):
        self.zoom = min(self.zoom * 1.25, 3.5)
        self.render_page()

    def zoom_out(self):
        self.zoom = max(self.zoom * 0.8, 0.8)
        self.render_page()

    def keyPressEvent(self, event):
        if event.key() == Qt.Key_Left:
            self.prev_page()
        elif event.key() == Qt.Key_Right:
            self.next_page()
        elif event.key() == Qt.Key_Escape:
            self.accept()
        else:
            super().keyPressEvent(event)


class FileConvertWorker(QThread):
    """Tiến trình chuyển đổi tài liệu ngầm, tối ưu tốc độ bằng session COM dùng chung"""
    file_converted_signal = Signal(dict)
    progress_signal = Signal(int, int)
    all_done_signal = Signal()

    def __init__(self, file_paths):
        super().__init__()
        self.file_paths = file_paths

    def run(self):
        total = len(self.file_paths)
        has_word = any(os.path.splitext(p)[1].lower() in [".doc", ".docx"] for p in self.file_paths)
        has_excel = any(os.path.splitext(p)[1].lower() in [".xls", ".xlsx"] for p in self.file_paths)

        word_converter = WordBatchConverter() if has_word else None
        excel_converter = ExcelBatchConverter() if has_excel else None

        try:
            if word_converter:
                word_converter.__enter__()
            if excel_converter:
                excel_converter.__enter__()

            for idx, p in enumerate(self.file_paths):
                ext = os.path.splitext(p)[1].lower()
                base_name = os.path.basename(p)
                try:
                    if ext in [".doc", ".docx"] and word_converter and word_converter.word:
                        from app.services.converter import TEMP_PDF_DIR
                        out_pdf = os.path.join(TEMP_PDF_DIR, f"{os.path.splitext(base_name)[0]}_{abs(hash(p)) % 1000000}.pdf")
                        ok = word_converter.convert(p, out_pdf)
                        pdf_path = out_pdf if ok else ""
                        err = "" if ok else "Không thể chuyển đổi Word sang PDF."
                    elif ext in [".xls", ".xlsx"] and excel_converter and excel_converter.excel:
                        from app.services.converter import TEMP_PDF_DIR
                        out_pdf = os.path.join(TEMP_PDF_DIR, f"{os.path.splitext(base_name)[0]}_{abs(hash(p)) % 1000000}.pdf")
                        ok = excel_converter.convert(p, out_pdf)
                        pdf_path = out_pdf if ok else ""
                        err = "" if ok else "Không thể chuyển đổi Excel sang PDF."
                    else:
                        ok, pdf_path, err = convert_to_pdf(p)

                    pages = count_pages(pdf_path) if ok else 1
                except Exception as e:
                    ok, pdf_path, err, pages = False, "", str(e), 1

                item = {
                    "original_path": p,
                    "pdf_path": pdf_path if ok else "",
                    "file_name": base_name,
                    "ext": ext,
                    "pages": pages,
                    "convert_ok": ok,
                    "convert_error": err
                }
                self.file_converted_signal.emit(item)
                self.progress_signal.emit(idx + 1, total)
        finally:
            if word_converter:
                word_converter.__exit__(None, None, None)
            if excel_converter:
                excel_converter.__exit__(None, None, None)

        self.all_done_signal.emit()


class BatchPrintWorker(QThread):
    """Tiến trình in liên tục toàn bộ hàng đợi file với báo cáo tiến độ chi tiết"""
    progress_signal = Signal(int, int, str)
    item_status_signal = Signal(int, str, str)
    finished_signal = Signal(dict)

    def __init__(self, queue_items_with_indices, job_configs, sumatra_exe):
        super().__init__()
        self.items_with_indices = queue_items_with_indices
        self.job_configs = job_configs
        self.sumatra_exe = sumatra_exe
        self._cancelled = False

    def cancel(self):
        self._cancelled = True

    def run(self):
        total = len(self.items_with_indices)
        success_count = 0
        failed_count = 0
        total_sheets = 0
        total_amount = 0.0

        for seq, (queue_idx, item) in enumerate(self.items_with_indices):
            if self._cancelled:
                break

            fname = item.get("file_name", f"File #{seq+1}")
            self.progress_signal.emit(seq + 1, total, fname)
            self.item_status_signal.emit(queue_idx, "🔵 Đang in...", "#0284c7")

            try:
                item_cfg = item.get('config', {})
                req_data = self.job_configs['req_data']
                duplex_val = item_cfg.get('duplex', self.job_configs['duplex_val'])
                paper = item_cfg.get('paper', self.job_configs['paper'])
                color = item_cfg.get('color', self.job_configs['color'])
                copies = item_cfg.get('copies', self.job_configs['copies'])
                layout_mode = item_cfg.get('layout_mode', self.job_configs.get('layout_mode', 'standard'))
                is_booklet = (duplex_val == 3 or layout_mode == 'booklet')
                is_2up = (layout_mode == '2up')
                staple_val = item_cfg.get('staple', self.job_configs.get('staple', 0))
                cover_val = item_cfg.get('cover_mode', self.job_configs.get('cover_mode', 0))
                tray_val = item_cfg.get('tray', self.job_configs.get('tray', 'auto'))
                fit_paper = item_cfg.get('fit_to_paper', self.job_configs.get('fit_to_paper', True))
                orig_paper = item_cfg.get('orig_paper', self.job_configs.get('original_paper', 'auto'))
                printer_name = self.job_configs['printer_name']

                src_pdf = item['pdf_path']
                ready_pdf = src_pdf
                duplex_for_printer = duplex_val

                if is_booklet:
                    booklet_pdf = os.path.splitext(ready_pdf)[0] + "_booklet.pdf"
                    create_booklet_pdf(ready_pdf, booklet_pdf, target_paper=paper)
                    ready_pdf = booklet_pdf
                    duplex_for_printer = 2
                elif is_2up:
                    two_up_pdf = os.path.splitext(ready_pdf)[0] + "_2up.pdf"
                    create_2up_pdf(ready_pdf, two_up_pdf, target_paper=paper)
                    ready_pdf = two_up_pdf
                    duplex_for_printer = duplex_val
                else:
                    if fit_paper and ready_pdf and os.path.exists(ready_pdf):
                        try:
                            scaled_pdf = os.path.splitext(ready_pdf)[0] + f"_{paper.lower()}.pdf"
                            scale_pdf_to_target_paper(ready_pdf, scaled_pdf, target_paper=paper)
                            ready_pdf = scaled_pdf
                        except Exception:
                            pass
                    duplex_for_printer = duplex_val

                cost_info = calculate_print_cost(
                    pages_count=item.get("pages", 1),
                    copies=copies,
                    paper=paper,
                    duplex=duplex_val,
                    color=color,
                    is_booklet=is_booklet,
                    nup=2 if is_2up else 1,
                    cover_mode=cover_val
                )

                saved_orig, saved_pdf = organize_and_save_files(
                    original_file_path=item['original_path'],
                    converted_pdf_path=ready_pdf,
                    requester_type=req_data['type'],
                    requester_name=req_data['name'],
                    copies=copies,
                    title=item['file_name']
                )

                job_data = {
                    "requester_id": req_data['id'],
                    "related_classes": self.job_configs.get('related_classes', ''),
                    "title": item['file_name'],
                    "file_type": item['ext'].replace(".", ""),
                    "original_file_path": item['original_path'],
                    "pages": item.get("pages", 1),
                    "page_range": "",
                    "copies": copies,
                    "sheets": cost_info['total_sheets'],
                    "printer_name": printer_name,
                    "paper": paper,
                    "duplex": duplex_val,
                    "color": color,
                    "unit_price": cost_info['unit_price'],
                    "amount": cost_info['amount'],
                    "amount_override": None,
                    "is_free": 0,
                    "override_reason": "",
                    "saved_path": saved_orig,
                    "pdf_path": saved_pdf,
                    "status": "pending",
                    "paid_status": "unpaid",
                    "note": self.job_configs.get('note', ''),
                    "print_file_path": ready_pdf,
                    "original_paper": orig_paper,
                    "layout_mode": layout_mode,
                    "staple": staple_val,
                    "cover_mode": cover_val
                }
                job_id = create_print_job(job_data)

                # Xu ly in bia Khay 2 hoac khay mac dinh
                if cover_val in (1, 2) and ready_pdf and os.path.exists(ready_pdf):
                    cov_p = os.path.splitext(ready_pdf)[0] + "_cover.pdf"
                    bod_p = os.path.splitext(ready_pdf)[0] + "_body.pdf"
                    c_pdf, b_pdf = split_cover_and_body_pdf(ready_pdf, cov_p, bod_p, cover_mode=cover_val)
                    tray2_bin = get_printer_tray_code(printer_name, "tray2")
                    body_bin = get_printer_tray_code(printer_name, tray_val)
                    c_settings = build_sumatra_print_settings(copies=copies, duplex=0, color=color, paper=paper, bin_name_or_code=tray2_bin, fit=True)
                    b_settings = build_sumatra_print_settings(copies=copies, duplex=duplex_for_printer, color=color, paper=paper, bin_name_or_code=body_bin, fit=True)
                    if c_pdf and os.path.exists(c_pdf):
                        execute_sumatra_print(self.sumatra_exe, printer_name, c_pdf, c_settings)
                    if b_pdf and os.path.exists(b_pdf):
                        res = execute_sumatra_print(self.sumatra_exe, printer_name, b_pdf, b_settings)
                    else:
                        res = {"success": True}
                else:
                    bin_code = get_printer_tray_code(printer_name, tray_val)
                    settings_str = build_sumatra_print_settings(
                        copies=copies,
                        duplex=duplex_for_printer,
                        color=color,
                        paper=paper,
                        bin_name_or_code=bin_code,
                        fit=True
                    )
                    res = execute_sumatra_print(
                        self.sumatra_exe,
                        printer_name,
                        ready_pdf,
                        settings_str
                    )

                if res.get("success"):
                    update_print_job_status(job_id, "printed")
                    success_count += 1
                    total_sheets += cost_info['total_sheets']
                    total_amount += cost_info['amount']
                    self.item_status_signal.emit(queue_idx, "✔️ Đã in", "#16a34a")
                else:
                    update_print_job_status(job_id, "error", res.get("error"))
                    failed_count += 1
                    self.item_status_signal.emit(queue_idx, "❌ Lỗi in", "#dc2626")

            except Exception as e:
                failed_count += 1
                self.item_status_signal.emit(queue_idx, f"❌ Lỗi: {e}", "#dc2626")

        # Đồng bộ Excel 1 lần duy nhất cho toàn bộ lô in thay vì ghi đè liên tục
        if success_count > 0:
            try:
                export_full_excel()
            except Exception as ex_err:
                pass

        self.finished_signal.emit({
            "total": total,
            "success": success_count,
            "failed": failed_count,
            "total_sheets": total_sheets,
            "total_amount": total_amount
        })


class FileDropListWidget(QTableWidget):
    """Bảng danh sách hàng đợi file hỗ trợ kéo thả trực tiếp từ Windows Explorer"""
    files_dropped = Signal(list)

    def __init__(self):
        super().__init__()
        self.setAcceptDrops(True)
        self.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.setSelectionMode(QAbstractItemView.SingleSelection)
        self.setColumnCount(5)
        self.setHorizontalHeaderLabels(["Tên file", "Định dạng", "Số trang", "Trạng thái", "Đường dẫn"])
        self.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeToContents)
        self.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeToContents)
        self.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeToContents)
        self.setColumnHidden(4, True) # Ẩn cột đường dẫn gốc
        self.verticalHeader().setDefaultSectionSize(32)
        self.setAlternatingRowColors(True)

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            event.ignore()

    def dragMoveEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            event.ignore()

    def dropEvent(self, event):
        urls = event.mimeData().urls()
        file_paths = []
        for url in urls:
            path = url.toLocalFile()
            if os.path.isfile(path):
                file_paths.append(path)
        if file_paths:
            self.files_dropped.emit(file_paths)
            event.acceptProposedAction()


class BackgroundPrintWorker(QThread):
    finished_signal = Signal(dict)

    def __init__(self, job_data, sumatra_exe, settings_str, print_mode="silent", cover_info=None):
        super().__init__()
        self.job_data = job_data
        self.sumatra_exe = sumatra_exe
        self.settings_str = settings_str
        self.print_mode = print_mode
        self.cover_info = cover_info

    def run(self):
        # Xu ly in bia rieng neu co (Khay 2 cho bia, Khay chinh cho ruot)
        if self.cover_info:
            cover_pdf = self.cover_info.get("cover_pdf")
            cover_settings = self.cover_info.get("cover_settings", "")
            res_cover = {"success": True}
            if cover_pdf and os.path.exists(cover_pdf):
                res_cover = execute_sumatra_print(
                    self.sumatra_exe,
                    self.job_data['printer_name'],
                    cover_pdf,
                    cover_settings
                )
                if not res_cover.get("success"):
                    self.finished_signal.emit({
                        "job_id": self.job_data.get('job_id'),
                        "result": res_cover,
                        "mode": self.print_mode
                    })
                    return

            body_pdf = self.cover_info.get("body_pdf")
            body_settings = self.cover_info.get("body_settings", self.settings_str)
            if body_pdf and os.path.exists(body_pdf):
                res = execute_sumatra_print(
                    self.sumatra_exe,
                    self.job_data['printer_name'],
                    body_pdf,
                    body_settings
                )
            else:
                res = res_cover
        else:
            # Gui lenh in truc tiep toi SumatraPDF (in ngam, khong hien bat ky hop thoai Windows nao)
            res = execute_sumatra_print(
                self.sumatra_exe,
                self.job_data['printer_name'],
                self.job_data['print_file_path'],
                self.settings_str
            )
        self.finished_signal.emit({
            "job_id": self.job_data.get('job_id'),
            "result": res,
            "mode": self.print_mode
        })


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(f"Quản lý in ấn - Trường THPT Bắc Đông Quan [{get_machine_name()}]")
        self.resize(1300, 820)

        # Dat icon cua so va taskbar
        from app.main import get_app_icon_path
        icon_path = get_app_icon_path()
        if icon_path:
            self.setWindowIcon(QIcon(icon_path))

        self.current_queue = [] # Danh sach cac file trong hang doi
        self.selected_file_index = -1
        self.current_preview_page = 1
        self.total_preview_pages = 1
        self.current_pdf_for_preview = None
        self.preview_cache = {} # Cache thumbnail: (pdf_path, page, zoom) -> QPixmap
        self.zoom_factor = 1.0

        # Co che Lazy Tab Loading de may yeu khoi dong sieu toc
        self._built_tabs = {0}
        self._loaded_tabs = set()
        self._dirty_history = False
        self._dirty_reports = False

        self.setStyleSheet(MODERN_STYLE)
        self.init_ui()
        QTimer.singleShot(0, self.load_initial_data)

    def init_ui(self):
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        main_layout = QVBoxLayout(central_widget)
        main_layout.setContentsMargins(10, 10, 10, 10)

        # Thanh Tabs chính
        self.tabs = QTabWidget()
        self.tabs.setStyleSheet("""
            QTabBar::tab { font-size: 11pt; font-weight: bold; padding: 10px 20px; }
            QTabBar::tab:selected { background-color: #1a56db; color: white; }
        """)

        # Tab 1: In ấn & Hàng đợi (luon khoi tao ngay)
        self.tab_print = QWidget()
        self.init_tab_print()
        self.tabs.addTab(self.tab_print, "🖨️ In ấn & Hàng đợi")

        # Cac tab phu: Tao placeholder rong, chi build giao dien khi nguoi dung bam vao (Lazy UI)
        self.tab_history = QWidget()
        self.tabs.addTab(self.tab_history, "📜 Lịch sử in")

        self.tab_reports = QWidget()
        self.tabs.addTab(self.tab_reports, "💰 Báo cáo & Thu tiền")

        self.tab_pricing = QWidget()
        self.tabs.addTab(self.tab_pricing, "💲 Cấu hình Bảng giá")

        self.tab_sync = QWidget()
        self.tabs.addTab(self.tab_sync, "☁️ Đồng bộ 2 máy ở xa")

        self.tab_settings = QWidget()
        self.tabs.addTab(self.tab_settings, "⚙️ Cài đặt & Danh mục")

        self.tabs.currentChanged.connect(self.on_tab_changed)

        main_layout.addWidget(self.tabs)

        # Status Bar dưới cùng
        self.status_bar_label = QLabel(f"Quản lý in ấn | Tác giả: Phạm Công Vinh (THPT Bắc Đông Quan) | Máy tính: {get_machine_name()}")
        self.statusBar().addWidget(self.status_bar_label)

    # ==================== TAB 1: IN ẤN & HÀNG ĐỢI ====================
    def init_tab_print(self):
        layout = QHBoxLayout(self.tab_print)
        splitter = QSplitter(Qt.Horizontal)

        # --- KHỐI TRÁI: HÀNG ĐỢI FILE KÉO THẢ ---
        left_widget = QWidget()
        left_layout = QVBoxLayout(left_widget)
        left_layout.setContentsMargins(0, 0, 0, 0)

        lbl_queue = QLabel("1. HÀNG ĐỢI FILE CẦN IN (Kéo thả file vào đây)")
        lbl_queue.setStyleSheet("font-weight: bold; color: #1e3a8a; font-size: 11pt;")
        left_layout.addWidget(lbl_queue)

        self.progress_queue = QProgressBar()
        self.progress_queue.setVisible(False)
        left_layout.addWidget(self.progress_queue)

        self.table_queue = FileDropListWidget()
        self.table_queue.setMinimumHeight(220)
        self.table_queue.files_dropped.connect(self.add_files_to_queue)
        self.table_queue.itemSelectionChanged.connect(self.on_queue_selection_changed)
        left_layout.addWidget(self.table_queue)

        btn_box = QHBoxLayout()
        self.btn_add_files = QPushButton("➕ Chọn thêm file...")
        self.btn_add_files.clicked.connect(self.choose_files_dialog)
        self.btn_remove_file = QPushButton("❌ Xóa file đã chọn")
        self.btn_remove_file.clicked.connect(self.remove_selected_file)
        self.btn_clear_queue = QPushButton("🗑️ Xóa toàn bộ")
        self.btn_clear_queue.clicked.connect(self.clear_queue)
        btn_box.addWidget(self.btn_add_files)
        btn_box.addWidget(self.btn_remove_file)
        btn_box.addWidget(self.btn_clear_queue)
        left_layout.addLayout(btn_box)

        # Preset nhanh
        preset_layout = QVBoxLayout()
        preset_h1 = QHBoxLayout()
        preset_h1.addWidget(QLabel("Mẫu cấu hình:"))
        self.cb_presets = QComboBox()
        self.cb_presets.currentIndexChanged.connect(self.apply_preset)
        preset_h1.addWidget(self.cb_presets, 1)
        preset_layout.addLayout(preset_h1)

        preset_h2 = QHBoxLayout()
        self.btn_open_config_left = QPushButton("⚙️ Thiết lập chi tiết...")
        self.btn_open_config_left.setStyleSheet("background-color: #0284c7; color: white; font-weight: bold; padding: 4px 8px; border-radius: 4px;")
        self.btn_open_config_left.clicked.connect(self.open_print_config_dialog)
        self.btn_save_current_preset = QPushButton("💾 Lưu mẫu hiện tại...")
        self.btn_save_current_preset.setStyleSheet("background-color: #0d9488; color: white; font-weight: bold; padding: 4px 8px; border-radius: 4px;")
        self.btn_save_current_preset.clicked.connect(self.save_current_as_preset_dialog)
        preset_h2.addWidget(self.btn_open_config_left)
        preset_h2.addWidget(self.btn_save_current_preset)
        preset_layout.addLayout(preset_h2)
        left_layout.addLayout(preset_layout)

        # Áp dụng cho tất cả
        self.btn_apply_all = QPushButton("📋 Áp dụng cấu hình này cho TẤT CẢ file")
        self.btn_apply_all.setStyleSheet("background-color: #f1f5f9; color: #1f2937; padding: 6px; font-weight: bold;")
        self.btn_apply_all.clicked.connect(self.apply_config_to_all)
        left_layout.addWidget(self.btn_apply_all)

        # Nút in toàn bộ hàng đợi
        self.btn_batch_print_all = QPushButton("🚀 IN TẤT CẢ FILE TRONG HÀNG ĐỢI (BATCH)")
        self.btn_batch_print_all.setFixedHeight(40)
        self.btn_batch_print_all.setStyleSheet("""
            QPushButton { background-color: #ea580c; color: white; font-weight: bold; font-size: 11pt; border-radius: 6px; }
            QPushButton:hover { background-color: #c2410c; }
        """)
        self.btn_batch_print_all.clicked.connect(self.execute_batch_print_all)
        left_layout.addWidget(self.btn_batch_print_all)

        splitter.addWidget(left_widget)

        # --- KHỐI GIỮA: BIỂU MẪU CẤU HÌNH IN ---
        mid_scroll = QScrollArea()
        mid_scroll.setWidgetResizable(True)
        mid_widget = QWidget()
        mid_layout = QVBoxLayout(mid_widget)
        mid_layout.setContentsMargins(10, 0, 10, 0)

        lbl_config = QLabel("2. CẤU HÌNH CHI TIẾT LƯỢT IN")
        lbl_config.setStyleSheet("font-weight: bold; color: #1e3a8a; font-size: 11pt;")
        mid_layout.addWidget(lbl_config)

        # Group 1: Người yêu cầu
        grp_req = QGroupBox("Người yêu cầu & Lớp liên quan")
        req_grid = QGridLayout(grp_req)

        req_grid.addWidget(QLabel("Tìm người yêu cầu:"), 0, 0)
        self.txt_search_req = QLineEdit()
        self.txt_search_req.setPlaceholderText("Gõ tên không dấu (vd: 'lan', '10a1')...")
        self.txt_search_req.textChanged.connect(self.on_search_requester_changed)
        req_grid.addWidget(self.txt_search_req, 0, 1)

        req_grid.addWidget(QLabel("Chọn người yêu cầu:"), 1, 0)
        self.cb_requesters = QComboBox()
        self.cb_requesters.currentIndexChanged.connect(self.on_requester_changed)
        req_grid.addWidget(self.cb_requesters, 1, 1)

        req_grid.addWidget(QLabel("Lớp liên quan (tuỳ chọn):"), 2, 0)
        self.txt_related_classes = QLineEdit()
        self.txt_related_classes.setPlaceholderText("Vd: 10A1, 10A2, 10A3...")
        req_grid.addWidget(self.txt_related_classes, 2, 1)

        # Gần đây
        recent_box = QHBoxLayout()
        recent_box.addWidget(QLabel("Gần đây:"))
        self.btn_recent_1 = QPushButton("-")
        self.btn_recent_2 = QPushButton("-")
        self.btn_recent_3 = QPushButton("-")
        for b in [self.btn_recent_1, self.btn_recent_2, self.btn_recent_3]:
            b.setStyleSheet("background-color: #e5e7eb; border-radius: 4px; padding: 2px 8px;")
            b.clicked.connect(self.on_recent_clicked)
            recent_box.addWidget(b)
        recent_box.addStretch()
        req_grid.addLayout(recent_box, 3, 0, 1, 2)

        mid_layout.addWidget(grp_req)

        # Group 2: Thiết lập máy in & Cấu hình in ấn
        grp_print = QGroupBox("Cấu hình in ấn chuyên nghiệp (Thay thế Print Dialog Windows)")
        grp_print.setStyleSheet("QGroupBox { font-weight: bold; color: #1e3a8a; }")
        print_vbox = QVBoxLayout(grp_print)
        print_vbox.setSpacing(8)

        # Thanh chọn nhanh Mẫu cấu hình 1-chạm
        qp_box = QGroupBox("🎯 Chọn nhanh cấu hình mẫu (1-chạm)")
        qp_box.setStyleSheet("QGroupBox { font-size: 8.5pt; color: #047857; font-weight: bold; }")
        qp_layout = QGridLayout(qp_box)
        qp_layout.setContentsMargins(6, 6, 6, 6)
        qp_layout.setSpacing(5)

        self.btn_qp_exam = QPushButton("📄 Đề thi A4 (2 mặt)")
        self.btn_qp_exam.setToolTip("In đề thi 2 mặt lật cạnh dài chuẩn, đen trắng, khổ A4")
        self.btn_qp_exam.setStyleSheet("background-color: #dbeafe; color: #1e40af; font-weight: bold; padding: 4px;")
        self.btn_qp_exam.clicked.connect(lambda: self.apply_quick_preset("📄 Đề thi A4 chuẩn (2 mặt, Đen trắng)"))
        qp_layout.addWidget(self.btn_qp_exam, 0, 0)

        self.btn_qp_booklet_a4 = QPushButton("📖 Sách Booklet A4")
        self.btn_qp_booklet_a4.setToolTip("Đóng sách gập đôi khổ A4, lật cạnh ngắn, ghim giữa")
        self.btn_qp_booklet_a4.setStyleSheet("background-color: #fef3c7; color: #92400e; font-weight: bold; padding: 4px;")
        self.btn_qp_booklet_a4.clicked.connect(lambda: self.apply_quick_preset("📖 Sách Booklet A4 (Gập đôi, Ghim giữa)"))
        qp_layout.addWidget(self.btn_qp_booklet_a4, 0, 1)

        self.btn_qp_booklet_a3 = QPushButton("📖 Sách Booklet A3")
        self.btn_qp_booklet_a3.setToolTip("Khổ A3 gập đôi thành sách A4")
        self.btn_qp_booklet_a3.setStyleSheet("background-color: #fef3c7; color: #92400e; font-weight: bold; padding: 4px;")
        self.btn_qp_booklet_a3.clicked.connect(lambda: self.apply_quick_preset("📖 Sách Booklet A3 (Khổ A3 gập đôi ra sách A4)"))
        qp_layout.addWidget(self.btn_qp_booklet_a3, 0, 2)

        self.btn_qp_2up = QPushButton("📑 2 trang/mặt (2-Up)")
        self.btn_qp_2up.setToolTip("Ghép 2 trang tài liệu vào 1 mặt giấy để tiết kiệm giấy in")
        self.btn_qp_2up.setStyleSheet("background-color: #e0e7ff; color: #3730a3; font-weight: bold; padding: 4px;")
        self.btn_qp_2up.clicked.connect(lambda: self.apply_quick_preset("📑 In 2 trang vào 1 mặt (2-Up tiết kiệm giấy)"))
        qp_layout.addWidget(self.btn_qp_2up, 0, 3)

        self.btn_qp_staple1 = QPushButton("📌 Đề 1 ghim góc")
        self.btn_qp_staple1.setToolTip("Đề thi bấm 1 ghim ở góc trên bên trái")
        self.btn_qp_staple1.setStyleSheet("background-color: #fce7f3; color: #9d174d; font-weight: bold; padding: 4px;")
        self.btn_qp_staple1.clicked.connect(lambda: self.apply_quick_preset("📌 Đề thi A4 kèm 1 ghim góc"))
        qp_layout.addWidget(self.btn_qp_staple1, 1, 0)

        self.btn_qp_staple2 = QPushButton("📌 Tài liệu 2 ghim")
        self.btn_qp_staple2.setToolTip("Tài liệu dày dập 2 ghim dọc mép gáy bên trái")
        self.btn_qp_staple2.setStyleSheet("background-color: #fce7f3; color: #9d174d; font-weight: bold; padding: 4px;")
        self.btn_qp_staple2.clicked.connect(lambda: self.apply_quick_preset("📌 Tài liệu dày kèm 2 ghim gáy"))
        qp_layout.addWidget(self.btn_qp_staple2, 1, 1)

        self.btn_qp_cover_tray2 = QPushButton("🎨 Bìa Khay 2 + Ruột")
        self.btn_qp_cover_tray2.setToolTip("Trang 1 lấy từ Khay 2 (giấy bìa màu), ruột in 2 mặt từ Khay 1")
        self.btn_qp_cover_tray2.setStyleSheet("background-color: #f3e8ff; color: #6b21a8; font-weight: bold; padding: 4px;")
        self.btn_qp_cover_tray2.clicked.connect(lambda: self.apply_quick_preset("🎨 Bìa Khay 2 + Ruột 2 mặt (Giáo trình)"))
        qp_layout.addWidget(self.btn_qp_cover_tray2, 1, 2)

        self.btn_qp_single = QPushButton("📄 Đề 1 mặt (Đơn)")
        self.btn_qp_single.setToolTip("In 1 mặt chuẩn A4 đen trắng")
        self.btn_qp_single.setStyleSheet("background-color: #f3f4f6; color: #374151; font-weight: bold; padding: 4px;")
        self.btn_qp_single.clicked.connect(lambda: self.apply_quick_preset("Phiếu học tập (A4, 1 mặt, Đen trắng)"))
        qp_layout.addWidget(self.btn_qp_single, 1, 3)

        print_vbox.addWidget(qp_box)

        print_grid = QGridLayout()
        print_grid.setSpacing(6)

        # Hang 0: May in + Nut thiet lap cau hinh
        print_grid.addWidget(QLabel("Máy in:"), 0, 0)
        printer_h_layout = QHBoxLayout()
        self.cb_printers = QComboBox()
        self.cb_printers.currentIndexChanged.connect(self.recalculate_cost)
        printer_h_layout.addWidget(self.cb_printers, 1)

        self.btn_printer_properties = QPushButton("⚙️ Thiết lập cấu hình in (Preferences)...")
        self.btn_printer_properties.setStyleSheet("""
            QPushButton {
                background-color: #0284c7;
                color: white;
                font-weight: bold;
                padding: 6px 14px;
                border-radius: 4px;
            }
            QPushButton:hover { background-color: #0369a1; }
        """)
        self.btn_printer_properties.setToolTip("Mở bảng thiết lập cấu hình in chi tiết (Khổ in, Màu, 2 mặt, 2-up, Booklet, Ghim, Bìa Khay 2) và quản lý mẫu cài sẵn")
        self.btn_printer_properties.clicked.connect(self.open_print_config_dialog)
        printer_h_layout.addWidget(self.btn_printer_properties)
        print_grid.addLayout(printer_h_layout, 0, 1)

        # Hang 1: Kho in (Kho file goc & Kho giay in ra)
        print_grid.addWidget(QLabel("Khổ in (Gốc → Ra):"), 1, 0)
        paper_box = QHBoxLayout()
        self.cb_orig_paper = QComboBox()
        self.cb_orig_paper.addItem("🔍 Auto phát hiện", "auto")
        self.cb_orig_paper.addItem("A4", "A4")
        self.cb_orig_paper.addItem("A3", "A3")
        self.cb_orig_paper.addItem("A5", "A5")
        self.cb_orig_paper.addItem("Letter", "Letter")
        self.cb_orig_paper.currentIndexChanged.connect(self.on_config_changed)
        paper_box.addWidget(self.cb_orig_paper)

        self.lbl_detected_paper = QLabel("(Gốc: A4)")
        self.lbl_detected_paper.setStyleSheet("color: #6b7280; font-size: 8.5pt;")
        paper_box.addWidget(self.lbl_detected_paper)

        paper_box.addWidget(QLabel("➔"))

        self.cb_paper = QComboBox()
        self.cb_paper.addItems(["A4", "A3", "A5", "Letter"])
        self.cb_paper.currentIndexChanged.connect(self.on_config_changed)
        paper_box.addWidget(self.cb_paper)

        self.chk_fit_paper = QCheckBox("Co giãn vừa khổ (Fit)")
        self.chk_fit_paper.setChecked(True)
        self.chk_fit_paper.toggled.connect(self.on_config_changed)
        paper_box.addWidget(self.chk_fit_paper)
        print_grid.addLayout(paper_box, 1, 1)

        # Hang 2: Mau sac
        print_grid.addWidget(QLabel("Màu sắc:"), 2, 0)
        self.cb_color = QComboBox()
        self.cb_color.addItem("⚫ Đen trắng (Monochrome)", 0)
        self.cb_color.addItem("🎨 In màu (Color)", 1)
        self.cb_color.currentIndexChanged.connect(self.on_config_changed)
        print_grid.addWidget(self.cb_color, 2, 1)

        # Hang 3: Che do mat in
        print_grid.addWidget(QLabel("Số mặt in:"), 3, 0)
        self.cb_duplex = QComboBox()
        self.cb_duplex.addItem("📄 2 mặt - Lật cạnh dài (Chuẩn dọc)", 1)
        self.cb_duplex.addItem("📄 1 mặt (Đơn)", 0)
        self.cb_duplex.addItem("📄 2 mặt - Lật cạnh ngắn (Ngang / Giấy thi)", 2)
        self.cb_duplex.currentIndexChanged.connect(self.on_config_changed)
        print_grid.addWidget(self.cb_duplex, 3, 1)

        # Hang 4: Bo cuc (2 trang vao 1 mat / Booklet)
        print_grid.addWidget(QLabel("Bố cục & Booklet:"), 4, 0)
        self.cb_layout_mode = QComboBox()
        self.cb_layout_mode.addItem("📄 Chuẩn (1 trang / mặt)", "standard")
        self.cb_layout_mode.addItem("📑 In 2 trang vào 1 mặt (2-Up - Tiết kiệm giấy)", "2up")
        self.cb_layout_mode.addItem("📖 In Booklet (Sách gập đôi ghim giữa)", "booklet")
        self.cb_layout_mode.currentIndexChanged.connect(self.on_layout_mode_changed)
        print_grid.addWidget(self.cb_layout_mode, 4, 1)

        # Hang 5: Tuy chon ghim
        print_grid.addWidget(QLabel("Tùy chọn ghim:"), 5, 0)
        self.cb_staple = QComboBox()
        self.cb_staple.addItem("❌ Không bấm ghim", 0)
        self.cb_staple.addItem("📌 1 ghim (Góc trên bên trái - Top Left)", 1)
        self.cb_staple.addItem("📌 2 ghim (Dọc mép gáy bên trái - Left Edge)", 2)
        self.cb_staple.addItem("📖 Ghim giữa gáy (Saddle Stitch Booklet)", 3)
        self.cb_staple.currentIndexChanged.connect(self.on_config_changed)
        print_grid.addWidget(self.cb_staple, 5, 1)

        # Hang 6: In bia Khay 2
        print_grid.addWidget(QLabel("Tùy chọn in bìa:"), 6, 0)
        self.cb_cover = QComboBox()
        self.cb_cover.addItem("❌ Không in bìa riêng", 0)
        self.cb_cover.addItem("🎨 Bìa trước lấy từ Khay 2 (Tray 2)", 1)
        self.cb_cover.addItem("🎨 Cả bìa trước & sau từ Khay 2 (Tray 2)", 2)
        self.cb_cover.addItem("📄 Toàn bộ tài liệu lấy từ Khay 2", 3)
        self.cb_cover.currentIndexChanged.connect(self.on_config_changed)
        print_grid.addWidget(self.cb_cover, 6, 1)

        # Hang 7: Khay giay chinh
        print_grid.addWidget(QLabel("Khay giấy chính:"), 7, 0)
        self.cb_tray = QComboBox()
        self.cb_tray.addItem("🔄 Tự động (Auto Tray)", "auto")
        self.cb_tray.addItem("📥 Khay 1 (Tray 1 - Giấy thường)", "tray1")
        self.cb_tray.addItem("📥 Khay 2 (Tray 2)", "tray2")
        self.cb_tray.addItem("📥 Khay tay (Bypass Tray)", "bypass")
        self.cb_tray.currentIndexChanged.connect(self.on_config_changed)
        print_grid.addWidget(self.cb_tray, 7, 1)

        # Hang 8: So ban in (Copies) & Khoang trang
        print_grid.addWidget(QLabel("Số bản in:"), 8, 0)
        copies_range_box = QHBoxLayout()
        self.sp_copies = QSpinBox()
        self.sp_copies.setRange(1, 1000)
        self.sp_copies.setValue(1)
        self.sp_copies.valueChanged.connect(self.recalculate_cost)
        copies_range_box.addWidget(self.sp_copies, 1)

        copies_range_box.addWidget(QLabel("Khoảng trang:"))
        self.txt_page_range = QLineEdit()
        self.txt_page_range.setPlaceholderText("Trống = in hết (vd: 1-3, 5)")
        self.txt_page_range.textChanged.connect(self.recalculate_cost)
        copies_range_box.addWidget(self.txt_page_range, 2)
        print_grid.addLayout(copies_range_box, 8, 1)

        # Hang 9: Ghi chu luot in
        print_grid.addWidget(QLabel("Ghi chú:"), 9, 0)
        self.txt_job_note = QLineEdit()
        self.txt_job_note.setPlaceholderText("Vd: Đề khảo sát chung, tài liệu ôn thi...")
        print_grid.addWidget(self.txt_job_note, 9, 1)

        # Hang 10: Tom tat cau hinh
        self.lbl_config_summary = QLabel("🏷️ Cấu hình: A4 → A4 | 2 mặt lật dài | Đen trắng | Bố cục: Chuẩn | Không ghim | Khay tự động")
        self.lbl_config_summary.setStyleSheet("background-color: #f8fafc; border: 1px solid #cbd5e1; padding: 6px 10px; border-radius: 4px; color: #1e3a8a; font-weight: bold; font-size: 8.5pt;")
        self.lbl_config_summary.setWordWrap(True)
        print_grid.addWidget(self.lbl_config_summary, 10, 0, 1, 2)

        print_vbox.addLayout(print_grid)
        mid_layout.addWidget(grp_print)

        # Group 3: Tiền và Miễn phí
        grp_cost = QGroupBox("Thành tiền & Điều chỉnh")
        cost_grid = QGridLayout(grp_cost)

        cost_grid.addWidget(QLabel("Đơn giá:"), 0, 0)
        self.lbl_unit_price = QLabel("0 đ / tờ")
        self.lbl_unit_price.setStyleSheet("font-weight: bold;")
        cost_grid.addWidget(self.lbl_unit_price, 0, 1)

        cost_grid.addWidget(QLabel("Số tờ thực tế:"), 1, 0)
        self.lbl_sheets_calc = QLabel("0 tờ")
        self.lbl_sheets_calc.setStyleSheet("font-weight: bold; color: #1e3a8a;")
        cost_grid.addWidget(self.lbl_sheets_calc, 1, 1)

        cost_grid.addWidget(QLabel("Thành tiền tính toán:"), 2, 0)
        self.lbl_calc_amount = QLabel("0 đ")
        self.lbl_calc_amount.setStyleSheet("font-size: 13pt; font-weight: bold; color: #047857;")
        cost_grid.addWidget(self.lbl_calc_amount, 2, 1)

        self.chk_override_amount = QCheckBox("Sửa tay số tiền:")
        self.chk_override_amount.toggled.connect(self.on_override_toggled)
        cost_grid.addWidget(self.chk_override_amount, 3, 0)

        self.sp_override_amount = QSpinBox()
        self.sp_override_amount.setRange(0, 10000000)
        self.sp_override_amount.setSingleStep(1000)
        self.sp_override_amount.setEnabled(False)
        cost_grid.addWidget(self.sp_override_amount, 3, 1)

        self.chk_free = QCheckBox("Miễn phí (In việc chung của trường)")
        self.chk_free.toggled.connect(self.on_free_toggled)
        cost_grid.addWidget(self.chk_free, 4, 0)

        self.txt_free_reason = QLineEdit()
        self.txt_free_reason.setPlaceholderText("Nhập lý do miễn phí hoặc sửa giá...")
        cost_grid.addWidget(self.txt_free_reason, 4, 1)

        mid_layout.addWidget(grp_cost)
        mid_layout.addStretch()

        mid_scroll.setWidget(mid_widget)
        splitter.addWidget(mid_scroll)

        # --- KHỐI PHẢI: XEM TRƯỚC VÀ NÚT HÀNH ĐỘNG ---
        right_widget = QWidget()
        right_layout = QVBoxLayout(right_widget)
        right_layout.setContentsMargins(0, 0, 0, 0)

        lbl_preview = QLabel("3. XEM TRƯỚC TRANG ĐỀ")
        lbl_preview.setStyleSheet("font-weight: bold; color: #1e3a8a; font-size: 11pt;")
        right_layout.addWidget(lbl_preview)

        # Khung ảnh xem trước
        self.lbl_preview_img = QLabel("Kéo file vào để xem trước")
        self.lbl_preview_img.setAlignment(Qt.AlignCenter)
        self.lbl_preview_img.setStyleSheet("background-color: #f9fafb; border: 1px solid #d1d5db; min-height: 340px;")
        right_layout.addWidget(self.lbl_preview_img, 1)

        # Nút chuyển trang preview
        nav_box = QHBoxLayout()
        self.btn_prev_page = QPushButton("◀ Trang trước")
        self.btn_prev_page.clicked.connect(self.prev_preview_page)
        self.lbl_page_indicator = QLabel("Trang 0 / 0")
        self.lbl_page_indicator.setAlignment(Qt.AlignCenter)
        self.btn_next_page = QPushButton("Trang sau ▶")
        self.btn_next_page.clicked.connect(self.next_preview_page)
        nav_box.addWidget(self.btn_prev_page)
        nav_box.addWidget(self.lbl_page_indicator)
        nav_box.addWidget(self.btn_next_page)
        right_layout.addLayout(nav_box)

        # Thanh phóng to / thu nhỏ & xem toàn màn hình
        zoom_box = QHBoxLayout()
        self.btn_zoom_out = QPushButton("🔍 -")
        self.btn_zoom_out.setFixedWidth(50)
        self.btn_zoom_out.clicked.connect(self.zoom_out_preview)

        self.btn_zoom_reset = QPushButton("100%")
        self.btn_zoom_reset.setFixedWidth(60)
        self.btn_zoom_reset.clicked.connect(self.zoom_reset_preview)

        self.btn_zoom_in = QPushButton("🔍 +")
        self.btn_zoom_in.setFixedWidth(50)
        self.btn_zoom_in.clicked.connect(self.zoom_in_preview)

        self.btn_fullscreen_preview = QPushButton("⛶ Xem lớn")
        self.btn_fullscreen_preview.setStyleSheet("background-color: #0284c7; color: white; font-weight: bold;")
        self.btn_fullscreen_preview.clicked.connect(self.open_fullscreen_preview)

        zoom_box.addWidget(self.btn_zoom_out)
        zoom_box.addWidget(self.btn_zoom_reset)
        zoom_box.addWidget(self.btn_zoom_in)
        zoom_box.addWidget(self.btn_fullscreen_preview)
        right_layout.addLayout(zoom_box)

        # Nút hành động lớn
        self.btn_print_now = QPushButton("🖨️ IN NGAY (THEO CẤU HÌNH - TỰ ĐỘNG)")
        self.btn_print_now.setFixedHeight(48)
        self.btn_print_now.setStyleSheet("""
            QPushButton { background-color: #059669; color: white; font-size: 12pt; font-weight: bold; border-radius: 6px; }
            QPushButton:hover { background-color: #047857; }
        """)
        self.btn_print_now.clicked.connect(self.execute_current_print)
        right_layout.addWidget(self.btn_print_now)

        self.btn_open_config_right = QPushButton("⚙️ THIẾT LẬP CẤU HÌNH IN (PREFERENCES)...")
        self.btn_open_config_right.setFixedHeight(38)
        self.btn_open_config_right.setStyleSheet("""
            QPushButton { background-color: #0284c7; color: white; font-size: 10pt; font-weight: bold; border-radius: 6px; }
            QPushButton:hover { background-color: #0369a1; }
        """)
        self.btn_open_config_right.clicked.connect(self.open_print_config_dialog)
        right_layout.addWidget(self.btn_open_config_right)

        self.btn_save_only = QPushButton("💾 LƯU KHÔNG IN (GHI SỔ THỦ CÔNG)")
        self.btn_save_only.setFixedHeight(34)
        self.btn_save_only.setStyleSheet("background-color: #3b82f6; color: white; font-weight: bold; border-radius: 4px;")
        self.btn_save_only.clicked.connect(self.execute_save_only)
        right_layout.addWidget(self.btn_save_only)

        splitter.addWidget(right_widget)
        splitter.setSizes([320, 520, 380])
        layout.addWidget(splitter)

    # ==================== TAB 2: LỊCH SỬ IN ====================
    def init_tab_history(self):
        layout = QVBoxLayout(self.tab_history)

        # Bộ lọc
        filter_box = QHBoxLayout()
        filter_box.addWidget(QLabel("Tìm kiếm nhanh:"))
        self.txt_history_search = QLineEdit()
        self.txt_history_search.setPlaceholderText("Tên người, tên đề, máy in...")
        self.txt_history_search.textChanged.connect(self.load_history_data)
        filter_box.addWidget(self.txt_history_search, 1)

        filter_box.addWidget(QLabel("Thời gian:"))
        self.cb_history_filter = QComboBox()
        self.cb_history_filter.addItems(["Hôm nay", "7 ngày gần nhất", "Tháng này", "Toàn bộ"])
        self.cb_history_filter.currentIndexChanged.connect(self.load_history_data)
        filter_box.addWidget(self.cb_history_filter)

        self.btn_refresh_history = QPushButton("🔄 Tải lại")
        self.btn_refresh_history.clicked.connect(self.load_history_data)
        filter_box.addWidget(self.btn_refresh_history)

        layout.addLayout(filter_box)

        # Bảng dữ liệu
        self.table_history = QTableWidget()
        self.table_history.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table_history.setSelectionMode(QAbstractItemView.SingleSelection)
        self.table_history.setColumnCount(12)
        self.table_history.setMinimumHeight(260)
        self.table_history.verticalHeader().setDefaultSectionSize(32)
        self.table_history.setAlternatingRowColors(True)
        self.table_history.setHorizontalHeaderLabels([
            "Mã", "Ngày giờ", "Máy tính", "Người in", "Lớp", "Tên tài liệu",
            "Trang", "Bản", "Tờ", "Thành tiền", "Trạng thái", "Thanh toán"
        ])
        self.table_history.horizontalHeader().setSectionResizeMode(5, QHeaderView.Stretch)
        layout.addWidget(self.table_history)

        # Nút thao tác dưới lịch sử
        act_box = QHBoxLayout()
        self.btn_open_file = QPushButton("📂 Mở file đã lưu")
        self.btn_open_file.clicked.connect(self.open_history_file)
        self.btn_open_folder = QPushButton("📁 Mở thư mục chứa")
        self.btn_open_folder.clicked.connect(self.open_history_folder)
        self.btn_reprint = QPushButton("🔁 In lại lượt này")
        self.btn_reprint.clicked.connect(self.reprint_history_job)
        self.btn_cancel_job = QPushButton("❌ Hủy lượt in này")
        self.btn_cancel_job.clicked.connect(self.cancel_history_job)

        act_box.addWidget(self.btn_open_file)
        act_box.addWidget(self.btn_open_folder)
        act_box.addWidget(self.btn_reprint)
        act_box.addWidget(self.btn_cancel_job)
        act_box.addStretch()
        layout.addLayout(act_box)

    # ==================== TAB 3: BÁO CÁO & THU TIỀN ====================
    def init_tab_reports(self):
        layout = QVBoxLayout(self.tab_reports)

        # Dashboard thống kê nhanh
        dash_box = QHBoxLayout()
        self.lbl_dash_today = QLabel("Hôm nay: 0 lượt | 0 tờ | 0 đ")
        self.lbl_dash_today.setStyleSheet("background-color: #ecfdf5; color: #065f46; font-size: 11pt; font-weight: bold; padding: 12px; border-radius: 6px; border: 1px solid #a7f3d0;")
        self.lbl_dash_debt = QLabel("Tổng nợ chưa thu: 0 đ")
        self.lbl_dash_debt.setStyleSheet("background-color: #fef2f2; color: #991b1b; font-size: 11pt; font-weight: bold; padding: 12px; border-radius: 6px; border: 1px solid #fecaca;")
        dash_box.addWidget(self.lbl_dash_today)
        dash_box.addWidget(self.lbl_dash_debt)
        layout.addLayout(dash_box)

        # Bộ lọc báo cáo
        filter_layout = QHBoxLayout()
        filter_layout.addWidget(QLabel("Khoảng thời gian báo cáo:"))
        self.cb_report_time = QComboBox()
        self.cb_report_time.addItem("Tháng này", "month")
        self.cb_report_time.addItem("Hôm nay", "today")
        self.cb_report_time.addItem("7 ngày gần đây", "week")
        self.cb_report_time.currentIndexChanged.connect(self.load_report_data)
        filter_layout.addWidget(self.cb_report_time)

        self.btn_refresh_report = QPushButton("🔄 Tải lại số liệu")
        self.btn_refresh_report.clicked.connect(self.load_report_data)
        filter_layout.addWidget(self.btn_refresh_report)

        self.btn_export_excel_report = QPushButton("📊 Xuất file Excel tổng hợp ngay")
        self.btn_export_excel_report.setStyleSheet("background-color: #107c41; color: white; font-weight: bold;")
        self.btn_export_excel_report.clicked.connect(self.export_excel_now)
        filter_layout.addWidget(self.btn_export_excel_report)
        filter_layout.addStretch()
        layout.addLayout(filter_layout)

        # Bảng tổng hợp theo giáo viên & lớp
        self.table_report = QTableWidget()
        self.table_report.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table_report.setSelectionMode(QAbstractItemView.SingleSelection)
        self.table_report.setColumnCount(8)
        self.table_report.setMinimumHeight(260)
        self.table_report.verticalHeader().setDefaultSectionSize(32)
        self.table_report.setAlternatingRowColors(True)
        self.table_report.setHorizontalHeaderLabels([
            "Mã", "Họ và tên / Lớp", "Loại", "Tổ / Khối", "Số lượt in",
            "Tổng số tờ", "Tổng tiền", "Còn nợ (đ)"
        ])
        self.table_report.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        layout.addWidget(self.table_report)

        # Nút thu tiền & In phiếu thu
        action_layout = QHBoxLayout()
        self.btn_mark_paid = QPushButton("✅ ĐÁNH DẤU ĐÃ THU TIỀN CHO NGƯỜI ĐANG CHỌN")
        self.btn_mark_paid.setFixedHeight(38)
        self.btn_mark_paid.setStyleSheet("background-color: #2563eb; color: white; font-weight: bold; font-size: 11pt;")
        self.btn_mark_paid.clicked.connect(self.mark_selected_requester_paid)
        action_layout.addWidget(self.btn_mark_paid)

        self.btn_print_receipt = QPushButton("🧾 XUẤT / IN PHIẾU THU TIỀN")
        self.btn_print_receipt.setFixedHeight(38)
        self.btn_print_receipt.setStyleSheet("background-color: #059669; color: white; font-weight: bold; font-size: 11pt;")
        self.btn_print_receipt.clicked.connect(self.generate_receipt_for_selected)
        action_layout.addWidget(self.btn_print_receipt)

        action_layout.addStretch()
        layout.addLayout(action_layout)

    # ==================== TAB 4: CẤU HÌNH TIỀN & BẢNG GIÁ ====================
    def init_tab_pricing(self):
        layout = QVBoxLayout(self.tab_pricing)
        layout.setSpacing(10)

        # 1. Header Banner & Chọn cách tính tiền
        top_box = QGroupBox("1. Quy ước tính tiền in ấn")
        top_lay = QHBoxLayout(top_box)

        top_lay.addWidget(QLabel("Cách tính tiền:"))
        self.cb_pricing_unit = QComboBox()
        self.cb_pricing_unit.addItem("Tính theo Tờ giấy thực tế (sheet - Mặc định)", "sheet")
        self.cb_pricing_unit.addItem("Tính theo Mặt in (page - Trang)", "page")
        if get_setting("pricing_unit", "sheet") == "page":
            self.cb_pricing_unit.setCurrentIndex(1)
        top_lay.addWidget(self.cb_pricing_unit, 1)

        self.btn_save_unit = QPushButton("💾 Lưu cách tính")
        self.btn_save_unit.clicked.connect(self.save_pricing_unit_setting)
        top_lay.addWidget(self.btn_save_unit)
        top_lay.addStretch()

        layout.addWidget(top_box)

        # 2. Bảng giá in chi tiết
        price_box = QGroupBox("2. Bảng đơn giá in ấn chi tiết theo Khổ giấy, Mặt in, Màu sắc (Áp dụng tự động)")
        price_lay = QVBoxLayout(price_box)

        self.table_prices = QTableWidget()
        self.table_prices.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table_prices.setSelectionMode(QAbstractItemView.SingleSelection)
        self.table_prices.setColumnCount(7)
        self.table_prices.setMinimumHeight(240)
        self.table_prices.verticalHeader().setDefaultSectionSize(32)
        self.table_prices.setAlternatingRowColors(True)
        self.table_prices.setHorizontalHeaderLabels([
            "Mã", "Khổ giấy", "Màu sắc", "Chế độ mặt", "Máy in áp dụng", "Đơn giá hiện tại (đ)", "Đơn vị"
        ])
        self.table_prices.horizontalHeader().setSectionResizeMode(4, QHeaderView.Stretch)
        self.table_prices.itemSelectionChanged.connect(self.on_price_table_selected)
        price_lay.addWidget(self.table_prices)

        # Dòng sửa nhanh đơn giá
        edit_row = QHBoxLayout()
        edit_row.addWidget(QLabel("<b>Sửa đơn giá cho dòng đang chọn:</b>"))
        self.sp_edit_price = QSpinBox()
        self.sp_edit_price.setRange(50, 100000)
        self.sp_edit_price.setSingleStep(50)
        self.sp_edit_price.setValue(350)
        edit_row.addWidget(self.sp_edit_price)

        self.btn_save_price_amount = QPushButton("💾 CẬP NHẬT ĐƠN GIÁ NÀY")
        self.btn_save_price_amount.setStyleSheet("background-color: #059669; color: white; font-weight: bold; padding: 6px 12px;")
        self.btn_save_price_amount.clicked.connect(self.save_selected_price_amount)
        edit_row.addWidget(self.btn_save_price_amount)
        edit_row.addStretch()

        self.btn_reset_prices = QPushButton("↺ Khôi phục bảng giá chuẩn")
        self.btn_reset_prices.clicked.connect(self.reset_prices_to_default)
        edit_row.addWidget(self.btn_reset_prices)

        price_lay.addLayout(edit_row)

        # Dòng thêm quy tắc mới
        add_box = QGroupBox("Thêm quy tắc giá mới")
        add_grid = QGridLayout(add_box)

        add_grid.addWidget(QLabel("Khổ giấy:"), 0, 0)
        self.cb_new_price_paper = QComboBox()
        self.cb_new_price_paper.addItems(["A4", "A3", "A5"])
        add_grid.addWidget(self.cb_new_price_paper, 0, 1)

        add_grid.addWidget(QLabel("Màu sắc:"), 0, 2)
        self.cb_new_price_color = QComboBox()
        self.cb_new_price_color.addItem("Đen trắng", 0)
        self.cb_new_price_color.addItem("In màu", 1)
        add_grid.addWidget(self.cb_new_price_color, 0, 3)

        add_grid.addWidget(QLabel("Mặt in:"), 0, 4)
        self.cb_new_price_duplex = QComboBox()
        self.cb_new_price_duplex.addItem("1 mặt", 0)
        self.cb_new_price_duplex.addItem("2 mặt", 1)
        add_grid.addWidget(self.cb_new_price_duplex, 0, 5)

        add_grid.addWidget(QLabel("Đơn giá (đ):"), 0, 6)
        self.sp_new_price_val = QSpinBox()
        self.sp_new_price_val.setRange(50, 100000)
        self.sp_new_price_val.setSingleStep(50)
        self.sp_new_price_val.setValue(350)
        add_grid.addWidget(self.sp_new_price_val, 0, 7)

        self.btn_add_price_rule = QPushButton("➕ Thêm quy tắc giá")
        self.btn_add_price_rule.setStyleSheet("background-color: #2563eb; color: white; font-weight: bold;")
        self.btn_add_price_rule.clicked.connect(self.add_new_price_rule_from_ui)
        add_grid.addWidget(self.btn_add_price_rule, 0, 8)

        price_lay.addWidget(add_box)

        layout.addWidget(price_box)

    # ==================== TAB 5: ĐỒNG BỘ 2 MÁY (CLOUD SYNC) ====================
    def init_tab_sync(self):
        layout = QVBoxLayout(self.tab_sync)
        layout.setSpacing(12)

        info_box = QGroupBox("Cấu hình Đồng bộ giữa 2 máy ở xa (không cùng mạng LAN)")
        info_layout = QGridLayout(info_box)

        info_layout.addWidget(QLabel("Tên máy tính này:"), 0, 0)
        lbl_my_machine = QLabel(f"<b>{get_machine_name()}</b> (tự động nhận diện)")
        info_layout.addWidget(lbl_my_machine, 0, 1)

        info_layout.addWidget(QLabel("Thư mục đồng bộ đám mây:"), 1, 0)
        from app.services.cloud_sync import get_cloud_sync_folder
        self.txt_cloud_folder = QLineEdit()
        self.txt_cloud_folder.setText(get_cloud_sync_folder())
        self.txt_cloud_folder.setPlaceholderText("Trỏ tới thư mục Google Drive hoặc OneDrive (vd: D:\\GoogleDrive\\InAn_DongBo)...")
        info_layout.addWidget(self.txt_cloud_folder, 1, 1)

        self.btn_browse_cloud = QPushButton("Chọn thư mục...")
        self.btn_browse_cloud.clicked.connect(self.browse_cloud_folder)
        info_layout.addWidget(self.btn_browse_cloud, 1, 2)

        self.btn_save_cloud_cfg = QPushButton("Lưu cấu hình thư mục")
        self.btn_save_cloud_cfg.clicked.connect(self.save_cloud_folder_setting)
        info_layout.addWidget(self.btn_save_cloud_cfg, 2, 1)

        layout.addWidget(info_box)

        # Nút hành động đồng bộ
        sync_act_box = QHBoxLayout()
        self.btn_do_sync = QPushButton("🔄 ĐỒNG BỘ 2 CHIỀU NGAY BÂY GIỜ")
        self.btn_do_sync.setFixedHeight(45)
        self.btn_do_sync.setStyleSheet("background-color: #0284c7; color: white; font-size: 12pt; font-weight: bold;")
        self.btn_do_sync.clicked.connect(self.execute_cloud_sync)
        sync_act_box.addWidget(self.btn_do_sync)
        layout.addLayout(sync_act_box)

        # Log đồng bộ
        log_box = QGroupBox("Nhật ký đồng bộ đám mây")
        log_lay = QVBoxLayout(log_box)
        self.txt_sync_log = QTextEdit()
        self.txt_sync_log.setReadOnly(True)
        self.txt_sync_log.setStyleSheet("background-color: #1e1e1e; color: #a3e635; font-family: Consolas; font-size: 10pt;")
        log_lay.addWidget(self.txt_sync_log)
        layout.addWidget(log_box)

    # ==================== TAB 6: CÀI ĐẶT & QUẢN LÝ DANH MỤC ====================
    def init_tab_settings(self):
        layout = QVBoxLayout(self.tab_settings)
        layout.setContentsMargins(0, 0, 0, 0)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setObjectName("settingsScroll")
        container = QWidget()
        container.setObjectName("settingsContainer")
        vbox = QVBoxLayout(container)
        vbox.setContentsMargins(16, 16, 16, 16)
        vbox.setSpacing(18)

        # --- PHẦN 1: CẤU HÌNH HỆ THỐNG ---
        grp_sys = QGroupBox("1. Thư mục lưu trữ & File Excel tổng hợp")
        sys_grid = QGridLayout(grp_sys)
        sys_grid.setContentsMargins(16, 22, 16, 16)
        sys_grid.setSpacing(12)

        sys_grid.addWidget(QLabel("Thư mục lưu trữ bản sao đề in (DeDaIn):"), 0, 0)
        self.txt_cfg_storage = QLineEdit(get_setting("storage_dir", "D:\\DeDaIn"))
        sys_grid.addWidget(self.txt_cfg_storage, 0, 1)

        sys_grid.addWidget(QLabel("Đường dẫn file Excel tổng hợp:"), 1, 0)
        self.txt_cfg_excel = QLineEdit(get_setting("excel_path", "D:\\DeDaIn\\TongHopInAn.xlsx"))
        sys_grid.addWidget(self.txt_cfg_excel, 1, 1)

        self.btn_save_sys_cfg = QPushButton("💾 Lưu đường dẫn hệ thống")
        self.btn_save_sys_cfg.setStyleSheet("background-color: #2563eb; color: white; font-weight: bold; padding: 6px;")
        self.btn_save_sys_cfg.clicked.connect(self.save_general_settings)
        sys_grid.addWidget(self.btn_save_sys_cfg, 2, 1)

        vbox.addWidget(grp_sys)

        # --- PHẦN 2: DANH MỤC LỚP & SĨ SỐ ---
        grp_class = QGroupBox("2. Quản lý Danh mục Lớp học & Sĩ số (Hỗ trợ Nhập từ Excel)")
        class_vbox = QVBoxLayout(grp_class)
        class_vbox.setContentsMargins(16, 22, 16, 16)
        class_vbox.setSpacing(12)

        # Nút thao tác lớp
        class_btn_box = QHBoxLayout()
        self.btn_import_classes_excel = QPushButton("📥 NHẬP DANH SÁCH LỚP TỪ FILE EXCEL (.xlsx)")
        self.btn_import_classes_excel.setStyleSheet("background-color: #107c41; color: white; font-weight: bold; padding: 8px 12px;")
        self.btn_import_classes_excel.clicked.connect(self.import_classes_excel_dialog)
        class_btn_box.addWidget(self.btn_import_classes_excel)

        self.btn_download_class_template = QPushButton("📄 Tải file Excel mẫu danh sách Lớp")
        self.btn_download_class_template.clicked.connect(self.download_classes_template_dialog)
        class_btn_box.addWidget(self.btn_download_class_template)
        class_btn_box.addStretch()
        class_vbox.addLayout(class_btn_box)

        # Bảng hiển thị danh mục lớp
        self.table_classes = QTableWidget()
        self.table_classes.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table_classes.setSelectionMode(QAbstractItemView.SingleSelection)
        self.table_classes.setColumnCount(5)
        self.table_classes.setHorizontalHeaderLabels(["ID", "Khối", "Tên lớp", "Sĩ số học sinh", "Ghi chú"])
        self.table_classes.horizontalHeader().setSectionResizeMode(2, QHeaderView.Stretch)
        self.table_classes.setMinimumHeight(200)
        self.table_classes.setMaximumHeight(260)
        self.table_classes.verticalHeader().setDefaultSectionSize(32)
        self.table_classes.setAlternatingRowColors(True)
        self.table_classes.itemSelectionChanged.connect(self.on_class_table_selected)
        class_vbox.addWidget(self.table_classes)

        # Sửa nhanh sĩ số lớp
        edit_class_box = QHBoxLayout()
        edit_class_box.addWidget(QLabel("<b>Sửa sĩ số cho lớp đang chọn:</b>"))
        self.sp_edit_student_count = QSpinBox()
        self.sp_edit_student_count.setRange(0, 100)
        self.sp_edit_student_count.setValue(45)
        edit_class_box.addWidget(self.sp_edit_student_count)

        self.btn_save_student_count = QPushButton("💾 Cập nhật sĩ số")
        self.btn_save_student_count.clicked.connect(self.save_class_student_count)
        edit_class_box.addWidget(self.btn_save_student_count)
        edit_class_box.addStretch()
        class_vbox.addLayout(edit_class_box)

        vbox.addWidget(grp_class)

        # --- PHẦN 3: DANH MỤC GIÁO VIÊN ---
        grp_teacher = QGroupBox("3. Quản lý Danh mục Giáo viên (Hỗ trợ Nhập từ Excel)")
        teacher_vbox = QVBoxLayout(grp_teacher)
        teacher_vbox.setContentsMargins(16, 22, 16, 16)
        teacher_vbox.setSpacing(12)

        # Nút thao tác giáo viên
        teacher_btn_box = QHBoxLayout()
        self.btn_import_teachers_excel = QPushButton("📥 NHẬP DANH SÁCH GIÁO VIÊN TỪ FILE EXCEL (.xlsx)")
        self.btn_import_teachers_excel.setStyleSheet("background-color: #107c41; color: white; font-weight: bold; padding: 8px 12px;")
        self.btn_import_teachers_excel.clicked.connect(self.import_teachers_excel_dialog)
        teacher_btn_box.addWidget(self.btn_import_teachers_excel)

        self.btn_download_teacher_template = QPushButton("📄 Tải file Excel mẫu danh sách Giáo viên")
        self.btn_download_teacher_template.clicked.connect(self.download_teachers_template_dialog)
        teacher_btn_box.addWidget(self.btn_download_teacher_template)
        teacher_btn_box.addStretch()
        teacher_vbox.addLayout(teacher_btn_box)

        # Bảng hiển thị giáo viên
        self.table_teachers = QTableWidget()
        self.table_teachers.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table_teachers.setSelectionMode(QAbstractItemView.SingleSelection)
        self.table_teachers.setColumnCount(4)
        self.table_teachers.setHorizontalHeaderLabels(["ID", "Họ và tên giáo viên", "Tổ chuyên môn", "Ghi chú"])
        self.table_teachers.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        self.table_teachers.setMinimumHeight(200)
        self.table_teachers.setMaximumHeight(260)
        self.table_teachers.verticalHeader().setDefaultSectionSize(32)
        self.table_teachers.setAlternatingRowColors(True)
        teacher_vbox.addWidget(self.table_teachers)

        # Thêm thủ công 1 giáo viên
        add_gv_box = QHBoxLayout()
        self.txt_new_gv_name = QLineEdit()
        self.txt_new_gv_name.setPlaceholderText("Họ và tên giáo viên...")
        self.txt_new_gv_dept = QLineEdit()
        self.txt_new_gv_dept.setPlaceholderText("Tổ chuyên môn...")
        self.btn_add_gv = QPushButton("➕ Thêm giáo viên")
        self.btn_add_gv.clicked.connect(self.add_new_teacher)
        add_gv_box.addWidget(self.txt_new_gv_name, 2)
        add_gv_box.addWidget(self.txt_new_gv_dept, 1)
        add_gv_box.addWidget(self.btn_add_gv)
        teacher_vbox.addLayout(add_gv_box)

        vbox.addWidget(grp_teacher)

        # --- PHẦN 4: SAO LƯU & KHÔI PHỤC DỮ LIỆU ---
        grp_backup = QGroupBox("4. An toàn dữ liệu: Sao lưu & Khôi phục CSDL")
        backup_vbox = QVBoxLayout(grp_backup)
        backup_vbox.setContentsMargins(16, 22, 16, 16)
        backup_vbox.setSpacing(12)
        backup_btn_box = QHBoxLayout()
        self.btn_backup_now = QPushButton("💾 Sao lưu dữ liệu CSDL ngay (.bak)")
        self.btn_backup_now.setStyleSheet("background-color: #2563eb; color: white; font-weight: bold; padding: 8px 14px;")
        self.btn_backup_now.clicked.connect(self.backup_database_now)
        backup_btn_box.addWidget(self.btn_backup_now)

        self.btn_restore_now = QPushButton("📂 Khôi phục CSDL từ file sao lưu...")
        self.btn_restore_now.setStyleSheet("background-color: #dc2626; color: white; font-weight: bold; padding: 8px 14px;")
        self.btn_restore_now.clicked.connect(self.restore_database_dialog)
        backup_btn_box.addWidget(self.btn_restore_now)
        backup_btn_box.addStretch()
        backup_vbox.addLayout(backup_btn_box)

        lbl_backup_info = QLabel("Khuyên dùng: Nên bấm sao lưu định kỳ hoặc trước khi cài lại Windows / chuyển máy.")
        lbl_backup_info.setStyleSheet("color: #64748b; font-style: italic;")
        backup_vbox.addWidget(lbl_backup_info)

        vbox.addWidget(grp_backup)

        # --- PHẦN 5: BẢN QUYỀN & THÔNG TIN TÁC GIẢ ---
        grp_about = QGroupBox("5. Bản quyền phần mềm & Thông tin tác giả")
        about_vbox = QVBoxLayout(grp_about)
        about_vbox.setContentsMargins(16, 20, 16, 16)
        about_vbox.setSpacing(8)

        lbl_app_title = QLabel("🖨️ PHẦN MỀM QUẢN LÝ IN ẤN")
        lbl_app_title.setStyleSheet("font-size: 13pt; font-weight: bold; color: #1e40af;")
        about_vbox.addWidget(lbl_app_title)

        lbl_author = QLabel("• <b>Tác giả:</b> Phạm Công Vinh")
        lbl_author.setStyleSheet("font-size: 11pt; color: #1e293b;")
        about_vbox.addWidget(lbl_author)

        lbl_role = QLabel("• <b>Chức vụ:</b> Bí thư chi đoàn 11A5, Chủ tịch CLB Nghiên cứu Khoa học, STEM và Robotics")
        lbl_role.setStyleSheet("font-size: 11pt; color: #1e293b;")
        about_vbox.addWidget(lbl_role)

        lbl_unit = QLabel("• <b>Đơn vị:</b> Trường THPT Bắc Đông Quan")
        lbl_unit.setStyleSheet("font-size: 11pt; color: #1e293b;")
        about_vbox.addWidget(lbl_unit)

        lbl_version = QLabel("• <b>Phiên bản:</b> v1.3.0 (Bản chính thức)")
        lbl_version.setStyleSheet("font-size: 10.5pt; color: #475569;")
        about_vbox.addWidget(lbl_version)

        lbl_copyright = QLabel("• <b>Bản quyền:</b> © 2026 Phạm Công Vinh - Trường THPT Bắc Đông Quan. All rights reserved.")
        lbl_copyright.setStyleSheet("font-size: 10pt; color: #64748b; font-style: italic;")
        about_vbox.addWidget(lbl_copyright)

        vbox.addWidget(grp_about)

        scroll.setWidget(container)
        layout.addWidget(scroll)

    # ==================== DATA LOADING & LOGIC ====================
    def on_tab_changed(self, index):
        """Lazy loading: Chi build UI va nap du lieu tab khi nguoi dung nhap vao"""
        if index not in self._built_tabs:
            if index == 1:
                self.init_tab_history()
            elif index == 2:
                self.init_tab_reports()
            elif index == 3:
                self.init_tab_pricing()
            elif index == 4:
                self.init_tab_sync()
            elif index == 5:
                self.init_tab_settings()
            self._built_tabs.add(index)

        if index == 1 and (1 not in self._loaded_tabs or self._dirty_history):
            self.load_history_data()
            self._loaded_tabs.add(1)
            self._dirty_history = False
        elif index == 2 and (2 not in self._loaded_tabs or self._dirty_reports):
            self.load_report_data()
            self._loaded_tabs.add(2)
            self._dirty_reports = False
        elif index == 3 and 3 not in self._loaded_tabs:
            self.load_prices_table()
            self._loaded_tabs.add(3)
        elif index == 5 and 5 not in self._loaded_tabs:
            self.load_classes_table()
            self.load_teachers_table()
            self._loaded_tabs.add(5)

    def mark_history_and_reports_dirty(self):
        """Danh dau can lam moi Lich su & Bao cao khi nguoi dung thuc hien in hoac doi trang thai"""
        self._dirty_history = True
        self._dirty_reports = True
        current_idx = self.tabs.currentIndex()
        if current_idx == 1:
            self.load_history_data()
            self._dirty_history = False
        elif current_idx == 2:
            self.load_report_data()
            self._dirty_reports = False

    def load_initial_data(self):
        # 1. Load danh sách máy in (được cache)
        self.cb_printers.clear()
        printers = list_windows_printers()
        default_idx = 0
        preferred_idx = -1
        for idx, p in enumerate(printers):
            self.cb_printers.addItem(p['display_name'], p)
            pname = p.get('windows_name', '').lower()
            if any(b in pname for b in ['ricoh', 'konica', 'canon', 'hp', 'brother', 'epson', 'bizhub', 'xerox']):
                if preferred_idx == -1 or p.get('is_default'):
                    preferred_idx = idx
            elif p.get('is_default') and preferred_idx == -1:
                default_idx = idx
        if printers:
            self.cb_printers.setCurrentIndex(preferred_idx if preferred_idx != -1 else default_idx)

        # 2. Load presets
        self.cb_presets.clear()
        self.cb_presets.addItem("-- Chọn mẫu cài sẵn --", None)
        presets = get_presets()
        for pr in presets:
            self.cb_presets.addItem(pr['name'], pr)

        # 3. Load Requesters từ RAM cache
        self.load_requesters_dropdown()

        # 4. Load 3 người gần đây
        self.update_recent_requester_buttons()

        # Đánh dấu Tab 0 đã sẵn sàng; các tab khác chỉ nạp khi người dùng bấm vào
        self._loaded_tabs.add(0)

    def get_selected_printer_name(self) -> str:
        """Lay ten may in Windows thuc te dang duoc chon"""
        printer_item = self.cb_printers.currentData()
        if printer_item and isinstance(printer_item, dict):
            return printer_item.get("windows_name", self.cb_printers.currentText())
        return self.cb_printers.currentText()

    def open_selected_printer_properties(self, mode="preferences"):
        """Chuyển tiếp trực tiếp sang bảng Thiết lập cấu hình in chi tiết (PrintConfigDialog)
        Loại bỏ hoàn toàn cửa sổ pop-up của Windows theo yêu cầu."""
        self.open_print_config_dialog()

    def refresh_printers_dropdown(self):
        """Quet lai danh sach may in tren Windows"""
        printers = list_windows_printers(force_refresh=True)
        self.cb_printers.clear()
        default_idx = 0
        preferred_idx = -1
        for idx, p in enumerate(printers):
            self.cb_printers.addItem(p['display_name'], p)
            pname = p.get('windows_name', '').lower()
            if any(b in pname for b in ['ricoh', 'konica', 'canon', 'hp', 'brother', 'epson', 'bizhub', 'xerox']):
                if preferred_idx == -1 or p.get('is_default'):
                    preferred_idx = idx
            elif p.get('is_default') and preferred_idx == -1:
                default_idx = idx
        if printers:
            self.cb_printers.setCurrentIndex(preferred_idx if preferred_idx != -1 else default_idx)
        self.status_bar_label.setText(f"Đã làm mới danh sách máy in: tìm thấy {len(printers)} máy in.")

    def load_requesters_dropdown(self, keyword=""):
        self.cb_requesters.blockSignals(True)
        self.cb_requesters.clear()
        reqs = search_requesters(keyword, limit=50)
        for r in reqs:
            dept = f" ({r['department']})" if r.get('department') else ""
            if r['type'] == 'class':
                st_count = r.get('student_count', 0)
                st_info = f" (Sĩ số: {st_count} hs)" if st_count > 0 else ""
                display = f"[Lớp] {r['name']}{st_info}"
            elif r['type'] == 'teacher':
                display = f"[GV] {r['name']}{dept}"
            else:
                display = f"[Khác] {r['name']}"
            self.cb_requesters.addItem(display, r)
        self.cb_requesters.blockSignals(False)

    def on_search_requester_changed(self, text):
        self.load_requesters_dropdown(text.strip())

    def update_recent_requester_buttons(self):
        recent_ids = get_recent_requester_ids(limit=3)
        all_reqs = {r['id']: r for r in get_cached_requesters(active_only=False)}
        buttons = [self.btn_recent_1, self.btn_recent_2, self.btn_recent_3]
        for i, b in enumerate(buttons):
            if i < len(recent_ids) and recent_ids[i] in all_reqs:
                r = all_reqs[recent_ids[i]]
                b.setText(r['name'])
                b.setProperty("req_data", r)
                b.setVisible(True)
            else:
                b.setVisible(False)

    def on_recent_clicked(self):
        sender = self.sender()
        r_data = sender.property("req_data")
        if r_data:
            # Chọn trên dropdown
            for i in range(self.cb_requesters.count()):
                item_r = self.cb_requesters.itemData(i)
                if item_r and item_r['id'] == r_data['id']:
                    self.cb_requesters.setCurrentIndex(i)
                    break

    def on_requester_changed(self, index):
        r_data = self.cb_requesters.itemData(index)
        if r_data and r_data['type'] == 'class':
            # Tự động điền vào lớp liên quan nếu chọn lớp
            if not self.txt_related_classes.text():
                self.txt_related_classes.setText(r_data['name'])
            # Tự động điền số bản in = Sĩ số lớp nếu có
            st_count = r_data.get('student_count', 0)
            if st_count and st_count > 0:
                self.sp_copies.setValue(st_count)
                self.status_bar_label.setText(f"💡 Đã tự động đặt số bản in = {st_count} (theo sĩ số lớp {r_data['name']})")

    # ==================== LOGIC BẢNG GIÁ ====================
    def load_prices_table(self):
        prices = get_all_price_rules()
        self.table_prices.setUpdatesEnabled(False)
        self.table_prices.clearContents()
        self.table_prices.setRowCount(len(prices))
        color_map = {0: "Đen trắng", 1: "In màu"}
        duplex_map = {0: "1 mặt", 1: "2 mặt"}
        unit_map = {"sheet": "đ / tờ", "page": "đ / mặt"}

        for idx, p in enumerate(prices):
            self.table_prices.setItem(idx, 0, QTableWidgetItem(str(p['id'])))
            self.table_prices.setItem(idx, 1, QTableWidgetItem(str(p['paper'])))
            self.table_prices.setItem(idx, 2, QTableWidgetItem(color_map.get(p['color'], "Đen trắng")))
            self.table_prices.setItem(idx, 3, QTableWidgetItem(duplex_map.get(p['duplex'], "1 mặt")))
            self.table_prices.setItem(idx, 4, QTableWidgetItem(str(p.get('printer_name') or "Tất cả máy in")))
            self.table_prices.setItem(idx, 5, QTableWidgetItem(f"{p['price_per_unit']:,.0f}"))
            self.table_prices.setItem(idx, 6, QTableWidgetItem(unit_map.get(p['unit_type'], "đ / tờ")))
        self.table_prices.setUpdatesEnabled(True)

    def on_price_table_selected(self):
        selected = self.table_prices.selectedItems()
        if not selected:
            return
        row = selected[0].row()
        val_str = self.table_prices.item(row, 5).text().replace(",", "").replace(".", "").strip()
        try:
            val = int(val_str)
            self.sp_edit_price.setValue(val)
        except ValueError:
            pass

    def save_selected_price_amount(self):
        selected = self.table_prices.selectedItems()
        if not selected:
            QMessageBox.warning(self, "Thông báo", "Vui lòng chọn một dòng quy tắc giá trong bảng!")
            return
        row = selected[0].row()
        rule_id = int(self.table_prices.item(row, 0).text())
        new_price = float(self.sp_edit_price.value())

        update_price_rule_amount(rule_id, new_price)
        QMessageBox.information(self, "Thành công", f"Đã cập nhật đơn giá thành {new_price:,.0f} đ!")
        self.load_prices_table()
        self.recalculate_cost()

    def add_new_price_rule_from_ui(self):
        paper = self.cb_new_price_paper.currentText()
        color = self.cb_new_price_color.currentData()
        duplex = self.cb_new_price_duplex.currentData()
        price = float(self.sp_new_price_val.value())
        unit_type = self.cb_pricing_unit.currentData()

        add_price_rule(paper=paper, color=color, duplex=duplex, price=price, unit_type=unit_type)
        QMessageBox.information(self, "Thành công", f"Đã thêm quy tắc giá mới: {paper} | {price:,.0f} đ")
        self.load_prices_table()
        self.recalculate_cost()

    def reset_prices_to_default(self):
        reply = QMessageBox.question(
            self, "Khôi phục", "Khôi phục toàn bộ bảng giá về mức chuẩn ban đầu (250đ/350đ/1.000đ)?",
            QMessageBox.Yes | QMessageBox.No
        )
        if reply == QMessageBox.Yes:
            reset_default_prices()
            QMessageBox.information(self, "Thành công", "Đã khôi phục bảng giá chuẩn!")
            self.load_prices_table()
            self.recalculate_cost()

    def save_pricing_unit_setting(self):
        unit = self.cb_pricing_unit.currentData()
        set_setting("pricing_unit", unit)
        QMessageBox.information(self, "Thành công", f"Đã lưu cách tính tiền: {'Tính theo Tờ giấy' if unit == 'sheet' else 'Tính theo Mặt in'}")
        self.recalculate_cost()

    # ==================== LOGIC LỚP & SĨ SỐ ====================
    def load_classes_table(self):
        conn = get_connection()
        try:
            cur = conn.cursor()
            cur.execute("SELECT id, grade, name, student_count, note FROM requesters WHERE type = 'class' ORDER BY grade ASC, name ASC")
            classes = cur.fetchall()
            self.table_classes.setUpdatesEnabled(False)
            self.table_classes.clearContents()
            self.table_classes.setRowCount(len(classes))
            for idx, c in enumerate(classes):
                self.table_classes.setItem(idx, 0, QTableWidgetItem(str(c[0])))
                self.table_classes.setItem(idx, 1, QTableWidgetItem(f"Khối {c[1]}" if c[1] else ""))
                self.table_classes.setItem(idx, 2, QTableWidgetItem(str(c[2])))
                self.table_classes.setItem(idx, 3, QTableWidgetItem(f"{c[3]} học sinh" if c[3] else "Chưa có"))
                self.table_classes.setItem(idx, 4, QTableWidgetItem(str(c[4] or "")))
            self.table_classes.setUpdatesEnabled(True)
        finally:
            conn.close()

    def on_class_table_selected(self):
        selected = self.table_classes.selectedItems()
        if not selected:
            return
        row = selected[0].row()
        count_text = self.table_classes.item(row, 3).text().replace("học sinh", "").strip()
        try:
            cnt = int(count_text)
            self.sp_edit_student_count.setValue(cnt)
        except ValueError:
            self.sp_edit_student_count.setValue(45)

    def save_class_student_count(self):
        selected = self.table_classes.selectedItems()
        if not selected:
            QMessageBox.warning(self, "Thông báo", "Vui lòng chọn một lớp trong bảng!")
            return
        row = selected[0].row()
        class_id = int(self.table_classes.item(row, 0).text())
        class_name = self.table_classes.item(row, 2).text()
        count = self.sp_edit_student_count.value()

        conn = get_connection()
        try:
            with conn:
                conn.execute("UPDATE requesters SET student_count = ? WHERE id = ?", (count, class_id))
            QMessageBox.information(self, "Thành công", f"Đã cập nhật sĩ số lớp {class_name} thành {count} học sinh!")
            self.load_classes_table()
            self.load_requesters_dropdown()
        finally:
            conn.close()

    def import_classes_excel_dialog(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "Chọn file Excel danh sách Lớp có Sĩ số", "", "File Excel (*.xlsx *.xls)"
        )
        if path:
            count, msg = import_classes_from_excel(path)
            if count > 0:
                QMessageBox.information(self, "Nhập Excel thành công", msg)
                self.load_classes_table()
                self.load_requesters_dropdown()
            else:
                QMessageBox.critical(self, "Lỗi nhập Excel", msg)

    def download_classes_template_dialog(self):
        dest, _ = QFileDialog.getSaveFileName(
            self, "Lưu file Excel mẫu danh sách Lớp", "Mau_Danh_Sach_Lop.xlsx", "File Excel (*.xlsx)"
        )
        if dest:
            try:
                create_classes_template_excel(dest)
                QMessageBox.information(self, "Thành công", f"Đã tạo file Excel mẫu tại:\n{dest}\n\nBạn có thể mở file này để điền danh sách lớp và sĩ số rồi bấm 'Nhập danh sách Lớp từ file Excel'.")
            except Exception as e:
                QMessageBox.critical(self, "Lỗi", f"Không thể tạo file mẫu: {e}")

    # ==================== LOGIC GIÁO VIÊN ====================
    def load_teachers_table(self):
        conn = get_connection()
        try:
            cur = conn.cursor()
            cur.execute("SELECT id, name, department, note FROM requesters WHERE type = 'teacher' AND active = 1 ORDER BY name ASC")
            teachers = cur.fetchall()
            self.table_teachers.setUpdatesEnabled(False)
            self.table_teachers.clearContents()
            self.table_teachers.setRowCount(len(teachers))
            for idx, t in enumerate(teachers):
                self.table_teachers.setItem(idx, 0, QTableWidgetItem(str(t[0])))
                self.table_teachers.setItem(idx, 1, QTableWidgetItem(str(t[1])))
                self.table_teachers.setItem(idx, 2, QTableWidgetItem(str(t[2] or "")))
                self.table_teachers.setItem(idx, 3, QTableWidgetItem(str(t[3] or "")))
            self.table_teachers.setUpdatesEnabled(True)
        finally:
            conn.close()

    def import_teachers_excel_dialog(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "Chọn file Excel danh sách Giáo viên", "", "File Excel (*.xlsx *.xls)"
        )
        if path:
            count, msg = import_teachers_from_excel(path)
            if count > 0:
                QMessageBox.information(self, "Nhập Excel thành công", msg)
                self.load_teachers_table()
                self.load_requesters_dropdown()
            else:
                QMessageBox.critical(self, "Lỗi nhập Excel", msg)

    def download_teachers_template_dialog(self):
        dest, _ = QFileDialog.getSaveFileName(
            self, "Lưu file Excel mẫu danh sách Giáo viên", "Mau_Danh_Sach_Giao_Vien.xlsx", "File Excel (*.xlsx)"
        )
        if dest:
            try:
                create_teachers_template_excel(dest)
                QMessageBox.information(self, "Thành công", f"Đã tạo file Excel mẫu tại:\n{dest}\n\nBạn có thể mở file này để điền danh sách giáo viên rồi bấm 'Nhập danh sách Giáo viên từ file Excel'.")
            except Exception as e:
                QMessageBox.critical(self, "Lỗi", f"Không thể tạo file mẫu: {e}")

    def on_config_changed(self):
        self.update_config_summary()
        self.recalculate_cost()

    def on_layout_mode_changed(self):
        mode = self.cb_layout_mode.currentData()
        if mode == "booklet":
            # Booklet yeu cau 2 mat lat canh ngan
            for i in range(self.cb_duplex.count()):
                if self.cb_duplex.itemData(i) == 2:
                    self.cb_duplex.setCurrentIndex(i)
                    break
        self.update_config_summary()
        self.recalculate_cost()

    def update_config_summary(self):
        if not hasattr(self, 'lbl_config_summary'):
            return
        orig = self.cb_orig_paper.currentData() if hasattr(self, 'cb_orig_paper') else 'auto'
        orig_txt = orig if orig != "auto" else "Auto"
        target_txt = self.cb_paper.currentText() if hasattr(self, 'cb_paper') else 'A4'
        color_val = self.cb_color.currentData() if hasattr(self, 'cb_color') else 0
        color_txt = "Màu" if color_val == 1 else "Đen trắng"
        duplex_val = self.cb_duplex.currentData() if hasattr(self, 'cb_duplex') else 1
        duplex_txt = "2 mặt (dài)" if duplex_val == 1 else ("2 mặt (ngắn)" if duplex_val == 2 else "1 mặt")
        layout_val = self.cb_layout_mode.currentData() if hasattr(self, 'cb_layout_mode') else 'standard'
        layout_txt = "2-Up" if layout_val == "2up" else ("Booklet" if layout_val == "booklet" else "Chuẩn")
        staple_val = self.cb_staple.currentData() if hasattr(self, 'cb_staple') else 0
        staple_txt = "1 ghim góc" if staple_val == 1 else ("2 ghim gáy" if staple_val == 2 else ("Ghim giữa" if staple_val == 3 else "Không ghim"))
        cover_val = self.cb_cover.currentData() if hasattr(self, 'cb_cover') else 0
        cover_txt = "Bìa Tray 2" if cover_val in (1, 2) else "Không bìa"

        summary = f"🏷️ Cấu hình: {orig_txt} → {target_txt} | {duplex_txt} | {color_txt} | Bố cục: {layout_txt} | {staple_txt} | {cover_txt}"
        self.lbl_config_summary.setText(summary)

    def apply_quick_preset(self, preset_name: str):
        """Ap dung nhanh mot mau cau hinh bang 1 cu click chuot"""
        presets = get_presets()
        target_preset = None
        for p in presets:
            if p['name'] == preset_name or preset_name in p['name']:
                target_preset = p
                break
        if target_preset:
            self.apply_preset_data(target_preset)
            # Cap nhat dropdown
            for i in range(self.cb_presets.count()):
                p = self.cb_presets.itemData(i)
                if p and p.get('name') == target_preset['name']:
                    self.cb_presets.blockSignals(True)
                    self.cb_presets.setCurrentIndex(i)
                    self.cb_presets.blockSignals(False)
                    break
            self.status_bar_label.setText(f"✅ Đã áp dụng mẫu cấu hình: '{target_preset['name']}'")
        else:
            QMessageBox.information(self, "Thông báo", f"Không tìm thấy mẫu cấu hình '{preset_name}'. Bạn có thể mở '⚙️ Thiết lập chi tiết' để tạo mẫu.")

    def apply_preset(self, index):
        preset = self.cb_presets.itemData(index)
        if not preset:
            return
        self.apply_preset_data(preset)

    def apply_preset_data(self, preset: dict):
        if not preset:
            return
        # 1. Kho in
        orig_paper = preset.get('original_paper', 'auto')
        idx_op = self.cb_orig_paper.findData(orig_paper)
        if idx_op >= 0:
            self.cb_orig_paper.setCurrentIndex(idx_op)

        paper = preset.get('paper', 'A4')
        paper_idx = self.cb_paper.findText(paper)
        if paper_idx >= 0:
            self.cb_paper.setCurrentIndex(paper_idx)

        self.chk_fit_paper.setChecked(bool(preset.get('fit_to_paper', 1)))

        # 2. Mau sac
        color_val = preset.get('color', 0)
        for i in range(self.cb_color.count()):
            if self.cb_color.itemData(i) == color_val:
                self.cb_color.setCurrentIndex(i)
                break

        # 3. So mat in
        duplex_val = preset.get('duplex', 1)
        for i in range(self.cb_duplex.count()):
            if self.cb_duplex.itemData(i) == duplex_val:
                self.cb_duplex.setCurrentIndex(i)
                break

        # 4. Bo cuc
        layout_mode = preset.get('layout_mode', 'standard')
        if preset.get('is_booklet') or duplex_val == 3:
            layout_mode = 'booklet'
        for i in range(self.cb_layout_mode.count()):
            if self.cb_layout_mode.itemData(i) == layout_mode:
                self.cb_layout_mode.setCurrentIndex(i)
                break

        # 5. Ghim
        staple_val = preset.get('staple', 0)
        for i in range(self.cb_staple.count()):
            if self.cb_staple.itemData(i) == staple_val:
                self.cb_staple.setCurrentIndex(i)
                break

        # 6. Bia Khay 2
        cover_val = preset.get('cover_mode', 0)
        for i in range(self.cb_cover.count()):
            if self.cb_cover.itemData(i) == cover_val:
                self.cb_cover.setCurrentIndex(i)
                break

        # Khay giay
        tray_val = preset.get('tray', 'auto')
        for i in range(self.cb_tray.count()):
            if self.cb_tray.itemData(i) == tray_val:
                self.cb_tray.setCurrentIndex(i)
                break

        if 'copies' in preset and preset['copies']:
            self.sp_copies.setValue(max(1, preset['copies']))

        self.update_config_summary()
        self.recalculate_cost()

    def open_print_config_dialog(self):
        """Mo bang thiet lap cau hinh in chuyen nghiep y nhu Windows Printing Preferences"""
        current_cfg = {
            "original_paper": self.cb_orig_paper.currentData(),
            "paper": self.cb_paper.currentText(),
            "fit_to_paper": 1 if self.chk_fit_paper.isChecked() else 0,
            "color": self.cb_color.currentData(),
            "duplex": self.cb_duplex.currentData(),
            "copies": self.sp_copies.value(),
            "layout_mode": self.cb_layout_mode.currentData(),
            "staple": self.cb_staple.currentData(),
            "cover_mode": self.cb_cover.currentData(),
            "tray": self.cb_tray.currentData(),
        }
        dlg = PrintConfigDialog(self, initial_config=current_cfg)
        dlg.config_applied.connect(self.apply_preset_data)
        if dlg.exec():
            # Reload lai danh sach presets tren man hinh chinh
            self.cb_presets.blockSignals(True)
            self.cb_presets.clear()
            self.cb_presets.addItem("-- Chọn mẫu cài sẵn --", None)
            for pr in get_presets():
                self.cb_presets.addItem(pr['name'], pr)
            self.cb_presets.blockSignals(False)
            self.recalculate_cost()

    def save_current_as_preset_dialog(self):
        """Luu nhanh toan bo thiet lap tren man hinh thanh mot mau moi"""
        from PySide6.QtWidgets import QInputDialog
        name, ok = QInputDialog.getText(
            self, "Lưu cấu hình in hiện tại", "Nhập tên cho mẫu cấu hình mới:"
        )
        if ok and name.strip():
            cfg = {
                "name": name.strip(),
                "original_paper": self.cb_orig_paper.currentData(),
                "paper": self.cb_paper.currentText(),
                "fit_to_paper": 1 if self.chk_fit_paper.isChecked() else 0,
                "color": self.cb_color.currentData(),
                "duplex": self.cb_duplex.currentData(),
                "copies": self.sp_copies.value(),
                "layout_mode": self.cb_layout_mode.currentData(),
                "staple": self.cb_staple.currentData(),
                "cover_mode": self.cb_cover.currentData(),
                "tray": self.cb_tray.currentData(),
            }
            try:
                preset_id = create_preset(cfg)
                QMessageBox.information(self, "Thành công", f"Đã lưu thành công mẫu cấu hình:\n'{name.strip()}'")
                self.cb_presets.blockSignals(True)
                self.cb_presets.clear()
                self.cb_presets.addItem("-- Chọn mẫu cài sẵn --", None)
                for pr in get_presets():
                    self.cb_presets.addItem(pr['name'], pr)
                # Chon dung preset vua luu
                for i in range(self.cb_presets.count()):
                    item = self.cb_presets.itemData(i)
                    if item and item.get('id') == preset_id:
                        self.cb_presets.setCurrentIndex(i)
                        break
                self.cb_presets.blockSignals(False)
            except Exception as e:
                QMessageBox.critical(self, "Lỗi lưu mẫu", f"Không thể lưu mẫu cấu hình:\n{e}")

    # ==================== QUEUE MANAGEMENT ====================
    def choose_files_dialog(self):
        files, _ = QFileDialog.getOpenFileNames(
            self, "Chọn file cần in", "",
            "Tất cả tài liệu hỗ trợ (*.docx *.doc *.xlsx *.xls *.pptx *.ppt *.pdf *.jpg *.png *.jpeg);;Word (*.docx *.doc);;Excel (*.xlsx *.xls);;PowerPoint (*.pptx *.ppt);;PDF (*.pdf);;Ảnh (*.jpg *.png *.jpeg)"
        )
        if files:
            self.add_files_to_queue(files)

    def add_files_to_queue(self, file_paths):
        if not file_paths:
            return

        self.progress_queue.setVisible(True)
        self.progress_queue.setMaximum(len(file_paths))
        self.progress_queue.setValue(0)
        self.status_bar_label.setText(f"Đang xử lý {len(file_paths)} file...")

        self.convert_worker = FileConvertWorker(file_paths)
        self.convert_worker.file_converted_signal.connect(self.on_file_converted)
        self.convert_worker.progress_signal.connect(self.on_convert_progress)
        self.convert_worker.all_done_signal.connect(self.on_convert_all_done)
        self.convert_worker.start()

    def on_file_converted(self, item):
        self.current_queue.append(item)
        row = self.table_queue.rowCount()
        self.table_queue.insertRow(row)
        self.table_queue.setItem(row, 0, QTableWidgetItem(item['file_name']))
        self.table_queue.setItem(row, 1, QTableWidgetItem(item['ext'].upper().replace(".", "")))
        self.table_queue.setItem(row, 2, QTableWidgetItem(str(item['pages'])))

        status_item = QTableWidgetItem()
        if item['convert_ok']:
            status_item.setText("🟢 Sẵn sàng")
            status_item.setForeground(QColor("#16a34a"))
        else:
            status_item.setText("❌ Lỗi đổi")
            status_item.setForeground(QColor("#dc2626"))
        self.table_queue.setItem(row, 3, status_item)
        self.table_queue.setItem(row, 4, QTableWidgetItem(item['original_path']))

        if self.selected_file_index == -1:
            self.table_queue.selectRow(0)

    def on_convert_progress(self, current, total):
        self.progress_queue.setValue(current)
        self.status_bar_label.setText(f"Đang xử lý file {current}/{total}...")

    def on_convert_all_done(self):
        self.progress_queue.setVisible(False)
        self.status_bar_label.setText(f"Hàng đợi: {len(self.current_queue)} file sẵn sàng.")
        self.recalculate_cost()

    def on_queue_selection_changed(self):
        selected_rows = self.table_queue.selectionModel().selectedRows()
        if not selected_rows:
            self.selected_file_index = -1
            return
        row = selected_rows[0].row()
        if 0 <= row < len(self.current_queue):
            self.selected_file_index = row
            item = self.current_queue[row]
            self.current_pdf_for_preview = item.get('pdf_path')
            self.total_preview_pages = item.get('pages', 1)
            self.current_preview_page = 1
            if self.current_pdf_for_preview and os.path.exists(self.current_pdf_for_preview):
                detected = detect_pdf_paper_size(self.current_pdf_for_preview)
                if hasattr(self, 'lbl_detected_paper'):
                    self.lbl_detected_paper.setText(f"(Gốc: {detected})")
            self.update_preview()
            self.recalculate_cost()

    def remove_selected_file(self):
        if self.selected_file_index >= 0 and self.selected_file_index < len(self.current_queue):
            self.current_queue.pop(self.selected_file_index)
            self.table_queue.removeRow(self.selected_file_index)
            self.selected_file_index = -1
            self.lbl_preview_img.setText("Đã xóa file khỏi hàng đợi.")
            self.recalculate_cost()

    def clear_queue(self):
        self.current_queue.clear()
        self.table_queue.setRowCount(0)
        self.selected_file_index = -1
        self.lbl_preview_img.setText("Hàng đợi trống.")
        self.recalculate_cost()

    def apply_config_to_all(self):
        if not self.current_queue:
            QMessageBox.warning(self, "Thông báo", "Hàng đợi đang trống!")
            return

        cfg = {
            "paper": self.cb_paper.currentText(),
            "color": self.cb_color.currentData() if hasattr(self.cb_color, 'currentData') else self.cb_color.currentIndex(),
            "duplex": self.cb_duplex.currentData() if hasattr(self.cb_duplex, 'currentData') else (self.cb_duplex.currentIndex() + 1),
            "copies": self.sp_copies.value(),
            "orig_paper": self.cb_orig_paper.currentData() if hasattr(self, 'cb_orig_paper') else "auto",
            "fit_to_paper": self.chk_fit_paper.isChecked() if hasattr(self, 'chk_fit_paper') else True,
            "layout_mode": self.cb_layout_mode.currentData() if hasattr(self, 'cb_layout_mode') else "standard",
            "staple": self.cb_staple.currentData() if hasattr(self, 'cb_staple') else 0,
            "cover_mode": self.cb_cover.currentData() if hasattr(self, 'cb_cover') else 0,
            "tray": self.cb_tray.currentData() if hasattr(self, 'cb_tray') else "auto"
        }
        for item in self.current_queue:
            item['config'] = cfg.copy()

        self.recalculate_cost()
        QMessageBox.information(
            self, "Thành công",
            f"Đã lưu và áp dụng cấu hình in hiện tại cho toàn bộ {len(self.current_queue)} file trong hàng đợi!"
        )

    # ==================== PREVIEW & PRICING ====================
    def update_preview(self):
        if not self.current_pdf_for_preview or not os.path.exists(self.current_pdf_for_preview):
            self.lbl_preview_img.setText("Kéo file vào để xem trước")
            self.lbl_page_indicator.setText("Trang 0 / 0")
            return

        cache_key = (self.current_pdf_for_preview, self.current_preview_page, round(self.zoom_factor, 2))
        if cache_key in self.preview_cache:
            pixmap = self.preview_cache[cache_key]
        else:
            # 75 DPI la do phan giai toi uu cho o preview (~350px), tiet kiem 70% CPU va RAM cho may yeu
            dpi = int(75 * self.zoom_factor)
            data = render_page_pixmap_data(self.current_pdf_for_preview, self.current_preview_page, dpi=dpi)
            if data:
                samples, w, h, s, a = data
                fmt = QImage.Format_RGBA8888 if a else QImage.Format_RGB888
                qimg = QImage(samples, w, h, s, fmt).copy()
                pixmap = QPixmap.fromImage(qimg)
                # Giu toi da 15 trang cache de khong tran RAM may yeu (chiem duoi 20MB)
                if len(self.preview_cache) > 15:
                    self.preview_cache.pop(next(iter(self.preview_cache)))
                self.preview_cache[cache_key] = pixmap
            else:
                pixmap = None

        if pixmap and not pixmap.isNull():
            transform_mode = Qt.FastTransformation if self.zoom_factor <= 1.0 else Qt.SmoothTransformation
            self.lbl_preview_img.setPixmap(
                pixmap.scaled(self.lbl_preview_img.width() - 10, self.lbl_preview_img.height() - 10, Qt.KeepAspectRatio, transform_mode)
            )
            self.lbl_page_indicator.setText(f"Trang {self.current_preview_page} / {self.total_preview_pages}")
            self.btn_zoom_reset.setText(f"{int(self.zoom_factor * 100)}%")

    def prev_preview_page(self):
        if self.current_preview_page > 1:
            self.current_preview_page -= 1
            self.update_preview()

    def next_preview_page(self):
        if self.current_preview_page < self.total_preview_pages:
            self.current_preview_page += 1
            self.update_preview()

    def zoom_in_preview(self):
        self.zoom_factor = min(self.zoom_factor * 1.25, 3.0)
        self.update_preview()

    def zoom_out_preview(self):
        self.zoom_factor = max(self.zoom_factor * 0.8, 0.4)
        self.update_preview()

    def zoom_reset_preview(self):
        self.zoom_factor = 1.0
        self.update_preview()

    def open_fullscreen_preview(self):
        if not self.current_pdf_for_preview or not os.path.exists(self.current_pdf_for_preview):
            QMessageBox.information(self, "Thông báo", "Chưa có file PDF nào để xem toàn màn hình.")
            return
        dlg = FullscreenPreviewDialog(self.current_pdf_for_preview, self.current_preview_page, self)
        dlg.exec()

    def recalculate_cost(self):
        if self.selected_file_index < 0 or self.selected_file_index >= len(self.current_queue):
            self.lbl_sheets_calc.setText("0 tờ")
            self.lbl_calc_amount.setText("0 đ")
            return

        item = self.current_queue[self.selected_file_index]
        total_p = item.get('pages', 1)

        # Khoảng trang
        range_str = self.txt_page_range.text().strip()
        selected_pages = parse_page_ranges(range_str, total_p)
        actual_pages = len(selected_pages)

        copies = self.sp_copies.value()
        paper = self.cb_paper.currentText()
        duplex = self.cb_duplex.currentData()
        color = self.cb_color.currentData()
        layout_mode = self.cb_layout_mode.currentData() if hasattr(self, 'cb_layout_mode') else "standard"
        cover_mode = self.cb_cover.currentData() if hasattr(self, 'cb_cover') else 0

        is_booklet = (duplex == 3 or layout_mode == "booklet")
        is_2up = (layout_mode == "2up")

        cost_info = calculate_print_cost(
            pages_count=actual_pages,
            copies=copies,
            paper=paper,
            duplex=duplex,
            color=color,
            is_booklet=is_booklet,
            nup=2 if is_2up else 1,
            cover_mode=cover_mode
        )

        self.lbl_unit_price.setText(f"{cost_info['unit_price']:,.0f} đ / {cost_info['unit_type']}")
        self.lbl_sheets_calc.setText(f"{cost_info['total_sheets']:,} tờ ({actual_pages} trang x {copies} bản)")

        if self.chk_free.isChecked():
            self.lbl_calc_amount.setText("0 đ (Miễn phí)")
        elif self.chk_override_amount.isChecked():
            self.lbl_calc_amount.setText(f"{self.sp_override_amount.value():,.0f} đ (Sửa tay)")
        else:
            self.lbl_calc_amount.setText(f"{cost_info['amount']:,.0f} đ")

    def on_override_toggled(self, checked):
        self.sp_override_amount.setEnabled(checked)
        self.recalculate_cost()

    def on_free_toggled(self, checked):
        self.recalculate_cost()

    # ==================== EXECUTE PRINT & SAVE ====================
    def execute_current_print(self):
        self._process_job(mode="silent")

    def execute_save_only(self):
        self._process_job(mode="save_only")

    def _process_job(self, mode="silent"):
        if self.selected_file_index < 0 or self.selected_file_index >= len(self.current_queue):
            QMessageBox.warning(self, "Cảnh báo", "Vui lòng chọn một file trong hàng đợi trước!")
            return

        item = self.current_queue[self.selected_file_index]
        if not item.get('convert_ok') or not item.get('pdf_path'):
            QMessageBox.critical(self, "Lỗi chuyển đổi", f"File này chưa được chuyển đổi thành công:\n{item.get('convert_error')}")
            return

        req_data = self.cb_requesters.currentData()
        if not req_data:
            QMessageBox.warning(self, "Cảnh báo", "Vui lòng chọn Người yêu cầu (giáo viên hoặc lớp)!")
            return

        # Cảnh báo an toàn nếu số bản lớn
        copies = self.sp_copies.value()
        warn_threshold = int(get_setting("warn_high_copies_threshold", "100"))
        if copies >= warn_threshold:
            reply = QMessageBox.question(
                self, "Xác nhận số lượng lớn",
                f"Bạn đang đặt in {copies} bản. Thao tác này sẽ in số lượng giấy rất lớn.\nBạn có chắc chắn muốn in không?",
                QMessageBox.Yes | QMessageBox.No
            )
            if reply != QMessageBox.Yes:
                return

        # 1. Trích xuất khoảng trang nếu có
        src_pdf = item.get('pdf_path')
        range_str = self.txt_page_range.text().strip()
        item_pages = item.get('pages', 1)
        selected_pages = parse_page_ranges(range_str, item_pages) if item_pages else [1]

        ready_pdf = src_pdf
        if src_pdf and os.path.exists(src_pdf):
            if len(selected_pages) < item_pages:
                custom_range_pdf = os.path.splitext(src_pdf)[0] + "_range.pdf"
                extract_pages_to_new_pdf(src_pdf, custom_range_pdf, selected_pages)
                ready_pdf = custom_range_pdf

        # 2. Đọc các thông số cấu hình chi tiết (6 cấu hình cốt lõi)
        printer_name = self.get_selected_printer_name()
        duplex_val = self.cb_duplex.currentData()
        paper = self.cb_paper.currentText()
        color = self.cb_color.currentData()
        layout_mode = self.cb_layout_mode.currentData() if hasattr(self, 'cb_layout_mode') else "standard"
        staple_val = self.cb_staple.currentData() if hasattr(self, 'cb_staple') else 0
        cover_val = self.cb_cover.currentData() if hasattr(self, 'cb_cover') else 0
        tray_val = self.cb_tray.currentData() if hasattr(self, 'cb_tray') else "auto"
        fit_paper = self.chk_fit_paper.isChecked() if hasattr(self, 'chk_fit_paper') else True
        orig_paper = self.cb_orig_paper.currentData() if hasattr(self, 'cb_orig_paper') else "auto"

        is_booklet = (duplex_val == 3 or layout_mode == "booklet")
        is_2up = (layout_mode == "2up")

        # 3. Xử lý dàn trang PDF theo bố cục (Booklet / 2-Up / Scale Fit)
        if is_booklet:
            if ready_pdf and os.path.exists(ready_pdf):
                booklet_pdf = os.path.splitext(ready_pdf)[0] + "_booklet.pdf"
                try:
                    create_booklet_pdf(ready_pdf, booklet_pdf, target_paper=paper)
                    ready_pdf = booklet_pdf
                    duplex_for_printer = 2  # Duplex short cho booklet
                except Exception as b_err:
                    QMessageBox.critical(self, "Lỗi tạo Booklet", f"Không thể dàn trang Booklet: {b_err}")
                    return
            else:
                QMessageBox.critical(self, "Lỗi", "In Booklet yêu cầu file cần được chuyển đổi qua PDF để dàn trang.")
                return
        elif is_2up:
            if ready_pdf and os.path.exists(ready_pdf):
                two_up_pdf = os.path.splitext(ready_pdf)[0] + "_2up.pdf"
                try:
                    create_2up_pdf(ready_pdf, two_up_pdf, target_paper=paper)
                    ready_pdf = two_up_pdf
                    duplex_for_printer = duplex_val
                except Exception as t_err:
                    QMessageBox.critical(self, "Lỗi tạo 2-Up", f"Không thể ghép 2 trang vào 1 mặt: {t_err}")
                    return
            else:
                QMessageBox.critical(self, "Lỗi", "In 2-Up yêu cầu file cần được chuyển đổi qua PDF.")
                return
        else:
            if fit_paper and ready_pdf and os.path.exists(ready_pdf):
                # Co giãn vừa vặn khổ in ra
                try:
                    scaled_pdf = os.path.splitext(ready_pdf)[0] + f"_{paper.lower()}.pdf"
                    scale_pdf_to_target_paper(ready_pdf, scaled_pdf, target_paper=paper)
                    ready_pdf = scaled_pdf
                except Exception as sc_err:
                    logger.warning(f"Lỗi co giãn trang: {sc_err}")
            duplex_for_printer = duplex_val

        # 4. Tính toán số tờ và thành tiền theo bảng giá
        cost_info = calculate_print_cost(
            pages_count=len(selected_pages),
            copies=copies,
            paper=paper,
            duplex=duplex_val,
            color=color,
            is_booklet=is_booklet,
            nup=2 if is_2up else 1,
            cover_mode=cover_val
        )

        final_amount = cost_info['amount']
        is_free = 1 if self.chk_free.isChecked() else 0
        override_reason = self.txt_free_reason.text().strip()
        amount_override = None

        if is_free:
            final_amount = 0.0
        elif self.chk_override_amount.isChecked():
            amount_override = float(self.sp_override_amount.value())
            final_amount = amount_override

        # Cập nhật hiển thị số tờ và thành tiền
        self.lbl_sheets_calc.setText(f"{cost_info['total_sheets']:,} tờ ({len(selected_pages)} trang x {copies} bản)")
        self.lbl_calc_amount.setText(f"{final_amount:,.0f} đ")

        # 5. Lưu bản sao theo Mục 5.4
        saved_orig, saved_pdf = organize_and_save_files(
            original_file_path=item['original_path'],
            converted_pdf_path=ready_pdf,
            requester_type=req_data['type'],
            requester_name=req_data['name'],
            copies=copies,
            title=item['file_name']
        )

        # 6. Ghi nhật ký vào SQLite & đồng bộ Excel
        job_data = {
            "requester_id": req_data['id'],
            "related_classes": self.txt_related_classes.text().strip(),
            "title": item['file_name'],
            "file_type": item['ext'].replace(".", ""),
            "original_file_path": item['original_path'],
            "pages": len(selected_pages),
            "page_range": range_str if range_str else "Toàn bộ",
            "copies": copies,
            "sheets": cost_info['total_sheets'],
            "printer_name": printer_name,
            "paper": paper,
            "duplex": duplex_val,
            "color": color,
            "unit_price": cost_info['unit_price'],
            "amount": final_amount,
            "amount_override": amount_override,
            "is_free": is_free,
            "override_reason": override_reason,
            "saved_path": saved_orig,
            "pdf_path": saved_pdf,
            "status": "pending" if mode != "save_only" else "printed",
            "paid_status": "unpaid" if not is_free else "paid",
            "note": self.txt_job_note.text().strip(),
            "print_file_path": ready_pdf,
            "original_paper": orig_paper,
            "layout_mode": layout_mode,
            "staple": staple_val,
            "cover_mode": cover_val
        }

        job_id = create_print_job(job_data)
        job_data['job_id'] = job_id

        # 7. Nếu chỉ ghi sổ (không in qua máy)
        if mode == "save_only":
            update_print_job_status(job_id, "printed")
            append_job_to_excel_async(job_id)
            QMessageBox.information(
                self, "Thành công",
                f"Đã ghi sổ thủ công lượt in #{job_id} thành công!\nSố tờ: {cost_info['total_sheets']} | Thành tiền: {final_amount:,.0f} đ"
            )
            self.mark_history_and_reports_dirty()
            return

        # 8. Xử lý cấu hình in và gửi lệnh in (100% Silent, không bật bất kỳ cửa sổ Windows nào)
        from app.services.printer import find_or_extract_sumatra
        sumatra_exe = find_or_extract_sumatra(get_setting("sumatra_path"))

        cover_info = None
        if cover_val in (1, 2) and ready_pdf and os.path.exists(ready_pdf):
            cov_p = os.path.splitext(ready_pdf)[0] + "_cover.pdf"
            bod_p = os.path.splitext(ready_pdf)[0] + "_body.pdf"
            c_pdf, b_pdf = split_cover_and_body_pdf(ready_pdf, cov_p, bod_p, cover_mode=cover_val)
            tray2_bin = get_printer_tray_code(printer_name, "tray2")
            body_bin = get_printer_tray_code(printer_name, tray_val)

            c_settings = build_sumatra_print_settings(
                copies=copies, duplex=0, color=color, paper=paper,
                bin_name_or_code=tray2_bin, fit=True
            )
            b_settings = build_sumatra_print_settings(
                copies=copies, duplex=duplex_for_printer, color=color, paper=paper,
                bin_name_or_code=body_bin, fit=True
            )
            cover_info = {
                "cover_pdf": c_pdf,
                "cover_settings": c_settings,
                "body_pdf": b_pdf,
                "body_settings": b_settings
            }
            settings_str = b_settings
        else:
            bin_code = get_printer_tray_code(printer_name, tray_val)
            settings_str = build_sumatra_print_settings(
                copies=copies,
                duplex=duplex_for_printer,
                color=color,
                paper=paper,
                bin_name_or_code=bin_code,
                fit=True
            )

        # Áp dụng DEVMODE dự phòng cho máy in
        try:
            apply_devmode_settings(
                printer_name=printer_name,
                duplex=duplex_for_printer,
                color=color,
                paper=paper,
                tray_code=get_printer_tray_code(printer_name, tray_val)
            )
        except Exception:
            pass

        self.btn_print_now.setEnabled(False)
        self.btn_print_now.setText("⏳ Đang gửi file tới máy in...")
        self.status_bar_label.setText(f"⏳ Đang gửi file in tới máy in [{printer_name}]...")

        self.worker = BackgroundPrintWorker(job_data, sumatra_exe, settings_str, print_mode="silent", cover_info=cover_info)
        self.worker.finished_signal.connect(self.on_print_job_finished)
        self.worker.start()

    def on_print_job_finished(self, data):
        self.btn_print_now.setEnabled(True)
        self.btn_print_now.setText("🖨️ IN NGAY (THEO CẤU HÌNH - TỰ ĐỘNG)")
        job_id = data.get("job_id")
        res = data.get("result", {})

        if res.get("success"):
            update_print_job_status(job_id, "printed")
            append_job_to_excel_async(job_id)
            QMessageBox.information(
                self, "In thành công",
                f"Đã gửi lệnh in #{job_id} tới máy in thành công!\n"
                f"- Bản sao file đã lưu vào thư mục có tổ chức\n"
                f"- Đã ghi nhật ký và đồng bộ Excel."
            )
        else:
            update_print_job_status(job_id, "error", res.get("error"))
            QMessageBox.critical(
                self, "Lỗi in",
                f"Lỗi gửi lệnh in #{job_id}:\n{res.get('error')}\n(Bản ghi vẫn được lưu trong lịch sử để bạn thử lại)"
            )

        self.mark_history_and_reports_dirty()
        self.update_recent_requester_buttons()

    def execute_batch_print_all(self):
        """In toàn bộ các file trong hàng đợi có convert_ok = True"""
        if not self.current_queue:
            QMessageBox.warning(self, "Thông báo", "Hàng đợi đang trống! Hãy kéo thả file vào trước.")
            return

        valid_items = [(idx, item) for idx, item in enumerate(self.current_queue) if item.get('convert_ok')]
        if not valid_items:
            QMessageBox.warning(self, "Thông báo", "Không có file nào trong hàng đợi sẵn sàng để in.")
            return

        req_data = self.cb_requesters.currentData()
        if not req_data:
            QMessageBox.warning(self, "Cảnh báo", "Vui lòng chọn Người yêu cầu (giáo viên hoặc lớp) trước khi in!")
            return

        copies = self.sp_copies.value()
        paper = self.cb_paper.currentText()
        duplex_val = self.cb_duplex.currentData()
        color = self.cb_color.currentData()
        is_booklet = (duplex_val == 3)
        printer_name = self.get_selected_printer_name()

        est_sheets = 0
        est_amount = 0.0
        for _, item in valid_items:
            c = calculate_print_cost(
                pages_count=item.get('pages', 1),
                copies=copies,
                paper=paper,
                duplex=duplex_val,
                color=color,
                is_booklet=is_booklet
            )
            est_sheets += c['total_sheets']
            est_amount += c['amount']

        confirm = QMessageBox.question(
            self, "Xác nhận in toàn bộ hàng đợi",
            f"Bạn có chắc chắn muốn in liên tiếp {len(valid_items)} file trong hàng đợi?\n\n"
            f"- Người yêu cầu: {req_data['name']}\n"
            f"- Máy in: {printer_name}\n"
            f"- Số bản in mỗi file: {copies}\n"
            f"- Ước tính tổng số tờ: {est_sheets:,} tờ\n"
            f"- Ước tính thành tiền: {est_amount:,.0f} đ\n\n"
            f"Hệ thống sẽ gửi lệnh in tự động lần lượt từng file.",
            QMessageBox.Yes | QMessageBox.No
        )
        if confirm != QMessageBox.Yes:
            return

        self.btn_batch_print_all.setEnabled(False)
        self.btn_batch_print_all.setText("Đang in hàng loạt...")
        self.btn_print_now.setEnabled(False)

        self.progress_queue.setVisible(True)
        self.progress_queue.setMaximum(len(valid_items))
        self.progress_queue.setValue(0)

        orig_paper = self.cb_orig_paper.currentData() if hasattr(self, 'cb_orig_paper') else "auto"
        fit_to_paper = self.chk_fit_paper.isChecked() if hasattr(self, 'chk_fit_paper') else True
        layout_mode = self.cb_layout_mode.currentData() if hasattr(self, 'cb_layout_mode') else "standard"
        staple = self.cb_staple.currentData() if hasattr(self, 'cb_staple') else 0
        cover_mode = self.cb_cover.currentData() if hasattr(self, 'cb_cover') else 0
        tray = self.cb_tray.currentData() if hasattr(self, 'cb_tray') else "auto"

        sumatra_exe = find_or_extract_sumatra(get_setting("sumatra_path"))
        job_configs = {
            "req_data": req_data,
            "related_classes": self.txt_related_classes.text().strip(),
            "duplex_val": duplex_val,
            "paper": paper,
            "color": color,
            "copies": copies,
            "printer_name": printer_name,
            "note": self.txt_job_note.text().strip(),
            "original_paper": orig_paper,
            "fit_to_paper": fit_to_paper,
            "layout_mode": layout_mode,
            "staple": staple,
            "cover_mode": cover_mode,
            "tray": tray
        }

        self.batch_worker = BatchPrintWorker(valid_items, job_configs, sumatra_exe)
        self.batch_worker.progress_signal.connect(self.on_batch_progress)
        self.batch_worker.item_status_signal.connect(self.on_batch_item_status)
        self.batch_worker.finished_signal.connect(self.on_batch_finished)
        self.batch_worker.start()

    def on_batch_progress(self, current, total, filename):
        self.progress_queue.setValue(current)
        self.status_bar_label.setText(f"Đang in hàng loạt: {current}/{total} - {filename}")

    def on_batch_item_status(self, queue_idx, status_text, color_code):
        if 0 <= queue_idx < self.table_queue.rowCount():
            item = self.table_queue.item(queue_idx, 3)
            if not item:
                item = QTableWidgetItem()
                self.table_queue.setItem(queue_idx, 3, item)
            item.setText(status_text)
            item.setForeground(QColor(color_code))

    def on_batch_finished(self, summary):
        self.btn_batch_print_all.setEnabled(True)
        self.btn_batch_print_all.setText("🚀 IN TẤT CẢ FILE TRONG HÀNG ĐỢI (BATCH)")
        self.btn_print_now.setEnabled(True)
        self.progress_queue.setVisible(False)
        self.status_bar_label.setText(f"Hoàn thành in hàng loạt {summary['success']}/{summary['total']} file.")

        play_alert_sound()

        self.mark_history_and_reports_dirty()
        self.update_recent_requester_buttons()

        QMessageBox.information(
            self, "Hoàn tất in hàng loạt",
            f"Đã hoàn thành in hàng loạt!\n\n"
            f"- Tổng số file: {summary['total']}\n"
            f"- Thành công: {summary['success']} file\n"
            f"- Thất bại: {summary['failed']} file\n"
            f"- Tổng số tờ giấy đã in: {summary['total_sheets']:,} tờ\n"
            f"- Tổng số tiền: {summary['total_amount']:,.0f} đ\n\n"
            f"Toàn bộ bản ghi đã được ghi sổ CSDL và đồng bộ Excel."
        )

    def generate_receipt_for_selected(self):
        """Xuất phiếu thu tiền in ấn đẹp theo quy chuẩn văn bản THPT"""
        selected_rows = self.table_report.selectionModel().selectedRows()
        if not selected_rows:
            QMessageBox.warning(self, "Cảnh báo", "Vui lòng chọn một người trong bảng báo cáo để xuất phiếu thu!")
            return

        row = selected_rows[0].row()
        req_id = int(self.table_report.item(row, 0).text())
        req_name = self.table_report.item(row, 1).text()
        req_type = self.table_report.item(row, 2).text()
        dept = self.table_report.item(row, 3).text()

        jobs = get_jobs_for_requester(req_id, unpaid_only=False, limit=30)
        if not jobs:
            QMessageBox.information(self, "Thông báo", f"Không tìm thấy lượt in nào của {req_name}.")
            return

        storage_dir = get_setting("storage_dir", "D:\\DeDaIn")
        receipt_dir = os.path.join(storage_dir, "PhieuThu")
        os.makedirs(receipt_dir, exist_ok=True)
        date_str = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        safe_name = "".join(c for c in req_name if c.isalnum() or c in " _-").strip()
        receipt_path = os.path.join(receipt_dir, f"PhieuThu_{safe_name}_{date_str}.pdf")

        try:
            from app.services.receipt import generate_receipt_pdf
            generate_receipt_pdf(
                requester_name=req_name,
                requester_type="teacher" if "giáo viên" in req_type.lower() else "class",
                department_or_grade=dept,
                jobs=jobs,
                output_pdf_path=receipt_path
            )

            reply = QMessageBox.question(
                self, "Xuất phiếu thu thành công",
                f"Đã tạo Phiếu xác nhận thanh toán in ấn cho:\n{req_name}\n\nĐường dẫn: {receipt_path}\n\nBạn có muốn mở xem và in ngay phiếu này không?",
                QMessageBox.Yes | QMessageBox.No
            )
            if reply == QMessageBox.Yes:
                os.startfile(receipt_path)
        except Exception as e:
            QMessageBox.critical(self, "Lỗi", f"Không thể tạo phiếu thu: {e}")

    def backup_database_now(self):
        """Sao lưu CSDL SQLite 1 chạm an toàn"""
        from app.services.backup import create_database_backup
        backup_dir = get_setting("backup_dir", os.path.join(get_setting("storage_dir", "D:\\DeDaIn"), "backups"))
        ok, res = create_database_backup(backup_dir)
        if ok:
            QMessageBox.information(
                self, "Sao lưu thành công",
                f"Đã sao lưu toàn bộ dữ liệu CSDL an toàn tới:\n{res}\n\nFile này lưu toàn bộ danh mục giáo viên, 42 lớp, bảng giá và toàn bộ lịch sử in ấn."
            )
        else:
            QMessageBox.critical(self, "Lỗi sao lưu", f"Không thể sao lưu CSDL:\n{res}")

    def restore_database_dialog(self):
        """Khôi phục CSDL từ file sao lưu .bak"""
        backup_file, _ = QFileDialog.getOpenFileName(
            self, "Chọn file sao lưu CSDL cần khôi phục", "", "File sao lưu SQLite (*.bak *.db);;Tất cả file (*.*)"
        )
        if not backup_file:
            return

        confirm = QMessageBox.question(
            self, "Xác nhận khôi phục",
            f"CẢNH BÁO: Thao tác này sẽ ghi đè dữ liệu hiện tại bằng dữ liệu từ file sao lưu:\n{backup_file}\n\nBạn có chắc chắn muốn khôi phục không?",
            QMessageBox.Yes | QMessageBox.No
        )
        if confirm != QMessageBox.Yes:
            return

        from app.services.backup import restore_database_from_backup
        ok, msg = restore_database_from_backup(backup_file)
        if ok:
            QMessageBox.information(self, "Khôi phục thành công", msg)
            self.load_initial_data()
            self.mark_history_and_reports_dirty()
        else:
            QMessageBox.critical(self, "Lỗi khôi phục", msg)

    # ==================== HISTORY & REPORTS ====================
    def load_history_data(self):
        conn = get_connection()
        try:
            cur = conn.cursor()
            kw = self.txt_history_search.text().strip()
            time_filter = self.cb_history_filter.currentText()

            query = """
                SELECT j.id, j.created_at, j.machine_name, r.name, j.related_classes,
                       j.title, j.pages, j.copies, j.sheets, j.amount, j.status, j.paid_status,
                       j.saved_path
                FROM print_jobs j
                LEFT JOIN requesters r ON j.requester_id = r.id
                WHERE 1=1
            """
            params = []
            if time_filter == "Hôm nay":
                query += " AND date(j.created_at) = date('now', 'localtime')"
            elif time_filter == "7 ngày gần nhất":
                query += " AND j.created_at >= date('now', '-7 days', 'localtime')"
            elif time_filter == "Tháng này":
                query += " AND j.created_at >= date('now', 'start of month', 'localtime')"

            if kw:
                query += " AND (j.title LIKE ? OR r.name LIKE ? OR j.printer_name LIKE ?)"
                params.extend([f"%{kw}%", f"%{kw}%", f"%{kw}%"])

            query += " ORDER BY j.id DESC LIMIT 200"
            cur.execute(query, params)
            rows = cur.fetchall()

            self.table_history.setUpdatesEnabled(False)
            self.table_history.clearContents()
            self.table_history.setRowCount(len(rows))
            status_vn = {"printed": "Đã gửi in", "pending": "Chờ", "error": "Lỗi", "cancelled": "Đã hủy"}
            paid_vn = {"unpaid": "Chưa thu", "paid": "Đã thu"}

            for row_idx, r in enumerate(rows):
                self.table_history.setItem(row_idx, 0, QTableWidgetItem(str(r[0])))
                self.table_history.setItem(row_idx, 1, QTableWidgetItem(str(r[1])))
                self.table_history.setItem(row_idx, 2, QTableWidgetItem(str(r[2] or "")))
                self.table_history.setItem(row_idx, 3, QTableWidgetItem(str(r[3] or "Khác")))
                self.table_history.setItem(row_idx, 4, QTableWidgetItem(str(r[4] or "")))
                self.table_history.setItem(row_idx, 5, QTableWidgetItem(str(r[5])))
                self.table_history.setItem(row_idx, 6, QTableWidgetItem(str(r[6])))
                self.table_history.setItem(row_idx, 7, QTableWidgetItem(str(r[7])))
                self.table_history.setItem(row_idx, 8, QTableWidgetItem(str(r[8])))
                self.table_history.setItem(row_idx, 9, QTableWidgetItem(f"{r[9]:,.0f} đ"))
                self.table_history.setItem(row_idx, 10, QTableWidgetItem(status_vn.get(r[10], r[10])))
                self.table_history.setItem(row_idx, 11, QTableWidgetItem(paid_vn.get(r[11], r[11])))
                # Lưu saved_path vào item data
                item_0 = self.table_history.item(row_idx, 0)
                if item_0:
                    item_0.setData(Qt.UserRole, r[12])
            self.table_history.setUpdatesEnabled(True)
        finally:
            conn.close()

    def open_history_file(self):
        selected = self.table_history.selectedItems()
        if not selected:
            return
        row = selected[0].row()
        path = self.table_history.item(row, 0).data(Qt.UserRole)
        if path and os.path.exists(path):
            os.startfile(path)
        else:
            QMessageBox.warning(self, "Thông báo", f"Không tìm thấy file: {path}")

    def open_history_folder(self):
        selected = self.table_history.selectedItems()
        if not selected:
            return
        row = selected[0].row()
        path = self.table_history.item(row, 0).data(Qt.UserRole)
        if path:
            folder = os.path.dirname(path)
            if os.path.exists(folder):
                os.startfile(folder)
            else:
                QMessageBox.warning(self, "Thông báo", f"Thư mục không tồn tại: {folder}")

    def reprint_history_job(self):
        selected = self.table_history.selectedItems()
        if not selected:
            return
        row = selected[0].row()
        job_id = int(self.table_history.item(row, 0).text())
        reply = QMessageBox.question(self, "In lại", f"Bạn có muốn in lại lượt in #{job_id} không?")
        if reply == QMessageBox.Yes:
            # Load path va in lai
            path = self.table_history.item(row, 0).data(Qt.UserRole)
            if path and os.path.exists(path):
                self.add_files_to_queue([path])
                self.tabs.setCurrentIndex(0)

    def cancel_history_job(self):
        selected = self.table_history.selectedItems()
        if not selected:
            return
        row = selected[0].row()
        job_id = int(self.table_history.item(row, 0).text())
        reply = QMessageBox.question(self, "Hủy lượt in", f"Hủy lượt in #{job_id} (giữ lại bản ghi đối chiếu)?")
        if reply == QMessageBox.Yes:
            update_print_job_status(job_id, "cancelled")
            self.load_history_data()
            self.load_report_data()

    def load_report_data(self):
        # 1. Dashboard summary
        summary = get_dashboard_summary()
        self.lbl_dash_today.setText(
            f"Hôm nay: {summary['today_jobs']} lượt | {summary['today_sheets']:,} tờ | {summary['today_amount']:,.0f} đ"
        )
        self.lbl_dash_debt.setText(
            f"Tổng nợ chưa thu: {summary['unpaid_amount']:,.0f} đ ({summary['unpaid_jobs']} lượt chưa thu)"
        )

        # 2. Table report
        time_range = self.cb_report_time.currentData()
        req_reports = get_report_by_requesters(time_range)

        self.table_report.setUpdatesEnabled(False)
        self.table_report.clearContents()
        self.table_report.setRowCount(len(req_reports))
        type_vn = {"teacher": "Giáo viên", "class": "Lớp", "other": "Khác"}

        for idx, r in enumerate(req_reports):
            self.table_report.setItem(idx, 0, QTableWidgetItem(str(r['id'])))
            self.table_report.setItem(idx, 1, QTableWidgetItem(r['name']))
            self.table_report.setItem(idx, 2, QTableWidgetItem(type_vn.get(r['type'], r['type'])))
            self.table_report.setItem(idx, 3, QTableWidgetItem(r.get('department') or ""))
            self.table_report.setItem(idx, 4, QTableWidgetItem(str(r['job_count'])))
            self.table_report.setItem(idx, 5, QTableWidgetItem(f"{r['total_sheets']:,}"))
            self.table_report.setItem(idx, 6, QTableWidgetItem(f"{r['total_amount']:,.0f} đ"))

            debt_item = QTableWidgetItem(f"{r['debt_amount']:,.0f} đ")
            if r['debt_amount'] > 0:
                debt_item.setForeground(QColor("#dc2626"))
                debt_item.setFont(QFont("Segoe UI", 9, QFont.Bold))
            self.table_report.setItem(idx, 7, debt_item)
        self.table_report.setUpdatesEnabled(True)

    def mark_selected_requester_paid(self):
        selected = self.table_report.selectedItems()
        if not selected:
            QMessageBox.warning(self, "Thông báo", "Vui lòng chọn một người trong bảng!")
            return
        row = selected[0].row()
        req_id = int(self.table_report.item(row, 0).text())
        name = self.table_report.item(row, 1).text()

        reply = QMessageBox.question(
            self, "Xác nhận thu tiền",
            f"Bạn có chắc muốn đánh dấu ĐÃ THU TIỀN cho toàn bộ các lượt in chưa thu của '{name}' không?",
            QMessageBox.Yes | QMessageBox.No
        )
        if reply == QMessageBox.Yes:
            mark_jobs_as_paid(requester_id=req_id)
            QMessageBox.information(self, "Thành công", f"Đã đánh dấu thu tiền thành công cho '{name}'.")
            self.load_report_data()
            self.load_history_data()

    def export_excel_now(self):
        ok, msg = export_full_excel()
        if ok:
            QMessageBox.information(self, "Xuất Excel", msg)
        else:
            QMessageBox.critical(self, "Lỗi xuất Excel", msg)

    # ==================== CLOUD SYNC & SETTINGS ====================
    def browse_cloud_folder(self):
        f = QFileDialog.getExistingDirectory(self, "Chọn thư mục Google Drive / OneDrive đồng bộ 2 máy")
        if f:
            self.txt_cloud_folder.setText(f)

    def save_cloud_folder_setting(self):
        from app.services.cloud_sync import set_cloud_sync_folder
        f = self.txt_cloud_folder.text().strip()
        set_cloud_sync_folder(f)
        QMessageBox.information(self, "Thành công", "Đã lưu đường dẫn thư mục đồng bộ đám mây!")

    def execute_cloud_sync(self):
        from app.services.cloud_sync import sync_both_ways
        f = self.txt_cloud_folder.text().strip()
        self.txt_sync_log.append(f"\n[{datetime.datetime.now().strftime('%H:%M:%S')}] Bắt đầu đồng bộ 2 chiều...")
        ok, msg = sync_both_ways(f)
        self.txt_sync_log.append(msg)
        if ok:
            QMessageBox.information(self, "Đồng bộ đám mây", "Đồng bộ 2 chiều thành công!")
            self.mark_history_and_reports_dirty()
        else:
            QMessageBox.warning(self, "Đồng bộ", msg)

    def save_general_settings(self):
        set_setting("storage_dir", self.txt_cfg_storage.text().strip())
        set_setting("excel_path", self.txt_cfg_excel.text().strip())
        set_setting("pricing_unit", self.cb_cfg_unit.currentData())
        QMessageBox.information(self, "Thành công", "Đã lưu cài đặt hệ thống!")

    def add_new_teacher(self):
        name = self.txt_new_gv_name.text().strip()
        dept = self.txt_new_gv_dept.text().strip()
        if not name:
            QMessageBox.warning(self, "Thông báo", "Vui lòng nhập họ tên giáo viên!")
            return
        add_requester(name=name, req_type="teacher", department=dept)
        QMessageBox.information(self, "Thành công", f"Đã thêm giáo viên '{name}' vào danh mục!")
        self.txt_new_gv_name.clear()
        self.txt_new_gv_dept.clear()
        self.load_requesters_dropdown()
