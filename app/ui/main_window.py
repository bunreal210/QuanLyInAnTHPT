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
    parse_page_ranges, parse_page_ranges_strict, extract_pages_to_new_pdf,
    build_temp_pdf_path, WordBatchConverter, ExcelBatchConverter
)
from app.services.booklet import (
    create_booklet_pdf, create_2up_pdf, scale_pdf_to_target_paper,
    split_cover_and_body_pdf, detect_pdf_paper_size
)
from app.services.printer import (
    list_windows_printers, build_sumatra_print_settings, execute_sumatra_print,
    get_printer_tray_code, apply_devmode_settings, find_or_extract_sumatra,
    print_pdf_document, show_native_windows_print_dialog
)
from app.services.win_driver import (
    get_printer_capabilities, get_default_devmode_bytes, parse_devmode_bytes,
    update_devmode_bytes, open_driver_preferences_modal, open_printer_queue,
    open_printer_device_settings, has_custom_driver_extra, format_driver_summary,
    serialize_devmode, deserialize_devmode, invalidate_caps_cache
)
from app.ui.print_config_dialog import PrintConfigDialog
from app.services.storage import organize_and_save_files, get_storage_base_dir
from app.services.pricing import calculate_print_cost
from app.services.paper_stats import format_sheet_breakdown_short, resolve_job_paper_breakdown
from app.services.excel_sync import export_full_excel, append_job_to_excel, append_job_to_excel_async
from app.services.reports import (
    get_dashboard_summary, get_report_by_requesters, mark_jobs_as_paid,
    get_jobs_for_requester
)
from app.db.connection import get_machine_name, get_connection
from app.db.models import (
    get_requesters, search_requesters, get_recent_requester_ids, get_cached_requesters,
    get_printers, get_printer_by_windows_name, get_presets, get_setting, set_setting,
    create_print_job, update_print_job_status, get_print_job_by_id,
    add_requester, delete_requester, update_class_student_count, normalize_paper_name,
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
                        out_pdf = build_temp_pdf_path(p)
                        ok = word_converter.convert(p, out_pdf)
                        pdf_path = out_pdf if ok else ""
                        err = "" if ok else "Không thể chuyển đổi Word sang PDF."
                    elif ext in [".xls", ".xlsx"] and excel_converter and excel_converter.excel:
                        out_pdf = build_temp_pdf_path(p)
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
        total_sheets_a3 = 0
        total_sheets_a4_reg = 0
        total_sheets_a4_cov = 0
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
                paper_code = item_cfg.get('paper_code', self.job_configs.get('paper_code', 0))
                color = item_cfg.get('color', self.job_configs['color'])
                copies = item_cfg.get('copies', self.job_configs['copies'])
                collate = bool(item_cfg.get('collate', self.job_configs.get('collate', True)))
                layout_mode = item_cfg.get('layout_mode', self.job_configs.get('layout_mode', 'standard'))
                is_booklet = (duplex_val == 3 or layout_mode == 'booklet')
                is_2up = (layout_mode == '2up')
                staple_val = item_cfg.get('staple', self.job_configs.get('staple', 0))
                cover_val = item_cfg.get('cover_mode', self.job_configs.get('cover_mode', 0))
                tray_val = item_cfg.get('tray', self.job_configs.get('tray', 'auto'))
                tray_code = item_cfg.get('tray_code', self.job_configs.get('tray_code', 0))
                cover_tray_code = item_cfg.get('cover_tray_code', self.job_configs.get('cover_tray_code', 0))
                media_type = item_cfg.get('media_type', self.job_configs.get('media_type', 0))
                media_type_label = item_cfg.get('media_type_text', self.job_configs.get('media_type_text', ''))
                if not media_type_label and isinstance(media_type, str):
                    media_type_label = media_type
                resolution_dpi = item_cfg.get('resolution_dpi', self.job_configs.get('resolution_dpi', 0))
                orientation = item_cfg.get('orientation', self.job_configs.get('orientation', 'auto'))
                scale_mode = item_cfg.get('scale_mode', self.job_configs.get('scale_mode', 'fit'))
                scale_percent = item_cfg.get('scale_percent', self.job_configs.get('scale_percent', 100))
                fit_paper = item_cfg.get('fit_to_paper', self.job_configs.get('fit_to_paper', True))
                orig_paper = item_cfg.get('orig_paper', self.job_configs.get('original_paper', 'auto'))
                printer_name = self.job_configs['printer_name']
                printer_id = self.job_configs.get('printer_id')
                print_engine = item_cfg.get('print_engine', self.job_configs.get('print_engine', 'gdi'))
                render_dpi = self.job_configs.get('render_dpi', 300)
                devmode_bytes = item_cfg.get('devmode_bytes') or self.job_configs.get('devmode_bytes')
                driver_summary = item_cfg.get('driver_summary') or self.job_configs.get('driver_summary', '')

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
                            scaled_pdf = os.path.splitext(ready_pdf)[0] + f"_{normalize_paper_name(paper).lower()}.pdf"
                            scale_pdf_to_target_paper(ready_pdf, scaled_pdf, target_paper=paper, orientation=orientation)
                            ready_pdf = scaled_pdf
                        except Exception:
                            pass
                    duplex_for_printer = duplex_val

                cost_info = calculate_print_cost(
                    pages_count=item.get("pages", 1),
                    copies=copies,
                    printer_id=printer_id,
                    paper=paper,
                    duplex=duplex_val,
                    color=color,
                    is_booklet=is_booklet,
                    nup=2 if is_2up else 1,
                    cover_mode=cover_val,
                    media_type=media_type_label
                )

                is_free = 1 if self.job_configs.get('is_free') else 0
                final_amount = 0.0 if is_free else cost_info['amount']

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
                    "sheets_a3": cost_info['sheets_a3'],
                    "sheets_a4_regular": cost_info['sheets_a4_regular'],
                    "sheets_a4_cover": cost_info['sheets_a4_cover'],
                    "printer_id": printer_id,
                    "printer_name": printer_name,
                    "paper": normalize_paper_name(paper),
                    "duplex": duplex_val,
                    "color": color,
                    "unit_price": cost_info['unit_price'],
                    "amount": final_amount,
                    "amount_override": None,
                    "is_free": is_free,
                    "override_reason": self.job_configs.get('override_reason', ''),
                    "saved_path": saved_orig,
                    "pdf_path": saved_pdf,
                    "status": "pending",
                    "paid_status": "paid" if is_free else "unpaid",
                    "note": self.job_configs.get('note', ''),
                    "original_paper": orig_paper,
                    "layout_mode": layout_mode,
                    "staple": staple_val,
                    "cover_mode": cover_val,
                    "tray": str(tray_val),
                    "media_type": str(media_type_label or media_type or ''),
                    "resolution_dpi": int(resolution_dpi or 0),
                    "orientation": orientation,
                    "collate_copies": 1 if collate else 0,
                    "scale_mode": scale_mode,
                    "print_engine": print_engine,
                    "driver_summary": driver_summary,
                }
                job_id = create_print_job(job_data)

                res = print_pdf_document(
                    printer_name=printer_name,
                    pdf_path=ready_pdf,
                    engine=print_engine,
                    devmode_bytes=devmode_bytes,
                    paper=paper,
                    paper_code=paper_code,
                    duplex=duplex_for_printer,
                    color=color,
                    copies=copies,
                    collate=collate,
                    tray=tray_val,
                    tray_code=tray_code,
                    cover_mode=cover_val,
                    cover_tray_code=cover_tray_code,
                    media_type=media_type,
                    resolution_dpi=resolution_dpi,
                    orientation=orientation,
                    scale_mode=scale_mode,
                    scale_percent=scale_percent,
                    render_dpi=render_dpi,
                    doc_title=item['file_name'],
                    sumatra_exe=self.sumatra_exe,
                    is_cancelled=lambda: self._cancelled,
                )

                if res.get("success"):
                    update_print_job_status(job_id, "printed")
                    success_count += 1
                    total_sheets += cost_info['total_sheets']
                    total_sheets_a3 += cost_info['sheets_a3']
                    total_sheets_a4_reg += cost_info['sheets_a4_regular']
                    total_sheets_a4_cov += cost_info['sheets_a4_cover']
                    total_amount += final_amount
                    self.item_status_signal.emit(queue_idx, "✔️ Đã in", "#16a34a")
                elif res.get("cancelled"):
                    update_print_job_status(job_id, "cancelled", "Người dùng đã hủy lô in")
                    self.item_status_signal.emit(queue_idx, "⏹ Đã hủy", "#64748b")
                    break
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
            "total_sheets_a3": total_sheets_a3,
            "total_sheets_a4_regular": total_sheets_a4_reg,
            "total_sheets_a4_cover": total_sheets_a4_cov,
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
        self.setEditTriggers(QAbstractItemView.NoEditTriggers)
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

    def __init__(self, job_data, print_params, sumatra_exe="", print_mode="silent"):
        super().__init__()
        self.job_data = job_data
        self.print_params = print_params
        self.sumatra_exe = sumatra_exe
        self.print_mode = print_mode

    def run(self):
        p = self.print_params
        res = print_pdf_document(
            printer_name=p["printer_name"],
            pdf_path=p["pdf_path"],
            engine=p.get("engine", "gdi"),
            devmode_bytes=p.get("devmode_bytes"),
            paper=p.get("paper", "A4"),
            paper_code=p.get("paper_code", 0),
            duplex=p.get("duplex", 1),
            color=p.get("color", 0),
            copies=p.get("copies", 1),
            collate=p.get("collate", True),
            tray=p.get("tray", "auto"),
            tray_code=p.get("tray_code", 0),
            cover_mode=p.get("cover_mode", 0),
            cover_tray_code=p.get("cover_tray_code", 0),
            media_type=p.get("media_type", 0),
            resolution_dpi=p.get("resolution_dpi", 0),
            orientation=p.get("orientation", "auto"),
            scale_mode=p.get("scale_mode", "fit"),
            scale_percent=p.get("scale_percent", 100),
            render_dpi=p.get("render_dpi", 300),
            doc_title=self.job_data.get("title", "QuanLyInAn"),
            sumatra_exe=self.sumatra_exe,
        )
        self.finished_signal.emit({
            "job_id": self.job_data.get("job_id"),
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

        self.current_queue = []  # Danh sach cac file trong hang doi
        self.selected_file_index = -1
        self.current_preview_page = 1
        self.total_preview_pages = 1
        self.current_pdf_for_preview = None
        self.preview_cache = {}  # Cache thumbnail: (pdf_path, page, zoom) -> QPixmap
        self.zoom_factor = 1.0

        # Trang thai Driver may in Windows (full DEVMODE + capabilities)
        self.current_driver_caps = {}
        self.current_devmode_bytes = None
        self.current_printer_for_devmode = ""
        self.current_scale_percent = 100
        self.current_cover_tray_code = 0
        self.current_print_engine = get_setting("print_engine", "gdi")
        self.pending_convert_files = []
        self.convert_worker = None
        self.worker = None
        self.batch_worker = None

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
        self.btn_delete_preset_left = QPushButton("🗑️")
        self.btn_delete_preset_left.setFixedWidth(34)
        self.btn_delete_preset_left.setToolTip("Xóa mẫu cấu hình đang chọn")
        self.btn_delete_preset_left.setStyleSheet(
            "QPushButton { background-color: #fee2e2; color: #b91c1c; font-weight: bold; padding: 3px; border-radius: 4px; }"
            "QPushButton:hover { background-color: #fecaca; }"
        )
        self.btn_delete_preset_left.clicked.connect(self.delete_selected_preset_from_combo)
        preset_h1.addWidget(self.btn_delete_preset_left)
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

        # Nút in toàn bộ hàng đợi + Hủy lô
        batch_btn_row = QHBoxLayout()
        self.btn_batch_print_all = QPushButton("🚀 IN TẤT CẢ FILE TRONG HÀNG ĐỢI (BATCH)")
        self.btn_batch_print_all.setFixedHeight(40)
        self.btn_batch_print_all.setStyleSheet("""
            QPushButton { background-color: #ea580c; color: white; font-weight: bold; font-size: 10.5pt; border-radius: 6px; }
            QPushButton:hover { background-color: #c2410c; }
        """)
        self.btn_batch_print_all.clicked.connect(self.execute_batch_print_all)
        batch_btn_row.addWidget(self.btn_batch_print_all, 1)

        self.btn_cancel_batch = QPushButton("⏹ Hủy")
        self.btn_cancel_batch.setFixedHeight(40)
        self.btn_cancel_batch.setStyleSheet("background-color: #dc2626; color: white; font-weight: bold; border-radius: 6px; padding: 0 12px;")
        self.btn_cancel_batch.setVisible(False)
        self.btn_cancel_batch.clicked.connect(self.cancel_batch_print)
        batch_btn_row.addWidget(self.btn_cancel_batch)
        left_layout.addLayout(batch_btn_row)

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

        # Thanh chọn nhanh Mẫu cấu hình 1-chạm (động từ CSDL - hỗ trợ thêm/xóa)
        qp_box = QGroupBox("🎯 Chọn nhanh cấu hình mẫu (1-chạm)")
        qp_box.setStyleSheet("QGroupBox { font-size: 8.5pt; color: #047857; font-weight: bold; }")
        qp_outer_layout = QVBoxLayout(qp_box)
        qp_outer_layout.setContentsMargins(6, 6, 6, 6)
        qp_outer_layout.setSpacing(6)

        qp_header = QHBoxLayout()
        lbl_qp_hint = QLabel("Bấm mẫu để áp dụng nhanh • Bấm ✕ để xóa mẫu")
        lbl_qp_hint.setStyleSheet("color: #64748b; font-size: 8pt; font-weight: normal;")
        qp_header.addWidget(lbl_qp_hint, 1)

        self.btn_add_quick_preset = QPushButton("➕ Thêm mẫu nhanh")
        self.btn_add_quick_preset.setStyleSheet(
            "QPushButton { background-color: #0d9488; color: white; font-weight: bold; "
            "padding: 3px 8px; border-radius: 4px; font-size: 8.5pt; }"
            "QPushButton:hover { background-color: #0f766e; }"
        )
        self.btn_add_quick_preset.setToolTip("Lưu cấu hình in đang thiết lập thành một mẫu nhanh mới")
        self.btn_add_quick_preset.clicked.connect(self.save_current_as_preset_dialog)
        qp_header.addWidget(self.btn_add_quick_preset)
        qp_outer_layout.addLayout(qp_header)

        self.qp_grid_layout = QGridLayout()
        self.qp_grid_layout.setContentsMargins(0, 0, 0, 0)
        self.qp_grid_layout.setSpacing(5)
        qp_outer_layout.addLayout(self.qp_grid_layout)
        self.quick_preset_widgets = []

        print_vbox.addWidget(qp_box)

        print_grid = QGridLayout()
        print_grid.setSpacing(6)

        # Hang 0: May in + Nut Driver Windows + Lam moi + Hang doi
        print_grid.addWidget(QLabel("Máy in:"), 0, 0)
        printer_h_layout = QHBoxLayout()
        self.cb_printers = QComboBox()
        self.cb_printers.currentIndexChanged.connect(self.on_printer_changed)
        printer_h_layout.addWidget(self.cb_printers, 1)

        self.btn_refresh_printers = QPushButton("🔄")
        self.btn_refresh_printers.setFixedWidth(34)
        self.btn_refresh_printers.setToolTip("Quét lại danh sách máy in & trạng thái Driver từ Windows")
        self.btn_refresh_printers.clicked.connect(self.refresh_printers_dropdown)
        printer_h_layout.addWidget(self.btn_refresh_printers)

        self.btn_driver_prefs = QPushButton("🔧 Driver Windows...")
        self.btn_driver_prefs.setStyleSheet("""
            QPushButton {
                background-color: #7c3aed;
                color: white;
                font-weight: bold;
                padding: 6px 10px;
                border-radius: 4px;
            }
            QPushButton:hover { background-color: #6d28d9; }
        """)
        self.btn_driver_prefs.setToolTip("Mở hộp thoại Printing Preferences CHÍNH CHỦ của Driver Windows (chỉnh Dập ghim, Đục lỗ, Khay giấy, Finisher...)")
        self.btn_driver_prefs.clicked.connect(self.open_native_driver_preferences_from_main)
        printer_h_layout.addWidget(self.btn_driver_prefs)

        self.btn_printer_queue = QPushButton("📋")
        self.btn_printer_queue.setFixedWidth(34)
        self.btn_printer_queue.setToolTip("Mở hàng đợi lệnh in của Windows cho máy in này")
        self.btn_printer_queue.clicked.connect(lambda: open_printer_queue(self.get_selected_printer_name()))
        printer_h_layout.addWidget(self.btn_printer_queue)

        self.btn_printer_properties = QPushButton("⚙️ Cấu hình...")
        self.btn_printer_properties.setStyleSheet("""
            QPushButton {
                background-color: #0284c7;
                color: white;
                font-weight: bold;
                padding: 6px 10px;
                border-radius: 4px;
            }
            QPushButton:hover { background-color: #0369a1; }
        """)
        self.btn_printer_properties.setToolTip("Mở bảng thiết lập cấu hình in chi tiết & Quản lý Mẫu (Presets)")
        self.btn_printer_properties.clicked.connect(self.open_print_config_dialog)
        printer_h_layout.addWidget(self.btn_printer_properties)
        print_grid.addLayout(printer_h_layout, 0, 1)

        # Hang 1: Trang thai Driver & Phan cung thuc te
        self.lbl_driver_status = QLabel("⏳ Đang đọc thông số Driver máy in Windows...")
        self.lbl_driver_status.setStyleSheet(
            "background-color: #f1f5f9; border: 1px solid #cbd5e1; padding: 4px 8px; "
            "border-radius: 4px; color: #334155; font-size: 8.5pt;"
        )
        self.lbl_driver_status.setWordWrap(True)
        print_grid.addWidget(self.lbl_driver_status, 1, 0, 1, 2)

        # Hang 2: Kho in (Kho file goc & Kho giay Driver dich)
        print_grid.addWidget(QLabel("Khổ in (Gốc → Ra):"), 2, 0)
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
        for code, pname in [(9, "A4"), (8, "A3"), (11, "A5"), (1, "Letter")]:
            self.cb_paper.addItem(pname, {"code": code, "canonical": pname, "name": pname})
        self.cb_paper.currentIndexChanged.connect(self.on_config_changed)
        paper_box.addWidget(self.cb_paper, 1)

        self.chk_fit_paper = QCheckBox("Vừa khổ (Fit)")
        self.chk_fit_paper.setChecked(True)
        self.chk_fit_paper.toggled.connect(self.on_fit_checkbox_toggled)
        paper_box.addWidget(self.chk_fit_paper)
        print_grid.addLayout(paper_box, 2, 1)

        # Hang 3: Mau sac & Mat in
        print_grid.addWidget(QLabel("Màu sắc & Mặt in:"), 3, 0)
        color_dup_box = QHBoxLayout()
        self.cb_color = QComboBox()
        self.cb_color.addItem("⚫ Đen trắng (Monochrome)", 0)
        self.cb_color.addItem("🎨 In màu (Color)", 1)
        self.cb_color.currentIndexChanged.connect(self.on_config_changed)
        color_dup_box.addWidget(self.cb_color, 1)

        self.cb_duplex = QComboBox()
        self.cb_duplex.addItem("📄 2 mặt - Lật cạnh dài", 1)
        self.cb_duplex.addItem("📄 1 mặt (Đơn)", 0)
        self.cb_duplex.addItem("📄 2 mặt - Lật cạnh ngắn", 2)
        self.cb_duplex.currentIndexChanged.connect(self.on_config_changed)
        color_dup_box.addWidget(self.cb_duplex, 1)
        print_grid.addLayout(color_dup_box, 3, 1)

        # Hang 4: Bo cuc & Ghim
        print_grid.addWidget(QLabel("Bố cục & Ghim:"), 4, 0)
        lay_staple_box = QHBoxLayout()
        self.cb_layout_mode = QComboBox()
        self.cb_layout_mode.addItem("📄 Chuẩn (1 trang / mặt)", "standard")
        self.cb_layout_mode.addItem("📑 2 trang / mặt (2-Up)", "2up")
        self.cb_layout_mode.addItem("📖 Sách Booklet (Gập đôi)", "booklet")
        self.cb_layout_mode.currentIndexChanged.connect(self.on_layout_mode_changed)
        lay_staple_box.addWidget(self.cb_layout_mode, 1)

        self.cb_staple = QComboBox()
        self.cb_staple.addItem("❌ Không ghim (theo Driver)", 0)
        self.cb_staple.addItem("📌 1 ghim góc trái", 1)
        self.cb_staple.addItem("📌 2 ghim mép gáy", 2)
        self.cb_staple.addItem("📖 Ghim giữa Booklet", 3)
        self.cb_staple.currentIndexChanged.connect(self.on_config_changed)
        lay_staple_box.addWidget(self.cb_staple, 1)
        print_grid.addLayout(lay_staple_box, 4, 1)

        # Hang 5: Khay giay Driver & In bia
        print_grid.addWidget(QLabel("Khay giấy & In bìa:"), 5, 0)
        tray_cov_box = QHBoxLayout()
        self.cb_tray = QComboBox()
        self.cb_tray.addItem("🔄 Tự động (Auto Tray)", {"code": 0, "key": "auto"})
        self.cb_tray.currentIndexChanged.connect(self.on_config_changed)
        tray_cov_box.addWidget(self.cb_tray, 1)

        self.cb_cover = QComboBox()
        self.cb_cover.addItem("❌ Không in bìa (Giấy thường)", 0)
        self.cb_cover.addItem("🎨 Bìa trước (Khay 2 - A4 bìa) + Ruột thường", 1)
        self.cb_cover.addItem("🎨 Bìa trước & sau (Khay 2 - A4 bìa) + Ruột thường", 2)
        self.cb_cover.addItem("📄 Toàn bộ là giấy bìa (Khay 2 - A4 bìa)", 3)
        self.cb_cover.currentIndexChanged.connect(self.on_config_changed)
        tray_cov_box.addWidget(self.cb_cover, 1)
        print_grid.addLayout(tray_cov_box, 5, 1)

        # Hang 6: Thong so Driver sau (Chat lieu giay & DPI)
        print_grid.addWidget(QLabel("Chất liệu & DPI Driver:"), 6, 0)
        media_dpi_box = QHBoxLayout()
        self.cb_media_type = QComboBox()
        self.cb_media_type.addItem("📄 Chất liệu: Mặc định Driver", 0)
        self.cb_media_type.currentIndexChanged.connect(self.on_config_changed)
        media_dpi_box.addWidget(self.cb_media_type, 1)

        self.cb_dpi = QComboBox()
        self.cb_dpi.addItem("⚙️ DPI: Mặc định Driver", 0)
        self.cb_dpi.currentIndexChanged.connect(self.on_config_changed)
        media_dpi_box.addWidget(self.cb_dpi, 1)
        print_grid.addLayout(media_dpi_box, 6, 1)

        # Hang 7: Huong giay, Ty le co gian & Chia tap (Collate)
        print_grid.addWidget(QLabel("Hướng, Tỷ lệ & Chia tập:"), 7, 0)
        orient_box = QHBoxLayout()
        self.cb_orientation = QComboBox()
        self.cb_orientation.addItem("Hướng: Tự động", "auto")
        self.cb_orientation.addItem("Dọc (Portrait)", "portrait")
        self.cb_orientation.addItem("Ngang (Landscape)", "landscape")
        self.cb_orientation.currentIndexChanged.connect(self.on_config_changed)
        orient_box.addWidget(self.cb_orientation, 1)

        self.cb_scale_mode = QComboBox()
        self.cb_scale_mode.addItem("Vừa trang (Fit)", "fit")
        self.cb_scale_mode.addItem("Chỉ thu nhỏ (Shrink)", "shrink")
        self.cb_scale_mode.addItem("100% (Actual)", "actual")
        self.cb_scale_mode.addItem("Tùy chỉnh %", "custom")
        self.cb_scale_mode.currentIndexChanged.connect(self.on_scale_mode_changed)
        orient_box.addWidget(self.cb_scale_mode, 1)

        self.chk_collate = QCheckBox("Chia bộ")
        self.chk_collate.setChecked(True)
        self.chk_collate.setToolTip("In trọn bộ 1-2-3 rồi mới sang bộ tiếp theo (Collate)")
        self.chk_collate.toggled.connect(self.on_config_changed)
        orient_box.addWidget(self.chk_collate)
        print_grid.addLayout(orient_box, 7, 1)

        # Hang 8: So ban in (Copies) & Khoang trang
        print_grid.addWidget(QLabel("Số bản & Khoảng trang:"), 8, 0)
        copies_range_box = QHBoxLayout()
        self.sp_copies = QSpinBox()
        self.sp_copies.setRange(1, 2000)
        self.sp_copies.setValue(1)
        self.sp_copies.valueChanged.connect(self.recalculate_cost)
        copies_range_box.addWidget(self.sp_copies, 1)

        copies_range_box.addWidget(QLabel("Trang:"))
        self.txt_page_range = QLineEdit()
        self.txt_page_range.setPlaceholderText("Trống = in hết (vd: 1-3, 5)")
        self.txt_page_range.textChanged.connect(self.recalculate_cost)
        copies_range_box.addWidget(self.txt_page_range, 2)
        print_grid.addLayout(copies_range_box, 8, 1)

        self.lbl_range_error = QLabel("")
        self.lbl_range_error.setStyleSheet("color: #dc2626; font-size: 8.5pt; font-weight: bold;")
        self.lbl_range_error.setVisible(False)
        print_grid.addWidget(self.lbl_range_error, 9, 1)

        # Hang 10: Ghi chu luot in
        print_grid.addWidget(QLabel("Ghi chú:"), 10, 0)
        self.txt_job_note = QLineEdit()
        self.txt_job_note.setPlaceholderText("Vd: Đề khảo sát chung, tài liệu ôn thi...")
        print_grid.addWidget(self.txt_job_note, 10, 1)

        # Hang 11: Tom tat cau hinh
        self.lbl_config_summary = QLabel("🏷️ Cấu hình: A4 → A4 | 2 mặt lật dài | Đen trắng | Bố cục: Chuẩn")
        self.lbl_config_summary.setStyleSheet("background-color: #f8fafc; border: 1px solid #cbd5e1; padding: 6px 10px; border-radius: 4px; color: #1e3a8a; font-weight: bold; font-size: 8.5pt;")
        self.lbl_config_summary.setWordWrap(True)
        print_grid.addWidget(self.lbl_config_summary, 11, 0, 1, 2)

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
        self.btn_print_now = QPushButton("🖨️ IN NGAY (THEO DRIVER & CẤU HÌNH)")
        self.btn_print_now.setFixedHeight(48)
        self.btn_print_now.setStyleSheet("""
            QPushButton { background-color: #059669; color: white; font-size: 11.5pt; font-weight: bold; border-radius: 6px; }
            QPushButton:hover { background-color: #047857; }
        """)
        self.btn_print_now.clicked.connect(self.execute_current_print)
        right_layout.addWidget(self.btn_print_now)

        self.btn_print_windows_dialog = QPushButton("🪟 IN QUA HỘP THOẠI WINDOWS (CTRL+P GỐC)...")
        self.btn_print_windows_dialog.setFixedHeight(38)
        self.btn_print_windows_dialog.setStyleSheet("""
            QPushButton { background-color: #4f46e5; color: white; font-size: 10pt; font-weight: bold; border-radius: 6px; }
            QPushButton:hover { background-color: #4338ca; }
        """)
        self.btn_print_windows_dialog.setToolTip("Mở hộp thoại in chuẩn của Windows (chọn máy in, khoảng trang, Preferences) rồi in bằng GDI và tự động đồng bộ chi phí")
        self.btn_print_windows_dialog.clicked.connect(self.execute_windows_native_print)
        right_layout.addWidget(self.btn_print_windows_dialog)

        self.btn_open_config_right = QPushButton("⚙️ THIẾT LẬP CẤU HÌNH IN (PREFERENCES)...")
        self.btn_open_config_right.setFixedHeight(36)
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

        # Thanh tổng kết số tờ theo loại giấy theo bộ lọc hiện tại
        self.lbl_history_summary = QLabel(
            "📊 Tổng hợp theo bộ lọc (0 lượt hợp lệ): Tổng 0 tờ  |  📄 A3: 0 tờ  |  📃 A4 thường: 0 tờ  |  🎨 A4 bìa: 0 tờ  |  💰 0 đ"
        )
        self.lbl_history_summary.setStyleSheet(
            "background-color: #f0f9ff; color: #0c4a6e; font-size: 9.5pt; font-weight: bold; "
            "padding: 8px 12px; border-radius: 6px; border: 1px solid #bae6fd;"
        )
        self.lbl_history_summary.setWordWrap(True)
        layout.addWidget(self.lbl_history_summary)

        # Bảng dữ liệu
        self.table_history = QTableWidget()
        self.table_history.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table_history.setSelectionMode(QAbstractItemView.SingleSelection)
        self.table_history.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table_history.setColumnCount(15)
        self.table_history.setMinimumHeight(260)
        self.table_history.verticalHeader().setDefaultSectionSize(32)
        self.table_history.setAlternatingRowColors(True)
        self.table_history.setHorizontalHeaderLabels([
            "Mã", "Ngày giờ", "Máy tính", "Người in", "Lớp", "Tên tài liệu",
            "Trang", "Bản", "Tờ A3", "Tờ A4 thường", "Tờ A4 bìa", "Tổng tờ",
            "Thành tiền", "Trạng thái", "Thanh toán"
        ])
        self.table_history.horizontalHeader().setSectionResizeMode(5, QHeaderView.Stretch)
        for col_i in (0, 6, 7, 8, 9, 10, 11):
            self.table_history.horizontalHeader().setSectionResizeMode(col_i, QHeaderView.ResizeToContents)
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
        self.lbl_dash_today = QLabel("Hôm nay: 0 lượt | 0 tờ (A3: 0 • A4 thường: 0 • A4 bìa: 0) | 0 đ")
        self.lbl_dash_today.setStyleSheet("background-color: #ecfdf5; color: #065f46; font-size: 10.5pt; font-weight: bold; padding: 12px; border-radius: 6px; border: 1px solid #a7f3d0;")
        self.lbl_dash_today.setWordWrap(True)
        self.lbl_dash_debt = QLabel("Tổng nợ chưa thu: 0 đ")
        self.lbl_dash_debt.setStyleSheet("background-color: #fef2f2; color: #991b1b; font-size: 10.5pt; font-weight: bold; padding: 12px; border-radius: 6px; border: 1px solid #fecaca;")
        dash_box.addWidget(self.lbl_dash_today, 2)
        dash_box.addWidget(self.lbl_dash_debt, 1)
        layout.addLayout(dash_box)

        # Bộ lọc báo cáo
        filter_layout = QHBoxLayout()
        filter_layout.addWidget(QLabel("Khoảng thời gian báo cáo:"))
        self.cb_report_time = QComboBox()
        self.cb_report_time.addItem("Tháng này", "month")
        self.cb_report_time.addItem("Hôm nay", "today")
        self.cb_report_time.addItem("7 ngày gần đây", "week")
        self.cb_report_time.addItem("Toàn bộ", "all")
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

        # Thanh tổng kết giấy in của kỳ báo cáo hiện tại
        self.lbl_report_paper_summary = QLabel(
            "📊 Tổng hợp kỳ báo cáo (0 lượt): Tổng 0 tờ  |  📄 A3: 0 tờ  |  📃 A4 thường: 0 tờ  |  🎨 A4 bìa: 0 tờ  |  💰 0 đ"
        )
        self.lbl_report_paper_summary.setStyleSheet(
            "background-color: #eff6ff; color: #1e3a8a; font-size: 9.5pt; font-weight: bold; "
            "padding: 8px 12px; border-radius: 6px; border: 1px solid #bfdbfe;"
        )
        self.lbl_report_paper_summary.setWordWrap(True)
        layout.addWidget(self.lbl_report_paper_summary)

        # Bảng tổng hợp theo giáo viên & lớp
        self.table_report = QTableWidget()
        self.table_report.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table_report.setSelectionMode(QAbstractItemView.SingleSelection)
        self.table_report.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table_report.setColumnCount(11)
        self.table_report.setMinimumHeight(260)
        self.table_report.verticalHeader().setDefaultSectionSize(32)
        self.table_report.setAlternatingRowColors(True)
        self.table_report.setHorizontalHeaderLabels([
            "Mã", "Họ và tên / Lớp", "Loại", "Tổ / Khối", "Số lượt in",
            "Tờ A3", "Tờ A4 thường", "Tờ A4 bìa", "Tổng số tờ", "Tổng tiền", "Còn nợ (đ)"
        ])
        self.table_report.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        for col_i in (0, 4, 5, 6, 7, 8):
            self.table_report.horizontalHeader().setSectionResizeMode(col_i, QHeaderView.ResizeToContents)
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
        self.table_prices.setEditTriggers(QAbstractItemView.NoEditTriggers)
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

        # --- PHẦN 1: CẤU HÌNH HỆ THỐNG & ĐỘNG CƠ IN ---
        grp_sys = QGroupBox("1. Thư mục lưu trữ, File Excel & Động cơ Driver in ấn")
        sys_grid = QGridLayout(grp_sys)
        sys_grid.setContentsMargins(16, 22, 16, 16)
        sys_grid.setSpacing(12)

        sys_grid.addWidget(QLabel("Thư mục lưu trữ bản sao đề in (DeDaIn):"), 0, 0)
        self.txt_cfg_storage = QLineEdit(get_setting("storage_dir", "D:\\DeDaIn"))
        sys_grid.addWidget(self.txt_cfg_storage, 0, 1)
        btn_browse_storage = QPushButton("Chọn thư mục...")
        btn_browse_storage.clicked.connect(self.browse_storage_folder)
        sys_grid.addWidget(btn_browse_storage, 0, 2)

        sys_grid.addWidget(QLabel("Đường dẫn file Excel tổng hợp:"), 1, 0)
        self.txt_cfg_excel = QLineEdit(get_setting("excel_path", "D:\\DeDaIn\\TongHopInAn.xlsx"))
        sys_grid.addWidget(self.txt_cfg_excel, 1, 1)
        btn_browse_excel = QPushButton("Chọn file...")
        btn_browse_excel.clicked.connect(self.browse_excel_file)
        sys_grid.addWidget(btn_browse_excel, 1, 2)

        sys_grid.addWidget(QLabel("Động cơ in mặc định:"), 2, 0)
        self.cb_cfg_engine = QComboBox()
        self.cb_cfg_engine.addItem("🚀 Windows Driver GDI (Full DEVMODE / Finisher / Ghim)", "gdi")
        self.cb_cfg_engine.addItem("📄 SumatraPDF Silent (Dự phòng)", "sumatra")
        if get_setting("print_engine", "gdi") == "sumatra":
            self.cb_cfg_engine.setCurrentIndex(1)
        sys_grid.addWidget(self.cb_cfg_engine, 2, 1)

        sys_grid.addWidget(QLabel("Độ phân giải render GDI (DPI):"), 3, 0)
        self.sp_cfg_gdi_dpi = QSpinBox()
        self.sp_cfg_gdi_dpi.setRange(150, 600)
        self.sp_cfg_gdi_dpi.setSingleStep(50)
        try:
            self.sp_cfg_gdi_dpi.setValue(int(get_setting("gdi_render_dpi", "300")))
        except ValueError:
            self.sp_cfg_gdi_dpi.setValue(300)
        self.sp_cfg_gdi_dpi.setSuffix(" dpi")
        sys_grid.addWidget(self.sp_cfg_gdi_dpi, 3, 1)

        sys_btn_row = QHBoxLayout()
        self.btn_save_sys_cfg = QPushButton("💾 Lưu cài đặt hệ thống")
        self.btn_save_sys_cfg.setStyleSheet("background-color: #2563eb; color: white; font-weight: bold; padding: 6px 14px;")
        self.btn_save_sys_cfg.clicked.connect(self.save_general_settings)
        sys_btn_row.addWidget(self.btn_save_sys_cfg)

        self.btn_open_printer_test = QPushButton("🧪 Mở công cụ kiểm tra máy in & Driver")
        self.btn_open_printer_test.setStyleSheet("background-color: #7c3aed; color: white; font-weight: bold; padding: 6px 14px;")
        self.btn_open_printer_test.clicked.connect(self.open_printer_test_window)
        sys_btn_row.addWidget(self.btn_open_printer_test)
        sys_btn_row.addStretch()
        sys_grid.addLayout(sys_btn_row, 4, 1, 1, 2)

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
        self.table_classes.setEditTriggers(QAbstractItemView.NoEditTriggers)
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
        self.table_teachers.setEditTriggers(QAbstractItemView.NoEditTriggers)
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

        self.btn_delete_gv = QPushButton("🗑️ Xóa GV đang chọn")
        self.btn_delete_gv.setStyleSheet("background-color: #fee2e2; color: #b91c1c; font-weight: bold; padding: 6px 10px;")
        self.btn_delete_gv.clicked.connect(self.delete_selected_teacher)
        add_gv_box.addWidget(self.btn_delete_gv)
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

        lbl_version = QLabel("• <b>Phiên bản:</b> v2.0.0 (Nâng cấp toàn diện & Tùy biến sâu Driver Windows)")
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
        self.cb_printers.blockSignals(True)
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
        self.cb_printers.blockSignals(False)
        self.on_printer_changed()

        # 2. Load presets (dong bo dropdown + thanh chon nhanh 1-cham)
        self.refresh_presets_ui()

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

    def get_selected_paper_canonical(self) -> str:
        d = self.cb_paper.currentData()
        if isinstance(d, dict) and d.get("canonical"):
            return d["canonical"]
        return normalize_paper_name(self.cb_paper.currentText())

    def get_selected_paper_code(self) -> int:
        d = self.cb_paper.currentData()
        if isinstance(d, dict) and d.get("code"):
            return int(d["code"])
        return 0

    def get_selected_tray_info(self):
        d = self.cb_tray.currentData()
        if isinstance(d, dict):
            return str(d.get("key") or "auto"), int(d.get("code") or 0)
        return str(d or "auto"), 0

    def on_printer_changed(self):
        """Nap nang luc phan cung & DEVMODE thuc te tu Driver Windows khi doi may in"""
        printer_name = self.get_selected_printer_name()
        if not printer_name:
            self.current_driver_caps = {}
            self.current_devmode_bytes = None
            if hasattr(self, 'lbl_driver_status'):
                self.lbl_driver_status.setText("Chưa có máy in nào được chọn.")
            return

        caps = get_printer_capabilities(printer_name)
        self.current_driver_caps = caps
        if self.current_printer_for_devmode != printer_name or not self.current_devmode_bytes:
            self.current_devmode_bytes = caps.get("default_devmode_bytes") or get_default_devmode_bytes(printer_name)
            self.current_printer_for_devmode = printer_name

        # Populate Paper Sizes from Driver
        prev_canon = self.get_selected_paper_canonical()
        self.cb_paper.blockSignals(True)
        self.cb_paper.clear()
        papers = caps.get("papers", [])
        if papers:
            for p in papers:
                dim = f" ({p['width_mm']:.0f}x{p['height_mm']:.0f}mm)" if p.get("width_mm") else ""
                self.cb_paper.addItem(f"{p['name']}{dim}", {"code": p["code"], "canonical": p["canonical"], "name": p["name"]})
        else:
            for code, name in [(9, "A4"), (8, "A3"), (11, "A5"), (1, "Letter")]:
                self.cb_paper.addItem(name, {"code": code, "canonical": name, "name": name})
        self._select_main_paper(0, prev_canon or "A4")
        self.cb_paper.blockSignals(False)

        # Populate Paper Trays from Driver
        self.cb_tray.blockSignals(True)
        self.cb_tray.clear()
        self.cb_tray.addItem("🔄 Tự động (Auto Tray)", {"code": 0, "key": "auto"})
        bins = caps.get("bins", [])
        if bins:
            for b in bins:
                self.cb_tray.addItem(f"📥 {b['name']}", {"code": b["code"], "key": b["name"]})
        else:
            for key, lbl in [("tray1", "📥 Khay 1 (Tray 1)"), ("tray2", "📥 Khay 2 (Tray 2)"), ("bypass", "📥 Khay tay (Bypass)")]:
                self.cb_tray.addItem(lbl, {"code": 0, "key": key})
        self.cb_tray.blockSignals(False)

        # Populate Media Types from Driver
        self.cb_media_type.blockSignals(True)
        self.cb_media_type.clear()
        self.cb_media_type.addItem("📄 Chất liệu: Mặc định Driver", 0)
        for m in caps.get("media_types", []):
            self.cb_media_type.addItem(f"📄 {m['name']}", m["code"])
        self.cb_media_type.blockSignals(False)

        # Populate DPI Resolutions from Driver
        self.cb_dpi.blockSignals(True)
        self.cb_dpi.clear()
        self.cb_dpi.addItem("⚙️ DPI: Mặc định Driver", 0)
        for r in caps.get("resolutions", []):
            self.cb_dpi.addItem(f"⚙️ {r['label']}", r["xdpi"])
        self.cb_dpi.blockSignals(False)

        self.update_driver_status_strip()
        self.update_config_summary()
        self.recalculate_cost()

    def _select_main_paper(self, paper_code: int = 0, paper_name: str = "A4"):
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

    def _select_main_tray(self, tray_code: int = 0, tray_key: str = "auto"):
        if tray_code:
            for i in range(self.cb_tray.count()):
                d = self.cb_tray.itemData(i)
                if isinstance(d, dict) and d.get("code") == tray_code:
                    self.cb_tray.setCurrentIndex(i)
                    return
        if tray_key:
            key_clean = str(tray_key).lower().replace(" ", "").replace("_", "")
            for i in range(self.cb_tray.count()):
                d = self.cb_tray.itemData(i)
                if isinstance(d, dict):
                    k = str(d.get("key", "")).lower().replace(" ", "").replace("_", "")
                    if k == key_clean or (key_clean != "auto" and key_clean in k):
                        self.cb_tray.setCurrentIndex(i)
                        return
        self.cb_tray.setCurrentIndex(0)

    def update_driver_status_strip(self):
        if not hasattr(self, 'lbl_driver_status'):
            return
        printer_name = self.get_selected_printer_name()
        caps = self.current_driver_caps or {}
        if not printer_name:
            self.lbl_driver_status.setText("Chưa chọn máy in.")
            return

        status_txt = caps.get("status_text", "Sẵn sàng")
        drv_name = caps.get("driver_name") or "Windows Driver"
        dup_txt = "2 mặt ✓" if caps.get("duplex_supported") else "1 mặt"
        col_txt = "Màu ✓" if caps.get("color_supported") else "Đen trắng"
        stp_txt = "Ghim ✓" if caps.get("staple_supported") else "Không báo ghim"
        bins_cnt = len(caps.get("bins", []))
        custom_extra = has_custom_driver_extra(printer_name, self.current_devmode_bytes)

        if custom_extra:
            self.lbl_driver_status.setText(
                f"🟢 {status_txt} | {drv_name} | {dup_txt} | {col_txt} | {stp_txt} | {bins_cnt} khay | "
                f"✨ Đã tùy chỉnh sâu trong Driver (Finisher/Ghim/Khay)"
            )
            self.lbl_driver_status.setStyleSheet(
                "background-color: #f3e8ff; border: 1px solid #c084fc; padding: 5px 8px; "
                "border-radius: 4px; color: #6b21a8; font-weight: bold; font-size: 8.5pt;"
            )
        else:
            self.lbl_driver_status.setText(
                f"🟢 {status_txt} | {drv_name} | {dup_txt} | {col_txt} | {stp_txt} | {bins_cnt} khay | DEVMODE: Mặc định"
            )
            self.lbl_driver_status.setStyleSheet(
                "background-color: #f1f5f9; border: 1px solid #cbd5e1; padding: 5px 8px; "
                "border-radius: 4px; color: #334155; font-size: 8.5pt;"
            )

    def _build_main_devmode_overrides(self) -> dict:
        _, tray_code = self.get_selected_tray_info()
        overrides = {
            "color": self.cb_color.currentData(),
            "duplex": self.cb_duplex.currentData(),
            "copies": self.sp_copies.value(),
            "collate": self.chk_collate.isChecked(),
        }
        p_code = self.get_selected_paper_code()
        if p_code:
            overrides["paper_code"] = p_code
        if tray_code:
            overrides["tray_code"] = tray_code
        if self.cb_media_type.currentData():
            overrides["media_type"] = self.cb_media_type.currentData()
        if self.cb_dpi.currentData():
            overrides["resolution_dpi"] = self.cb_dpi.currentData()
        orient = self.cb_orientation.currentData()
        if orient in ("portrait", "landscape"):
            overrides["orientation"] = orient
        return overrides

    def open_native_driver_preferences_from_main(self):
        """Mo thang hop thoai Printing Preferences CHINH CHU cua Driver Windows va thu hoi DEVMODE"""
        printer_name = self.get_selected_printer_name()
        if not printer_name:
            QMessageBox.warning(self, "Cảnh báo", "Vui lòng chọn máy in trước.")
            return

        prepared_dm = update_devmode_bytes(
            printer_name, self.current_devmode_bytes, self._build_main_devmode_overrides()
        )
        res = open_driver_preferences_modal(
            printer_name, parent_hwnd=int(self.winId()), current_dm_bytes=prepared_dm
        )
        if not res:
            return

        self.current_devmode_bytes = res["devmode_bytes"]
        self.current_printer_for_devmode = printer_name
        self._apply_parsed_driver_to_main(res.get("parsed", {}))
        self.update_driver_status_strip()
        self.update_config_summary()
        self.recalculate_cost()
        self.status_bar_label.setText(f"✅ Đã cập nhật Driver Preferences: {res.get('summary', '')}")

    def _apply_parsed_driver_to_main(self, parsed: dict):
        if not parsed:
            return
        self._select_main_paper(int(parsed.get("paper_code") or 0), parsed.get("canonical_paper", "A4"))
        self._select_main_tray(int(parsed.get("tray_code") or 0), "")
        idx_m = self.cb_media_type.findData(int(parsed.get("media_type") or 0))
        if idx_m >= 0:
            self.cb_media_type.setCurrentIndex(idx_m)
        idx_dpi = self.cb_dpi.findData(int(parsed.get("resolution_dpi") or 0))
        if idx_dpi >= 0:
            self.cb_dpi.setCurrentIndex(idx_dpi)
        idx_c = self.cb_color.findData(int(parsed.get("color", 0)))
        if idx_c >= 0:
            self.cb_color.setCurrentIndex(idx_c)
        idx_d = self.cb_duplex.findData(int(parsed.get("duplex", 1)))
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

    def on_fit_checkbox_toggled(self, checked: bool):
        idx = self.cb_scale_mode.findData("fit" if checked else "actual")
        if idx >= 0:
            self.cb_scale_mode.blockSignals(True)
            self.cb_scale_mode.setCurrentIndex(idx)
            self.cb_scale_mode.blockSignals(False)
        self.on_config_changed()

    def on_scale_mode_changed(self):
        mode = self.cb_scale_mode.currentData()
        self.chk_fit_paper.blockSignals(True)
        self.chk_fit_paper.setChecked(mode in ("fit", "shrink"))
        self.chk_fit_paper.blockSignals(False)
        self.on_config_changed()

    def open_selected_printer_properties(self, mode="preferences"):
        self.open_print_config_dialog()

    def refresh_printers_dropdown(self):
        """Quet lai danh sach may in & nang luc driver tren Windows"""
        invalidate_caps_cache()
        printers = list_windows_printers(force_refresh=True)
        self.cb_printers.blockSignals(True)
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
        self.cb_printers.blockSignals(False)
        self.on_printer_changed()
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
        if not r_data:
            return
        if self.txt_search_req.text().strip():
            self.txt_search_req.clear()
            self.load_requesters_dropdown("")
        for i in range(self.cb_requesters.count()):
            item_r = self.cb_requesters.itemData(i)
            if item_r and item_r['id'] == r_data['id']:
                self.cb_requesters.setCurrentIndex(i)
                return
        # Neu danh sach vuot qua gioi han 50 -> chen truc tiep vao combo va chon
        display = f"[{r_data.get('type', 'Khác')}] {r_data['name']}"
        self.cb_requesters.addItem(display, r_data)
        self.cb_requesters.setCurrentIndex(self.cb_requesters.count() - 1)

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

        update_class_student_count(class_id, count)
        QMessageBox.information(self, "Thành công", f"Đã cập nhật sĩ số lớp {class_name} thành {count} học sinh!")
        self.load_classes_table()
        self.load_requesters_dropdown(self.txt_search_req.text().strip())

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

    def _get_current_full_config(self) -> dict:
        tray_key, tray_code = self.get_selected_tray_info()
        scale_mode = self.cb_scale_mode.currentData() if hasattr(self, 'cb_scale_mode') else ("fit" if self.chk_fit_paper.isChecked() else "actual")
        printer_name = self.get_selected_printer_name()
        return {
            "printer_name": printer_name,
            "original_paper": self.cb_orig_paper.currentData() if hasattr(self, 'cb_orig_paper') else "auto",
            "paper": self.get_selected_paper_canonical(),
            "paper_code": self.get_selected_paper_code(),
            "fit_to_paper": 1 if self.chk_fit_paper.isChecked() else 0,
            "scale_mode": scale_mode,
            "scale_percent": self.current_scale_percent,
            "color": self.cb_color.currentData(),
            "duplex": self.cb_duplex.currentData(),
            "copies": self.sp_copies.value(),
            "collate": 1 if (not hasattr(self, 'chk_collate') or self.chk_collate.isChecked()) else 0,
            "collate_copies": 1 if (not hasattr(self, 'chk_collate') or self.chk_collate.isChecked()) else 0,
            "layout_mode": self.cb_layout_mode.currentData() if hasattr(self, 'cb_layout_mode') else "standard",
            "staple": self.cb_staple.currentData() if hasattr(self, 'cb_staple') else 0,
            "cover_mode": self.cb_cover.currentData() if hasattr(self, 'cb_cover') else 0,
            "tray": tray_key,
            "tray_code": tray_code,
            "cover_tray_code": self.current_cover_tray_code,
            "media_type": int(self.cb_media_type.currentData() or 0) if hasattr(self, 'cb_media_type') else 0,
            "media_type_text": self.cb_media_type.currentText() if hasattr(self, 'cb_media_type') else "",
            "resolution_dpi": int(self.cb_dpi.currentData() or 0) if hasattr(self, 'cb_dpi') else 0,
            "orientation": self.cb_orientation.currentData() if hasattr(self, 'cb_orientation') else "auto",
            "print_engine": self.current_print_engine or get_setting("print_engine", "gdi"),
            "devmode_bytes": self.current_devmode_bytes,
            "devmode_b64": serialize_devmode(self.current_devmode_bytes),
            "driver_summary": format_driver_summary(printer_name, self.current_devmode_bytes, self.current_driver_caps) if printer_name else "",
        }

    def update_config_summary(self):
        if not hasattr(self, 'lbl_config_summary'):
            return
        orig = self.cb_orig_paper.currentData() if hasattr(self, 'cb_orig_paper') else 'auto'
        orig_txt = orig if orig != "auto" else "Auto"
        target_txt = self.get_selected_paper_canonical()
        color_val = self.cb_color.currentData() if hasattr(self, 'cb_color') else 0
        color_txt = "Màu" if color_val == 1 else "Đen trắng"
        duplex_val = self.cb_duplex.currentData() if hasattr(self, 'cb_duplex') else 1
        duplex_txt = "2 mặt (dài)" if duplex_val == 1 else ("2 mặt (ngắn)" if duplex_val == 2 else "1 mặt")
        layout_val = self.cb_layout_mode.currentData() if hasattr(self, 'cb_layout_mode') else 'standard'
        layout_txt = "2-Up" if layout_val == "2up" else ("Booklet" if layout_val == "booklet" else "Chuẩn")
        staple_val = self.cb_staple.currentData() if hasattr(self, 'cb_staple') else 0
        staple_txt = "1 ghim góc" if staple_val == 1 else ("2 ghim gáy" if staple_val == 2 else ("Ghim giữa" if staple_val == 3 else "Không ghim"))
        cover_val = self.cb_cover.currentData() if hasattr(self, 'cb_cover') else 0
        cover_txt = "Bìa Khay 2" if cover_val in (1, 2) else ("Toàn bộ Khay 2" if cover_val == 3 else "Không bìa")
        eng_txt = "GDI Driver" if (self.current_print_engine or get_setting("print_engine", "gdi")) == "gdi" else "Sumatra"

        summary = f"🏷️ {orig_txt} → {target_txt} | {duplex_txt} | {color_txt} | {layout_txt} | {staple_txt} | {cover_txt} | {eng_txt}"
        self.lbl_config_summary.setText(summary)

    def _get_quick_preset_colors(self, preset: dict):
        """Chon bang mau (bg, fg, border) cho chip mau cau hinh nhanh."""
        layout_mode = preset.get("layout_mode", "standard")
        duplex = int(preset.get("duplex", 1))
        staple = int(preset.get("staple") or 0)
        cover_mode = int(preset.get("cover_mode") or 0)

        if layout_mode == "booklet" or duplex == 3:
            return ("#fef3c7", "#92400e", "#fcd34d")
        if layout_mode == "2up":
            return ("#e0e7ff", "#3730a3", "#c7d2fe")
        if staple in (1, 2):
            return ("#fce7f3", "#9d174d", "#fbcfe8")
        if cover_mode in (1, 2, 3):
            return ("#f3e8ff", "#6b21a8", "#e9d5ff")
        if duplex == 0:
            return ("#f3f4f6", "#374151", "#d1d5db")
        return ("#dbeafe", "#1e40af", "#bfdbfe")

    def _format_preset_tooltip(self, preset: dict) -> str:
        """Tao tooltip chi tiet cho nut mau cau hinh nhanh."""
        orig = preset.get("original_paper", "auto")
        orig_txt = "Tự động" if orig == "auto" else orig
        paper = preset.get("paper", "A4")
        duplex = int(preset.get("duplex", 1))
        duplex_txt = "2 mặt (lật cạnh dài)" if duplex == 1 else ("2 mặt (lật cạnh ngắn)" if duplex == 2 else "1 mặt")
        color_txt = "In màu" if int(preset.get("color", 0)) == 1 else "Đen trắng"
        layout_mode = preset.get("layout_mode", "standard")
        layout_txt = "2-Up (2 trang/mặt)" if layout_mode == "2up" else ("Booklet" if layout_mode == "booklet" else "Chuẩn")
        staple = int(preset.get("staple") or 0)
        staple_map = {0: "Không ghim", 1: "1 ghim góc", 2: "2 ghim gáy", 3: "Ghim giữa"}
        cover = int(preset.get("cover_mode") or 0)
        cover_map = {0: "Không bìa", 1: "Bìa trước Khay 2", 2: "Bìa trước & sau Khay 2", 3: "Toàn bộ Khay 2"}

        lines = [
            preset.get("name", ""),
            f"• Khổ giấy: {orig_txt} → {paper}",
            f"• Kiểu in: {duplex_txt} | {color_txt}",
            f"• Bố cục: {layout_txt} | Ghim: {staple_map.get(staple, 'Không')}",
            f"• Bìa & Khay: {cover_map.get(cover, 'Mặc định')}",
        ]
        note = (preset.get("note") or "").strip()
        if note:
            lines.append(f"• Ghi chú: {note}")
        return "\n".join(lines)

    def rebuild_quick_presets_grid(self, presets: list):
        """Render dong luoi nut Chon nhanh cau hinh mau (1-cham) tu danh sach presets trong CSDL."""
        if not hasattr(self, "qp_grid_layout"):
            return

        while self.qp_grid_layout.count():
            item = self.qp_grid_layout.takeAt(0)
            w = item.widget()
            if w is not None:
                w.setParent(None)
                w.deleteLater()

        self.quick_preset_widgets = []

        if not presets:
            lbl_empty = QLabel("Chưa có mẫu cấu hình nhanh nào. Bấm '➕ Thêm mẫu nhanh' để lưu cấu hình hiện tại.")
            lbl_empty.setAlignment(Qt.AlignCenter)
            lbl_empty.setWordWrap(True)
            lbl_empty.setStyleSheet("color: #64748b; font-style: italic; font-size: 8.5pt; padding: 8px;")
            self.qp_grid_layout.addWidget(lbl_empty, 0, 0, 1, 2)
            return

        for idx, preset in enumerate(presets):
            pid = preset["id"]
            pname = preset["name"]
            bg, fg, border = self._get_quick_preset_colors(preset)

            chip = QFrame()
            chip.setStyleSheet(
                f"QFrame {{ background-color: {bg}; border: 1px solid {border}; border-radius: 5px; }}"
            )
            chip_layout = QHBoxLayout(chip)
            chip_layout.setContentsMargins(0, 0, 0, 0)
            chip_layout.setSpacing(0)

            display_name = pname if len(pname) <= 28 else pname[:27] + "…"
            btn_apply = QPushButton(display_name)
            btn_apply.setCursor(Qt.PointingHandCursor)
            btn_apply.setToolTip(self._format_preset_tooltip(preset))
            btn_apply.setStyleSheet(
                f"QPushButton {{ background: transparent; color: {fg}; font-weight: bold; "
                f"padding: 5px 6px; border: none; text-align: left; font-size: 8.5pt; }}"
                f"QPushButton:hover {{ background-color: rgba(255, 255, 255, 0.45); border-radius: 4px; }}"
            )
            btn_apply.clicked.connect(lambda checked=False, p_id=pid: self.apply_quick_preset_by_id(p_id))
            chip_layout.addWidget(btn_apply, 1)

            btn_del = QPushButton("✕")
            btn_del.setFixedWidth(26)
            btn_del.setCursor(Qt.PointingHandCursor)
            btn_del.setToolTip(f"Xóa mẫu '{pname}'")
            btn_del.setStyleSheet(
                f"QPushButton {{ background: transparent; color: {fg}; font-weight: bold; "
                f"padding: 5px 2px; border: none; border-left: 1px solid {border}; font-size: 8.5pt; }}"
                f"QPushButton:hover {{ background-color: #fee2e2; color: #dc2626; border-top-right-radius: 4px; border-bottom-right-radius: 4px; }}"
            )
            btn_del.clicked.connect(lambda checked=False, p_id=pid, p_name=pname: self.confirm_delete_preset(p_id, p_name))
            chip_layout.addWidget(btn_del)

            self.qp_grid_layout.addWidget(chip, idx // 2, idx % 2)
            self.quick_preset_widgets.append({
                "id": pid,
                "name": pname,
                "container": chip,
                "apply_btn": btn_apply,
                "delete_btn": btn_del,
            })

    def refresh_presets_ui(self, select_preset_id: int = None):
        """Tai lai danh sach mau cau hinh cho ca ComboBox ben trai va luoi nut nhanh 1-cham."""
        if select_preset_id is None:
            curr = self.cb_presets.currentData()
            if isinstance(curr, dict) and curr.get("id"):
                select_preset_id = curr["id"]

        presets = get_presets()

        self.cb_presets.blockSignals(True)
        self.cb_presets.clear()
        self.cb_presets.addItem("-- Chọn mẫu cài sẵn --", None)
        selected_idx = 0
        for pr in presets:
            self.cb_presets.addItem(pr["name"], pr)
            if select_preset_id is not None and pr.get("id") == select_preset_id:
                selected_idx = self.cb_presets.count() - 1
        self.cb_presets.setCurrentIndex(selected_idx)
        self.cb_presets.blockSignals(False)

        self.rebuild_quick_presets_grid(presets)

    def apply_quick_preset_by_id(self, preset_id: int):
        """Ap dung nhanh mot mau cau hinh theo ID."""
        target_preset = get_preset_by_id(preset_id)
        if not target_preset:
            self.refresh_presets_ui()
            QMessageBox.information(self, "Thông báo", "Mẫu cấu hình này không còn tồn tại.")
            return

        self.apply_preset_data(target_preset)
        for i in range(self.cb_presets.count()):
            p = self.cb_presets.itemData(i)
            if p and p.get("id") == target_preset["id"]:
                self.cb_presets.blockSignals(True)
                self.cb_presets.setCurrentIndex(i)
                self.cb_presets.blockSignals(False)
                break
        self.status_bar_label.setText(f"✅ Đã áp dụng mẫu cấu hình: '{target_preset['name']}'")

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
                if p and (p.get('id') == target_preset.get('id') or p.get('name') == target_preset['name']):
                    self.cb_presets.blockSignals(True)
                    self.cb_presets.setCurrentIndex(i)
                    self.cb_presets.blockSignals(False)
                    break
            self.status_bar_label.setText(f"✅ Đã áp dụng mẫu cấu hình: '{target_preset['name']}'")
        else:
            QMessageBox.information(self, "Thông báo", f"Không tìm thấy mẫu cấu hình '{preset_name}'. Bạn có thể mở '⚙️ Thiết lập chi tiết' để tạo mẫu.")

    def confirm_delete_preset(self, preset_id: int, preset_name: str) -> bool:
        """Hoi xac nhan va xoa mau cau hinh nhanh khoi CSDL, dong bo lai giao dien."""
        reply = QMessageBox.question(
            self, "Xác nhận xóa mẫu",
            f"Bạn có chắc chắn muốn xóa mẫu cấu hình '{preset_name}' không?",
            QMessageBox.Yes | QMessageBox.No
        )
        if reply == QMessageBox.Yes:
            delete_preset(preset_id)
            self.refresh_presets_ui()
            self.status_bar_label.setText(f"🗑️ Đã xóa mẫu cấu hình: '{preset_name}'")
            return True
        return False

    def delete_selected_preset_from_combo(self):
        """Xoa mau cau hinh dang duoc chon o ComboBox ben trai."""
        p = self.cb_presets.currentData()
        if not p or not p.get("id"):
            QMessageBox.warning(self, "Chưa chọn mẫu", "Vui lòng chọn một mẫu cấu hình trong danh sách để xóa!")
            return
        self.confirm_delete_preset(p["id"], p["name"])

    def apply_preset(self, index):
        preset = self.cb_presets.itemData(index)
        if not preset:
            return
        self.apply_preset_data(preset)

    def apply_preset_data(self, preset: dict):
        if not preset:
            return

        # Neu preset co may in rieng -> chon may in do truoc
        p_win_name = preset.get('printer_name')
        if p_win_name and p_win_name != self.get_selected_printer_name():
            for i in range(self.cb_printers.count()):
                d = self.cb_printers.itemData(i)
                if isinstance(d, dict) and d.get("windows_name") == p_win_name:
                    self.cb_printers.setCurrentIndex(i)
                    break

        # Khoi phuc DEVMODE nhi phan neu cung may in
        if preset.get('devmode_bytes'):
            self.current_devmode_bytes = preset['devmode_bytes']
            self.current_printer_for_devmode = self.get_selected_printer_name()
        elif preset.get('devmode_b64') and (not p_win_name or p_win_name == self.get_selected_printer_name()):
            dm = deserialize_devmode(preset.get('devmode_b64'))
            if dm:
                self.current_devmode_bytes = dm
                self.current_printer_for_devmode = self.get_selected_printer_name()

        # 1. Kho in
        orig_paper = preset.get('original_paper', 'auto')
        idx_op = self.cb_orig_paper.findData(orig_paper)
        if idx_op >= 0:
            self.cb_orig_paper.setCurrentIndex(idx_op)

        self._select_main_paper(int(preset.get('paper_code') or 0), preset.get('paper', 'A4'))

        scale_mode = preset.get('scale_mode') or ('fit' if bool(preset.get('fit_to_paper', 1)) else 'actual')
        idx_sm = self.cb_scale_mode.findData(scale_mode)
        if idx_sm >= 0:
            self.cb_scale_mode.setCurrentIndex(idx_sm)
        self.chk_fit_paper.setChecked(scale_mode in ("fit", "shrink"))
        self.current_scale_percent = max(25, int(preset.get('scale_percent') or 100))

        # 2. Mau sac
        color_val = int(preset.get('color', 0))
        idx_c = self.cb_color.findData(color_val)
        if idx_c >= 0:
            self.cb_color.setCurrentIndex(idx_c)

        # 3. So mat in
        duplex_val = int(preset.get('duplex', 1))
        idx_d = self.cb_duplex.findData(duplex_val)
        if idx_d >= 0:
            self.cb_duplex.setCurrentIndex(idx_d)

        # 4. Bo cuc
        layout_mode = preset.get('layout_mode', 'standard')
        if preset.get('is_booklet') or duplex_val == 3:
            layout_mode = 'booklet'
        idx_l = self.cb_layout_mode.findData(layout_mode)
        if idx_l >= 0:
            self.cb_layout_mode.setCurrentIndex(idx_l)

        # 5. Ghim
        idx_s = self.cb_staple.findData(int(preset.get('staple', 0)))
        if idx_s >= 0:
            self.cb_staple.setCurrentIndex(idx_s)

        # 6. Bia & Khay giay
        idx_cv = self.cb_cover.findData(int(preset.get('cover_mode', 0)))
        if idx_cv >= 0:
            self.cb_cover.setCurrentIndex(idx_cv)

        self._select_main_tray(int(preset.get('tray_code') or 0), preset.get('tray', 'auto'))
        self.current_cover_tray_code = int(preset.get('cover_tray_code') or 0)

        idx_m = self.cb_media_type.findData(int(preset.get('media_type') or 0))
        if idx_m >= 0:
            self.cb_media_type.setCurrentIndex(idx_m)

        idx_dpi = self.cb_dpi.findData(int(preset.get('resolution_dpi') or 0))
        if idx_dpi >= 0:
            self.cb_dpi.setCurrentIndex(idx_dpi)

        idx_o = self.cb_orientation.findData(preset.get('orientation', 'auto'))
        if idx_o >= 0:
            self.cb_orientation.setCurrentIndex(idx_o)

        self.chk_collate.setChecked(bool(preset.get('collate_copies', preset.get('collate', 1))))
        if preset.get('print_engine'):
            self.current_print_engine = preset['print_engine']

        if preset.get('copies'):
            self.sp_copies.setValue(max(1, int(preset['copies'])))

        self.update_driver_status_strip()
        self.update_config_summary()
        self.recalculate_cost()

    def open_print_config_dialog(self):
        """Mo bang thiet lap cau hinh in chuyen nghiep ket noi truc tiep Driver Windows"""
        current_cfg = self._get_current_full_config()
        printer_name = self.get_selected_printer_name()
        dlg = PrintConfigDialog(
            self,
            initial_config=current_cfg,
            printer_name=printer_name,
            devmode_bytes=self.current_devmode_bytes
        )
        dlg.config_applied.connect(self.apply_preset_data)
        dlg.presets_changed.connect(self.refresh_presets_ui)
        accepted = dlg.exec()
        self.refresh_presets_ui()
        if accepted:
            self.update_driver_status_strip()
            self.recalculate_cost()

    def save_current_as_preset_dialog(self):
        """Luu nhanh toan bo thiet lap (gom ca DEVMODE Driver) thanh mot mau moi"""
        from PySide6.QtWidgets import QInputDialog
        name, ok = QInputDialog.getText(
            self, "Lưu cấu hình in hiện tại", "Nhập tên cho mẫu cấu hình mới:"
        )
        if ok:
            clean_name = name.strip()
            if not clean_name:
                QMessageBox.warning(self, "Thiếu tên mẫu", "Vui lòng nhập tên cho mẫu cấu hình mới!")
                return
            if get_preset_by_name(clean_name):
                QMessageBox.warning(
                    self, "Tên mẫu đã tồn tại",
                    f"Mẫu cấu hình '{clean_name}' đã tồn tại. Vui lòng nhập tên khác!"
                )
                return

            cfg = self._get_current_full_config()
            cfg["name"] = clean_name
            cfg.pop("devmode_bytes", None)
            cfg.pop("cover_tray_code", None)
            cfg.pop("print_engine", None)
            try:
                preset_id = create_preset(cfg)
                self.refresh_presets_ui(select_preset_id=preset_id)
                self.status_bar_label.setText(f"✅ Đã lưu mẫu cấu hình nhanh: '{clean_name}'")
                QMessageBox.information(self, "Thành công", f"Đã lưu thành công mẫu cấu hình:\n'{clean_name}'")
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

        if self.convert_worker and self.convert_worker.isRunning():
            self.pending_convert_files.extend(file_paths)
            self.status_bar_label.setText(f"Đang xếp hàng thêm {len(self.pending_convert_files)} file chờ chuyển đổi...")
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
        if self.pending_convert_files:
            next_batch = list(self.pending_convert_files)
            self.pending_convert_files.clear()
            self.add_files_to_queue(next_batch)
            return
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

        cfg = self._get_current_full_config()
        cfg["orig_paper"] = cfg.get("original_paper", "auto")
        for item in self.current_queue:
            item['config'] = cfg.copy()

        self.recalculate_cost()
        QMessageBox.information(
            self, "Thành công",
            f"Đã lưu và áp dụng cấu hình in & Driver hiện tại cho toàn bộ {len(self.current_queue)} file trong hàng đợi!"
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
            if hasattr(self, 'lbl_range_error'):
                self.lbl_range_error.setVisible(False)
            return

        item = self.current_queue[self.selected_file_index]
        total_p = item.get('pages', 1)

        range_str = self.txt_page_range.text().strip()
        selected_pages, range_err = parse_page_ranges_strict(range_str, total_p)
        if hasattr(self, 'lbl_range_error'):
            if range_err:
                self.lbl_range_error.setText(f"⚠️ {range_err}")
                self.lbl_range_error.setVisible(True)
            else:
                self.lbl_range_error.setVisible(False)
        actual_pages = len(selected_pages) if not range_err else total_p

        copies = self.sp_copies.value()
        paper = self.get_selected_paper_canonical()
        duplex = self.cb_duplex.currentData()
        color = self.cb_color.currentData()
        layout_mode = self.cb_layout_mode.currentData() if hasattr(self, 'cb_layout_mode') else "standard"
        cover_mode = self.cb_cover.currentData() if hasattr(self, 'cb_cover') else 0

        printer_name = self.get_selected_printer_name()
        printer_rec = get_printer_by_windows_name(printer_name) if printer_name else None
        printer_id = printer_rec["id"] if printer_rec else None

        is_booklet = (duplex == 3 or layout_mode == "booklet")
        is_2up = (layout_mode == "2up")

        media_type_text = self.cb_media_type.currentText() if hasattr(self, 'cb_media_type') else ""
        cost_info = calculate_print_cost(
            pages_count=actual_pages,
            copies=copies,
            printer_id=printer_id,
            paper=paper,
            duplex=duplex,
            color=color,
            is_booklet=is_booklet,
            nup=2 if is_2up else 1,
            cover_mode=cover_mode,
            media_type=media_type_text
        )

        unit_lbl = "tờ" if cost_info['unit_type'] == "sheet" else "mặt"
        self.lbl_unit_price.setText(f"{cost_info['unit_price']:,.0f} đ / {unit_lbl}")
        bd_text = format_sheet_breakdown_short(
            cost_info['sheets_a3'], cost_info['sheets_a4_regular'], cost_info['sheets_a4_cover'], cost_info['total_sheets']
        )
        self.lbl_sheets_calc.setText(f"{cost_info['total_sheets']:,} tờ [{bd_text}] ({actual_pages} trang x {copies} bản)")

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

    def execute_windows_native_print(self):
        """Mo hop thoai in Windows chuan (Ctrl+P) voi full DEVMODE, sau do in bang GDI va dong bo chi phi"""
        if self.selected_file_index < 0 or self.selected_file_index >= len(self.current_queue):
            QMessageBox.warning(self, "Cảnh báo", "Vui lòng chọn một file trong hàng đợi trước!")
            return
        item = self.current_queue[self.selected_file_index]
        if not item.get('convert_ok') or not item.get('pdf_path'):
            QMessageBox.critical(self, "Lỗi", "File này chưa sẵn sàng để in.")
            return

        res = show_native_windows_print_dialog(
            parent_hwnd=int(self.winId()),
            current_printer=self.get_selected_printer_name(),
            current_copies=self.sp_copies.value(),
            current_duplex=self.cb_duplex.currentData(),
            current_color=self.cb_color.currentData(),
            current_paper=self.get_selected_paper_canonical(),
            total_pages=item.get('pages', 1),
            current_devmode_bytes=self.current_devmode_bytes,
        )
        if not res:
            return

        # Dong bo lai lua chon tu hop thoai Windows ve UI
        chosen_printer = res.get("printer_name", "")
        if chosen_printer:
            for i in range(self.cb_printers.count()):
                d = self.cb_printers.itemData(i)
                if isinstance(d, dict) and d.get("windows_name") == chosen_printer:
                    self.cb_printers.setCurrentIndex(i)
                    break

        if res.get("devmode_bytes"):
            self.current_devmode_bytes = res["devmode_bytes"]
            self.current_printer_for_devmode = chosen_printer

        self._select_main_paper(int(res.get("paper_code") or 0), res.get("paper", "A4"))
        self._select_main_tray(int(res.get("tray_code") or 0), "")
        idx_c = self.cb_color.findData(int(res.get("color", 0)))
        if idx_c >= 0:
            self.cb_color.setCurrentIndex(idx_c)
        idx_d = self.cb_duplex.findData(int(res.get("duplex", 1)))
        if idx_d >= 0:
            self.cb_duplex.setCurrentIndex(idx_d)
        self.sp_copies.setValue(max(1, int(res.get("copies", 1))))
        if res.get("page_range"):
            self.txt_page_range.setText(res["page_range"])
        self.update_driver_status_strip()
        self.update_config_summary()
        self.recalculate_cost()

        self._process_job(mode="silent", force_engine="gdi")

    def _process_job(self, mode="silent", force_engine: str = None):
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

        # 1. Kiem tra & trich xuat khoang trang
        src_pdf = item.get('pdf_path')
        range_str = self.txt_page_range.text().strip()
        item_pages = item.get('pages', 1)
        selected_pages, range_err = parse_page_ranges_strict(range_str, item_pages)
        if range_err:
            QMessageBox.warning(self, "Khoảng trang không hợp lệ", range_err)
            self.txt_page_range.setFocus()
            return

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

        ready_pdf = src_pdf
        if src_pdf and os.path.exists(src_pdf) and len(selected_pages) < item_pages:
            custom_range_pdf = os.path.splitext(src_pdf)[0] + "_range.pdf"
            extract_pages_to_new_pdf(src_pdf, custom_range_pdf, selected_pages)
            ready_pdf = custom_range_pdf

        # 2. Doc thong so cau hinh & Driver
        printer_name = self.get_selected_printer_name()
        printer_rec = get_printer_by_windows_name(printer_name) if printer_name else None
        printer_id = printer_rec["id"] if printer_rec else None

        duplex_val = self.cb_duplex.currentData()
        paper = self.get_selected_paper_canonical()
        paper_code = self.get_selected_paper_code()
        color = self.cb_color.currentData()
        layout_mode = self.cb_layout_mode.currentData() if hasattr(self, 'cb_layout_mode') else "standard"
        staple_val = self.cb_staple.currentData() if hasattr(self, 'cb_staple') else 0
        cover_val = self.cb_cover.currentData() if hasattr(self, 'cb_cover') else 0
        tray_val, tray_code = self.get_selected_tray_info()
        media_type = int(self.cb_media_type.currentData() or 0) if hasattr(self, 'cb_media_type') else 0
        resolution_dpi = int(self.cb_dpi.currentData() or 0) if hasattr(self, 'cb_dpi') else 0
        orientation = self.cb_orientation.currentData() if hasattr(self, 'cb_orientation') else "auto"
        scale_mode = self.cb_scale_mode.currentData() if hasattr(self, 'cb_scale_mode') else ("fit" if self.chk_fit_paper.isChecked() else "actual")
        collate = self.chk_collate.isChecked() if hasattr(self, 'chk_collate') else True
        fit_paper = scale_mode in ("fit", "shrink")
        orig_paper = self.cb_orig_paper.currentData() if hasattr(self, 'cb_orig_paper') else "auto"
        print_engine = force_engine or self.current_print_engine or get_setting("print_engine", "gdi")
        try:
            render_dpi = int(get_setting("gdi_render_dpi", "300"))
        except ValueError:
            render_dpi = 300

        is_booklet = (duplex_val == 3 or layout_mode == "booklet")
        is_2up = (layout_mode == "2up")

        # 3. Xu ly dan trang PDF (Booklet / 2-Up / Scale)
        if is_booklet:
            if ready_pdf and os.path.exists(ready_pdf):
                booklet_pdf = os.path.splitext(ready_pdf)[0] + "_booklet.pdf"
                try:
                    create_booklet_pdf(ready_pdf, booklet_pdf, target_paper=paper)
                    ready_pdf = booklet_pdf
                    duplex_for_printer = 2
                except Exception as b_err:
                    QMessageBox.critical(self, "Lỗi tạo Booklet", f"Không thể dàn trang Booklet: {b_err}")
                    return
            else:
                QMessageBox.critical(self, "Lỗi", "In Booklet yêu cầu file PDF hợp lệ.")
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
                QMessageBox.critical(self, "Lỗi", "In 2-Up yêu cầu file PDF hợp lệ.")
                return
        else:
            if fit_paper and ready_pdf and os.path.exists(ready_pdf):
                try:
                    scaled_pdf = os.path.splitext(ready_pdf)[0] + f"_{paper.lower()}.pdf"
                    scale_pdf_to_target_paper(ready_pdf, scaled_pdf, target_paper=paper, orientation=orientation)
                    ready_pdf = scaled_pdf
                except Exception as sc_err:
                    logger.warning(f"Lỗi co giãn trang: {sc_err}")
            duplex_for_printer = duplex_val

        # 4. Tinh toan chi phi
        media_type_text = self.cb_media_type.currentText() if hasattr(self, 'cb_media_type') else ""
        cost_info = calculate_print_cost(
            pages_count=len(selected_pages),
            copies=copies,
            printer_id=printer_id,
            paper=paper,
            duplex=duplex_val,
            color=color,
            is_booklet=is_booklet,
            nup=2 if is_2up else 1,
            cover_mode=cover_val,
            media_type=media_type_text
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

        bd_text = format_sheet_breakdown_short(
            cost_info['sheets_a3'], cost_info['sheets_a4_regular'], cost_info['sheets_a4_cover'], cost_info['total_sheets']
        )
        self.lbl_sheets_calc.setText(f"{cost_info['total_sheets']:,} tờ [{bd_text}] ({len(selected_pages)} trang x {copies} bản)")
        self.lbl_calc_amount.setText(f"{final_amount:,.0f} đ")

        # 5. Luu ban sao co to chuc
        saved_orig, saved_pdf = organize_and_save_files(
            original_file_path=item['original_path'],
            converted_pdf_path=ready_pdf,
            requester_type=req_data['type'],
            requester_name=req_data['name'],
            copies=copies,
            title=item['file_name']
        )

        driver_summary = format_driver_summary(printer_name, self.current_devmode_bytes, self.current_driver_caps) if printer_name else ""

        # 6. Ghi nhat ky SQLite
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
            "sheets_a3": cost_info['sheets_a3'],
            "sheets_a4_regular": cost_info['sheets_a4_regular'],
            "sheets_a4_cover": cost_info['sheets_a4_cover'],
            "printer_id": printer_id,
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
            "paid_status": "paid" if is_free else "unpaid",
            "note": self.txt_job_note.text().strip(),
            "original_paper": orig_paper,
            "layout_mode": layout_mode,
            "staple": staple_val,
            "cover_mode": cover_val,
            "tray": tray_val,
            "media_type": self.cb_media_type.currentText() if hasattr(self, 'cb_media_type') else "",
            "resolution_dpi": resolution_dpi,
            "orientation": orientation,
            "collate_copies": 1 if collate else 0,
            "scale_mode": scale_mode,
            "print_engine": print_engine,
            "driver_summary": driver_summary,
        }

        job_id = create_print_job(job_data)
        job_data['job_id'] = job_id

        if mode == "save_only":
            update_print_job_status(job_id, "printed")
            append_job_to_excel_async(job_id)
            QMessageBox.information(
                self, "Thành công",
                f"Đã ghi sổ thủ công lượt in #{job_id} thành công!\n"
                f"Số tờ: {cost_info['total_sheets']:,} tờ ({bd_text})\n"
                f"Thành tiền: {final_amount:,.0f} đ"
            )
            self.mark_history_and_reports_dirty()
            return

        # 7. Gui lenh in qua Windows GDI (Full DEVMODE) hoac SumatraPDF
        sumatra_exe = find_or_extract_sumatra(get_setting("sumatra_path")) if print_engine != "gdi" else ""
        print_params = {
            "printer_name": printer_name,
            "pdf_path": ready_pdf,
            "engine": print_engine,
            "devmode_bytes": self.current_devmode_bytes,
            "paper": paper,
            "paper_code": paper_code,
            "duplex": duplex_for_printer,
            "color": color,
            "copies": copies,
            "collate": collate,
            "tray": tray_val,
            "tray_code": tray_code,
            "cover_mode": cover_val,
            "cover_tray_code": self.current_cover_tray_code,
            "media_type": media_type,
            "resolution_dpi": resolution_dpi,
            "orientation": orientation,
            "scale_mode": scale_mode,
            "scale_percent": self.current_scale_percent,
            "render_dpi": render_dpi,
        }

        self.btn_print_now.setEnabled(False)
        self.btn_print_now.setText("⏳ Đang gửi file tới máy in...")
        self.status_bar_label.setText(f"⏳ Đang gửi lệnh in [{print_engine.upper()}] tới [{printer_name}]...")

        self.worker = BackgroundPrintWorker(job_data, print_params, sumatra_exe=sumatra_exe, print_mode=print_engine)
        self.worker.finished_signal.connect(self.on_print_job_finished)
        self.worker.start()

    def on_print_job_finished(self, data):
        self.btn_print_now.setEnabled(True)
        self.btn_print_now.setText("🖨️ IN NGAY (THEO DRIVER & CẤU HÌNH)")
        job_id = data.get("job_id")
        res = data.get("result", {})

        if res.get("success"):
            update_print_job_status(job_id, "printed")
            append_job_to_excel_async(job_id)
            QMessageBox.information(
                self, "In thành công",
                f"Đã gửi lệnh in #{job_id} tới máy in thành công!\n"
                f"• {res.get('message', '')}\n"
                f"• Bản sao file đã lưu vào thư mục có tổ chức\n"
                f"• Đã ghi nhật ký và đồng bộ Excel."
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

        cfg = self._get_current_full_config()
        printer_name = cfg["printer_name"]
        printer_rec = get_printer_by_windows_name(printer_name) if printer_name else None
        printer_id = printer_rec["id"] if printer_rec else None
        is_free = self.chk_free.isChecked()

        est_sheets = 0
        est_a3 = 0
        est_a4_reg = 0
        est_a4_cov = 0
        est_amount = 0.0
        for _, item in valid_items:
            ic = item.get('config', {})
            d_val = ic.get('duplex', cfg['duplex'])
            l_mode = ic.get('layout_mode', cfg['layout_mode'])
            is_bk = (d_val == 3 or l_mode == 'booklet')
            is_2u = (l_mode == '2up')
            m_txt = ic.get('media_type_text', cfg.get('media_type_text', ''))
            c = calculate_print_cost(
                pages_count=item.get('pages', 1),
                copies=ic.get('copies', cfg['copies']),
                printer_id=printer_id,
                paper=ic.get('paper', cfg['paper']),
                duplex=d_val,
                color=ic.get('color', cfg['color']),
                is_booklet=is_bk,
                nup=2 if is_2u else 1,
                cover_mode=ic.get('cover_mode', cfg['cover_mode']),
                media_type=m_txt
            )
            est_sheets += c['total_sheets']
            est_a3 += c['sheets_a3']
            est_a4_reg += c['sheets_a4_regular']
            est_a4_cov += c['sheets_a4_cover']
            if not is_free:
                est_amount += c['amount']

        confirm = QMessageBox.question(
            self, "Xác nhận in toàn bộ hàng đợi",
            f"Bạn có chắc chắn muốn in liên tiếp {len(valid_items)} file trong hàng đợi?\n\n"
            f"- Người yêu cầu: {req_data['name']}\n"
            f"- Máy in: {printer_name}\n"
            f"- Động cơ: {cfg['print_engine'].upper()}\n"
            f"- Số bản in mặc định: {cfg['copies']}\n"
            f"- Ước tính tổng số tờ: {est_sheets:,} tờ "
            f"(A3: {est_a3:,} • A4 thường: {est_a4_reg:,} • A4 bìa: {est_a4_cov:,})\n"
            f"- Ước tính thành tiền: {est_amount:,.0f} đ\n\n"
            f"Hệ thống sẽ gửi lệnh in tự động lần lượt từng file.",
            QMessageBox.Yes | QMessageBox.No
        )
        if confirm != QMessageBox.Yes:
            return

        self.btn_batch_print_all.setEnabled(False)
        self.btn_batch_print_all.setText("Đang in hàng loạt...")
        self.btn_cancel_batch.setVisible(True)
        self.btn_cancel_batch.setEnabled(True)
        self.btn_print_now.setEnabled(False)

        self.progress_queue.setVisible(True)
        self.progress_queue.setMaximum(len(valid_items))
        self.progress_queue.setValue(0)

        try:
            render_dpi = int(get_setting("gdi_render_dpi", "300"))
        except ValueError:
            render_dpi = 300

        sumatra_exe = find_or_extract_sumatra(get_setting("sumatra_path")) if cfg["print_engine"] != "gdi" else ""
        job_configs = {
            "req_data": req_data,
            "related_classes": self.txt_related_classes.text().strip(),
            "duplex_val": cfg["duplex"],
            "paper": cfg["paper"],
            "paper_code": cfg["paper_code"],
            "color": cfg["color"],
            "copies": cfg["copies"],
            "collate": bool(cfg["collate"]),
            "printer_id": printer_id,
            "printer_name": printer_name,
            "note": self.txt_job_note.text().strip(),
            "original_paper": cfg["original_paper"],
            "fit_to_paper": bool(cfg["fit_to_paper"]),
            "layout_mode": cfg["layout_mode"],
            "staple": cfg["staple"],
            "cover_mode": cfg["cover_mode"],
            "tray": cfg["tray"],
            "tray_code": cfg["tray_code"],
            "cover_tray_code": cfg["cover_tray_code"],
            "media_type": cfg["media_type"],
            "media_type_text": cfg.get("media_type_text", ""),
            "resolution_dpi": cfg["resolution_dpi"],
            "orientation": cfg["orientation"],
            "scale_mode": cfg["scale_mode"],
            "scale_percent": cfg["scale_percent"],
            "print_engine": cfg["print_engine"],
            "render_dpi": render_dpi,
            "devmode_bytes": cfg["devmode_bytes"],
            "driver_summary": cfg["driver_summary"],
            "is_free": is_free,
            "override_reason": self.txt_free_reason.text().strip(),
        }

        self.batch_worker = BatchPrintWorker(valid_items, job_configs, sumatra_exe)
        self.batch_worker.progress_signal.connect(self.on_batch_progress)
        self.batch_worker.item_status_signal.connect(self.on_batch_item_status)
        self.batch_worker.finished_signal.connect(self.on_batch_finished)
        self.batch_worker.start()

    def cancel_batch_print(self):
        if self.batch_worker and self.batch_worker.isRunning():
            self.batch_worker.cancel()
            self.btn_cancel_batch.setEnabled(False)
            self.status_bar_label.setText("⏹ Đang dừng lô in hàng loạt...")

    def on_batch_finished(self, summary):
        self.btn_batch_print_all.setEnabled(True)
        self.btn_batch_print_all.setText("🚀 IN TẤT CẢ FILE TRONG HÀNG ĐỢI (BATCH)")
        self.btn_cancel_batch.setVisible(False)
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
            f"  • A3: {summary.get('total_sheets_a3', 0):,} tờ\n"
            f"  • A4 thường: {summary.get('total_sheets_a4_regular', 0):,} tờ\n"
            f"  • A4 bìa: {summary.get('total_sheets_a4_cover', 0):,} tờ\n"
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

        choice = QMessageBox.question(
            self, "Phạm vi phiếu thu",
            f"Bạn muốn xuất phiếu thu cho '{req_name}' gồm:\n\n"
            f"• Yes: CHỈ các lượt CHƯA THU TIỀN\n"
            f"• No: TẤT CẢ các lượt in hợp lệ",
            QMessageBox.Yes | QMessageBox.No | QMessageBox.Cancel
        )
        if choice == QMessageBox.Cancel:
            return
        unpaid_only = (choice == QMessageBox.Yes)

        jobs = get_jobs_for_requester(req_id, unpaid_only=unpaid_only, limit=500)
        if not jobs:
            QMessageBox.information(self, "Thông báo", f"Không tìm thấy lượt in phù hợp của {req_name}.")
            return

        storage_dir = get_storage_base_dir()
        receipt_dir = os.path.join(storage_dir, "PhieuThu")
        os.makedirs(receipt_dir, exist_ok=True)
        date_str = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        safe_name = "".join(c for c in req_name if c.isalnum() or c in " _-").strip() or "PhieuThu"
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
                f"Đã tạo Phiếu xác nhận thanh toán ({len(jobs)} lượt) cho:\n{req_name}\n\nĐường dẫn: {receipt_path}\n\nBạn có muốn mở xem và in ngay phiếu này không?",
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

            where_sql = " WHERE 1=1"
            params = []
            if time_filter == "Hôm nay":
                where_sql += " AND date(j.created_at) = date('now', 'localtime')"
            elif time_filter == "7 ngày gần nhất":
                where_sql += " AND j.created_at >= date('now', '-7 days', 'localtime')"
            elif time_filter == "Tháng này":
                where_sql += " AND j.created_at >= date('now', 'start of month', 'localtime')"

            if kw:
                where_sql += " AND (j.title LIKE ? OR r.name LIKE ? OR j.printer_name LIKE ? OR j.paper LIKE ?)"
                params.extend([f"%{kw}%", f"%{kw}%", f"%{kw}%", f"%{kw}%"])

            # Tổng hợp chính xác trên toàn bộ bản ghi hợp lệ khớp bộ lọc (không bị giới hạn 200 dòng)
            sum_query = f"""
                SELECT COUNT(*),
                       COALESCE(SUM(j.sheets_a3), 0),
                       COALESCE(SUM(j.sheets_a4_regular), 0),
                       COALESCE(SUM(j.sheets_a4_cover), 0),
                       COALESCE(SUM(j.sheets), 0),
                       COALESCE(SUM(j.amount), 0)
                FROM print_jobs j
                LEFT JOIN requesters r ON j.requester_id = r.id
                {where_sql} AND j.status NOT IN ('cancelled', 'error')
            """
            cur.execute(sum_query, params)
            srow = cur.fetchone()
            if hasattr(self, 'lbl_history_summary'):
                self.lbl_history_summary.setText(
                    f"📊 Tổng hợp theo bộ lọc ({srow[0]:,} lượt hợp lệ): Tổng {srow[4]:,} tờ  |  "
                    f"📄 A3: {srow[1]:,} tờ  |  📃 A4 thường: {srow[2]:,} tờ  |  "
                    f"🎨 A4 bìa: {srow[3]:,} tờ  |  💰 {srow[5]:,.0f} đ"
                )

            query = f"""
                SELECT j.id, j.created_at, j.machine_name, r.name, j.related_classes,
                       j.title, j.pages, j.copies,
                       j.sheets_a3, j.sheets_a4_regular, j.sheets_a4_cover, j.sheets,
                       j.amount, j.status, j.paid_status, j.saved_path,
                       j.paper, j.duplex, j.layout_mode, j.cover_mode, j.media_type
                FROM print_jobs j
                LEFT JOIN requesters r ON j.requester_id = r.id
                {where_sql}
                ORDER BY j.id DESC LIMIT 200
            """
            cur.execute(query, params)
            rows = cur.fetchall()

            self.table_history.setUpdatesEnabled(False)
            self.table_history.clearContents()
            self.table_history.setRowCount(len(rows))
            status_vn = {"printed": "Đã gửi in", "pending": "Chờ", "error": "Lỗi", "cancelled": "Đã hủy"}
            paid_vn = {"unpaid": "Chưa thu", "paid": "Đã thu"}
            bold_font = QFont("Segoe UI", 9, QFont.Bold)

            for row_idx, r in enumerate(rows):
                a3_v, a4_reg_v, a4_cov_v = resolve_job_paper_breakdown({
                    "sheets_a3": r[8],
                    "sheets_a4_regular": r[9],
                    "sheets_a4_cover": r[10],
                    "sheets": r[11],
                    "paper": r[16],
                    "duplex": r[17],
                    "pages": r[6],
                    "copies": r[7],
                    "layout_mode": r[18],
                    "cover_mode": r[19],
                    "media_type": r[20],
                })
                self.table_history.setItem(row_idx, 0, QTableWidgetItem(str(r[0])))
                self.table_history.setItem(row_idx, 1, QTableWidgetItem(str(r[1])))
                self.table_history.setItem(row_idx, 2, QTableWidgetItem(str(r[2] or "")))
                self.table_history.setItem(row_idx, 3, QTableWidgetItem(str(r[3] or "Khác")))
                self.table_history.setItem(row_idx, 4, QTableWidgetItem(str(r[4] or "")))
                self.table_history.setItem(row_idx, 5, QTableWidgetItem(str(r[5])))
                self.table_history.setItem(row_idx, 6, QTableWidgetItem(str(r[6])))
                self.table_history.setItem(row_idx, 7, QTableWidgetItem(str(r[7])))

                item_a3 = QTableWidgetItem(f"{a3_v:,}")
                item_a3.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                if a3_v > 0:
                    item_a3.setForeground(QColor("#b45309"))
                    item_a3.setFont(bold_font)
                self.table_history.setItem(row_idx, 8, item_a3)

                item_a4_reg = QTableWidgetItem(f"{a4_reg_v:,}")
                item_a4_reg.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                self.table_history.setItem(row_idx, 9, item_a4_reg)

                item_a4_cov = QTableWidgetItem(f"{a4_cov_v:,}")
                item_a4_cov.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                if a4_cov_v > 0:
                    item_a4_cov.setForeground(QColor("#7c3aed"))
                    item_a4_cov.setFont(bold_font)
                self.table_history.setItem(row_idx, 10, item_a4_cov)

                item_tot = QTableWidgetItem(f"{r[11]:,}")
                item_tot.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                item_tot.setFont(bold_font)
                self.table_history.setItem(row_idx, 11, item_tot)

                self.table_history.setItem(row_idx, 12, QTableWidgetItem(f"{r[12]:,.0f} đ"))
                self.table_history.setItem(row_idx, 13, QTableWidgetItem(status_vn.get(r[13], r[13])))
                self.table_history.setItem(row_idx, 14, QTableWidgetItem(paid_vn.get(r[14], r[14])))
                # Lưu saved_path vào item data
                item_0 = self.table_history.item(row_idx, 0)
                if item_0:
                    item_0.setData(Qt.UserRole, r[15])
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
        job = get_print_job_by_id(job_id)
        if not job:
            QMessageBox.warning(self, "Thông báo", f"Không tìm thấy dữ liệu lượt in #{job_id}.")
            return

        path = job.get("saved_path") or job.get("pdf_path") or job.get("original_file_path")
        if not path or not os.path.exists(path):
            QMessageBox.warning(
                self, "Không tìm thấy file",
                f"File lưu trữ của lượt in #{job_id} không còn tồn tại trên đĩa:\n{path}"
            )
            return

        reply = QMessageBox.question(
            self, "In lại",
            f"Bạn có muốn nạp lại file '{job['title']}' (lượt #{job_id}) cùng cấu hình cũ vào hàng đợi không?"
        )
        if reply == QMessageBox.Yes:
            # Khoi phuc nguoi yeu cau & thong so cu
            if job.get("requester_id"):
                for i in range(self.cb_requesters.count()):
                    r = self.cb_requesters.itemData(i)
                    if r and r.get("id") == job["requester_id"]:
                        self.cb_requesters.setCurrentIndex(i)
                        break
            if job.get("printer_name"):
                for i in range(self.cb_printers.count()):
                    p = self.cb_printers.itemData(i)
                    if isinstance(p, dict) and p.get("windows_name") == job["printer_name"]:
                        self.cb_printers.setCurrentIndex(i)
                        break
            self.apply_preset_data(job)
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
            self.mark_history_and_reports_dirty()

    def load_report_data(self):
        # 1. Dashboard summary
        summary = get_dashboard_summary()
        self.lbl_dash_today.setText(
            f"Hôm nay: {summary['today_jobs']} lượt | {summary['today_sheets']:,} tờ "
            f"(A3: {summary.get('today_sheets_a3', 0):,} • "
            f"A4 thường: {summary.get('today_sheets_a4_regular', 0):,} • "
            f"A4 bìa: {summary.get('today_sheets_a4_cover', 0):,}) | "
            f"{summary['today_amount']:,.0f} đ"
        )
        self.lbl_dash_debt.setText(
            f"Tổng nợ chưa thu: {summary['unpaid_amount']:,.0f} đ ({summary['unpaid_jobs']} lượt chưa thu)"
        )

        # 2. Table report
        time_range = self.cb_report_time.currentData()
        req_reports = get_report_by_requesters(time_range)

        total_jobs = sum(int(r['job_count'] or 0) for r in req_reports)
        total_a3 = sum(int(r.get('total_sheets_a3') or 0) for r in req_reports)
        total_a4_reg = sum(int(r.get('total_sheets_a4_regular') or 0) for r in req_reports)
        total_a4_cov = sum(int(r.get('total_sheets_a4_cover') or 0) for r in req_reports)
        total_sheets = sum(int(r['total_sheets'] or 0) for r in req_reports)
        total_amt = sum(float(r['total_amount'] or 0) for r in req_reports)
        if hasattr(self, 'lbl_report_paper_summary'):
            self.lbl_report_paper_summary.setText(
                f"📊 Tổng hợp kỳ báo cáo ({total_jobs:,} lượt): Tổng {total_sheets:,} tờ  |  "
                f"📄 A3: {total_a3:,} tờ  |  📃 A4 thường: {total_a4_reg:,} tờ  |  "
                f"🎨 A4 bìa: {total_a4_cov:,} tờ  |  💰 {total_amt:,.0f} đ"
            )

        self.table_report.setUpdatesEnabled(False)
        self.table_report.clearContents()
        self.table_report.setRowCount(len(req_reports))
        type_vn = {"teacher": "Giáo viên", "class": "Lớp", "other": "Khác"}
        bold_font = QFont("Segoe UI", 9, QFont.Bold)

        for idx, r in enumerate(req_reports):
            a3_v = int(r.get('total_sheets_a3') or 0)
            a4_reg_v = int(r.get('total_sheets_a4_regular') or 0)
            a4_cov_v = int(r.get('total_sheets_a4_cover') or 0)

            self.table_report.setItem(idx, 0, QTableWidgetItem(str(r['id'])))
            self.table_report.setItem(idx, 1, QTableWidgetItem(r['name']))
            self.table_report.setItem(idx, 2, QTableWidgetItem(type_vn.get(r['type'], r['type'])))
            dept_or_grade = r.get('department') or (f"Khối {r['grade']}" if r.get('type') == 'class' and r.get('grade') else "")
            self.table_report.setItem(idx, 3, QTableWidgetItem(dept_or_grade))
            self.table_report.setItem(idx, 4, QTableWidgetItem(str(r['job_count'])))

            item_a3 = QTableWidgetItem(f"{a3_v:,}")
            item_a3.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
            if a3_v > 0:
                item_a3.setForeground(QColor("#b45309"))
                item_a3.setFont(bold_font)
            self.table_report.setItem(idx, 5, item_a3)

            item_a4_reg = QTableWidgetItem(f"{a4_reg_v:,}")
            item_a4_reg.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
            self.table_report.setItem(idx, 6, item_a4_reg)

            item_a4_cov = QTableWidgetItem(f"{a4_cov_v:,}")
            item_a4_cov.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
            if a4_cov_v > 0:
                item_a4_cov.setForeground(QColor("#7c3aed"))
                item_a4_cov.setFont(bold_font)
            self.table_report.setItem(idx, 7, item_a4_cov)

            item_tot = QTableWidgetItem(f"{r['total_sheets']:,}")
            item_tot.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
            item_tot.setFont(bold_font)
            self.table_report.setItem(idx, 8, item_tot)

            self.table_report.setItem(idx, 9, QTableWidgetItem(f"{r['total_amount']:,.0f} đ"))

            debt_item = QTableWidgetItem(f"{r['debt_amount']:,.0f} đ")
            if r['debt_amount'] > 0:
                debt_item.setForeground(QColor("#dc2626"))
                debt_item.setFont(bold_font)
            self.table_report.setItem(idx, 10, debt_item)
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
            append_job_to_excel_async(0)
            QMessageBox.information(self, "Thành công", f"Đã đánh dấu thu tiền thành công cho '{name}'.")
            self.mark_history_and_reports_dirty()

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

    def browse_storage_folder(self):
        d = QFileDialog.getExistingDirectory(self, "Chọn thư mục lưu trữ bản sao đề in (DeDaIn)")
        if d:
            self.txt_cfg_storage.setText(d)

    def browse_excel_file(self):
        f, _ = QFileDialog.getSaveFileName(self, "Chọn file Excel tổng hợp", self.txt_cfg_excel.text(), "File Excel (*.xlsx)")
        if f:
            self.txt_cfg_excel.setText(f)

    def open_printer_test_window(self):
        from app.ui.test_printer_window import PrinterTestWindow
        self._test_win = PrinterTestWindow()
        self._test_win.show()

    def save_general_settings(self):
        set_setting("storage_dir", self.txt_cfg_storage.text().strip())
        set_setting("excel_path", self.txt_cfg_excel.text().strip())
        if hasattr(self, 'cb_cfg_engine'):
            eng = self.cb_cfg_engine.currentData()
            set_setting("print_engine", eng)
            self.current_print_engine = eng
            self.update_config_summary()
        if hasattr(self, 'sp_cfg_gdi_dpi'):
            set_setting("gdi_render_dpi", str(self.sp_cfg_gdi_dpi.value()))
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
        self.load_teachers_table()
        self.load_requesters_dropdown(self.txt_search_req.text().strip())

    def delete_selected_teacher(self):
        selected = self.table_teachers.selectedItems()
        if not selected:
            QMessageBox.warning(self, "Thông báo", "Vui lòng chọn một giáo viên trong bảng để xóa!")
            return
        row = selected[0].row()
        req_id = int(self.table_teachers.item(row, 0).text())
        name = self.table_teachers.item(row, 1).text()
        reply = QMessageBox.question(
            self, "Xác nhận xóa",
            f"Bạn có chắc muốn ẩn/xóa giáo viên '{name}' khỏi danh mục chọn nhanh không?",
            QMessageBox.Yes | QMessageBox.No
        )
        if reply == QMessageBox.Yes:
            delete_requester(req_id)
            self.load_teachers_table()
            self.load_requesters_dropdown(self.txt_search_req.text().strip())

    def closeEvent(self, event):
        if self.batch_worker and self.batch_worker.isRunning():
            self.batch_worker.cancel()
            self.batch_worker.wait(3000)
        if self.worker and self.worker.isRunning():
            self.worker.wait(2000)
        if self.convert_worker and self.convert_worker.isRunning():
            self.convert_worker.wait(2000)
        super().closeEvent(event)
