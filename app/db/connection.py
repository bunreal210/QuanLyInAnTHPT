import os
import sys
import sqlite3
import socket
import logging
import shutil

from app.services.paper_stats import resolve_job_paper_breakdown

logger = logging.getLogger("print_manager.db")

DEFAULT_PRESETS = [
    ("📄 Đề thi A4 chuẩn (2 mặt, Đen trắng)", None, 'auto', 'A4', 1, 1, 0, 'standard', 0, 0, 'auto', 1, 'auto', "In đề thi / kiểm tra 2 mặt chuẩn A4"),
    ("📖 Sách Booklet A4 (Gập đôi, Ghim giữa)", None, 'auto', 'A4', 1, 2, 0, 'booklet', 3, 0, 'auto', 1, 'auto', "Đóng sách Booklet A4 gập đôi ghim giữa"),
    ("📖 Sách Booklet A3 (Khổ A3 gập đôi ra sách A4)", None, 'auto', 'A3', 1, 2, 0, 'booklet', 3, 0, 'auto', 1, 'auto', "Tài liệu A3 gập đôi thành sách A4"),
    ("📑 In 2 trang vào 1 mặt (2-Up tiết kiệm giấy)", None, 'auto', 'A4', 1, 1, 0, '2up', 0, 0, 'auto', 1, 'auto', "Ghép 2 trang tài liệu lên 1 mặt giấy"),
    ("📌 Đề thi A4 kèm 1 ghim góc", None, 'auto', 'A4', 1, 1, 0, 'standard', 1, 0, 'auto', 1, 'auto', "Đề thi nhiều trang dập 1 ghim góc trên trái"),
    ("📌 Tài liệu dày kèm 2 ghim gáy", None, 'auto', 'A4', 1, 1, 0, 'standard', 2, 0, 'auto', 1, 'auto', "Tài liệu chuyên đề dập 2 ghim mép gáy"),
    ("🎨 Bìa Khay 2 + Ruột 2 mặt (Giáo trình)", None, 'auto', 'A4', 1, 1, 0, 'standard', 0, 1, 'tray1', 1, 'auto', "Trang 1 lấy từ Khay 2 (giấy bìa), ruột in 2 mặt từ Khay 1"),
    ("Phiếu học tập (A4, 1 mặt, Đen trắng)", None, 'auto', 'A4', 1, 0, 0, 'standard', 0, 0, 'auto', 1, 'auto', "Phiếu học tập hoặc đề 1 mặt đơn"),
]

def is_dir_writable(path: str) -> bool:
    """Kiem tra xem thu muc co the ghi duoc hay khong"""
    try:
        os.makedirs(path, exist_ok=True)
        test_file = os.path.join(path, f".write_test_{os.getpid()}")
        with open(test_file, "w") as f:
            f.write("ok")
        os.remove(test_file)
        return True
    except Exception:
        return False

_APP_DIR = None

def get_app_dir() -> str:
    """
    Xac dinh thu muc luu tru du lieu (CSDL, log, config, backups):
    1. Chay Dev: nam tai thu muc goc du an.
    2. Chay Portable (USB/Desktop): neu thu muc chua exe co quyen ghi thi luu truc tiep ben canh exe.
    3. Cai dat trong Program Files (hoac thu muc he thong khong co quyen ghi): 
       Tu dong su dung %LOCALAPPDATA%\\QuanLyInAn (chuan Windows, luon co quyen ghi day du).
    """
    global _APP_DIR
    if _APP_DIR:
        return _APP_DIR

    if getattr(sys, 'frozen', False):
        exe_dir = os.path.dirname(sys.executable)
        program_files = os.environ.get("ProgramFiles", r"C:\Program Files")
        program_files_x86 = os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")
        is_in_program_files = (
            exe_dir.lower().startswith(program_files.lower()) or
            exe_dir.lower().startswith(program_files_x86.lower())
        )

        # Neu khong nam trong Program Files va thu muc exe_dir co quyen ghi -> dung thu muc do (Portable)
        if not is_in_program_files and is_dir_writable(os.path.join(exe_dir, "data")):
            _APP_DIR = exe_dir
            return _APP_DIR

        # Nguoc lai: Dung AppData cua Windows
        local_app_data = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
        _APP_DIR = os.path.join(local_app_data, "QuanLyInAn")
    else:
        dev_dir = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
        _APP_DIR = dev_dir

    os.makedirs(_APP_DIR, exist_ok=True)
    return _APP_DIR

def get_data_dir() -> str:
    d = os.path.join(get_app_dir(), "data")
    os.makedirs(d, exist_ok=True)
    return d

def get_default_db_path() -> str:
    return os.path.join(get_data_dir(), "print_manager.db")

APP_DIR = get_app_dir()
DEFAULT_DATA_DIR = os.path.join(APP_DIR, "data")
DEFAULT_DB_PATH = get_default_db_path()

# Cache current DB path
_CURRENT_DB_PATH = None

def get_machine_name():
    """Lay ten may tinh Windows hien tai (ho tro phan biet 2 may)"""
    return socket.gethostname()

def get_database_path():
    """Lay duong dan database hien tai tu file config hoac mac dinh"""
    global _CURRENT_DB_PATH
    if _CURRENT_DB_PATH:
        return _CURRENT_DB_PATH

    app_dir = get_app_dir()
    # Kiem tra file config cuc bo local_config.txt neu co
    config_file = os.path.join(app_dir, "local_config.txt")
    if os.path.exists(config_file):
        try:
            with open(config_file, "r", encoding="utf-8") as f:
                path = f.read().strip()
                if path and os.path.exists(os.path.dirname(path)):
                    _CURRENT_DB_PATH = path
                    return _CURRENT_DB_PATH
        except Exception as e:
            logger.warning(f"Loi doc local_config.txt: {e}")

    default_path = get_default_db_path()

    # Neu database trong AppData chua co, copy database khoi tao tu ban cai dat (neu co)
    if not os.path.exists(default_path) and getattr(sys, 'frozen', False):
        exe_dir = os.path.dirname(sys.executable)
        candidates = [
            os.path.join(exe_dir, "data", "print_manager.db"),
            os.path.join(exe_dir, "_internal", "data", "print_manager.db"),
        ]
        for c in candidates:
            if os.path.isfile(c) and os.path.getsize(c) > 0:
                try:
                    shutil.copy2(c, default_path)
                    logger.info(f"Da sao chep database khoi tao tu {c} sang {default_path}")
                    break
                except Exception as e:
                    logger.warning(f"Khong the sao chep database ban dau tu {c}: {e}")

    _CURRENT_DB_PATH = default_path
    return _CURRENT_DB_PATH

def reset_database_path_cache():
    """Dat lai cache duong dan database (huu ich khi test hoac doi DB)"""
    global _CURRENT_DB_PATH
    _CURRENT_DB_PATH = None

def set_database_path(new_path, persist_config: bool = True):
    """Luu duong dan database moi (khi nguoi dung tro sang thu muc mang dung chung 2 may)"""
    global _CURRENT_DB_PATH
    dir_name = os.path.dirname(new_path)
    if dir_name:
        os.makedirs(dir_name, exist_ok=True)
    _CURRENT_DB_PATH = new_path
    if persist_config:
        config_file = os.path.join(get_app_dir(), "local_config.txt")
        with open(config_file, "w", encoding="utf-8") as f:
            f.write(new_path)
    logger.info(f"Da chuyen duong dan database sang: {new_path}")
    init_db()

def get_connection():
    """Tao ket noi SQLite voi che do WAL, cache toi uu may yeu va Memory-Mapped I/O doc dia HDD sieu toc"""
    db_path = get_database_path()
    conn = sqlite3.connect(db_path, timeout=15.0)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA journal_mode = WAL;")
    conn.execute("PRAGMA busy_timeout = 10000;")
    conn.execute("PRAGMA foreign_keys = ON;")
    conn.execute("PRAGMA synchronous = NORMAL;")
    conn.execute("PRAGMA cache_size = -16000;") # 16MB cache vua van khong chiem RAM may yeu
    conn.execute("PRAGMA temp_store = MEMORY;")
    conn.execute("PRAGMA mmap_size = 33554432;") # 32MB Memory-Mapped I/O tang toc doc CSDL tren o dia HDD
    return conn

def init_db():
    """Khoi tao database theo schema va chen du lieu co dinh ban dau"""
    db_path = get_database_path()
    schema_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "schema.sql")

    if not os.path.exists(schema_path):
        raise FileNotFoundError(f"Khong tim thay file schema: {schema_path}")

    with open(schema_path, "r", encoding="utf-8") as f:
        schema_sql = f.read()

    conn = get_connection()
    try:
        with conn:
            conn.executescript(schema_sql)
            # Migration: Dam bao cot student_count ton tai trong requesters
            cur = conn.cursor()
            cur.execute("PRAGMA table_info(requesters)")
            cols = [col[1] for col in cur.fetchall()]
            if "student_count" not in cols:
                conn.execute("ALTER TABLE requesters ADD COLUMN student_count INTEGER DEFAULT 0;")
                logger.info("Da chay migration them cot student_count vao bang requesters.")

            # Migration cho bang printers
            cur.execute("PRAGMA table_info(printers)")
            pr_cols = [col[1] for col in cur.fetchall()]
            new_printer_cols = [
                ("driver_name", "TEXT"),
                ("port_name", "TEXT"),
                ("default_devmode_b64", "TEXT"),
            ]
            for c_name, c_type in new_printer_cols:
                if c_name not in pr_cols:
                    conn.execute(f"ALTER TABLE printers ADD COLUMN {c_name} {c_type};")
                    logger.info(f"Da chay migration them cot {c_name} vao bang printers.")

            # Migration cho bang presets (ho tro 6 tinh nang cau hinh chuyen sau & Driver DEVMODE)
            cur.execute("PRAGMA table_info(presets)")
            p_cols = [col[1] for col in cur.fetchall()]
            new_preset_cols = [
                ("printer_name", "TEXT"),
                ("original_paper", "TEXT NOT NULL DEFAULT 'auto'"),
                ("paper_code", "INTEGER DEFAULT 0"),
                ("fit_to_paper", "INTEGER NOT NULL DEFAULT 1"),
                ("layout_mode", "TEXT NOT NULL DEFAULT 'standard'"),
                ("staple", "INTEGER NOT NULL DEFAULT 0"),
                ("cover_mode", "INTEGER NOT NULL DEFAULT 0"),
                ("tray", "TEXT NOT NULL DEFAULT 'auto'"),
                ("tray_code", "INTEGER DEFAULT 0"),
                ("media_type", "INTEGER DEFAULT 0"),
                ("resolution_dpi", "INTEGER DEFAULT 0"),
                ("collate_copies", "INTEGER NOT NULL DEFAULT 1"),
                ("scale_mode", "TEXT NOT NULL DEFAULT 'fit'"),
                ("scale_percent", "INTEGER NOT NULL DEFAULT 100"),
                ("copies", "INTEGER NOT NULL DEFAULT 1"),
                ("devmode_b64", "TEXT"),
                ("driver_summary", "TEXT"),
            ]
            for c_name, c_type in new_preset_cols:
                if c_name not in p_cols:
                    conn.execute(f"ALTER TABLE presets ADD COLUMN {c_name} {c_type};")
                    logger.info(f"Da chay migration them cot {c_name} vao bang presets.")

            # Migration cho bang print_jobs
            cur.execute("PRAGMA table_info(print_jobs)")
            pj_cols = [col[1] for col in cur.fetchall()]
            new_pj_cols = [
                ("original_paper", "TEXT DEFAULT 'auto'"),
                ("layout_mode", "TEXT DEFAULT 'standard'"),
                ("staple", "INTEGER DEFAULT 0"),
                ("cover_mode", "INTEGER DEFAULT 0"),
                ("tray", "TEXT DEFAULT 'auto'"),
                ("media_type", "TEXT"),
                ("resolution_dpi", "INTEGER DEFAULT 0"),
                ("orientation", "TEXT DEFAULT 'auto'"),
                ("collate_copies", "INTEGER DEFAULT 1"),
                ("scale_mode", "TEXT DEFAULT 'fit'"),
                ("print_engine", "TEXT DEFAULT 'gdi'"),
                ("driver_summary", "TEXT"),
                ("sheets_a3", "INTEGER NOT NULL DEFAULT 0"),
                ("sheets_a4_regular", "INTEGER NOT NULL DEFAULT 0"),
                ("sheets_a4_cover", "INTEGER NOT NULL DEFAULT 0"),
            ]
            for c_name, c_type in new_pj_cols:
                if c_name not in pj_cols:
                    conn.execute(f"ALTER TABLE print_jobs ADD COLUMN {c_name} {c_type};")
                    logger.info(f"Da chay migration them cot {c_name} vao bang print_jobs.")

            # Backfill an toan & idempotent cho cac ban ghi print_jobs cu
            cur.execute("""
                SELECT id, paper, pages, copies, sheets, duplex, layout_mode, cover_mode, media_type
                FROM print_jobs
                WHERE COALESCE(sheets, 0) > 0
                  AND COALESCE(sheets_a3, 0) = 0
                  AND COALESCE(sheets_a4_regular, 0) = 0
                  AND COALESCE(sheets_a4_cover, 0) = 0
            """)
            legacy_rows = cur.fetchall()
            if legacy_rows:
                updates = []
                for lrow in legacy_rows:
                    a3, a4_reg, a4_cov = resolve_job_paper_breakdown(dict(lrow))
                    if (a3, a4_reg, a4_cov) != (0, 0, 0):
                        updates.append((a3, a4_reg, a4_cov, lrow["id"]))
                if updates:
                    conn.executemany(
                        "UPDATE print_jobs SET sheets_a3 = ?, sheets_a4_regular = ?, sheets_a4_cover = ? WHERE id = ?",
                        updates
                    )
                    logger.info(f"Da backfill phan loai giay cho {len(updates)} luot in cu.")

            # Indexes toi uu hieu nang cho Dashboard & Bao cao
            conn.execute("CREATE INDEX IF NOT EXISTS idx_print_jobs_dashboard ON print_jobs(status, paid_status, is_free);")
            conn.execute("CREATE INDEX IF NOT EXISTS idx_print_jobs_created_status ON print_jobs(created_at, status);")
            conn.execute("CREATE INDEX IF NOT EXISTS idx_requesters_type_active ON requesters(type, active);")

            _seed_default_data(conn)
        logger.info(f"Khoi tao database thanh cong tai: {db_path}")
    finally:
        conn.close()

def _seed_default_data(conn):
    """Nap 42 lop co dinh, cai dat he thong va cac mau in mac dinh neu chua co"""
    cursor = conn.cursor()

    # 1. Kiem tra va nap 42 lop hoc: 10A1 -> 10A14, 11A1 -> 11A14, 12A1 -> 12A14
    cursor.execute("SELECT COUNT(*) FROM requesters WHERE type = 'class'")
    class_count = cursor.fetchone()[0]
    if class_count == 0:
        logger.info("Dang nap 42 lop hoc co dinh (Khoi 10, 11, 12)...")
        classes_data = []
        for grade in [10, 11, 12]:
            for num in range(1, 15):
                class_name = f"{grade}A{num}"
                classes_data.append((class_name, 'class', None, grade, f"Lop {class_name}"))
        cursor.executemany(
            "INSERT INTO requesters (name, type, department, grade, note) VALUES (?, ?, ?, ?, ?)",
            classes_data
        )

    # 2. Nap cai dat mac dinh vao bang settings
    default_settings = [
        ('storage_dir', 'D:\\DeDaIn'),
        ('excel_path', 'D:\\DeDaIn\\TongHopInAn.xlsx'),
        ('pricing_unit', 'sheet'), # 'sheet' (theo to giay) hoac 'page' (theo mat in)
        ('unaccent_folder_name', '0'), # 0: giu nguyen tieng Viet co dau, 1: bo dau
        ('save_converted_pdf', '1'), # 1: luu ca file PDF da chuyen doi, 0: chi luu file goc
        ('warn_high_pages_threshold', '100'), # Canh bao neu so trang vuot nguon
        ('warn_high_copies_threshold', '100'), # Canh bao neu so ban in qua lon
        ('sumatra_path', ''), # De trong de he thong tu dong nhan dien duong dan chinh xac theo runtime
        ('libreoffice_path', ''), # Tu do tim neu de trong
        ('backup_dir', os.path.join(APP_DIR, "backups")),
        ('auto_backup_days', '30'),
        ('print_engine', 'gdi'), # 'gdi' (Windows Driver GDI day du DEVMODE) hoac 'sumatra'
        ('gdi_render_dpi', '300')
    ]
    for key, val in default_settings:
        cursor.execute("INSERT OR IGNORE INTO settings (key, value) VALUES (?, ?)", (key, val))

    # Tu dong don dep sumatra_path neu dang tro vao duong dan temp _MEI cu hoac khong ton tai
    try:
        cursor.execute("SELECT value FROM settings WHERE key = 'sumatra_path'")
        row = cursor.fetchone()
        if row and row[0]:
            val = str(row[0])
            if "_MEI" in val or not os.path.exists(val):
                cursor.execute("UPDATE settings SET value = '' WHERE key = 'sumatra_path'")
    except Exception:
        pass

    # 3. Nap bang gia mac dinh (to hop chung: NULL cho printer_id nghia la ap dung moi may)
    cursor.execute("SELECT COUNT(*) FROM price_rules")
    if cursor.fetchone()[0] == 0:
        default_prices = [
            (None, 'A4', 0, 0, 250.0, 'sheet'), # A4 trang den 1 mat: 250d/to
            (None, 'A4', 0, 1, 350.0, 'sheet'), # A4 trang den 2 mat: 350d/to
            (None, 'A4', 1, 0, 1000.0, 'sheet'), # A4 mau 1 mat: 1000d/to
            (None, 'A4', 1, 1, 1500.0, 'sheet'), # A4 mau 2 mat: 1500d/to
            (None, 'A3', 0, 0, 500.0, 'sheet'), # A3 trang den 1 mat: 500d/to
            (None, 'A3', 0, 1, 700.0, 'sheet'), # A3 trang den 2 mat: 700d/to
            (None, 'A3', 1, 0, 2000.0, 'sheet'), # A3 mau 1 mat: 2000d/to
            (None, 'A3', 1, 1, 3000.0, 'sheet'), # A3 mau 2 mat: 3000d/to
        ]
        cursor.executemany(
            "INSERT INTO price_rules (printer_id, paper, color, duplex, price_per_unit, unit_type) VALUES (?, ?, ?, ?, ?, ?)",
            default_prices
        )

    # 4. Nap mau cau hinh in cai san (presets) - chi nap 1 lan duy nhat de nguoi dung co the xoa vinh vien
    cursor.execute("SELECT value FROM settings WHERE key = 'presets_seeded'")
    if not cursor.fetchone():
        cursor.execute("SELECT COUNT(*) FROM presets")
        if cursor.fetchone()[0] == 0:
            cursor.executemany(
                """INSERT INTO presets
                   (name, printer_id, original_paper, paper, fit_to_paper, duplex, color, layout_mode, staple, cover_mode, tray, copies, orientation, note)
                   VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                DEFAULT_PRESETS
            )
        cursor.execute("INSERT OR REPLACE INTO settings (key, value) VALUES ('presets_seeded', '1')")
