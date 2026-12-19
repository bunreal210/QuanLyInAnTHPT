import math
import re
import unicodedata
from typing import Any, Dict, Tuple


def _strip_accents(value: Any) -> str:
    if not value:
        return ""
    text = str(value)
    nfkd = unicodedata.normalize("NFKD", text)
    no_accent = "".join(c for c in nfkd if not unicodedata.combining(c))
    no_accent = no_accent.replace("đ", "d").replace("Đ", "D")
    return no_accent.lower().strip()


def normalize_paper_size(paper: Any) -> str:
    """Chuan hoa ten kho giay tu driver may in (vd: 'A4 (210 x 297 mm)' -> 'A4')."""
    if not paper:
        return "A4"
    p = str(paper).strip().upper()
    for std in ("A3", "A4", "A5", "B4", "B5", "LETTER", "LEGAL"):
        if p == std or re.search(rf"\b{std}\b", p):
            if std == "LETTER":
                return "Letter"
            if std == "LEGAL":
                return "Legal"
            return std
    if "11" in p and "17" in p:
        return "A3"
    return str(paper).strip()


def is_cover_media_type(media_type: Any) -> bool:
    """Nhan dien chat lieu giay bia / giay day tu chuoi media_type cua driver hoac UI."""
    clean = _strip_accents(media_type)
    if not clean or clean in ("0", "none", "auto"):
        return False
    if any(skip in clean for skip in ("mac dinh", "plain", "normal", "thin")):
        return False
    keywords = ("bia", "cover", "thick", "card", "heavy", "giay day")
    return any(kw in clean for kw in keywords)


def calculate_paper_sheet_breakdown(
    pages_count: int,
    copies: int = 1,
    paper: str = "A4",
    duplex: int = 1,
    is_booklet: bool = False,
    nup: int = 1,
    cover_mode: int = 0,
    media_type: Any = "",
) -> Dict[str, Any]:
    """
    Tinh chi tiet so to giay theo 3 nhom: A3, A4 thuong, A4 bia (va kho khac neu co).
    Ham thuan khong phu thuoc DB/UI de tranh circular import.
    """
    try:
        pages_count = max(1, int(pages_count or 1))
    except (ValueError, TypeError):
        pages_count = 1
    try:
        copies = max(1, int(copies or 1))
    except (ValueError, TypeError):
        copies = 1
    try:
        cover_mode = int(cover_mode or 0)
    except (ValueError, TypeError):
        cover_mode = 0
    try:
        duplex = int(duplex if duplex is not None else 1)
    except (ValueError, TypeError):
        duplex = 1
    try:
        nup = int(nup or 1)
    except (ValueError, TypeError):
        nup = 1

    norm_paper = normalize_paper_size(paper)
    all_cover_by_media = cover_mode == 0 and is_cover_media_type(media_type)
    is_duplex_mode = duplex in (1, 2)

    if is_booklet or duplex == 3:
        total_per_copy = math.ceil(pages_count / 4.0)
        sides_per_copy = math.ceil(pages_count / 2.0)
        if cover_mode == 3 or all_cover_by_media:
            cover_sheets_per_copy = total_per_copy
            body_sheets_per_copy = 0
        elif cover_mode in (1, 2):
            cover_sheets_per_copy = 1
            body_sheets_per_copy = max(0, total_per_copy - 1)
        else:
            cover_sheets_per_copy = 0
            body_sheets_per_copy = total_per_copy
    elif nup == 2:
        imposed_pages = math.ceil(pages_count / 2.0)
        sides_per_copy = imposed_pages
        if cover_mode == 3 or all_cover_by_media:
            cover_sheets_per_copy = math.ceil(imposed_pages / 2.0) if is_duplex_mode else imposed_pages
            body_sheets_per_copy = 0
        elif cover_mode == 1:
            cover_sheets_per_copy = 1
            rem = max(0, imposed_pages - 1)
            body_sheets_per_copy = math.ceil(rem / 2.0) if is_duplex_mode else rem
        elif cover_mode == 2:
            cover_sheets_per_copy = 2 if imposed_pages >= 2 else 1
            rem = max(0, imposed_pages - 2)
            body_sheets_per_copy = math.ceil(rem / 2.0) if is_duplex_mode else rem
        else:
            cover_sheets_per_copy = 0
            body_sheets_per_copy = math.ceil(imposed_pages / 2.0) if is_duplex_mode else imposed_pages
    else:
        sides_per_copy = pages_count
        if cover_mode == 3 or all_cover_by_media:
            cover_sheets_per_copy = math.ceil(pages_count / 2.0) if is_duplex_mode else pages_count
            body_sheets_per_copy = 0
        elif cover_mode == 1:
            cover_sheets_per_copy = 1
            rem = max(0, pages_count - 1)
            body_sheets_per_copy = math.ceil(rem / 2.0) if is_duplex_mode else rem
        elif cover_mode == 2:
            cover_sheets_per_copy = 2 if pages_count >= 2 else 1
            rem = max(0, pages_count - 2)
            body_sheets_per_copy = math.ceil(rem / 2.0) if is_duplex_mode else rem
        else:
            cover_sheets_per_copy = 0
            body_sheets_per_copy = math.ceil(pages_count / 2.0) if is_duplex_mode else pages_count

    sheets_per_copy = cover_sheets_per_copy + body_sheets_per_copy
    total_cover = cover_sheets_per_copy * copies
    total_body = body_sheets_per_copy * copies
    total_sheets = total_cover + total_body
    total_sides = sides_per_copy * copies

    if norm_paper == "A3":
        sheets_a3 = total_sheets
        sheets_a4_regular = 0
        sheets_a4_cover = 0
        sheets_other = 0
    elif norm_paper == "A4":
        sheets_a3 = 0
        sheets_a4_regular = total_body
        sheets_a4_cover = total_cover
        sheets_other = 0
    else:
        sheets_a3 = 0
        sheets_a4_regular = 0
        sheets_a4_cover = 0
        sheets_other = total_sheets

    return {
        "paper": norm_paper,
        "sheets_per_copy": sheets_per_copy,
        "sides_per_copy": sides_per_copy,
        "cover_sheets_per_copy": cover_sheets_per_copy,
        "body_sheets_per_copy": body_sheets_per_copy,
        "total_sheets": total_sheets,
        "total_sides": total_sides,
        "sheets_a3": sheets_a3,
        "sheets_a4_regular": sheets_a4_regular,
        "sheets_a4_cover": sheets_a4_cover,
        "sheets_other": sheets_other,
    }


def _safe_int(val: Any, default: int = 0) -> int:
    try:
        if val is None or val == "":
            return default
        return int(val)
    except (ValueError, TypeError):
        return default


def resolve_job_paper_breakdown(job: Dict[str, Any]) -> Tuple[int, int, int]:
    """
    Tra ve (sheets_a3, sheets_a4_regular, sheets_a4_cover) cho mot ban ghi job.
    Ho tro tuong thich du lieu cu / cloud sync thieu cot phan loai.
    """
    has_all_keys = all(k in job for k in ("sheets_a3", "sheets_a4_regular", "sheets_a4_cover"))
    cur_a3 = max(0, _safe_int(job.get("sheets_a3"), 0))
    cur_a4_reg = max(0, _safe_int(job.get("sheets_a4_regular"), 0))
    cur_a4_cov = max(0, _safe_int(job.get("sheets_a4_cover"), 0))
    total_sheets = max(0, _safe_int(job.get("sheets"), 0))

    if (cur_a3 + cur_a4_reg + cur_a4_cov) > 0:
        return (cur_a3, cur_a4_reg, cur_a4_cov)
    if has_all_keys and total_sheets == 0:
        return (0, 0, 0)
    if total_sheets == 0:
        return (0, 0, 0)

    norm_paper = normalize_paper_size(job.get("paper") or "A4")
    if norm_paper == "A3":
        return (total_sheets, 0, 0)
    if norm_paper == "A4":
        cover_mode = _safe_int(job.get("cover_mode"), 0)
        media_type = job.get("media_type", "")
        duplex = _safe_int(job.get("duplex"), 1)
        layout_mode = str(job.get("layout_mode") or "standard").strip().lower()
        is_booklet = layout_mode == "booklet" or duplex == 3
        nup = 2 if layout_mode == "2up" else 1

        if cover_mode == 3 or (cover_mode == 0 and is_cover_media_type(media_type)):
            return (0, 0, total_sheets)
        if cover_mode in (1, 2):
            bd = calculate_paper_sheet_breakdown(
                pages_count=max(1, _safe_int(job.get("pages"), 1)),
                copies=max(1, _safe_int(job.get("copies"), 1)),
                paper=norm_paper,
                duplex=duplex,
                is_booklet=is_booklet,
                nup=nup,
                cover_mode=cover_mode,
                media_type=media_type,
            )
            a4_cover = min(total_sheets, bd["sheets_a4_cover"])
            a4_regular = max(0, total_sheets - a4_cover)
            return (0, a4_regular, a4_cover)
        return (0, total_sheets, 0)

    return (0, 0, 0)


def format_cover_mode_vn(cover_mode: Any) -> str:
    mode = _safe_int(cover_mode, 0)
    return {
        0: "Không bìa",
        1: "Bìa trước",
        2: "Bìa trước & sau",
        3: "Toàn bộ bìa",
    }.get(mode, "Không bìa")


def format_sheet_breakdown_short(
    sheets_a3: int,
    sheets_a4_regular: int,
    sheets_a4_cover: int,
    total_sheets: int = 0,
) -> str:
    """Tao chuoi tom tat ngan gon so to theo loai giay cho UI."""
    a3 = max(0, _safe_int(sheets_a3, 0))
    a4_reg = max(0, _safe_int(sheets_a4_regular, 0))
    a4_cov = max(0, _safe_int(sheets_a4_cover, 0))
    parts = []
    if a3 > 0:
        parts.append(f"{a3:,} tờ A3")
    if a4_cov > 0:
        parts.append(f"{a4_cov:,} tờ A4 bìa")
    if a4_reg > 0:
        parts.append(f"{a4_reg:,} tờ A4 thường")
    if parts:
        return " + ".join(parts)
    tot = max(0, _safe_int(total_sheets, 0))
    return f"{tot:,} tờ"
