import logging
from typing import Dict, Any
from app.db.models import get_price, get_setting, normalize_paper_name
from app.services.paper_stats import calculate_paper_sheet_breakdown

logger = logging.getLogger("print_manager.pricing")


def calculate_print_cost(
    pages_count: int,
    copies: int = 1,
    printer_id: int = None,
    paper: str = "A4",
    duplex: int = 1,  # 0: 1 mat, 1: 2 mat lat dai, 2: 2 mat lat ngan, 3: booklet
    color: int = 0,   # 0: den trang, 1: mau
    is_booklet: bool = False,
    nup: int = 1,
    cover_mode: int = 0,
    media_type: Any = ""
) -> Dict[str, Any]:
    """
    Tinh so to giay, so mat in, phan loai A3 / A4 thuong / A4 bia va thanh tien theo dung quy tac:
    - In 1 mat: so_to_moi_ban = so_trang
    - In 2 mat: so_to_moi_ban = ceil(so_trang / 2)
    - In 2 trang vao 1 mat (2-Up):
        + Neu 1 mat: 2 trang/to -> ceil(so_trang / 2)
        + Neu 2 mat: 4 trang/to -> ceil(so_trang / 4)
    - In Booklet: 1 to chua 4 trang -> so_to_moi_ban = ceil(so_trang / 4)
    - Tach bia (cover_mode 1, 2, 3) hoac media_type giay bia: tinh rieng so to bia va ruot.
    - Tong so to = so_to_moi_ban * so_ban
    - Thanh tien = tong_so_to * don_gia (neu pricing_unit='sheet') hoac tong_so_mat * don_gia (neu pricing_unit='page')
    """
    if pages_count <= 0:
        pages_count = 1
    if copies <= 0:
        copies = 1

    norm_paper = normalize_paper_name(paper)
    unit_type = get_setting("pricing_unit", "sheet")  # 'sheet' (to) hoac 'page' (mat in)

    bd = calculate_paper_sheet_breakdown(
        pages_count=pages_count,
        copies=copies,
        paper=norm_paper,
        duplex=duplex,
        is_booklet=is_booklet,
        nup=nup,
        cover_mode=cover_mode,
        media_type=media_type,
    )

    if is_booklet or duplex == 3:
        duplex_for_price = 1
    elif nup == 2:
        duplex_for_price = 1 if duplex in (1, 2) else 0
    elif duplex in (1, 2):
        duplex_for_price = 1
    else:
        duplex_for_price = 0

    sheets_per_copy = bd["sheets_per_copy"]
    sides_per_copy = bd["sides_per_copy"]
    total_sheets = bd["total_sheets"]
    total_sides = bd["total_sides"]
    total_pages = pages_count * copies

    unit_price = get_price(
        printer_id=printer_id,
        paper=norm_paper,
        color=color,
        duplex=duplex_for_price,
        unit_type=unit_type
    )

    if unit_type == "page":
        amount = total_sides * unit_price
    else:
        amount = total_sheets * unit_price

    return {
        "pages_per_copy": pages_count,
        "copies": copies,
        "sheets_per_copy": sheets_per_copy,
        "sides_per_copy": sides_per_copy,
        "cover_sheets_per_copy": bd["cover_sheets_per_copy"],
        "body_sheets_per_copy": bd["body_sheets_per_copy"],
        "total_sheets": total_sheets,
        "total_sides": total_sides,
        "total_pages": total_pages,
        "sheets_a3": bd["sheets_a3"],
        "sheets_a4_regular": bd["sheets_a4_regular"],
        "sheets_a4_cover": bd["sheets_a4_cover"],
        "sheets_other": bd["sheets_other"],
        "unit_price": unit_price,
        "amount": amount,
        "unit_type": unit_type,
        "paper": norm_paper,
    }
