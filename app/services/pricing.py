import math
import logging
from typing import Dict, Any
from app.db.models import get_price, get_setting, normalize_paper_name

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
    cover_mode: int = 0
) -> Dict[str, Any]:
    """
    Tinh so to giay, so mat in va thanh tien theo dung quy tac:
    - In 1 mat: so_to_moi_ban = so_trang
    - In 2 mat: so_to_moi_ban = ceil(so_trang / 2)
    - In 2 trang vao 1 mat (2-Up):
        + Neu 1 mat: 2 trang/to -> ceil(so_trang / 2)
        + Neu 2 mat: 4 trang/to -> ceil(so_trang / 4)
    - In Booklet: 1 to chua 4 trang -> so_to_moi_ban = ceil(so_trang / 4)
    - Tong so to = so_to_moi_ban * so_ban
    - Thanh tien = tong_so_to * don_gia (neu pricing_unit='sheet') hoac tong_so_mat * don_gia (neu pricing_unit='page')
    """
    if pages_count <= 0:
        pages_count = 1
    if copies <= 0:
        copies = 1

    norm_paper = normalize_paper_name(paper)
    unit_type = get_setting("pricing_unit", "sheet")  # 'sheet' (to) hoac 'page' (mat in)

    if is_booklet or duplex == 3:
        sheets_per_copy = math.ceil(pages_count / 4.0)
        sides_per_copy = math.ceil(pages_count / 2.0)
        duplex_for_price = 1
    elif nup == 2:
        sides_per_copy = math.ceil(pages_count / 2.0)
        if duplex in (1, 2):
            sheets_per_copy = math.ceil(pages_count / 4.0)
            duplex_for_price = 1
        else:
            sheets_per_copy = math.ceil(pages_count / 2.0)
            duplex_for_price = 0
    elif duplex in (1, 2):
        sheets_per_copy = math.ceil(pages_count / 2.0)
        sides_per_copy = pages_count
        duplex_for_price = 1
    else:
        sheets_per_copy = pages_count
        sides_per_copy = pages_count
        duplex_for_price = 0

    total_sheets = sheets_per_copy * copies
    total_sides = sides_per_copy * copies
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
        "total_sheets": total_sheets,
        "total_sides": total_sides,
        "total_pages": total_pages,
        "unit_price": unit_price,
        "amount": amount,
        "unit_type": unit_type,
        "paper": norm_paper,
    }
