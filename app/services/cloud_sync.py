import datetime
import json
import logging
import os
from typing import Any, Dict, List, Tuple

from app.db.connection import get_connection, get_machine_name
from app.db.models import get_setting, invalidate_requesters_cache, set_setting
from app.services.paper_stats import resolve_job_paper_breakdown

logger = logging.getLogger("print_manager.cloud_sync")


def get_cloud_sync_folder() -> str:
    """Lay thu muc dong bo dam may (Google Drive, OneDrive...) tu cai dat"""
    return get_setting("cloud_sync_folder", "")


def set_cloud_sync_folder(folder_path: str):
    """Thiet lap thu muc dong bo dam may"""
    if folder_path and os.path.exists(folder_path):
        set_setting("cloud_sync_folder", folder_path)
        logger.info(f"Da dat thu muc dong bo dam may: {folder_path}")


def export_sync_package(cloud_dir: str = None) -> Tuple[bool, str]:
    """
    Xuat tat ca cac ban ghi print_jobs va requesters cua may nay
    thanh file JSON trong thu muc dam may de may kia nap vao.
    Ten file: sync_<machine_name>.json
    """
    if not cloud_dir:
        cloud_dir = get_cloud_sync_folder()

    if not cloud_dir or not os.path.exists(cloud_dir):
        return False, "Chưa cấu hình thư mục đồng bộ đám mây (Google Drive/OneDrive) hoặc thư mục không tồn tại."

    machine = get_machine_name()
    sync_file = os.path.join(cloud_dir, f"sync_{machine}.json")

    conn = get_connection()
    try:
        cur = conn.cursor()
        cur.execute("SELECT * FROM print_jobs WHERE machine_name = ?", (machine,))
        jobs = [dict(r) for r in cur.fetchall()]

        cur.execute("SELECT id, name, type, department, grade, student_count, note, active FROM requesters")
        requesters = [dict(r) for r in cur.fetchall()]

        data = {
            "version": "2.0",
            "machine_name": machine,
            "exported_at": datetime.datetime.now().isoformat(),
            "requesters": requesters,
            "jobs": jobs
        }

        tmp_file = sync_file + ".tmp"
        with open(tmp_file, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)

        os.replace(tmp_file, sync_file)

        msg = f"Đã xuất {len(jobs)} bản ghi in từ máy [{machine}] sang đám mây."
        logger.info(msg)
        return True, msg
    except Exception as e:
        logger.error(f"Loi xuat goi dong bo: {e}")
        return False, f"Lỗi xuất đồng bộ: {str(e)}"
    finally:
        conn.close()


def import_sync_packages(cloud_dir: str = None) -> Tuple[bool, str]:
    """
    Quet thu muc dam may, tim file sync cua CAC MAY KHAC va nap vao CSDL cua may nay.
    Tu dong anh xa requester theo (name, type) de khong trung lap va cap nhat trang thai thanh toan/huy.
    """
    if not cloud_dir:
        cloud_dir = get_cloud_sync_folder()

    if not cloud_dir or not os.path.exists(cloud_dir):
        return False, "Chưa cấu hình hoặc không tìm thấy thư mục đám mây."

    my_machine = get_machine_name()
    conn = get_connection()
    total_imported_jobs = 0
    total_updated_jobs = 0
    total_synced_reqs = 0

    try:
        for fname in os.listdir(cloud_dir):
            if fname.startswith("sync_") and fname.endswith(".json") and not fname.startswith(f"sync_{my_machine}"):
                file_path = os.path.join(cloud_dir, fname)
                try:
                    with open(file_path, "r", encoding="utf-8") as f:
                        data = json.load(f)
                except Exception as read_err:
                    logger.warning(f"Chua the doc file {fname} (co the dang dong bo): {read_err}")
                    continue

                source_machine = data.get("machine_name", "UNKNOWN")
                jobs = data.get("jobs", [])
                requesters = data.get("requesters", [])

                with conn:
                    cur = conn.cursor()

                    # Build lookup of existing local requesters by normalized (name, type)
                    cur.execute("SELECT id, name, type FROM requesters")
                    local_lookup: Dict[Tuple[str, str], int] = {}
                    for lr in cur.fetchall():
                        key = (str(lr["name"]).strip().lower(), str(lr["type"]).strip().lower())
                        local_lookup[key] = int(lr["id"])

                    id_map: Dict[int, int] = {}
                    for r in requesters:
                        r_name = str(r.get("name") or "").strip()
                        r_type = str(r.get("type") or "other").strip().lower()
                        if not r_name:
                            continue
                        key = (r_name.lower(), r_type)
                        remote_id = r.get("id")

                        if key in local_lookup:
                            local_id = local_lookup[key]
                            cur.execute(
                                "UPDATE requesters SET department = COALESCE(NULLIF(?, ''), department), "
                                "grade = COALESCE(?, grade), "
                                "student_count = CASE WHEN COALESCE(?, 0) > 0 THEN ? ELSE student_count END, "
                                "note = CASE WHEN COALESCE(?, '') != '' THEN ? ELSE note END "
                                "WHERE id = ?",
                                (
                                    r.get("department") or "",
                                    r.get("grade"),
                                    r.get("student_count", 0),
                                    r.get("student_count", 0),
                                    r.get("note") or "",
                                    r.get("note") or "",
                                    local_id,
                                )
                            )
                        else:
                            cur.execute(
                                "INSERT INTO requesters (name, type, department, grade, student_count, note, active) "
                                "VALUES (?, ?, ?, ?, ?, ?, ?)",
                                (
                                    r_name,
                                    r_type,
                                    r.get("department"),
                                    r.get("grade"),
                                    int(r.get("student_count") or 0),
                                    r.get("note", ""),
                                    int(r.get("active", 1)),
                                )
                            )
                            local_id = cur.lastrowid
                            local_lookup[key] = local_id
                            total_synced_reqs += 1

                        if remote_id is not None:
                            id_map[int(remote_id)] = local_id

                    # Dong bo Print Jobs voi ID da anh xa chinh xac
                    for j in jobs:
                        rem_req_id = j.get("requester_id")
                        rem_payer_id = j.get("payer_id")
                        local_req_id = id_map.get(int(rem_req_id)) if rem_req_id is not None else None
                        local_payer_id = id_map.get(int(rem_payer_id)) if rem_payer_id is not None else None

                        cur.execute(
                            "SELECT id FROM print_jobs WHERE machine_name = ? AND title = ? AND created_at = ?",
                            (source_machine, j.get("title"), j.get("created_at"))
                        )
                        existing_job = cur.fetchone()
                        a3, a4_reg, a4_cov = resolve_job_paper_breakdown(j)
                        if existing_job:
                            cur.execute(
                                "UPDATE print_jobs SET status = ?, paid_status = ?, paid_at = ?, note = ?, "
                                "sheets_a3 = CASE WHEN sheets_a3 = 0 AND sheets_a4_regular = 0 AND sheets_a4_cover = 0 THEN ? ELSE sheets_a3 END, "
                                "sheets_a4_regular = CASE WHEN sheets_a3 = 0 AND sheets_a4_regular = 0 AND sheets_a4_cover = 0 THEN ? ELSE sheets_a4_regular END, "
                                "sheets_a4_cover = CASE WHEN sheets_a3 = 0 AND sheets_a4_regular = 0 AND sheets_a4_cover = 0 THEN ? ELSE sheets_a4_cover END "
                                "WHERE id = ?",
                                (
                                    j.get("status", "printed"),
                                    j.get("paid_status", "unpaid"),
                                    j.get("paid_at"),
                                    j.get("note"),
                                    a3, a4_reg, a4_cov,
                                    existing_job["id"],
                                )
                            )
                            total_updated_jobs += 1
                        else:
                            cur.execute(
                                "INSERT INTO print_jobs (machine_name, requester_id, payer_id, related_classes, "
                                "title, file_type, original_file_path, pages, page_range, copies, sheets, "
                                "sheets_a3, sheets_a4_regular, sheets_a4_cover, "
                                "printer_name, original_paper, paper, duplex, color, layout_mode, staple, cover_mode, "
                                "tray, media_type, resolution_dpi, orientation, collate_copies, scale_mode, print_engine, driver_summary, "
                                "unit_price, amount, amount_override, is_free, override_reason, saved_path, pdf_path, "
                                "status, error_message, paid_status, paid_at, note, created_at) "
                                "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
                                (
                                    source_machine, local_req_id, local_payer_id, j.get("related_classes"),
                                    j.get("title"), j.get("file_type", "pdf"), j.get("original_file_path"),
                                    j.get("pages", 1), j.get("page_range"), j.get("copies", 1), j.get("sheets", 1),
                                    a3, a4_reg, a4_cov,
                                    j.get("printer_name"), j.get("original_paper", "auto"), j.get("paper", "A4"),
                                    j.get("duplex", 1), j.get("color", 0), j.get("layout_mode", "standard"),
                                    j.get("staple", 0), j.get("cover_mode", 0), j.get("tray", "auto"),
                                    j.get("media_type"), j.get("resolution_dpi", 0), j.get("orientation", "auto"),
                                    j.get("collate_copies", j.get("collate", 1)), j.get("scale_mode", "fit"), j.get("print_engine", "gdi"),
                                    j.get("driver_summary"),
                                    j.get("unit_price", 0), j.get("amount", 0), j.get("amount_override"),
                                    j.get("is_free", 0), j.get("override_reason"), j.get("saved_path"), j.get("pdf_path"),
                                    j.get("status", "printed"), j.get("error_message"), j.get("paid_status", "unpaid"),
                                    j.get("paid_at"), j.get("note"), j.get("created_at")
                                )
                            )
                            total_imported_jobs += 1

        invalidate_requesters_cache()
        msg = (
            f"Đồng bộ thành công! Đã nạp {total_imported_jobs} lượt in mới, "
            f"cập nhật {total_updated_jobs} lượt in và đồng bộ {total_synced_reqs} danh mục mới."
        )
        logger.info(msg)
        return True, msg
    except Exception as e:
        logger.error(f"Loi nap goi dong bo: {e}")
        return False, f"Lỗi đồng bộ: {str(e)}"
    finally:
        conn.close()


def sync_both_ways(cloud_dir: str = None) -> Tuple[bool, str]:
    """Thuc hien dong bo 2 chieu: Nhap du lieu moi ve truoc, sau do Xuat du lieu cua minh len"""
    ok_in, msg_in = import_sync_packages(cloud_dir)
    ok_out, msg_out = export_sync_package(cloud_dir)
    if ok_in or ok_out:
        return True, f"{msg_in}\n{msg_out}"
    return False, f"{msg_in} | {msg_out}"
