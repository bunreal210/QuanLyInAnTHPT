import datetime
import logging
from typing import Any, Dict, List
from app.db.connection import get_connection

logger = logging.getLogger("print_manager.reports")


def get_dashboard_summary() -> Dict[str, Any]:
    """Lay so lieu tong quan cho bang dieu khien: Hom nay & Cong no (loai tru luot huy/loi)"""
    conn = get_connection()
    try:
        cur = conn.cursor()
        cur.execute("""
            SELECT COUNT(*),
                   COALESCE(SUM(sheets), 0),
                   COALESCE(SUM(sheets_a3), 0),
                   COALESCE(SUM(sheets_a4_regular), 0),
                   COALESCE(SUM(sheets_a4_cover), 0),
                   COALESCE(SUM(amount), 0)
            FROM print_jobs
            WHERE date(created_at) = date('now', 'localtime')
              AND status NOT IN ('cancelled', 'error')
        """)
        today_row = cur.fetchone()

        cur.execute("""
            SELECT COALESCE(SUM(amount), 0), COUNT(*)
            FROM print_jobs
            WHERE paid_status = 'unpaid' AND is_free = 0
              AND status NOT IN ('cancelled', 'error')
        """)
        unpaid_row = cur.fetchone()

        cur.execute("""
            SELECT COALESCE(SUM(amount), 0)
            FROM print_jobs
            WHERE paid_status = 'paid'
              AND status NOT IN ('cancelled', 'error')
        """)
        paid_row = cur.fetchone()

        return {
            "today_jobs": today_row[0],
            "today_sheets": today_row[1],
            "today_sheets_a3": today_row[2],
            "today_sheets_a4_regular": today_row[3],
            "today_sheets_a4_cover": today_row[4],
            "today_amount": today_row[5],
            "unpaid_amount": unpaid_row[0],
            "unpaid_jobs": unpaid_row[1],
            "paid_amount": paid_row[0]
        }
    finally:
        conn.close()


def get_report_by_requesters(time_range: str = "month") -> List[Dict[str, Any]]:
    """Tong hop theo giao vien & nguoi yeu cau trong khoang thoi gian"""
    where_time = ""
    if time_range == "today":
        where_time = " AND date(j.created_at) = date('now', 'localtime')"
    elif time_range == "week":
        where_time = " AND j.created_at >= date('now', '-7 days', 'localtime')"
    elif time_range == "month":
        where_time = " AND j.created_at >= date('now', 'start of month', 'localtime')"
    # 'all' -> khong loc thoi gian

    conn = get_connection()
    try:
        cur = conn.cursor()
        query = f"""
            SELECT r.id, r.name, r.type, r.department, r.grade,
                   COUNT(j.id) as job_count,
                   COALESCE(SUM(j.sheets_a3), 0) as total_sheets_a3,
                   COALESCE(SUM(j.sheets_a4_regular), 0) as total_sheets_a4_regular,
                   COALESCE(SUM(j.sheets_a4_cover), 0) as total_sheets_a4_cover,
                   COALESCE(SUM(j.sheets), 0) as total_sheets,
                   COALESCE(SUM(j.amount), 0) as total_amount,
                   COALESCE(SUM(CASE WHEN j.paid_status = 'paid' THEN j.amount ELSE 0 END), 0) as paid_amount,
                   COALESCE(SUM(CASE WHEN j.paid_status = 'unpaid' AND j.is_free = 0 THEN j.amount ELSE 0 END), 0) as debt_amount
            FROM requesters r
            LEFT JOIN print_jobs j
                   ON j.requester_id = r.id
                  AND j.status NOT IN ('cancelled', 'error') {where_time}
            WHERE r.active = 1
            GROUP BY r.id
            HAVING job_count > 0 OR debt_amount > 0
            ORDER BY total_amount DESC, r.name ASC
        """
        cur.execute(query)
        return [dict(r) for r in cur.fetchall()]
    finally:
        conn.close()


def mark_jobs_as_paid(job_ids: List[int] = None, requester_id: int = None):
    """Danh dau da thu tien cho danh sach job hoac tat ca job hop le cua mot nguoi"""
    conn = get_connection()
    now_str = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    try:
        with conn:
            cur = conn.cursor()
            affected_ids: List[int] = []
            if job_ids:
                placeholders = ",".join(["?"] * len(job_ids))
                cur.execute(
                    f"SELECT id FROM print_jobs WHERE id IN ({placeholders}) AND status NOT IN ('cancelled', 'error')",
                    job_ids
                )
                affected_ids = [int(r[0]) for r in cur.fetchall()]
                if affected_ids:
                    ph2 = ",".join(["?"] * len(affected_ids))
                    cur.execute(
                        f"UPDATE print_jobs SET paid_status = 'paid', paid_at = ? WHERE id IN ({ph2})",
                        [now_str] + affected_ids
                    )
            elif requester_id:
                cur.execute(
                    "SELECT id FROM print_jobs WHERE requester_id = ? AND paid_status = 'unpaid' AND status NOT IN ('cancelled', 'error')",
                    (requester_id,)
                )
                affected_ids = [int(r[0]) for r in cur.fetchall()]
                if affected_ids:
                    cur.execute(
                        "UPDATE print_jobs SET paid_status = 'paid', paid_at = ? "
                        "WHERE requester_id = ? AND paid_status = 'unpaid' AND status NOT IN ('cancelled', 'error')",
                        (now_str, requester_id)
                    )

            for jid in affected_ids:
                cur.execute("INSERT INTO sync_queue (job_id, operation, status) VALUES (?, 'update', 'pending')", (jid,))
    finally:
        conn.close()


def get_jobs_for_requester(requester_id: int, unpaid_only: bool = False, limit: int = 500) -> List[Dict[str, Any]]:
    """Lay danh sach cac luot in hop le cua mot nguoi yeu cau de lap phieu thu"""
    conn = get_connection()
    try:
        cur = conn.cursor()
        query = "SELECT * FROM print_jobs WHERE requester_id = ? AND status NOT IN ('cancelled', 'error')"
        if unpaid_only:
            query += " AND paid_status = 'unpaid' AND is_free = 0"
        query += " ORDER BY created_at DESC LIMIT ?"
        cur.execute(query, (requester_id, limit))
        return [dict(r) for r in cur.fetchall()]
    finally:
        conn.close()
