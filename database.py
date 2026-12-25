"""SQLite persistence layer for appointment requests.

All queries strictly use parameterized placeholders (?) to prevent SQL injection.
"""

from __future__ import annotations

import sqlite3
from contextlib import contextmanager
from datetime import date, datetime
from pathlib import Path
from typing import Any, Dict, Iterator, List, Optional, Tuple

import config


def _resolve_db_path(db_path: Optional[Path] = None) -> Path:
    path = Path(db_path) if db_path is not None else Path(config.DATABASE_PATH)
    path.parent.mkdir(parents=True, exist_ok=True)
    return path


@contextmanager
def get_connection(db_path: Optional[Path] = None) -> Iterator[sqlite3.Connection]:
    """Yield a configured SQLite connection and always close it cleanly."""
    path = _resolve_db_path(db_path)
    conn = sqlite3.connect(str(path), timeout=10.0)
    conn.row_factory = sqlite3.Row
    try:
        conn.execute("PRAGMA foreign_keys = ON;")
        conn.execute("PRAGMA journal_mode = WAL;")
        yield conn
    finally:
        conn.close()


def init_db(db_path: Optional[Path] = None) -> None:
    """Create the appointments table and indexes if they do not exist."""
    with get_connection(db_path) as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS appointments (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                appointment_id TEXT NOT NULL UNIQUE,
                booking_timestamp TEXT NOT NULL,
                patient_name TEXT NOT NULL,
                age INTEGER NOT NULL CHECK (age >= 0 AND age <= 120),
                gender TEXT NOT NULL,
                mobile_number TEXT NOT NULL,
                email TEXT DEFAULT '',
                health_concern TEXT NOT NULL,
                appointment_date TEXT NOT NULL,
                appointment_time TEXT NOT NULL,
                visit_type TEXT NOT NULL,
                additional_notes TEXT DEFAULT '',
                privacy_consent INTEGER NOT NULL DEFAULT 1,
                status TEXT NOT NULL DEFAULT 'Pending',
                submission_hash TEXT NOT NULL,
                updated_at TEXT NOT NULL
            );
            """
        )
        conn.execute(
            """
            CREATE INDEX IF NOT EXISTS idx_appointments_date
            ON appointments (appointment_date);
            """
        )
        conn.execute(
            """
            CREATE INDEX IF NOT EXISTS idx_appointments_status
            ON appointments (status);
            """
        )
        conn.execute(
            """
            CREATE INDEX IF NOT EXISTS idx_appointments_mobile
            ON appointments (mobile_number);
            """
        )
        # Prevent duplicate active requests while still allowing re-booking
        # if a previous matching request was cancelled.
        conn.execute(
            """
            CREATE UNIQUE INDEX IF NOT EXISTS idx_active_submission_hash
            ON appointments (submission_hash)
            WHERE status != 'Cancelled';
            """
        )
        conn.commit()


def insert_appointment(
    record: Dict[str, Any],
    db_path: Optional[Path] = None,
) -> Tuple[bool, str]:
    """Insert a validated appointment request safely.

    Returns (True, "created") on success, or (False, reason_code/message).
    """
    init_db(db_path)
    now_str = record.get("booking_timestamp") or datetime.now().strftime(
        "%Y-%m-%d %H:%M:%S"
    )
    sql = """
        INSERT INTO appointments (
            appointment_id,
            booking_timestamp,
            patient_name,
            age,
            gender,
            mobile_number,
            email,
            health_concern,
            appointment_date,
            appointment_time,
            visit_type,
            additional_notes,
            privacy_consent,
            status,
            submission_hash,
            updated_at
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?);
    """
    params = (
        record["appointment_id"],
        now_str,
        record["patient_name"],
        int(record["age"]),
        record["gender"],
        record["mobile_number"],
        record.get("email", ""),
        record["health_concern"],
        record["appointment_date"],
        record["appointment_time"],
        record["visit_type"],
        record.get("additional_notes", ""),
        1 if record.get("privacy_consent", True) else 0,
        record.get("status", "Pending"),
        record["submission_hash"],
        now_str,
    )
    try:
        with get_connection(db_path) as conn:
            conn.execute(sql, params)
            conn.commit()
        return True, "created"
    except sqlite3.IntegrityError as exc:
        err_text = str(exc).lower()
        if "submission_hash" in err_text or "idx_active_submission_hash" in err_text:
            return False, "duplicate_request"
        if "appointment_id" in err_text:
            return False, "duplicate_id"
        return False, f"integrity_error: {exc}"


def find_active_by_hash(
    submission_hash: str,
    db_path: Optional[Path] = None,
) -> Optional[Dict[str, Any]]:
    """Return an existing non-cancelled appointment matching submission_hash."""
    init_db(db_path)
    with get_connection(db_path) as conn:
        row = conn.execute(
            """
            SELECT * FROM appointments
            WHERE submission_hash = ? AND status != 'Cancelled'
            LIMIT 1;
            """,
            (submission_hash,),
        ).fetchone()
    return dict(row) if row else None


def fetch_appointments(
    search: str = "",
    status: str = "All",
    exact_date: Optional[str] = None,
    date_from: Optional[str] = None,
    date_to: Optional[str] = None,
    db_path: Optional[Path] = None,
) -> List[Dict[str, Any]]:
    """Query appointments using parameterized filters ordered by newest first."""
    init_db(db_path)
    clauses: List[str] = []
    params: List[Any] = []

    if search and search.strip():
        like = f"%{search.strip()}%"
        clauses.append(
            "(patient_name LIKE ? OR appointment_id LIKE ? OR mobile_number LIKE ? OR health_concern LIKE ?)"
        )
        params.extend([like, like, like, like])

    if status and status != "All":
        clauses.append("status = ?")
        params.append(status)

    if exact_date:
        clauses.append("appointment_date = ?")
        params.append(exact_date)

    if date_from:
        clauses.append("appointment_date >= ?")
        params.append(date_from)

    if date_to:
        clauses.append("appointment_date <= ?")
        params.append(date_to)

    where_sql = f"WHERE {' AND '.join(clauses)}" if clauses else ""
    query = f"""
        SELECT
            id,
            appointment_id,
            booking_timestamp,
            patient_name,
            age,
            gender,
            mobile_number,
            email,
            health_concern,
            appointment_date,
            appointment_time,
            visit_type,
            additional_notes,
            privacy_consent,
            status,
            updated_at
        FROM appointments
        {where_sql}
        ORDER BY appointment_date DESC, booking_timestamp DESC, id DESC;
    """
    with get_connection(db_path) as conn:
        rows = conn.execute(query, params).fetchall()
    return [dict(row) for row in rows]


def get_appointment_by_id(
    appointment_id: str,
    db_path: Optional[Path] = None,
) -> Optional[Dict[str, Any]]:
    """Fetch a single appointment record by its unique public appointment ID."""
    init_db(db_path)
    with get_connection(db_path) as conn:
        row = conn.execute(
            """
            SELECT * FROM appointments
            WHERE appointment_id = ?
            LIMIT 1;
            """,
            (appointment_id,),
        ).fetchone()
    return dict(row) if row else None


def update_appointment_status(
    appointment_id: str,
    new_status: str,
    db_path: Optional[Path] = None,
) -> bool:
    """Update the workflow status of an appointment."""
    if new_status not in config.APPOINTMENT_STATUSES:
        raise ValueError(f"Unsupported status: {new_status}")
    init_db(db_path)
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with get_connection(db_path) as conn:
        cursor = conn.execute(
            """
            UPDATE appointments
            SET status = ?, updated_at = ?
            WHERE appointment_id = ?;
            """,
            (new_status, now_str, appointment_id),
        )
        conn.commit()
    return cursor.rowcount > 0


def delete_appointment(
    appointment_id: str,
    db_path: Optional[Path] = None,
) -> bool:
    """Permanently delete an appointment record by appointment_id."""
    init_db(db_path)
    with get_connection(db_path) as conn:
        cursor = conn.execute(
            "DELETE FROM appointments WHERE appointment_id = ?;",
            (appointment_id,),
        )
        conn.commit()
    return cursor.rowcount > 0


def get_dashboard_metrics(db_path: Optional[Path] = None) -> Dict[str, int]:
    """Compute live KPI counts for the admin dashboard."""
    init_db(db_path)
    today_str = date.today().isoformat()
    with get_connection(db_path) as conn:
        row = conn.execute(
            """
            SELECT
                COUNT(*) AS total,
                SUM(CASE WHEN appointment_date = ? AND status != 'Cancelled' THEN 1 ELSE 0 END) AS today_requests,
                SUM(CASE WHEN appointment_date > ? AND status IN ('Pending', 'Approved') THEN 1 ELSE 0 END) AS upcoming_requests,
                SUM(CASE WHEN status = 'Pending' THEN 1 ELSE 0 END) AS pending,
                SUM(CASE WHEN status = 'Approved' THEN 1 ELSE 0 END) AS approved,
                SUM(CASE WHEN status = 'Completed' THEN 1 ELSE 0 END) AS completed,
                SUM(CASE WHEN status = 'Cancelled' THEN 1 ELSE 0 END) AS cancelled
            FROM appointments;
            """,
            (today_str, today_str),
        ).fetchone()
    return {
        "total": int(row["total"] or 0),
        "today_requests": int(row["today_requests"] or 0),
        "upcoming_requests": int(row["upcoming_requests"] or 0),
        "pending": int(row["pending"] or 0),
        "approved": int(row["approved"] or 0),
        "completed": int(row["completed"] or 0),
        "cancelled": int(row["cancelled"] or 0),
    }
