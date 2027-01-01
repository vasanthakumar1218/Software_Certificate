"""SQLite database initialization and connection helpers.

Designed with clean SQL schema and JSON payloads so migration to PostgreSQL
in production requires minimal changes.
"""
from datetime import datetime, timezone
import sqlite3
from typing import Iterator
from contextlib import contextmanager

from .config import SQLITE_DB_PATH


def utc_now_iso() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


@contextmanager
def get_conn() -> Iterator[sqlite3.Connection]:
    conn = sqlite3.connect(str(SQLITE_DB_PATH), check_same_thread=False)
    conn.row_factory = sqlite3.Row
    try:
        conn.execute("PRAGMA foreign_keys = ON;")
        yield conn
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def init_db() -> None:
    """Create tables if they do not exist and seed reference directory records."""
    now = utc_now_iso()
    with get_conn() as conn:
        conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS certificates (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                full_ulr_no TEXT NOT NULL DEFAULT '',
                customer_name TEXT NOT NULL DEFAULT '',
                date_of_calibration TEXT NOT NULL DEFAULT '',
                instrument_range TEXT NOT NULL DEFAULT '',
                serial_number TEXT NOT NULL DEFAULT '',
                srf_certificate_no TEXT NOT NULL DEFAULT '',
                status TEXT NOT NULL DEFAULT 'draft',
                payload_json TEXT NOT NULL,
                calculation_json TEXT,
                xlsx_path TEXT,
                pdf_path TEXT,
                preview_path TEXT,
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            );

            CREATE INDEX IF NOT EXISTS idx_certs_ulr ON certificates(full_ulr_no);
            CREATE INDEX IF NOT EXISTS idx_certs_customer ON certificates(customer_name);
            CREATE INDEX IF NOT EXISTS idx_certs_srf ON certificates(srf_certificate_no);

            CREATE TABLE IF NOT EXISTS master_equipment (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                slot INTEGER NOT NULL UNIQUE,
                instruments_used TEXT NOT NULL,
                make TEXT NOT NULL,
                id_no TEXT NOT NULL,
                traceability_no TEXT NOT NULL DEFAULT '',
                validity_date TEXT NOT NULL DEFAULT '',
                updated_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS employees (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                designation TEXT NOT NULL,
                role_type TEXT NOT NULL DEFAULT 'both',
                is_active INTEGER NOT NULL DEFAULT 1,
                signature_path TEXT,
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS users (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                username TEXT NOT NULL UNIQUE,
                full_name TEXT NOT NULL,
                role TEXT NOT NULL DEFAULT 'engineer',
                password_hash TEXT NOT NULL,
                is_active INTEGER NOT NULL DEFAULT 1,
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            );
            """
        )

        # Safe migrations for existing SQLite databases
        cert_cols = {row["name"] for row in conn.execute("PRAGMA table_info(certificates)").fetchall()}
        if "template_id" not in cert_cols:
            conn.execute("ALTER TABLE certificates ADD COLUMN template_id TEXT NOT NULL DEFAULT 'bore_gauge'")

        cols = {row["name"] for row in conn.execute("PRAGMA table_info(employees)").fetchall()}
        if "signature_path" not in cols:
            conn.execute("ALTER TABLE employees ADD COLUMN signature_path TEXT")

        # Seed fixed Master Equipment table entries from template (if empty)
        cur = conn.execute("SELECT COUNT(*) FROM master_equipment")
        if cur.fetchone()[0] == 0:
            conn.executemany(
                """
                INSERT INTO master_equipment
                    (slot, instruments_used, make, id_no, traceability_no, validity_date, updated_at)
                VALUES (?, ?, ?, ?, ?, ?, ?)
                """,
                [
                    (
                        1,
                        "DIAL CALIBRATION TESTER",
                        "METRIC",
                        "AII-RS-02",
                        "Lab.No.CC2231\nCer No:TSC/25-26/25082-1",
                        "2027-05-06",
                        now,
                    ),
                    (
                        2,
                        "PLUNGER DIAL GAUGE",
                        "MITUTOYO",
                        "AII-RS-09",
                        "Lab.No.CC3859\nCer No:SBE/2526/1230/DL-01",
                        "2026-12-15",
                        now,
                    ),
                ],
            )

        # Seed employee directory for dropdown selection (new certificates remain empty!)
        cur = conn.execute("SELECT COUNT(*) FROM employees")
        if cur.fetchone()[0] == 0:
            conn.executemany(
                """
                INSERT INTO employees (name, designation, role_type, is_active, created_at, updated_at)
                VALUES (?, ?, ?, 1, ?, ?)
                """,
                [
                    ("S.M.S. MOHANA", "CALIBRATION ENGINEER", "calibrated_by", now, now),
                    ("S.VAIDHEGI", "TM", "signatory", now, now),
                ],
            )
