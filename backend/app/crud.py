"""Database CRUD operations for certificates, master equipment, and employees."""
import json
from pathlib import Path
from typing import List, Optional, Dict, Any

from .database import get_conn, utc_now_iso
from .models import (
    CertificatePayload,
    CertificateRecord,
    CertificateSummary,
    CalculationResult,
    MasterEquipmentRecord,
    MasterEquipmentUpdate,
    EmployeeBase,
    EmployeeRecord,
)


def _row_to_cert(row) -> CertificateRecord:
    payload = CertificatePayload.model_validate_json(row["payload_json"])
    calc = (
        CalculationResult.model_validate_json(row["calculation_json"])
        if row["calculation_json"]
        else None
    )
    xlsx_ok = bool(row["xlsx_path"] and Path(row["xlsx_path"]).exists())
    pdf_ok = bool(row["pdf_path"] and Path(row["pdf_path"]).exists())
    prev_ok = bool(row["preview_path"] and Path(row["preview_path"]).exists())
    tid = row["template_id"] if "template_id" in row.keys() and row["template_id"] else "bore_gauge"
    payload.template_id = tid
    return CertificateRecord(
        id=row["id"],
        template_id=tid,
        full_ulr_no=row["full_ulr_no"],
        status=row["status"],
        payload=payload,
        calculation=calc,
        xlsx_ready=xlsx_ok,
        pdf_ready=pdf_ok,
        preview_ready=prev_ok,
        created_at=row["created_at"],
        updated_at=row["updated_at"],
    )


def create_certificate(payload: CertificatePayload, full_ulr_no: str) -> CertificateRecord:
    now = utc_now_iso()
    with get_conn() as conn:
        cur = conn.execute(
            """
            INSERT INTO certificates (
                template_id, full_ulr_no, customer_name, date_of_calibration, instrument_range,
                serial_number, srf_certificate_no, status, payload_json, created_at, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                payload.template_id or "bore_gauge",
                full_ulr_no,
                payload.customer_name.strip(),
                payload.date_of_calibration.strip(),
                payload.instrument_range.strip(),
                payload.serial_number.strip(),
                payload.srf_certificate_no.strip(),
                payload.status,
                payload.model_dump_json(),
                now,
                now,
            ),
        )
        cid = cur.lastrowid
        row = conn.execute("SELECT * FROM certificates WHERE id = ?", (cid,)).fetchone()
    return _row_to_cert(row)


def update_certificate(
    cert_id: int,
    payload: CertificatePayload,
    full_ulr_no: str,
    calculation: Optional[CalculationResult] = None,
    xlsx_path: Optional[str] = None,
    pdf_path: Optional[str] = None,
    preview_path: Optional[str] = None,
    status: Optional[str] = None,
) -> Optional[CertificateRecord]:
    now = utc_now_iso()
    with get_conn() as conn:
        existing = conn.execute("SELECT * FROM certificates WHERE id = ?", (cert_id,)).fetchone()
        if not existing:
            return None
        new_status = status or payload.status or existing["status"]
        calc_json = (
            calculation.model_dump_json()
            if calculation is not None
            else existing["calculation_json"]
        )
        conn.execute(
            """
            UPDATE certificates SET
                template_id = ?,
                full_ulr_no = ?,
                customer_name = ?,
                date_of_calibration = ?,
                instrument_range = ?,
                serial_number = ?,
                srf_certificate_no = ?,
                status = ?,
                payload_json = ?,
                calculation_json = ?,
                xlsx_path = COALESCE(?, xlsx_path),
                pdf_path = COALESCE(?, pdf_path),
                preview_path = COALESCE(?, preview_path),
                updated_at = ?
            WHERE id = ?
            """,
            (
                payload.template_id or "bore_gauge",
                full_ulr_no,
                payload.customer_name.strip(),
                payload.date_of_calibration.strip(),
                payload.instrument_range.strip(),
                payload.serial_number.strip(),
                payload.srf_certificate_no.strip(),
                new_status,
                payload.model_dump_json(),
                calc_json,
                xlsx_path,
                pdf_path,
                preview_path,
                now,
                cert_id,
            ),
        )
        row = conn.execute("SELECT * FROM certificates WHERE id = ?", (cert_id,)).fetchone()
    return _row_to_cert(row)


def get_certificate(cert_id: int) -> Optional[CertificateRecord]:
    with get_conn() as conn:
        row = conn.execute("SELECT * FROM certificates WHERE id = ?", (cert_id,)).fetchone()
    return _row_to_cert(row) if row else None


def get_certificate_files(cert_id: int) -> Optional[Dict[str, Any]]:
    with get_conn() as conn:
        row = conn.execute(
            "SELECT id, full_ulr_no, xlsx_path, pdf_path, preview_path FROM certificates WHERE id = ?",
            (cert_id,),
        ).fetchone()
    return dict(row) if row else None


def delete_certificate(cert_id: int) -> bool:
    with get_conn() as conn:
        cur = conn.execute("DELETE FROM certificates WHERE id = ?", (cert_id,))
        return cur.rowcount > 0


def list_certificates(search: str = "", limit: int = 100) -> List[CertificateSummary]:
    q = f"%{search.strip()}%"
    with get_conn() as conn:
        if search.strip():
            rows = conn.execute(
                """
                SELECT * FROM certificates
                WHERE full_ulr_no LIKE ?
                   OR customer_name LIKE ?
                   OR serial_number LIKE ?
                   OR srf_certificate_no LIKE ?
                   OR instrument_range LIKE ?
                ORDER BY updated_at DESC, id DESC
                LIMIT ?
                """,
                (q, q, q, q, q, limit),
            ).fetchall()
        else:
            rows = conn.execute(
                "SELECT * FROM certificates ORDER BY updated_at DESC, id DESC LIMIT ?",
                (limit,),
            ).fetchall()

    results = []
    for r in rows:
        tid = r["template_id"] if "template_id" in r.keys() and r["template_id"] else "bore_gauge"
        results.append(
            CertificateSummary(
                id=r["id"],
                template_id=tid,
                full_ulr_no=r["full_ulr_no"],
                customer_name=r["customer_name"],
                date_of_calibration=r["date_of_calibration"],
                instrument_range=r["instrument_range"],
                serial_number=r["serial_number"],
                srf_certificate_no=r["srf_certificate_no"],
                status=r["status"],
                updated_at=r["updated_at"],
                pdf_ready=bool(r["pdf_path"] and Path(r["pdf_path"]).exists()),
                xlsx_ready=bool(r["xlsx_path"] and Path(r["xlsx_path"]).exists()),
            )
        )
    return results


# ---- Master Equipment ----

def list_master_equipment() -> List[MasterEquipmentRecord]:
    with get_conn() as conn:
        rows = conn.execute("SELECT * FROM master_equipment ORDER BY slot ASC").fetchall()
    return [MasterEquipmentRecord(**dict(r)) for r in rows]


def update_master_equipment(slot: int, data: MasterEquipmentUpdate) -> Optional[MasterEquipmentRecord]:
    """Update ONLY editable fields (traceability_no, validity_date)."""
    now = utc_now_iso()
    with get_conn() as conn:
        cur = conn.execute(
            """
            UPDATE master_equipment
            SET traceability_no = ?, validity_date = ?, updated_at = ?
            WHERE slot = ?
            """,
            (data.traceability_no.strip(), data.validity_date.strip(), now, slot),
        )
        if cur.rowcount == 0:
            return None
        row = conn.execute("SELECT * FROM master_equipment WHERE slot = ?", (slot,)).fetchone()
    return MasterEquipmentRecord(**dict(row))


# ---- Employees & Authorised Signatories ----

def _row_to_employee(r) -> EmployeeRecord:
    sig_file = r["signature_path"] if "signature_path" in r.keys() else None
    has_sig = bool(sig_file and (Path(__file__).resolve().parent.parent / "data" / "signatures" / Path(sig_file).name).exists())
    return EmployeeRecord(
        id=r["id"],
        name=r["name"],
        designation=r["designation"],
        role_type=r["role_type"],
        is_active=bool(r["is_active"]),
        has_signature=has_sig,
        signature_url=f"/api/employees/{r['id']}/signature" if has_sig else None,
        created_at=r["created_at"],
        updated_at=r["updated_at"],
    )


def list_employees(active_only: bool = False) -> List[EmployeeRecord]:
    with get_conn() as conn:
        if active_only:
            rows = conn.execute(
                "SELECT * FROM employees WHERE is_active = 1 ORDER BY name ASC"
            ).fetchall()
        else:
            rows = conn.execute("SELECT * FROM employees ORDER BY is_active DESC, name ASC").fetchall()
    return [_row_to_employee(r) for r in rows]


def get_employee_raw(emp_id: int) -> Optional[Dict[str, Any]]:
    with get_conn() as conn:
        r = conn.execute("SELECT * FROM employees WHERE id = ?", (emp_id,)).fetchone()
    return dict(r) if r else None


def create_employee(data: EmployeeBase) -> EmployeeRecord:
    now = utc_now_iso()
    with get_conn() as conn:
        cur = conn.execute(
            """
            INSERT INTO employees (name, designation, role_type, is_active, created_at, updated_at)
            VALUES (?, ?, ?, ?, ?, ?)
            """,
            (
                data.name.strip().upper(),
                data.designation.strip().upper(),
                data.role_type,
                1 if data.is_active else 0,
                now,
                now,
            ),
        )
        eid = cur.lastrowid
        r = conn.execute("SELECT * FROM employees WHERE id = ?", (eid,)).fetchone()
    return _row_to_employee(r)


def update_employee(emp_id: int, data: EmployeeBase) -> Optional[EmployeeRecord]:
    now = utc_now_iso()
    with get_conn() as conn:
        cur = conn.execute(
            """
            UPDATE employees
            SET name = ?, designation = ?, role_type = ?, is_active = ?, updated_at = ?
            WHERE id = ?
            """,
            (
                data.name.strip().upper(),
                data.designation.strip().upper(),
                data.role_type,
                1 if data.is_active else 0,
                now,
                emp_id,
            ),
        )
        if cur.rowcount == 0:
            return None
        r = conn.execute("SELECT * FROM employees WHERE id = ?", (emp_id,)).fetchone()
    return _row_to_employee(r)


def set_employee_signature(emp_id: int, filename: Optional[str]) -> Optional[EmployeeRecord]:
    now = utc_now_iso()
    with get_conn() as conn:
        cur = conn.execute(
            "UPDATE employees SET signature_path = ?, updated_at = ? WHERE id = ?",
            (filename, now, emp_id),
        )
        if cur.rowcount == 0:
            return None
        r = conn.execute("SELECT * FROM employees WHERE id = ?", (emp_id,)).fetchone()
    return _row_to_employee(r)


def delete_employee(emp_id: int) -> bool:
    with get_conn() as conn:
        cur = conn.execute("DELETE FROM employees WHERE id = ?", (emp_id,))
        return cur.rowcount > 0
