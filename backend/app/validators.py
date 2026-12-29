"""Validation helpers: ULR formatting, date parsing/formatting, customer address
wrapping & overflow checks, optional hyphen defaulting, and master validity checks.
"""
from datetime import datetime, date
import re
import textwrap
from typing import List, Optional, Tuple

from .cell_mapping import (
    CUSTOMER_NAME_MAX_CHARS,
    CUSTOMER_ADDR_LINE_MAX_CHARS,
    CUSTOMER_MAX_ROWS,
    CALIBRATED_BY_MAX_CHARS,
    SIGNATORY_MAX_CHARS,
)
from .config import CERT_DATE_FORMAT
from .models import CertificatePayload, WarningItem


def split_ulr_template(ulr_value: str) -> Tuple[str, str, str]:
    """Split template ULR e.g. 'CC287826000016030F' into (prefix, digits6, suffix).

    Preserves the existing prefix and suffix and extracts the last 6 digits before suffix.
    """
    raw = (ulr_value or "").strip()
    if len(raw) >= 8 and raw[-1].isalpha() and raw[-7:-1].isdigit():
        return raw[:-7], raw[-7:-1], raw[-1]
    if len(raw) >= 7 and raw[-6:].isdigit():
        return raw[:-6], raw[-6:], ""
    # Fallback matching Accurate India Instruments pattern
    return "CC287826000", "000000", "F"


def build_full_ulr(prefix: str, digits: str, suffix: str) -> str:
    """Return full ULR string preserving leading zeros."""
    clean = (digits or "").strip()
    if not clean:
        return f"{prefix}______ {suffix}".replace(" ", "")
    return f"{prefix}{clean}{suffix}"


def validate_ulr_digits(digits: str) -> Optional[WarningItem]:
    """Validate last 6 numerical digits of ULR."""
    clean = (digits or "").strip()
    if not clean:
        return WarningItem(
            field="ulr_digits",
            severity="error",
            message="ULR Number (last 6 digits) is required.",
        )
    if not re.fullmatch(r"\d{6}", clean):
        return WarningItem(
            field="ulr_digits",
            severity="error",
            message="ULR Number must contain strictly 6 numerical digits (leading zeros allowed, e.g. 016030).",
        )
    return None


def parse_any_date(value: str) -> Optional[date]:
    """Parse YYYY-MM-DD, DD.MM.YYYY, or DD/MM/YYYY into a date object."""
    s = (value or "").strip()
    if not s or s == "-":
        return None
    for fmt in ("%Y-%m-%d", "%d.%m.%Y", "%d/%m/%Y", "%d-%m-%Y"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return None


def format_cert_date(value: str, default_if_empty: str = "") -> str:
    """Format a date string into the original certificate format DD.MM.YYYY."""
    d = parse_any_date(value)
    if d is None:
        raw = (value or "").strip()
        return raw if raw else default_if_empty
    return d.strftime(CERT_DATE_FORMAT)


def optional_value(value: str) -> str:
    """Return '-' if optional field is blank, otherwise trimmed value."""
    s = (value or "").strip()
    return s if s else "-"


def wrap_customer_block(
    customer_name: str, customer_address: str
) -> Tuple[List[str], List[WarningItem]]:
    """Fit Customer Name + Address into the 4 existing certificate rows (C15..C18)
    without inserting any extra rows.

    Returns (lines[0..3], warnings).
    """
    warnings: List[WarningItem] = []
    name = (customer_name or "").strip()
    addr_raw = (customer_address or "").strip()

    name_lines: List[str] = []
    if name:
        for para in name.splitlines():
            p = para.strip()
            if not p:
                continue
            wrapped = textwrap.wrap(
                p,
                width=CUSTOMER_NAME_MAX_CHARS,
                break_long_words=True,
                break_on_hyphens=False,
            )
            name_lines.extend(wrapped or [p])

    addr_lines: List[str] = []
    if addr_raw:
        for para in addr_raw.splitlines():
            p = para.strip()
            if not p:
                continue
            wrapped = textwrap.wrap(
                p,
                width=CUSTOMER_ADDR_LINE_MAX_CHARS,
                break_long_words=True,
                break_on_hyphens=False,
            )
            addr_lines.extend(wrapped or [p])

    combined = name_lines + addr_lines
    total = len(combined)

    if total > CUSTOMER_MAX_ROWS:
        warnings.append(
            WarningItem(
                field="customer_address",
                severity="warning",
                message=(
                    f"Customer Name & Address wraps to {total} lines, which exceeds the "
                    f"{CUSTOMER_MAX_ROWS} fixed rows (C15:C18) reserved in the certificate template. "
                    "Extra lines are consolidated into the last row to prevent overlapping "
                    "the Instrument section or inserting extra Excel rows. Please shorten or review the preview."
                ),
            )
        )
        # Keep rows 1..3 intact and join overflow into row 4 (without losing text)
        fitted = combined[: CUSTOMER_MAX_ROWS - 1]
        fitted.append(", ".join(combined[CUSTOMER_MAX_ROWS - 1 :]))
    else:
        fitted = combined + [""] * (CUSTOMER_MAX_ROWS - total)

    return fitted, warnings


def validate_certificate(
    payload: CertificatePayload,
    ulr_prefix: str,
    ulr_suffix: str,
    require_for_export: bool = False,
) -> List[WarningItem]:
    """Validate certificate fields and return actionable warnings/errors."""
    warnings: List[WarningItem] = []

    ulr_err = validate_ulr_digits(payload.ulr_digits)
    if ulr_err:
        if not require_for_export and not payload.ulr_digits:
            ulr_err.severity = "warning"
        warnings.append(ulr_err)

    cal_date = parse_any_date(payload.date_of_calibration)
    due_date = parse_any_date(payload.next_calibration_due)
    iss_date = parse_any_date(payload.issued_date)
    rec_date = parse_any_date(payload.date_of_receipt)

    sev = "error" if require_for_export else "warning"
    required_checks = [
        ("date_of_calibration", payload.date_of_calibration, "Date of Calibration"),
        ("next_calibration_due", payload.next_calibration_due, "Next Calibration Due Date"),
        ("issued_date", payload.issued_date, "Issued Date"),
        ("customer_name", payload.customer_name, "Customer Name"),
        ("date_of_receipt", payload.date_of_receipt, "Date of Receipt"),
        ("instrument_range", payload.instrument_range, "Instrument Range"),
        ("srf_certificate_no", payload.srf_certificate_no, "SRF / Certificate Number"),
        ("condition_of_item", payload.condition_of_item, "Condition of Item"),
        ("calibrated_by_name", payload.calibrated_by_name, "Calibrated By — Employee Name"),
        ("calibrated_by_designation", payload.calibrated_by_designation, "Calibrated By — Designation"),
        ("signatory_name", payload.signatory_name, "Authorised Signatory — Name"),
        ("signatory_designation", payload.signatory_designation, "Authorised Signatory — Designation"),
    ]
    for field_name, val, label in required_checks:
        if not (val or "").strip():
            warnings.append(
                WarningItem(
                    field=field_name,
                    severity=sev,
                    message=f"{label} is required.",
                )
            )

    # Logical date warnings
    if cal_date and due_date and due_date < cal_date:
        warnings.append(
            WarningItem(
                field="next_calibration_due",
                severity="warning",
                message="Next Calibration Due Date is earlier than Date of Calibration.",
            )
        )
    if cal_date and iss_date and iss_date < cal_date:
        warnings.append(
            WarningItem(
                field="issued_date",
                severity="warning",
                message="Issued Date is earlier than Date of Calibration.",
            )
        )
    if rec_date and cal_date and cal_date < rec_date:
        warnings.append(
            WarningItem(
                field="date_of_calibration",
                severity="warning",
                message="Date of Calibration is earlier than Date of Receipt.",
            )
        )

    # Customer address fit check
    _, addr_warnings = wrap_customer_block(payload.customer_name, payload.customer_address)
    warnings.extend(addr_warnings)

    # Master equipment validity checks
    today = date.today()
    for m in payload.masters:
        vdate = parse_any_date(m.validity_date)
        label = m.instruments_used or f"Master #{m.slot}"
        if not (m.validity_date or "").strip():
            warnings.append(
                WarningItem(
                    field=f"master_{m.slot}_validity",
                    severity="warning",
                    message=f"{label}: Validity Date is blank.",
                )
            )
        elif vdate is None:
            warnings.append(
                WarningItem(
                    field=f"master_{m.slot}_validity",
                    severity="warning",
                    message=f"{label}: Validity Date '{m.validity_date}' could not be parsed (use DD.MM.YYYY).",
                )
            )
        else:
            if cal_date and vdate < cal_date:
                warnings.append(
                    WarningItem(
                        field=f"master_{m.slot}_validity",
                        severity="warning",
                        message=(
                            f"{label} ({m.id_no or ''}) validity ({vdate.strftime(CERT_DATE_FORMAT)}) "
                            f"does NOT cover the Date of Calibration ({cal_date.strftime(CERT_DATE_FORMAT)})."
                        ),
                    )
                )
            elif vdate < today:
                warnings.append(
                    WarningItem(
                        field=f"master_{m.slot}_validity",
                        severity="warning",
                        message=(
                            f"{label} ({m.id_no or ''}) validity expired on "
                            f"{vdate.strftime(CERT_DATE_FORMAT)}."
                        ),
                    )
                )

    # Name / designation overflow warnings
    if len((payload.calibrated_by_name or "").strip()) > CALIBRATED_BY_MAX_CHARS:
        warnings.append(
            WarningItem(
                field="calibrated_by_name",
                severity="warning",
                message="Calibrated By name is long and may approach the QR code area. Verify PDF preview.",
            )
        )
    if len((payload.calibrated_by_designation or "").strip()) > CALIBRATED_BY_MAX_CHARS + 4:
        warnings.append(
            WarningItem(
                field="calibrated_by_designation",
                severity="warning",
                message="Calibrated By designation is long and may approach the QR code area. Verify PDF preview.",
            )
        )
    if len((payload.signatory_name or "").strip()) > SIGNATORY_MAX_CHARS:
        warnings.append(
            WarningItem(
                field="signatory_name",
                severity="warning",
                message="Authorised Signatory name is long. Verify right-hand alignment in PDF preview.",
            )
        )

    # Readings check (do not fabricate artificial values!)
    entered_count = sum(
        1 for r in payload.readings
        if r.standard_indicator is not None or r.master_equipment is not None
    )
    if entered_count == 0:
        warnings.append(
            WarningItem(
                field="readings",
                severity=sev,
                message="No calibration readings have been entered.",
            )
        )
    else:
        for r in payload.readings:
            if (r.standard_indicator is None) != (r.master_equipment is None):
                warnings.append(
                    WarningItem(
                        field=f"reading_row_{r.row}",
                        severity="warning",
                        message=f"Row {r.row}: enter both Standard Indicator Value and Master Equipment Value.",
                    )
                )

    return warnings
