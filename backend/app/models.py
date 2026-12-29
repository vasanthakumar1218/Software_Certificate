"""Pydantic request/response schemas.

NOTE: Uncertainty fields are intentionally EXCLUDED per project scope (Section 9).
"""
from typing import List, Optional, Literal
from pydantic import BaseModel, Field


class ReadingInput(BaseModel):
    row: int
    standard_indicator: Optional[float] = None
    master_equipment: Optional[float] = None


class ReadingResult(BaseModel):
    row: int
    standard_indicator: Optional[float] = None
    master_equipment: Optional[float] = None
    bore_gauge_error: Optional[str] = None
    bore_gauge_error_num: Optional[float] = None
    has_template_formula: bool = True
    formula_note: Optional[str] = None


class MasterEquipmentInput(BaseModel):
    slot: int
    instruments_used: Optional[str] = None   # Read-only from template/DB
    make: Optional[str] = None               # Read-only from template/DB
    id_no: Optional[str] = None              # Read-only from template/DB
    traceability_no: str = ""
    validity_date: str = ""                  # YYYY-MM-DD or DD.MM.YYYY


class MasterEquipmentRecord(BaseModel):
    id: int
    slot: int
    instruments_used: str
    make: str
    id_no: str
    traceability_no: str
    validity_date: str
    updated_at: str


class MasterEquipmentUpdate(BaseModel):
    traceability_no: str
    validity_date: str


class EmployeeBase(BaseModel):
    name: str = Field(..., min_length=1, max_length=100)
    designation: str = Field(..., min_length=1, max_length=100)
    role_type: Literal["calibrated_by", "signatory", "both"] = "both"
    is_active: bool = True


class EmployeeRecord(EmployeeBase):
    id: int
    has_signature: bool = False
    signature_url: Optional[str] = None
    created_at: str
    updated_at: str


class CertificatePayload(BaseModel):
    # Template selector (defaults to 'bore_gauge' for full backward compatibility)
    template_id: str = "bore_gauge"

    # Certificate Information (all initially empty for new certs)
    ulr_digits: str = ""                     # Exactly 6 numerical digits
    date_of_calibration: str = ""            # YYYY-MM-DD
    next_calibration_due: str = ""           # YYYY-MM-DD
    issued_date: str = ""                    # YYYY-MM-DD

    # Customer Information
    customer_name: str = ""
    customer_address: str = ""               # Multiline (auto-wrapped to fit C15:J18)
    dc_number: str = ""                      # Optional -> '-'
    dc_date: str = ""                        # Optional -> '-'
    date_of_receipt: str = ""                # YYYY-MM-DD

    # Instrument Information
    instrument_description: str = "Bore Gauge"
    instrument_range: str = ""
    serial_number: str = ""                  # Optional -> '-'
    make: str = ""                           # Optional -> '-'
    identification_no: str = ""              # Optional -> '-'
    srf_certificate_no: str = ""
    condition_of_item: str = ""
    location: str = ""                       # Optional — keeps template default if blank

    # Master Equipment (only traceability & validity editable)
    masters: List[MasterEquipmentInput] = Field(default_factory=list)

    # Mechanical Calibration - Dimension (Bore Gauge structured rows)
    zero_standard: Optional[float] = 0.0
    readings: List[ReadingInput] = Field(default_factory=list)

    # Generic template fields & table rows (for Ext Mic, Engineer Square, Air Gauge, Bench Center, Bevel Protractor)
    extra_values: dict = Field(default_factory=dict)
    zero_values: dict = Field(default_factory=dict)
    generic_rows: List[dict] = Field(default_factory=list)

    # Flexible decimal precision controls (increase / decrease zeros)
    std_decimals: int = Field(default=1, ge=0, le=6)
    obs_decimals: int = Field(default=4, ge=0, le=6)
    err_decimals: int = Field(default=4, ge=0, le=6)
    trim_trailing_zeros: bool = False

    # Calibrated By & Authorised Signatory
    calibrated_by_name: str = ""
    calibrated_by_designation: str = ""
    calibrated_by_signature_emp_id: Optional[int] = None
    calibrated_by_signature_file: Optional[str] = None
    signatory_name: str = ""
    signatory_designation: str = ""
    signatory_signature_emp_id: Optional[int] = None
    signatory_signature_file: Optional[str] = None

    status: Literal["draft", "calculated", "exported"] = "draft"


class WarningItem(BaseModel):
    field: str
    severity: Literal["warning", "error", "info"] = "warning"
    message: str


class CalculationResult(BaseModel):
    full_ulr_no: str
    zero_standard: Optional[float] = None
    zero_master: Optional[float] = None
    zero_error: str = "0SET"
    readings: List[ReadingResult] = Field(default_factory=list)
    adjacent_error: Optional[str] = None
    adjacent_error_num: Optional[float] = None
    wide_range_accuracy: Optional[str] = None
    wide_range_accuracy_num: Optional[float] = None
    engine_used: str = ""
    calculated_at: str = ""
    warnings: List[WarningItem] = Field(default_factory=list)
    formula_anomalies: List[dict] = Field(default_factory=list)
    # Generic template results (non-Bore Gauge templates)
    generic_results: List[dict] = Field(default_factory=list)
    summary_results: dict = Field(default_factory=dict)


class CertificateRecord(BaseModel):
    id: int
    template_id: str = "bore_gauge"
    full_ulr_no: str
    status: str
    payload: CertificatePayload
    calculation: Optional[CalculationResult] = None
    xlsx_ready: bool = False
    pdf_ready: bool = False
    preview_ready: bool = False
    created_at: str
    updated_at: str


class CertificateSummary(BaseModel):
    id: int
    template_id: str = "bore_gauge"
    full_ulr_no: str
    customer_name: str
    date_of_calibration: str
    instrument_range: str
    serial_number: str
    srf_certificate_no: str
    status: str
    updated_at: str
    pdf_ready: bool = False
    xlsx_ready: bool = False
