"""Declarative Excel cell mapping for Accurate India Instruments Bore Gauge template.

All mappings were verified directly against inputs/BORE GAUGE.xlsx (sheet: FRONT)
and inputs/BORE GAUGE.pdf.
Keeping this declarative allows future instrument types (e.g. Vernier Caliper,
Micrometer) to plug in their own mapping definitions.
"""
from dataclasses import dataclass, field
from typing import List, Dict, Any


@dataclass(frozen=True)
class ReadingRowMap:
    row: int
    std_cell: str       # Editable: Standard Indicator Value (mm)
    master_cell: str    # Editable: Master Equipment Value / Observed Value (mm)
    error_cell: str     # Output/Formula: Bore Gauge Error (mm) = Observed - Standard
    has_template_formula: bool
    expected_formula_note: str
    working_copy_formula: str = ""  # Applied on working copies if missing in untouched master template


@dataclass(frozen=True)
class MasterEquipmentRowMap:
    slot: int
    instrument_cell: str    # Non-editable
    make_cell: str          # Non-editable
    id_no_cell: str         # Non-editable
    traceability_cell: str  # Editable (multiline)
    validity_cell: str      # Editable (DD.MM.YYYY)
    default_instrument: str
    default_make: str
    default_id_no: str


@dataclass(frozen=True)
class FormulaAuditItem:
    cell: str
    label: str
    status: str         # "ok" | "missing_formula" | "suspicious_reference"
    template_content: str
    message: str


SHEET_NAME = "FRONT"
HIDDEN_UNC_SHEET = "UNC (2)"
PRINT_AREA = "FRONT!$C$7:$S$79"

# Editable single-value fields
CELL_MAP: Dict[str, str] = {
    # Title / Description (rich-text preserved when default "Bore Gauge")
    "instrument_description": "C7",

    # Certificate Information
    "ulr_no": "P8",                 # Merged P8:R9
    "date_of_calibration": "P10",   # Merged P10:Q10 (text '@', DD.MM.YYYY)
    "next_calibration_due": "P11",  # Merged P11:R11 (text '@', DD.MM.YYYY)
    "issued_date": "P12",           # Merged P12:Q12 (text '@', DD.MM.YYYY)

    # Customer Name & Address (unmerged rows flowing across cols C..J)
    "customer_name": "C15",
    "customer_addr_1": "C16",
    "customer_addr_2": "C17",
    "customer_addr_3": "C18",

    # Customer Reference / Receipt
    "dc_number": "K20",             # Merged K20:N20 (optional -> '-')
    "dc_date": "P20",               # Merged P20:Q20 (optional -> '-')
    "date_of_receipt": "I21",       # Merged I21:L21

    # Instrument Information
    "instrument_range": "P15",
    "serial_number": "P16",         # Optional -> '-'
    "make": "P17",                  # Optional -> '-'
    "identification_no": "P18",     # Merged P18:Q18 (optional -> '-')
    "srf_certificate_no": "P21",    # Merged P21:Q21
    "condition_of_item": "I22",
    "location": "M22",              # Merged M22:Q22 (prefix "Calibration at : ")

    # Summary Calculated Formula Cells (READ-ONLY)
    "adjacent_error": "M62",        # Merged M62:O62, formula: =FRONT!M39
    "wide_range_accuracy": "M63",   # Merged M63:O63, formula: =FRONT!M57

    # Zero-setting row (row 37)
    "zero_std": "E37",              # Editable (default 0)
    "zero_master": "H37",           # Formula: =E37
    "zero_error": "M37",            # Preserved zero-setting representation: "0SET"

    # Calibrated By (left side, clear of QR code at cols F..I rows 72..77)
    "calibrated_by_name": "C76",
    "calibrated_by_designation": "C77",

    # Authorised Signatory (right side)
    "signatory_name": "N76",        # Merged N76:R76
    "signatory_designation": "O77", # Merged O77:Q77
}

# Previous customer's uncertainty cells (cleared on new draft output, row 25 kept intact)
UNCERTAINTY_VALUE_CELL = "J25"
UNCERTAINTY_DISPLAY_CELLS = ["I25", "J25", "K25"]

# Protected fixed cells (NEVER overwritten)
PROTECTED_FIXED_CELLS = [
    "L8", "O8", "L10", "O10", "L11", "O11", "L12", "O12",
    "P7", "C13", "L13", "L15", "O15", "L16", "O16", "L17", "O17", "L18",
    "C20", "H20", "I20", "O20", "C21", "H21", "M21", "C22", "H22", "M22",
    "C23", "H23", "I23", "C24", "H24", "I24", "C25", "H25",
    "C27", "C28", "G28", "J28", "M28", "Q28",
    "C29", "G29", "J29", "C31", "G31", "J31",
    "G33", "C34", "E35", "H35", "M35", "M37", "E62", "E63", "H68",
    "C72", "P72", "I78", "C79", "M79",
]

# Non-editable space padding cell next to condition_of_item
CLEAR_ON_NEW_COPY = ["K22"]

# Master equipment rows (2 rows in original template)
MASTER_EQUIPMENT_ROWS: List[MasterEquipmentRowMap] = [
    MasterEquipmentRowMap(
        slot=1,
        instrument_cell="C29",
        make_cell="G29",
        id_no_cell="J29",
        traceability_cell="M29",
        validity_cell="Q29",
        default_instrument="DIAL CALIBRATION TESTER",
        default_make="METRIC",
        default_id_no="AII-RS-02",
    ),
    MasterEquipmentRowMap(
        slot=2,
        instrument_cell="C31",
        make_cell="G31",
        id_no_cell="J31",
        traceability_cell="M31",
        validity_cell="Q31",
        default_instrument="PLUNGER DIAL GAUGE",
        default_make="MITUTOYO",
        default_id_no="AII-RS-09",
    ),
]

# 10 measurement reading rows (after zero-setting row 37)
# Formula confirmed by user: Bore Gauge Error = Observed (H) - Standard (E) => =H{row}-E{row}
READING_ROWS: List[ReadingRowMap] = [
    ReadingRowMap(39, "E39", "H39", "M39", True, "=H39-E39"),
    ReadingRowMap(41, "E41", "H41", "M41", False, "User-confirmed formula =H41-E41 applied on working copy (master template missing formula)", "H41-E41"),
    ReadingRowMap(43, "E43", "H43", "M43", True, "=H43-E43"),
    ReadingRowMap(45, "E45", "H45", "M45", True, "=H45-E45"),
    ReadingRowMap(47, "E47", "H47", "M47", True, "=H47-E47"),
    ReadingRowMap(49, "E49", "H49", "M49", True, "=H49-E49"),
    ReadingRowMap(51, "E51", "H51", "M51", True, "=H51-E51"),
    ReadingRowMap(53, "E53", "H53", "M53", True, "=H53-E53"),
    ReadingRowMap(55, "E55", "H55", "M55", True, "=H55-E55"),
    ReadingRowMap(57, "E57", "H57", "M57", False, "User-confirmed formula =H57-E57 applied on working copy (master template missing formula)", "H57-E57"),
]

# All formula audit items detected on the reference workbook
KNOWN_FORMULA_ANOMALIES: List[Dict[str, Any]] = [
    {
        "cell": "M41",
        "label": "Bore Gauge Error (Reading Row 2 / 0.2 mm)",
        "severity": "info",
        "template_value": "0.0006 (hardcoded in original — applied =H41-E41 on working copy)",
        "description": (
            "Cell M41 in the original BORE GAUGE.xlsx contains a hardcoded value (0.0006). "
            "Per user confirmation (=H-E, Observed minus Standard), generated working copies "
            "restore the live Excel formula =H41-E41 while keeping the original master file untouched."
        ),
    },
    {
        "cell": "M57",
        "label": "Bore Gauge Error (Reading Row 10 / 1.0 mm)",
        "severity": "info",
        "template_value": "0.0024 (hardcoded in original — applied =H57-E57 on working copy)",
        "description": (
            "Cell M57 in the original BORE GAUGE.xlsx contains a hardcoded value (0.0024, "
            "while original sample H57=1.2004, E57=1.0). Per user confirmation (=H-E, "
            "Observed minus Standard), generated working copies restore the live Excel formula "
            "=H57-E57 while keeping the original master file untouched."
        ),
    },
    {
        "cell": "M62",
        "label": "Adjacent Error Summary",
        "severity": "info",
        "template_value": "=FRONT!M39",
        "description": (
            "Cell M62 uses formula =FRONT!M39, which directly references only the first "
            "error cell (M39) rather than computing the maximum difference between adjacent "
            "readings across rows 39–57. Formula is preserved unchanged for technical verification."
        ),
    },
    {
        "cell": "M63",
        "label": "Wide Range Accuracy Summary",
        "severity": "info",
        "template_value": "=FRONT!M57",
        "description": (
            "Cell M63 uses formula =FRONT!M57, which now calculates automatically from "
            "the live Excel formula =H57-E57 on generated working copies."
        ),
    },
]

# Customer address visual constraints (Cols C..J in FRONT)
# Column widths sum: 7.71 + 7.71 + 7.0 + 6.71 + 6.14 + 3.43 + 6.29 + 4.86 = 49.85 Excel chars
CUSTOMER_NAME_MAX_CHARS = 44       # Bold 10pt Times New Roman uppercase approximation
CUSTOMER_ADDR_LINE_MAX_CHARS = 50  # Regular 10pt Times New Roman approximation
CUSTOMER_MAX_ROWS = 4              # Rows 15, 16, 17, 18 (do not insert rows!)

# Calibrated by / Signatory max recommended chars to prevent QR/border overlap
CALIBRATED_BY_MAX_CHARS = 24
SIGNATORY_MAX_CHARS = 26
