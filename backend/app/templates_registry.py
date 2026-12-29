"""Declarative multi-template registry for Accurate India Instruments certificates.

All 6 templates live untouched in inputs/ and preserve their exact formulas,
merged cells, VML header/footer images, logos, QR codes, and A4 Print Areas.
Uncertainty data entry and calculation are intentionally excluded from all templates.
"""
from __future__ import annotations

import json
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from .config import DATA_DIR, INPUTS_DIR


@dataclass(frozen=True)
class FieldSpec:
    key: str
    label: str
    cell: str
    kind: str = "text"          # "text" | "number" | "date"
    optional: bool = False
    default: str = ""
    placeholder: str = ""
    prefix: str = ""            # Inline label prefix inside same merged cell (e.g. "Issued Date : ")
    section: str = "extra"      # "instrument" | "extra"


@dataclass(frozen=True)
class MasterSlotSpec:
    slot: int
    instrument_cell: str
    make_cell: str
    id_no_cell: str
    traceability_cell: str
    validity_cell: str


@dataclass(frozen=True)
class TableColumnSpec:
    key: str
    label: str
    col: str                    # Excel column letter (e.g. "E")
    kind: str = "number"        # "number" | "text" | "formula"
    role: str = "input"         # "std" | "obs" | "err" | "text" | "formula"
    placeholder: str = ""


@dataclass(frozen=True)
class TableSpec:
    title: str
    unit_label: str
    columns: List[TableColumnSpec]
    rows: List[int]
    row_labels: Dict[int, str] = field(default_factory=dict)
    zero_row: Optional[int] = None
    zero_defaults: Dict[str, Any] = field(default_factory=dict)
    summary_cells: List[Dict[str, str]] = field(default_factory=list)
    formula_cells: List[Dict[str, str]] = field(default_factory=list)
    extra_note: str = ""


@dataclass(frozen=True)
class TemplateSpec:
    id: str
    name: str
    short_name: str
    filename: str
    sheet_name: str
    print_area: str
    default_description: str
    ulr_cell: str
    ulr_prefix_inline: str = ""   # e.g. ":  " or "ULR No. : " if stored inside same cell as ULR
    cal_date_cell: str = ""
    cal_date_prefix: str = ""
    due_date_cell: str = ""
    due_date_prefix: str = ""
    issued_date_cell: str = ""
    issued_date_prefix: str = ""
    customer_cells: List[str] = field(default_factory=list)
    dc_no_cell: str = ""
    dc_no_prefix: str = ""
    dc_date_cell: str = ""
    receipt_date_cell: str = ""
    srf_cell: str = ""
    condition_cell: str = ""
    location_cell: str = ""
    location_prefix: str = ""
    uncertainty_clear_cells: List[str] = field(default_factory=list)
    clear_extra_cells: List[str] = field(default_factory=list)
    instrument_fields: List[FieldSpec] = field(default_factory=list)
    extra_fields: List[FieldSpec] = field(default_factory=list)
    masters: List[MasterSlotSpec] = field(default_factory=list)
    table: Optional[TableSpec] = None
    cal_by_name_cell: str = ""
    cal_by_desig_cell: str = ""
    sig_name_cell: str = ""
    sig_desig_cell: str = ""
    cal_sig_box: Tuple[float, float, float, float] = (60.6, 771.0, 125.0, 33.0)
    auth_sig_box: Tuple[float, float, float, float] = (449.6, 771.0, 140.0, 33.0)
    supports_decimals: bool = True
    default_std_decimals: int = 1
    default_obs_decimals: int = 4
    default_err_decimals: int = 4
    sample_sheet_name: str = ""   # For API display
    hidden_sheets: List[str] = field(default_factory=list)
    category: str = "Core"
    file_path_override: Optional[str] = None
    auto_sig_boxes: bool = False  # Compute non-overlapping signature boxes live from Excel COM

    @property
    def path(self) -> Path:
        if self.file_path_override:
            return Path(self.file_path_override)
        return INPUTS_DIR / self.filename


TEMPLATES: Dict[str, TemplateSpec] = {
    "bore_gauge": TemplateSpec(
        id="bore_gauge",
        name="Bore Gauge",
        short_name="Bore Gauge",
        filename="BORE GAUGE.xlsx",
        sheet_name="FRONT",
        print_area="$C$7:$S$79",
        default_description="Bore Gauge",
        ulr_cell="P8",
        cal_date_cell="P10",
        due_date_cell="P11",
        issued_date_cell="P12",
        customer_cells=["C15", "C16", "C17", "C18"],
        dc_no_cell="K20",
        dc_date_cell="P20",
        receipt_date_cell="I21",
        srf_cell="P21",
        condition_cell="I22",
        uncertainty_clear_cells=["I25", "J25", "K25"],
        hidden_sheets=["UNC (2)"],
        cal_sig_box=(60.6, 771.0, 125.0, 33.0),
        auth_sig_box=(449.6, 771.0, 140.0, 33.0),
    ),

    "ext_mic": TemplateSpec(
        id="ext_mic",
        name="External Micrometer with Setting Standard",
        short_name="Ext. Micrometer + SS",
        filename="016278F-EXT MIC WITH SS 100-200 mm - 0.01-SSF PLASTICS.xlsx",
        sheet_name="FRONT ",
        print_area="$C$7:$P$62",
        default_description="External Micrometer With Setting Standard",
        ulr_cell="N8",
        cal_date_cell="N9",
        due_date_cell="N10",
        issued_date_cell="N11",
        customer_cells=["C14", "C15", "C16", "C17"],
        dc_no_cell="J20",
        dc_date_cell="N20",
        receipt_date_cell="I21",
        srf_cell="N21",
        condition_cell="I22",
        location_cell="L22",
        location_prefix="Calibration at: ",
        uncertainty_clear_cells=["I25", "J25", "K25"],
        instrument_fields=[
            FieldSpec("instrument_range", "Range", "N14", placeholder="e.g. 100 - 200 mm", section="instrument"),
            FieldSpec("resolution", "Resolution", "N15", placeholder="e.g. 0.01 mm", section="instrument"),
            FieldSpec("identification_no", "Identification No", "N16", optional=True, placeholder='Leave blank for "-"', section="instrument"),
            FieldSpec("serial_number", "Sl. No", "N17", optional=True, placeholder='Leave blank for "-"', section="instrument"),
            FieldSpec("inst_type", "Type", "N18", optional=True, placeholder='Leave blank for "-"', section="instrument"),
            FieldSpec("make", "Make", "N19", optional=True, placeholder='Leave blank for "-"', section="instrument"),
        ],
        extra_fields=[
            FieldSpec("flatness_spindle", "Flatness — Spindle (mm)", "M41", placeholder="e.g. <0.001"),
            FieldSpec("flatness_anvil", "Flatness — Anvil (mm)", "M42", placeholder="e.g. <0.001"),
            FieldSpec("parallelism_faces", "Parallelism of Measuring Faces (mm)", "O41", placeholder="e.g. <0.001"),
            FieldSpec("zero_error_before", "Zero Error before Calibration (mm)", "O43", placeholder="e.g. 0.001"),
            FieldSpec("ss_id_no", "Setting Standard — ID No", "K51", optional=True, placeholder='Leave blank for "-"'),
            FieldSpec("ss_nominal", "Setting Standard — Nominal Value (mm)", "M51", kind="number", placeholder="e.g. 100"),
            FieldSpec("ss_actual", "Setting Standard — Actual Value (mm)", "O51", kind="number", placeholder="e.g. 100.0002"),
        ],
        masters=[
            MasterSlotSpec(1, "C31", "G31", "J31", "M31", "O31"),
            MasterSlotSpec(2, "C33", "G33", "J33", "M33", "O33"),
        ],
        table=TableSpec(
            title="Calibration Results — Error of Measurement",
            unit_label="Unit: mm (Error = Observed − Ref. Value, live Excel formula =E-C)",
            columns=[
                TableColumnSpec("ref", "Ref. Value (mm)", "C", kind="number", role="std", placeholder="e.g. 78.501"),
                TableColumnSpec("obs", "Observed Value (mm)", "E", kind="number", role="obs", placeholder="e.g. 78.502"),
                TableColumnSpec("err", "Error (mm) — Excel Formula", "G", kind="formula", role="err"),
            ],
            zero_row=42,
            zero_defaults={"ref": 0, "obs": 0, "err": "0SET"},
            rows=[43, 44, 45, 46, 47, 48, 49, 50, 51, 52],
            summary_cells=[
                {"cell": "K47", "label": "MPE — Error of Measurement (IS:2967, live formula =(4+C42/50-0.1)/1000)"},
            ],
            formula_cells=[
                {"cell": f"G{r}", "formula": f"E{r}-C{r}"} for r in range(43, 53)
            ],
            extra_note="Row 42 holds the Setting Standard zero-point (e.g. 75 or 100 mm). Error G43:G52 is calculated by Excel formula =E-C.",
        ),
        cal_by_name_cell="C60",
        cal_by_desig_cell="C61",
        sig_name_cell="N60",
        sig_desig_cell="N61",
        cal_sig_box=(42.6, 875.0, 140.0, 35.0),
        auth_sig_box=(490.0, 875.0, 140.0, 35.0),
        default_std_decimals=3,
        default_obs_decimals=3,
        default_err_decimals=3,
        hidden_sheets=["instrument (2)", "UNC"],
    ),

    "engineer_square": TemplateSpec(
        id="engineer_square",
        name="Engineer Square (Straight Edge)",
        short_name="Engineer Square",
        filename="016384F-ENGINEER SQUARE.xlsx",
        sheet_name="Engineers Square",
        print_area="$B$10:$P$60",
        default_description="Engineers Square",
        ulr_cell="N11",
        ulr_prefix_inline=":  ",
        cal_date_cell="N13",
        cal_date_prefix=":  ",
        due_date_cell="N15",
        due_date_prefix=":  ",
        issued_date_cell="L17",
        issued_date_prefix="Issued Date                           :   ",
        customer_cells=["C20", "C21", "C22", "C23"],
        dc_no_cell="I25",
        dc_no_prefix="D.C . No :  ",
        dc_date_cell="N25",
        receipt_date_cell="I26",
        srf_cell="N26",
        condition_cell="I27",
        location_cell="L27",
        location_prefix="Calibration at: ",
        uncertainty_clear_cells=["I30", "J30", "K30"],
        instrument_fields=[
            FieldSpec("instrument_range", "Size", "O20", placeholder="e.g. 0-1000 mm", section="instrument"),
            FieldSpec("make", "Make", "O21", optional=True, placeholder='Leave blank for "-"', section="instrument"),
            FieldSpec("serial_number", "Sl. No", "O22", optional=True, placeholder='Leave blank for "-"', section="instrument"),
            FieldSpec("identification_no", "ID No", "O23", optional=True, placeholder='Leave blank for "-"', section="instrument"),
        ],
        masters=[
            MasterSlotSpec(1, "C36", "F36", "H36", "L36", "O36"),
            MasterSlotSpec(2, "C40", "F40", "H40", "L40", "O40"),
        ],
        table=TableSpec(
            title="Calibration Results — Engineer Square",
            unit_label="All values in mm",
            columns=[
                TableColumnSpec("value", "Observed Value (mm)", "K", kind="number", role="obs", placeholder="e.g. 0.003"),
            ],
            rows=[46, 47, 48],
            row_labels={
                46: "Outside Squareness",
                47: "Parallelism of Blade",
                48: "Parallelism of Stock",
            },
        ),
        cal_by_name_cell="C56",
        cal_by_desig_cell="C57",
        sig_name_cell="L56",
        sig_desig_cell="L57",
        cal_sig_box=(34.2, 712.2, 120.0, 35.0),
        auth_sig_box=(361.0, 712.2, 140.0, 35.0),
        default_std_decimals=3,
        default_obs_decimals=3,
        default_err_decimals=3,
        hidden_sheets=["TOLERANCE", "UNC"],
    ),

    "air_gauge": TemplateSpec(
        id="air_gauge",
        name="Air Gauge Unit",
        short_name="Air Gauge Unit",
        filename="AIR GAUGE UNIT.xlsx",
        sheet_name="Single",
        print_area="$B$15:$Q$61",
        default_description="Air Gauge Unit",
        ulr_cell="M16",
        ulr_prefix_inline="ULR  No.                       :          ",
        cal_date_cell="O18",
        due_date_cell="O19",
        issued_date_cell="O20",
        customer_cells=["D23"],
        dc_no_cell="J29",
        dc_no_prefix="DC.NO : ",
        dc_date_cell="P29",
        receipt_date_cell="J30",
        srf_cell="P30",
        location_cell="K33",
        uncertainty_clear_cells=["J34", "K34", "L34"],
        instrument_fields=[
            FieldSpec("instrument_range", "Range", "O23", placeholder="e.g. ± 0.04 mm", section="instrument"),
            FieldSpec("least_count", "Least Count", "O24", placeholder="e.g. 0.001 mm", section="instrument"),
            FieldSpec("serial_number", "Sl. No", "O25", optional=True, placeholder='Leave blank for "-"', section="instrument"),
            FieldSpec("make", "Make", "O26", optional=True, placeholder='Leave blank for "-"', section="instrument"),
            FieldSpec("identification_no", "ID No", "O27", optional=True, placeholder='Leave blank for "-"', section="instrument"),
        ],
        masters=[
            MasterSlotSpec(1, "D40", "G40", "J40", "M40", "P40"),
        ],
        table=TableSpec(
            title="Calibration Results — Air Gauge Unit",
            unit_label="Unit: mm",
            columns=[
                TableColumnSpec("parameter", "Parameter (Nominal)", "F", kind="text", role="text", placeholder="e.g. 17"),
                TableColumnSpec("ref_size", "Reference Size on Setting Ring Gauge", "H", kind="text", role="text", placeholder="e.g. + 0.011"),
                TableColumnSpec("obs_size", "Observed Size in Air Gauge Unit", "K", kind="number", role="obs", placeholder="e.g. 17.011"),
                TableColumnSpec("rot_err", "Rotation Error (mm)", "N", kind="number", role="err", placeholder="e.g. 0.000"),
            ],
            rows=[50, 51],
            row_labels={
                50: "Setting Ring Reading #1 (High / +)",
                51: "Setting Ring Reading #2 (Low / −)",
            },
        ),
        cal_by_name_cell="D58",
        cal_by_desig_cell="D59",
        sig_name_cell="O58",
        sig_desig_cell="O59",
        cal_sig_box=(54.6, 872.0, 140.0, 34.0),
        auth_sig_box=(480.0, 872.0, 140.0, 34.0),
        default_std_decimals=3,
        default_obs_decimals=3,
        default_err_decimals=3,
        hidden_sheets=["TOL ", "UNC"],
    ),

    "bench_center": TemplateSpec(
        id="bench_center",
        name="Bench Center",
        short_name="Bench Center",
        filename="BENCH CENTER.xlsx",
        sheet_name="BENCH CENTRE",
        print_area="$C$4:$P$60",
        default_description="Bench Centre",
        ulr_cell="N5",
        cal_date_cell="N7",
        due_date_cell="N8",
        issued_date_cell="N9",
        customer_cells=["C13"],
        dc_no_cell="I22",
        dc_no_prefix="DC NO: ",
        dc_date_cell="N22",
        receipt_date_cell="I23",
        srf_cell="N23",
        condition_cell="I24",
        location_cell="I27",
        uncertainty_clear_cells=["I29", "J29", "K29"],
        instrument_fields=[
            FieldSpec("instrument_range", "Size (Line 1 — e.g. E max)", "N13", placeholder="e.g. E max : 150 mm", section="instrument"),
            FieldSpec("size_line_2", "Size (Line 2 — e.g. Height)", "N14", optional=True, placeholder="e.g. Height : 75 mm", section="instrument"),
            FieldSpec("serial_number", "Sl. No", "N15", optional=True, placeholder='Leave blank for "-"', section="instrument"),
            FieldSpec("identification_no", "ID No", "N16", optional=True, placeholder='Leave blank for "-"', section="instrument"),
            FieldSpec("make", "Make", "N17", optional=True, placeholder='Leave blank for "-"', section="instrument"),
        ],
        masters=[
            MasterSlotSpec(1, "C33", "G33", "J33", "L33", "N33"),
            MasterSlotSpec(2, "C36", "G36", "J36", "L36", "N36"),
        ],
        table=TableSpec(
            title="Calibration Results — Co-axiality of Centres",
            unit_label="All values in mm",
            columns=[
                TableColumnSpec("value", "Observed Reading (mm)", "L", kind="number", role="obs", placeholder="e.g. 0.003"),
            ],
            rows=[46, 47, 48, 49],
            row_labels={
                46: "At Position 'A' in plane 'a'",
                47: "At Position 'B' in plane 'a'",
                48: "At Position 'A' in plane 'b'",
                49: "At Position 'B' in plane 'b'",
            },
        ),
        cal_by_name_cell="C56",
        cal_by_desig_cell="C57",
        sig_name_cell="N56",
        sig_desig_cell="N57",
        cal_sig_box=(34.2, 682.0, 140.0, 34.0),
        auth_sig_box=(468.0, 682.0, 138.0, 34.0),
        default_std_decimals=3,
        default_obs_decimals=3,
        default_err_decimals=3,
        hidden_sheets=["TOLERANCE", "OLD UNC"],
    ),

    "bevel_protractor": TemplateSpec(
        id="bevel_protractor",
        name="Bevel Protractor",
        short_name="Bevel Protractor",
        filename="BEVEL PROTRACTOR.xlsx",
        sheet_name="FRONT",
        print_area="$B$12:$P$60",
        default_description="Bevel Protractor",
        ulr_cell="N13",
        cal_date_cell="N14",
        due_date_cell="N15",
        issued_date_cell="N16",
        customer_cells=["C20", "C21", "C22", "C23"],
        dc_no_cell="I25",
        dc_date_cell="N25",
        receipt_date_cell="I26",
        srf_cell="N26",
        condition_cell="I27",
        location_cell="L27",
        location_prefix="Calibration at: ",
        uncertainty_clear_cells=["I30", "J30", "K30", "L30"],
        instrument_fields=[
            FieldSpec("instrument_range", "Range", "N20", placeholder="e.g. 0-180°", section="instrument"),
            FieldSpec("least_count", "Least Count", "N21", placeholder="e.g. 5'", section="instrument"),
            FieldSpec("serial_number", "Sl. No", "N22", optional=True, placeholder='Leave blank for "-"', section="instrument"),
            FieldSpec("identification_no", "Identification No", "N23", optional=True, placeholder='Leave blank for "-"', section="instrument"),
            FieldSpec("make", "Make", "N24", optional=True, placeholder='Leave blank for "-"', section="instrument"),
        ],
        masters=[
            MasterSlotSpec(1, "C36", "G36", "I36", "L36", "N36"),
        ],
        table=TableSpec(
            title="Calibration Results — Angular Error",
            unit_label="Format: Degrees / Minutes / Seconds (e.g. 0° 01' 25\")",
            columns=[
                TableColumnSpec("ref_angle", "Reference Size", "E", kind="text", role="text", placeholder="e.g. 30°"),
                TableColumnSpec("clockwise", "Clockwise Error", "H", kind="text", role="text", placeholder="e.g. 0° 00' 35\""),
                TableColumnSpec("anticlockwise", "Anti-Clockwise Error", "L", kind="text", role="text", placeholder="e.g. 0° 00' 39\""),
            ],
            rows=[43, 44, 45, 46, 47, 48, 49, 50, 51, 52],
            row_labels={
                43: "0°", 44: "15°", 45: "30°", 46: "45°", 47: "60°",
                48: "90°", 49: "120°", 50: "135°", 51: "150°", 52: "180°",
            },
        ),
        cal_by_name_cell="C58",
        cal_by_desig_cell="C59",
        sig_name_cell="M58",
        sig_desig_cell="M59",
        cal_sig_box=(34.2, 752.0, 150.0, 36.0),
        auth_sig_box=(439.0, 752.0, 142.0, 36.0),
        supports_decimals=False,
        hidden_sheets=["TOLERANCE", "UNC"],
    ),
}


def _load_auto_templates() -> List[Dict[str, str]]:
    """Load auto-mapped NABL templates (items #7..#43) from backend/data/auto_templates.json."""
    json_path = DATA_DIR / "auto_templates.json"
    if not json_path.exists():
        return []
    data = json.loads(json_path.read_text(encoding="utf-8"))
    for rec in data.get("templates", []):
        tid = rec["id"]
        if tid in TEMPLATES:
            continue
        inst_fields = [
            FieldSpec(
                key=f["key"],
                label=f["label"],
                cell=f["cell"],
                kind=f.get("kind", "text"),
                optional=f.get("optional", False),
                default=f.get("default", ""),
                placeholder=f.get("placeholder", ""),
                prefix=f.get("prefix", ""),
                section=f.get("section", "instrument"),
            )
            for f in rec.get("instrument_fields", [])
        ]
        masters = [
            MasterSlotSpec(
                slot=m["slot"],
                instrument_cell=m["instrument_cell"],
                make_cell=m["make_cell"],
                id_no_cell=m["id_no_cell"],
                traceability_cell=m["traceability_cell"],
                validity_cell=m["validity_cell"],
            )
            for m in rec.get("masters", [])
        ]
        table = None
        if rec.get("table"):
            t = rec["table"]
            cols = [
                TableColumnSpec(
                    key=c["key"],
                    label=c["label"],
                    col=c["col"],
                    kind=c.get("kind", "number"),
                    role=c.get("role", "obs"),
                    placeholder=c.get("placeholder", ""),
                )
                for c in t.get("columns", [])
            ]
            table = TableSpec(
                title=t.get("title", "Calibration Results"),
                unit_label=t.get("unit_label", ""),
                columns=cols,
                rows=t.get("rows", []),
                row_labels={int(k): v for k, v in t.get("row_labels", {}).items()},
                zero_row=t.get("zero_row"),
                zero_defaults=t.get("zero_defaults", {}),
                summary_cells=t.get("summary_cells", []),
                formula_cells=t.get("formula_cells", []),
                extra_note=t.get("extra_note", ""),
            )
        TEMPLATES[tid] = TemplateSpec(
            id=tid,
            name=rec["name"],
            short_name=rec["short_name"],
            filename=rec["filename"],
            sheet_name=rec["sheet_name"],
            print_area=rec.get("print_area", ""),
            default_description=rec["name"],
            ulr_cell=rec.get("ulr_cell", ""),
            ulr_prefix_inline=rec.get("ulr_prefix_inline", ""),
            cal_date_cell=rec.get("cal_date_cell", ""),
            cal_date_prefix=rec.get("cal_date_prefix", ""),
            due_date_cell=rec.get("due_date_cell", ""),
            due_date_prefix=rec.get("due_date_prefix", ""),
            issued_date_cell=rec.get("issued_date_cell", ""),
            issued_date_prefix=rec.get("issued_date_prefix", ""),
            customer_cells=rec.get("customer_cells", []),
            dc_no_cell=rec.get("dc_no_cell", ""),
            dc_no_prefix=rec.get("dc_no_prefix", ""),
            dc_date_cell=rec.get("dc_date_cell", ""),
            receipt_date_cell=rec.get("receipt_date_cell", ""),
            srf_cell=rec.get("srf_cell", ""),
            condition_cell=rec.get("condition_cell", ""),
            location_cell=rec.get("location_cell", ""),
            location_prefix=rec.get("location_prefix", ""),
            uncertainty_clear_cells=rec.get("uncertainty_clear_cells", []),
            instrument_fields=inst_fields,
            masters=masters,
            table=table,
            cal_by_name_cell=rec.get("cal_by_name_cell", ""),
            cal_by_desig_cell=rec.get("cal_by_desig_cell", ""),
            sig_name_cell=rec.get("sig_name_cell", ""),
            sig_desig_cell=rec.get("sig_desig_cell", ""),
            supports_decimals=rec.get("supports_decimals", True),
            default_std_decimals=rec.get("default_std_decimals", 2),
            default_obs_decimals=rec.get("default_obs_decimals", 3),
            default_err_decimals=rec.get("default_err_decimals", 3),
            hidden_sheets=rec.get("hidden_sheets", []),
            category=rec.get("category", "Other"),
            file_path_override=rec.get("file_path"),
            auto_sig_boxes=True,
        )
    return data.get("skipped", [])


SKIPPED_LEGACY_TEMPLATES: List[Dict[str, str]] = _load_auto_templates()


def get_template(template_id: str) -> TemplateSpec:
    spec = TEMPLATES.get(template_id)
    if not spec:
        raise KeyError(f"Unknown template_id: {template_id}")
    return spec
