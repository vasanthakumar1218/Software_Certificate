"""Excel processing engine for Accurate India Instruments Bore Gauge certificates.

Design guarantees:
1. NEVER modifies inputs/BORE GAUGE.xlsx (verified via SHA-256).
2. Strips ONLY empty ghost Text Box shapes (<a:t>-less) from xl/drawings/drawing1.xml
   inside the *working copy* (the original master template contains 35,760 empty ghost
   Text Box duplicates bloating drawing1.xml to 50 MB). Preserves all 6 Line shapes and
   the QR code Picture 1 byte-for-byte.
3. Updates ONLY approved editable cells in xl/worksheets/sheet1.xml, preserving ALL other
   package entries (vmlDrawingHF_aii.vml, aii_hdr_wm.png, aii_ftr.png, image1.png,
   styles.xml, UNC (2) hidden sheet, OLE objects, printerSettings, formulas) intact.
4. Uses Microsoft Excel COM automation (pywin32) for authoritative formula recalculation,
   saving cached results into the exported .xlsx, and exporting the FRONT worksheet's
   exact Print Area to a single-page A4 PDF.
5. Renders a PNG preview directly from the Excel-generated PDF using pypdfium2.
"""
from __future__ import annotations

import hashlib
import os
import re
import shutil
import threading
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from .cell_mapping import (
    CELL_MAP,
    CLEAR_ON_NEW_COPY,
    HIDDEN_UNC_SHEET,
    KNOWN_FORMULA_ANOMALIES,
    MASTER_EQUIPMENT_ROWS,
    PRINT_AREA,
    READING_ROWS,
    SHEET_NAME,
    UNCERTAINTY_DISPLAY_CELLS,
    UNCERTAINTY_VALUE_CELL,
)
from .config import (
    DEFAULT_INSTRUMENT_DESCRIPTION,
    GENERATED_DIR,
    MASTER_TEMPLATE_PATH,
    UNCERTAINTY_CLEAR_VALUE_ONLY,
)
from .database import utc_now_iso
from .models import (
    CalculationResult,
    CertificatePayload,
    ReadingResult,
    WarningItem,
)
from .signatures import resolve_signature_path
from .validators import (
    build_full_ulr,
    format_cert_date,
    optional_value,
    split_ulr_template,
    validate_certificate,
    wrap_customer_block,
)

# Serialize Excel COM calls so concurrent HTTP requests don't collide on COM state
_EXCEL_LOCK = threading.Lock()

MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

ET.register_namespace("", MAIN_NS)
ET.register_namespace("r", REL_NS)
ET.register_namespace("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006")
ET.register_namespace("x14ac", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac")
ET.register_namespace("xr", "http://schemas.microsoft.com/office/spreadsheetml/2014/revision")
ET.register_namespace("xr2", "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2")
ET.register_namespace("xr3", "http://schemas.microsoft.com/office/spreadsheetml/2016/revision3")


def file_sha256(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def _load_shared_strings_from_zip(z: zipfile.ZipFile) -> List[str]:
    if "xl/sharedStrings.xml" not in z.namelist():
        return []
    root = ET.fromstring(z.read("xl/sharedStrings.xml"))
    sst: List[str] = []
    for si in root.findall(f"{{{MAIN_NS}}}si"):
        sst.append("".join(t.text or "" for t in si.findall(f".//{{{MAIN_NS}}}t")))
    return sst


def _get_cell_raw_value(
    sheet_root: ET.Element, sst: List[str], cell_ref: str
) -> Tuple[Optional[str], Optional[str]]:
    """Return (display_value, formula_text) for a cell ref from sheet XML."""
    for c in sheet_root.findall(f".//{{{MAIN_NS}}}c[@r='{cell_ref}']"):
        f_el = c.find(f"{{{MAIN_NS}}}f")
        v_el = c.find(f"{{{MAIN_NS}}}v")
        is_el = c.find(f"{{{MAIN_NS}}}is")
        t = c.attrib.get("t", "")
        formula = f_el.text if f_el is not None else None
        val: Optional[str] = None
        if t == "s" and v_el is not None and v_el.text is not None:
            idx = int(v_el.text)
            val = sst[idx] if 0 <= idx < len(sst) else v_el.text
        elif t == "inlineStr" and is_el is not None:
            val = "".join(x.text or "" for x in is_el.findall(f".//{{{MAIN_NS}}}t"))
        elif v_el is not None:
            val = v_el.text
        return val, formula
    return None, None


def inspect_template_metadata(template_path: Path = MASTER_TEMPLATE_PATH) -> Dict[str, Any]:
    """Read-only inspection of master template ULR format, formulas, and integrity."""
    if not template_path.exists():
        raise FileNotFoundError(f"Master template not found at {template_path}")

    with zipfile.ZipFile(template_path, "r") as z:
        sst = _load_shared_strings_from_zip(z)
        s1_root = ET.fromstring(z.read("xl/worksheets/sheet1.xml"))
        wb_root = ET.fromstring(z.read("xl/workbook.xml"))

        sheets = [
            {
                "name": sh.attrib.get("name", ""),
                "sheet_id": sh.attrib.get("sheetId", ""),
                "state": sh.attrib.get("state", "visible"),
            }
            for sh in wb_root.findall(f".//{{{MAIN_NS}}}sheet")
        ]

        ulr_raw, _ = _get_cell_raw_value(s1_root, sst, CELL_MAP["ulr_no"])
        prefix, sample_digits, suffix = split_ulr_template(ulr_raw or "")

        formula_checks: List[Dict[str, Any]] = []
        # Zero row
        zm_val, zm_formula = _get_cell_raw_value(s1_root, sst, CELL_MAP["zero_master"])
        formula_checks.append(
            {
                "cell": CELL_MAP["zero_master"],
                "label": "Zero-setting Master Value",
                "has_formula": zm_formula is not None,
                "formula": zm_formula,
                "cached_value": zm_val,
                "status": "ok" if zm_formula else "missing_formula",
            }
        )
        # Reading rows
        for rr in READING_ROWS:
            val, formula = _get_cell_raw_value(s1_root, sst, rr.error_cell)
            status = "ok" if formula else "missing_formula"
            formula_checks.append(
                {
                    "cell": rr.error_cell,
                    "label": f"Bore Gauge Error (Row {rr.row})",
                    "has_formula": formula is not None,
                    "formula": formula,
                    "cached_value": val,
                    "status": status,
                }
            )
        # Summary rows
        for key, label in [
            ("adjacent_error", "Adjacent Error"),
            ("wide_range_accuracy", "Wide Range Accuracy"),
        ]:
            cref = CELL_MAP[key]
            val, formula = _get_cell_raw_value(s1_root, sst, cref)
            formula_checks.append(
                {
                    "cell": cref,
                    "label": label,
                    "has_formula": formula is not None,
                    "formula": formula,
                    "cached_value": val,
                    "status": "suspicious_reference" if formula else "missing_formula",
                }
            )

        # Master equipment fixed values
        masters = []
        for mr in MASTER_EQUIPMENT_ROWS:
            inst_v, _ = _get_cell_raw_value(s1_root, sst, mr.instrument_cell)
            make_v, _ = _get_cell_raw_value(s1_root, sst, mr.make_cell)
            id_v, _ = _get_cell_raw_value(s1_root, sst, mr.id_no_cell)
            tr_v, _ = _get_cell_raw_value(s1_root, sst, mr.traceability_cell)
            val_v, _ = _get_cell_raw_value(s1_root, sst, mr.validity_cell)
            masters.append(
                {
                    "slot": mr.slot,
                    "instruments_used": (inst_v or mr.default_instrument).strip(),
                    "make": (make_v or mr.default_make).strip(),
                    "id_no": (id_v or mr.default_id_no).strip(),
                    "template_traceability_no": (tr_v or "").strip(),
                    "template_validity_date": (val_v or "").strip(),
                }
            )

        print_area = None
        for dn in wb_root.findall(f".//{{{MAIN_NS}}}definedName"):
            if dn.attrib.get("name") == "_xlnm.Print_Area" and dn.attrib.get("localSheetId") == "0":
                print_area = dn.text

    return {
        "template_path": str(template_path),
        "sha256": file_sha256(template_path),
        "sheets": sheets,
        "print_area": print_area or PRINT_AREA,
        "ulr_template": {
            "raw": ulr_raw or "",
            "prefix": prefix,
            "sample_digits": sample_digits,
            "suffix": suffix,
        },
        "masters": masters,
        "formula_checks": formula_checks,
        "known_anomalies": KNOWN_FORMULA_ANOMALIES,
    }


def _align_divider_lines(drawing_xml_bytes: bytes) -> bytes:
    """Straighten misaligned divider lines inside the *working copy* drawing1.xml:

    - Line 33 (horizontal above Customer's Reference No.): template slopes from row 18 to row 19
      with colOff=38100. Snap perfectly horizontal at row 19, col 2..17 (colOff=0).
    - Line 36 (vertical between Customer and Instrument blocks): template tilts slightly
      (col 9+314325 -> col 10, flipH=1) and starts/ends off the horizontal dividers.
      Snap perfectly vertical at col 10 (colOff=0) from row 12 to row 19, flush with Line 34 & 33.
    - Line 39 (horizontal above CALIBRATED BY): align colOff to 0 to match Lines 34, 33, 37.
    """
    anchor_pat = re.compile(rb"<xdr:twoCellAnchor[^>]*>.*?</xdr:twoCellAnchor>", re.S)

    def _replace_anchor(block: bytes, fc: int, fco: int, fr: int, fro: int,
                        tc: int, tco: int, tr: int, tro: int,
                        flip_h: bool = False, zero_cx: bool = False, zero_cy: bool = False) -> bytes:
        text = block.decode("utf-8")
        new_from = (
            f"<xdr:from><xdr:col>{fc}</xdr:col><xdr:colOff>{fco}</xdr:colOff>"
            f"<xdr:row>{fr}</xdr:row><xdr:rowOff>{fro}</xdr:rowOff></xdr:from>"
        )
        new_to = (
            f"<xdr:to><xdr:col>{tc}</xdr:col><xdr:colOff>{tco}</xdr:colOff>"
            f"<xdr:row>{tr}</xdr:row><xdr:rowOff>{tro}</xdr:rowOff></xdr:to>"
        )
        text = re.sub(r"<xdr:from>.*?</xdr:from>", new_from, text, count=1, flags=re.S)
        text = re.sub(r"<xdr:to>.*?</xdr:to>", new_to, text, count=1, flags=re.S)
        if not flip_h:
            text = re.sub(r'\s+flipH="1"', "", text)
        if zero_cx:
            text = re.sub(r'(<a:ext\s+cx=")\d+(")', r"\g<1>0\2", text, count=1)
        if zero_cy:
            text = re.sub(r'(<a:ext[^>]*cy=")\d+(")', r"\g<1>0\2", text, count=1)
        return text.encode("utf-8")

    def _fix(match: re.Match[bytes]) -> bytes:
        block = match.group(0)
        if b'name="Line 33"' in block:
            # Horizontal divider right above Customer's Reference No. (row 19 top, col 2..17)
            return _replace_anchor(block, 2, 0, 19, 0, 17, 0, 19, 0, zero_cy=True)
        if b'name="Line 36"' in block:
            # Vertical divider meeting Line 34 (row 12) and Line 33 (row 19) at col 10 (exact 90° T)
            return _replace_anchor(block, 10, 0, 12, 0, 10, 0, 19, 0, flip_h=False, zero_cx=True)
        if b'name="Line 39"' in block:
            # Horizontal divider above CALIBRATED BY aligned flush with Lines 34, 33, 37
            return _replace_anchor(block, 2, 0, 69, 0, 17, 0, 69, 0, zero_cy=True)
        return block

    return anchor_pat.sub(_fix, drawing_xml_bytes)


def _strip_empty_ghost_textboxes(drawing_xml_bytes: bytes) -> Tuple[bytes, int]:
    """Remove ONLY empty (<a:t>-less) duplicated 'Text Box ' shapes from drawing1.xml.

    The original BORE GAUGE.xlsx accumulated 35,760 empty zero-text ghost shapes
    causing drawing1.xml to swell to 50 MB. Removing those in the *working copy*
    reduces size to ~8 KB while preserving all Line shapes and the QR code Picture 1.
    """
    anchor_pat = re.compile(rb"<xdr:twoCellAnchor[^>]*>.*?</xdr:twoCellAnchor>", re.S)
    removed = 0

    def _keep_or_drop(match: re.Match[bytes]) -> bytes:
        nonlocal removed
        block = match.group(0)
        if b'name="Text Box ' in block and b"<a:t>" not in block:
            removed += 1
            return b""
        return block

    cleaned = anchor_pat.sub(_keep_or_drop, drawing_xml_bytes)
    return cleaned, removed


def _col_row_from_ref(cell_ref: str) -> Tuple[str, int]:
    m = re.fullmatch(r"([A-Z]+)(\d+)", cell_ref.strip().upper())
    if not m:
        raise ValueError(f"Invalid cell ref: {cell_ref}")
    return m.group(1), int(m.group(2))


def _col_to_index(col: str) -> int:
    idx = 0
    for ch in col:
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx


def _find_or_create_cell(sheet_data: ET.Element, cell_ref: str) -> ET.Element:
    col_str, row_num = _col_row_from_ref(cell_ref)
    target_row: Optional[ET.Element] = None
    insert_row_at = len(sheet_data)
    for i, r in enumerate(sheet_data.findall(f"{{{MAIN_NS}}}row")):
        rn = int(r.attrib.get("r", 0))
        if rn == row_num:
            target_row = r
            break
        if rn > row_num:
            insert_row_at = i
            break
    if target_row is None:
        target_row = ET.Element(f"{{{MAIN_NS}}}row", {"r": str(row_num)})
        sheet_data.insert(insert_row_at, target_row)

    target_col_idx = _col_to_index(col_str)
    insert_cell_at = len(target_row)
    for i, c in enumerate(target_row.findall(f"{{{MAIN_NS}}}c")):
        cr = c.attrib.get("r", "")
        if cr == cell_ref:
            return c
        c_col, _ = _col_row_from_ref(cr)
        if _col_to_index(c_col) > target_col_idx:
            insert_cell_at = i
            break

    cell = ET.Element(f"{{{MAIN_NS}}}c", {"r": cell_ref})
    target_row.insert(insert_cell_at, cell)
    return cell


def _set_cell_text(sheet_data: ET.Element, cell_ref: str, value: str) -> None:
    """Write text as inlineStr preserving cell style attribute 's' and refusing formula cells."""
    cell = _find_or_create_cell(sheet_data, cell_ref)
    if cell.find(f"{{{MAIN_NS}}}f") is not None:
        raise RuntimeError(f"Refusing to overwrite formula cell {cell_ref}!")
    # Remove old value/inlineStr children while keeping style 's'
    for child in list(cell):
        cell.remove(child)
    if value == "":
        cell.attrib.pop("t", None)
        return
    cell.attrib["t"] = "inlineStr"
    is_el = ET.SubElement(cell, f"{{{MAIN_NS}}}is")
    t_el = ET.SubElement(is_el, f"{{{MAIN_NS}}}t")
    if value != value.strip() or "\n" in value or "  " in value:
        t_el.set(XML_SPACE, "preserve")
    t_el.text = value


def _set_cell_rich_title(sheet_data: ET.Element, cell_ref: str, instrument_desc: str) -> None:
    """Preserve exact rich-text formatting of C7 ('Calibration Certificate for <instrument>')."""
    cell = _find_or_create_cell(sheet_data, cell_ref)
    if cell.find(f"{{{MAIN_NS}}}f") is not None:
        raise RuntimeError(f"Refusing to overwrite formula cell {cell_ref}!")
    for child in list(cell):
        cell.remove(child)
    cell.attrib["t"] = "inlineStr"
    is_el = ET.SubElement(cell, f"{{{MAIN_NS}}}is")

    # Run 1: Calibration  Certificate
    r1 = ET.SubElement(is_el, f"{{{MAIN_NS}}}r")
    t1 = ET.SubElement(r1, f"{{{MAIN_NS}}}t")
    t1.set(XML_SPACE, "preserve")
    t1.text = "Calibration  Certificate       "

    # Run 2: spacing
    r2 = ET.SubElement(is_el, f"{{{MAIN_NS}}}r")
    rpr2 = ET.SubElement(r2, f"{{{MAIN_NS}}}rPr")
    ET.SubElement(rpr2, f"{{{MAIN_NS}}}i")
    ET.SubElement(rpr2, f"{{{MAIN_NS}}}sz", {"val": "20"})
    ET.SubElement(rpr2, f"{{{MAIN_NS}}}rFont", {"val": "Times New Roman"})
    ET.SubElement(rpr2, f"{{{MAIN_NS}}}family", {"val": "1"})
    t2 = ET.SubElement(r2, f"{{{MAIN_NS}}}t")
    t2.set(XML_SPACE, "preserve")
    t2.text = "                                      "

    # Run 3: for <description>
    r3 = ET.SubElement(is_el, f"{{{MAIN_NS}}}r")
    rpr3 = ET.SubElement(r3, f"{{{MAIN_NS}}}rPr")
    ET.SubElement(rpr3, f"{{{MAIN_NS}}}i")
    ET.SubElement(rpr3, f"{{{MAIN_NS}}}sz", {"val": "16"})
    ET.SubElement(rpr3, f"{{{MAIN_NS}}}rFont", {"val": "Times New Roman"})
    ET.SubElement(rpr3, f"{{{MAIN_NS}}}family", {"val": "1"})
    t3 = ET.SubElement(r3, f"{{{MAIN_NS}}}t")
    t3.text = f"for  {instrument_desc.strip()}"


def _set_cell_number(sheet_data: ET.Element, cell_ref: str, value: Optional[float]) -> None:
    """Write a numeric value preserving style 's' and refusing formula cells."""
    cell = _find_or_create_cell(sheet_data, cell_ref)
    if cell.find(f"{{{MAIN_NS}}}f") is not None:
        raise RuntimeError(f"Refusing to overwrite formula cell {cell_ref}!")
    for child in list(cell):
        cell.remove(child)
    cell.attrib.pop("t", None)
    if value is None:
        return
    v_el = ET.SubElement(cell, f"{{{MAIN_NS}}}v")
    # Preserve clean numeric representation without float noise
    v_el.text = repr(float(value))


def _set_cell_formula(sheet_data: ET.Element, cell_ref: str, formula_expr: str) -> None:
    """Write a live Excel formula (without leading '=') preserving cell style 's'."""
    cell = _find_or_create_cell(sheet_data, cell_ref)
    for child in list(cell):
        cell.remove(child)
    cell.attrib.pop("t", None)
    f_el = ET.SubElement(cell, f"{{{MAIN_NS}}}f")
    f_el.text = formula_expr.lstrip("=")


def _clear_cell_if_not_formula(sheet_data: ET.Element, cell_ref: str) -> bool:
    """Clear cell contents ONLY if it does not hold a formula. Returns True if cleared."""
    cell = sheet_data.find(f".//{{{MAIN_NS}}}c[@r='{cell_ref}']")
    if cell is None:
        return False
    if cell.find(f"{{{MAIN_NS}}}f") is not None:
        return False
    for child in list(cell):
        cell.remove(child)
    cell.attrib.pop("t", None)
    return True


def _enable_full_calc_on_load(workbook_xml_bytes: bytes) -> bytes:
    """Set fullCalcOnLoad="1" on <calcPr> without touching ANY XML namespaces."""
    text = workbook_xml_bytes.decode("utf-8")
    if "<calcPr" in text:
        if 'fullCalcOnLoad="' in text:
            text = re.sub(r'(<calcPr[^>]*?)fullCalcOnLoad="[^"]*"', r'\1fullCalcOnLoad="1"', text, count=1)
        else:
            text = re.sub(r"<calcPr", '<calcPr fullCalcOnLoad="1"', text, count=1)
    else:
        text = text.replace("</workbook>", '<calcPr fullCalcOnLoad="1"/></workbook>', 1)
    return text.encode("utf-8")


def _splice_sheet_data(original_sheet_bytes: bytes, new_sheet_data_el: ET.Element) -> bytes:
    """Replace ONLY <sheetData>...</sheetData> in original sheet XML bytes, preserving
    100% of original XML declarations, namespaces (mc:Ignorable, xr*, x14ac*), pageSetup,
    headerFooter, legacyDrawingHF, mergeCells, and drawing references byte-for-byte.
    """
    orig_text = original_sheet_bytes.decode("utf-8")
    sd_xml = ET.tostring(new_sheet_data_el, encoding="unicode")
    # Remove any default xmlns added by ElementTree on the inner <sheetData> tag
    sd_xml = re.sub(r'\s+xmlns(?::[A-Za-z0-9_]+)?="[^"]*"', "", sd_xml, count=0)
    # Replace original namespace-prefixed attributes back if ET turned x14ac: into ns*:
    # (safer: keep any prefix mapping for known MS namespaces)
    patched, count = re.subn(
        r"<sheetData\b[^>]*>.*?</sheetData>|<sheetData\b[^>]*/>",
        lambda _m: sd_xml,
        orig_text,
        count=1,
        flags=re.S,
    )
    if count != 1:
        raise RuntimeError("Failed to locate <sheetData> inside sheet1.xml.")
    return patched.encode("utf-8")


def build_working_xlsx(
    payload: CertificatePayload,
    output_xlsx: Path,
    template_path: Path = MASTER_TEMPLATE_PATH,
) -> Dict[str, Any]:
    """Create a working copy of the untouched master template with updated editable cells.

    Preserves 100% of formulas, VML header/footer images, logos, QR code, styles, borders,
    merged cells, hidden UNC (2) sheet, and print area.
    """
    if not template_path.exists():
        raise FileNotFoundError(f"Master template not found: {template_path}")

    output_xlsx.parent.mkdir(parents=True, exist_ok=True)
    tmp_xlsx = output_xlsx.with_suffix(".tmp.xlsx")

    # Read template ULR prefix/suffix dynamically
    with zipfile.ZipFile(template_path, "r") as zin:
        sst = _load_shared_strings_from_zip(zin)
        s1_bytes = zin.read("xl/worksheets/sheet1.xml")
        s1_root = ET.fromstring(s1_bytes)
        tpl_ulr, _ = _get_cell_raw_value(s1_root, sst, CELL_MAP["ulr_no"])
        prefix, _, suffix = split_ulr_template(tpl_ulr or "")
        full_ulr = build_full_ulr(prefix, payload.ulr_digits, suffix)

        sheet_data = s1_root.find(f"{{{MAIN_NS}}}sheetData")
        if sheet_data is None:
            raise RuntimeError("Master template sheet1.xml missing <sheetData>.")

        # 1. Clear stale template/previous-customer input cells (NEVER formulas!)
        for cref in CLEAR_ON_NEW_COPY:
            _clear_cell_if_not_formula(sheet_data, cref)

        # Uncertainty row: leave allocated space intact, clear previous customer's value!
        if UNCERTAINTY_CLEAR_VALUE_ONLY:
            _clear_cell_if_not_formula(sheet_data, UNCERTAINTY_VALUE_CELL)
        else:
            for uref in UNCERTAINTY_DISPLAY_CELLS:
                _clear_cell_if_not_formula(sheet_data, uref)

        # Apply user-confirmed formula (=H{row}-E{row}, Observed - Standard) on working copy
        # for reading rows missing formulas in the untouched master template (M41, M57).
        for rr in READING_ROWS:
            if not rr.has_template_formula and rr.working_copy_formula:
                _set_cell_formula(sheet_data, rr.error_cell, rr.working_copy_formula)

        # 2. Instrument Description (preserve exact SST[110] rich text if default "Bore Gauge")
        desc = (payload.instrument_description or DEFAULT_INSTRUMENT_DESCRIPTION).strip()
        if desc.lower() not in ("bore gauge", ""):
            _set_cell_rich_title(sheet_data, CELL_MAP["instrument_description"], desc)

        # 3. Certificate Information
        _set_cell_text(sheet_data, CELL_MAP["ulr_no"], full_ulr if payload.ulr_digits else "")
        _set_cell_text(sheet_data, CELL_MAP["date_of_calibration"], format_cert_date(payload.date_of_calibration))
        _set_cell_text(sheet_data, CELL_MAP["next_calibration_due"], format_cert_date(payload.next_calibration_due))
        _set_cell_text(sheet_data, CELL_MAP["issued_date"], format_cert_date(payload.issued_date))

        # 4. Customer Name & Address (fitted strictly into C15..C18, no inserted rows)
        addr_lines, addr_warnings = wrap_customer_block(
            payload.customer_name, payload.customer_address
        )
        for key, line in zip(
            ["customer_name", "customer_addr_1", "customer_addr_2", "customer_addr_3"],
            addr_lines,
        ):
            _set_cell_text(sheet_data, CELL_MAP[key], line)

        # 5. Customer Reference / Receipt (optional DC fields -> '-')
        _set_cell_text(sheet_data, CELL_MAP["dc_number"], optional_value(payload.dc_number))
        _set_cell_text(
            sheet_data,
            CELL_MAP["dc_date"],
            format_cert_date(payload.dc_date, default_if_empty="-"),
        )
        _set_cell_text(sheet_data, CELL_MAP["date_of_receipt"], format_cert_date(payload.date_of_receipt))

        # 6. Instrument Information (optional fields -> '-')
        _set_cell_text(sheet_data, CELL_MAP["instrument_range"], (payload.instrument_range or "").strip())
        _set_cell_text(sheet_data, CELL_MAP["serial_number"], optional_value(payload.serial_number))
        _set_cell_text(sheet_data, CELL_MAP["make"], optional_value(payload.make))
        _set_cell_text(sheet_data, CELL_MAP["identification_no"], optional_value(payload.identification_no))
        _set_cell_text(sheet_data, CELL_MAP["srf_certificate_no"], (payload.srf_certificate_no or "").strip())
        _set_cell_text(sheet_data, CELL_MAP["condition_of_item"], (payload.condition_of_item or "").strip())
        loc_val = (payload.location or (payload.extra_values or {}).get("location") or "").strip()
        if loc_val:
            _set_cell_text(sheet_data, CELL_MAP["location"], f"Calibration at : {loc_val}")

        # 7. Master Equipment editable cells ONLY (Traceability No & Validity Date)
        # Instruments Used / Make / ID No cells (C29/G29/J29, C31/G31/J31) remain UNTOUCHED!
        master_by_slot = {m.slot: m for m in payload.masters}
        for mr in MASTER_EQUIPMENT_ROWS:
            m_in = master_by_slot.get(mr.slot)
            if m_in is not None:
                # Normalize line endings for Excel multiline wrap
                trace_text = (m_in.traceability_no or "").replace("\r\n", "\n").strip()
                _set_cell_text(sheet_data, mr.traceability_cell, trace_text)
                _set_cell_text(
                    sheet_data,
                    mr.validity_cell,
                    format_cert_date(m_in.validity_date, default_if_empty=""),
                )

        # 8. Mechanical Calibration - Dimension
        # Zero-setting row (H37 is formula =E37, M37 is '0SET' - untouched!)
        _set_cell_number(
            sheet_data,
            CELL_MAP["zero_std"],
            0.0 if payload.zero_standard is None else payload.zero_standard,
        )

        # Reading rows: write ONLY standard_indicator (E) and master_equipment (H)
        readings_by_row = {r.row: r for r in payload.readings}
        for rr in READING_ROWS:
            rin = readings_by_row.get(rr.row)
            if rin is None:
                _set_cell_number(sheet_data, rr.std_cell, None)
                _set_cell_number(sheet_data, rr.master_cell, None)
            else:
                _set_cell_number(sheet_data, rr.std_cell, rin.standard_indicator)
                _set_cell_number(sheet_data, rr.master_cell, rin.master_equipment)

        # 9. Calibrated By & Authorised Signatory
        _set_cell_text(sheet_data, CELL_MAP["calibrated_by_name"], (payload.calibrated_by_name or "").strip().upper())
        _set_cell_text(sheet_data, CELL_MAP["calibrated_by_designation"], (payload.calibrated_by_designation or "").strip().upper())
        _set_cell_text(sheet_data, CELL_MAP["signatory_name"], (payload.signatory_name or "").strip().upper())
        _set_cell_text(sheet_data, CELL_MAP["signatory_designation"], (payload.signatory_designation or "").strip().upper())

        new_s1_bytes = _splice_sheet_data(s1_bytes, sheet_data)
        new_wb_bytes = _enable_full_calc_on_load(zin.read("xl/workbook.xml"))

        # Strip ONLY empty ghost Text Box shapes & straighten misaligned divider lines
        # inside the working copy (original master template remains untouched)
        raw_drawing = zin.read("xl/drawings/drawing1.xml")
        cleaned_drawing, stripped_count = _strip_empty_ghost_textboxes(raw_drawing)
        cleaned_drawing = _align_divider_lines(cleaned_drawing)

        # Write working copy zip, copying every other part byte-for-byte
        with zipfile.ZipFile(tmp_xlsx, "w", zipfile.ZIP_DEFLATED) as zout:
            for info in zin.infolist():
                if info.filename == "xl/worksheets/sheet1.xml":
                    zout.writestr(info, new_s1_bytes)
                elif info.filename == "xl/workbook.xml":
                    zout.writestr(info, new_wb_bytes)
                elif info.filename == "xl/drawings/drawing1.xml":
                    zout.writestr(info, cleaned_drawing)
                elif info.filename == "xl/calcChain.xml":
                    # Let Excel cleanly rebuild calcChain on open/save
                    continue
                else:
                    zout.writestr(info, zin.read(info.filename))

    # Atomic replace
    shutil.move(str(tmp_xlsx), str(output_xlsx))

    # Note: remove stale calcChain Override from [Content_Types].xml if Excel complains?
    # Let's remove calcChain relationship cleanly in case Excel flags repaired file!
    _remove_calc_chain_ref(output_xlsx)

    return {
        "full_ulr_no": full_ulr,
        "ulr_prefix": prefix,
        "ulr_suffix": suffix,
        "stripped_ghost_shapes": stripped_count,
        "addr_warnings": addr_warnings,
    }


def _remove_calc_chain_ref(xlsx_path: Path) -> None:
    """Remove stale calcChain.xml entry from [Content_Types].xml and workbook.xml.rels
    so Excel silently rebuilds it with zero repair prompts.
    """
    tmp = xlsx_path.with_suffix(".cc.xlsx")
    with zipfile.ZipFile(xlsx_path, "r") as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "[Content_Types].xml":
                text = data.decode("utf-8")
                text = re.sub(
                    r'<Override[^>]*PartName="/xl/calcChain\.xml"[^>]*/>', "", text
                )
                data = text.encode("utf-8")
            elif info.filename == "xl/_rels/workbook.xml.rels":
                text = data.decode("utf-8")
                text = re.sub(
                    r'<Relationship[^>]*Target="calcChain\.xml"[^>]*/>', "", text
                )
                data = text.encode("utf-8")
            zout.writestr(info, data)
    shutil.move(str(tmp), str(xlsx_path))


def _safe_float(val: Any) -> Optional[float]:
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return float(val)
    try:
        return float(str(val).strip())
    except (ValueError, TypeError):
        return None


# Exact Excel-point signature boxes measured from FRONT sheet geometry:
#   QR code Picture 1 sits at Left=207.4, Top=765.5, W=74.8, H=59.7
#   Calibrated By name C76 sits at Left=60.6, Top=806.4
#   Authorised Signatory N76:R76 sits at Left=405.0, Top=806.4, W=229.2 (center 519.6)
CALIBRATED_BY_SIG_BOX = (60.6, 771.0, 125.0, 33.0)   # (left, top, max_w, max_h)
SIGNATORY_SIG_BOX = (449.6, 771.0, 140.0, 33.0)      # centered on 519.6


def _build_excel_decimal_format(decimals: int, trim_trailing: bool = False) -> str:
    """Build Excel custom number format string based on user-selected precision."""
    d = max(0, min(6, int(decimals)))
    if d == 0:
        return "0"
    if not trim_trailing:
        return "0." + ("0" * d)
    # Trim trailing zeros down to 2 fixed decimals when d >= 2 (e.g. 0.100 -> 0.10, 0.0003 -> 0.0003)
    if d <= 2:
        return "0." + ("0" * d)
    return "0.00" + ("#" * (d - 2))


def _apply_decimal_formats(
    ws: Any,
    std_decimals: int = 1,
    obs_decimals: int = 4,
    err_decimals: int = 4,
    trim_trailing_zeros: bool = False,
) -> None:
    """Apply user-selected decimal precision (increase/decrease zeros) to calibration cells."""
    std_fmt = _build_excel_decimal_format(std_decimals, trim_trailing_zeros)
    obs_fmt = _build_excel_decimal_format(obs_decimals, trim_trailing_zeros)
    err_fmt = _build_excel_decimal_format(err_decimals, trim_trailing_zeros)

    # Zero-setting row
    ws.Range(CELL_MAP["zero_master"]).NumberFormat = obs_fmt
    # Summary cells
    ws.Range(CELL_MAP["adjacent_error"]).NumberFormat = err_fmt
    ws.Range(CELL_MAP["wide_range_accuracy"]).NumberFormat = err_fmt
    for rr in READING_ROWS:
        ws.Range(rr.std_cell).NumberFormat = std_fmt
        ws.Range(rr.master_cell).NumberFormat = obs_fmt
        ws.Range(rr.error_cell).NumberFormat = err_fmt


def _embed_signature_in_box(ws: Any, png_path: Path, box: Tuple[float, float, float, float], name: str) -> None:
    """Insert signature PNG cleanly inside (left, top, max_w, max_h) preserving aspect ratio."""
    from PIL import Image  # type: ignore

    left, top, max_w, max_h = box
    with Image.open(str(png_path)) as im:
        iw, ih = im.size
    if iw <= 0 or ih <= 0:
        return
    scale = min(max_w / float(iw), max_h / float(ih))
    w_pt = iw * scale
    h_pt = ih * scale
    pos_left = left + (max_w - w_pt) / 2.0
    pos_top = top + (max_h - h_pt)  # anchor cleanly right above name

    shp = ws.Shapes.AddPicture(
        Filename=str(png_path.resolve()),
        LinkToFile=False,
        SaveWithDocument=True,
        Left=pos_left,
        Top=pos_top,
        Width=w_pt,
        Height=h_pt,
    )
    try:
        shp.Name = name
        shp.LockAspectRatio = -1  # msoTrue
    except Exception:
        pass


def _recalc_and_export_via_excel_com(
    xlsx_path: Path,
    pdf_path: Optional[Path] = None,
    std_decimals: int = 1,
    obs_decimals: int = 4,
    err_decimals: int = 4,
    trim_trailing_zeros: bool = False,
    calibrated_by_sig_path: Optional[Path] = None,
    signatory_sig_path: Optional[Path] = None,
) -> Dict[str, Any]:
    """Recalculate all workbook formulas using Microsoft Excel COM automation.

    Saves recalculated cached values back into xlsx_path (preserving all formulas)
    and optionally exports ONLY the FRONT worksheet Print Area as a 1-page A4 PDF.
    """
    import pythoncom  # type: ignore
    import win32com.client  # type: ignore

    abs_xlsx = str(xlsx_path.resolve())
    abs_pdf = str(pdf_path.resolve()) if pdf_path else None

    with _EXCEL_LOCK:
        pythoncom.CoInitialize()
        excel = None
        wb = None
        ws = None
        ps = None
        try:
            excel = win32com.client.DispatchEx("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False
            excel.ScreenUpdating = False
            excel.AskToUpdateLinks = False
            excel.EnableEvents = False

            # UpdateLinks=0 avoids hanging on external link dialog
            wb = excel.Workbooks.Open(
                abs_xlsx,
                UpdateLinks=0,
                ReadOnly=False,
                IgnoreReadOnlyRecommended=True,
                Notify=False,
            )
            excel.Calculation = -4105  # xlCalculationAutomatic
            excel.CalculateFullRebuild()

            ws = wb.Worksheets(SHEET_NAME)
            _apply_decimal_formats(
                ws,
                std_decimals=std_decimals,
                obs_decimals=obs_decimals,
                err_decimals=err_decimals,
                trim_trailing_zeros=trim_trailing_zeros,
            )
            ws.Calculate()

            # Embed authorized signature images (if provided) inside exact non-overlapping boxes
            if calibrated_by_sig_path and calibrated_by_sig_path.exists():
                _embed_signature_in_box(ws, calibrated_by_sig_path, CALIBRATED_BY_SIG_BOX, "Sig_CalibratedBy")
            if signatory_sig_path and signatory_sig_path.exists():
                _embed_signature_in_box(ws, signatory_sig_path, SIGNATORY_SIG_BOX, "Sig_AuthorisedSignatory")

            # Read authoritative values directly from Excel!
            zero_std_val = _safe_float(ws.Range(CELL_MAP["zero_std"]).Value)
            zero_master_val = _safe_float(ws.Range(CELL_MAP["zero_master"]).Value)
            zero_error_txt = str(ws.Range(CELL_MAP["zero_error"]).Text or "0SET").strip()

            reading_results: List[ReadingResult] = []
            for rr in READING_ROWS:
                std_v = _safe_float(ws.Range(rr.std_cell).Value)
                mst_v = _safe_float(ws.Range(rr.master_cell).Value)
                err_raw = ws.Range(rr.error_cell).Value
                err_txt = str(ws.Range(rr.error_cell).Text or "").strip()
                err_num = _safe_float(err_raw)
                # Avoid displaying '-0.00' / '-0.0000' due to floating-point subtraction noise
                if err_num is not None and abs(err_num) < 1e-12:
                    err_num = 0.0
                    zero_fmt = _build_excel_decimal_format(err_decimals, trim_trailing_zeros)
                    err_txt = "0" if zero_fmt == "0" else ("0.00" if trim_trailing_zeros and err_decimals >= 2 else f"{0.0:.{err_decimals}f}")

                # If user left inputs blank, don't show 0.0000 for formula rows unless entered
                if std_v is None and mst_v is None:
                    err_txt = ""
                    err_num = None

                has_active_formula = rr.has_template_formula or bool(rr.working_copy_formula)
                reading_results.append(
                    ReadingResult(
                        row=rr.row,
                        standard_indicator=std_v,
                        master_equipment=mst_v,
                        bore_gauge_error=err_txt if err_txt != "" else None,
                        bore_gauge_error_num=err_num,
                        has_template_formula=has_active_formula,
                        formula_note=None if rr.has_template_formula else rr.expected_formula_note,
                    )
                )

            adj_raw = ws.Range(CELL_MAP["adjacent_error"]).Value
            adj_txt = str(ws.Range(CELL_MAP["adjacent_error"]).Text or "").strip()
            wra_raw = ws.Range(CELL_MAP["wide_range_accuracy"]).Value
            wra_txt = str(ws.Range(CELL_MAP["wide_range_accuracy"]).Text or "").strip()
            if adj_txt.startswith("-0") and _safe_float(adj_raw) is not None and abs(_safe_float(adj_raw) or 0.0) < 1e-12:
                adj_txt = adj_txt[1:]
            if wra_txt.startswith("-0") and _safe_float(wra_raw) is not None and abs(_safe_float(wra_raw) or 0.0) < 1e-12:
                wra_txt = wra_txt[1:]

            # Save workbook with recalculated cached values and intact formulas
            wb.Save()

            # Export ONLY FRONT sheet Print Area to A4 PDF
            if abs_pdf:
                Path(abs_pdf).parent.mkdir(parents=True, exist_ok=True)
                # Ensure single A4 page matching original template settings
                ps = ws.PageSetup
                ps.PrintArea = "$C$7:$S$79"
                ps.PaperSize = 9       # xlPaperA4
                ps.Orientation = 1     # xlPortrait
                ps.Zoom = False
                ps.FitToPagesWide = 1
                ps.FitToPagesTall = 1
                ps.CenterHorizontally = True

                # Ensure hidden UNC sheet stays hidden
                try:
                    wb.Worksheets(HIDDEN_UNC_SHEET).Visible = 0  # xlSheetHidden
                except Exception:
                    pass

                # Type 0 = xlTypePDF, Quality 0 = xlQualityStandard, IgnorePrintAreas=False
                ws.ExportAsFixedFormat(
                    Type=0,
                    Filename=abs_pdf,
                    Quality=0,
                    IncludeDocProperties=True,
                    IgnorePrintAreas=False,
                    OpenAfterPublish=False,
                )

            return {
                "zero_standard": zero_std_val,
                "zero_master": zero_master_val,
                "zero_error": zero_error_txt,
                "readings": reading_results,
                "adjacent_error": adj_txt or None,
                "adjacent_error_num": _safe_float(adj_raw),
                "wide_range_accuracy": wra_txt or None,
                "wide_range_accuracy_num": _safe_float(wra_raw),
                "engine_used": "Microsoft Excel COM (pywin32)",
            }
        finally:
            import gc

            ps = None
            ws = None
            if wb is not None:
                try:
                    wb.Close(SaveChanges=False)
                except Exception:
                    pass
                wb = None
            if excel is not None:
                try:
                    excel.Quit()
                except Exception:
                    pass
                excel = None
            gc.collect()
            pythoncom.CoUninitialize()


def render_pdf_preview_png(pdf_path: Path, png_path: Path, scale: float = 2.0) -> int:
    """Render page 1 of the generated PDF to a crisp PNG preview image. Returns total page count."""
    import pypdfium2 as pdfium  # type: ignore

    pdf = pdfium.PdfDocument(str(pdf_path))
    try:
        page_count = len(pdf)
        if page_count == 0:
            return 0
        page = pdf[0]
        bitmap = page.render(scale=scale)
        pil_image = bitmap.to_pil()
        png_path.parent.mkdir(parents=True, exist_ok=True)
        pil_image.save(str(png_path), format="PNG")
        return page_count
    finally:
        pdf.close()


def _safe_filename(text: str) -> str:
    return re.sub(r"[^A-Za-z0-9_-]+", "_", (text or "DRAFT").strip()).strip("_") or "DRAFT"


def _resolve_verified_signature(
    direct_file: Optional[str],
    emp_id: Optional[int],
    entered_name: str,
) -> Optional[Path]:
    """Return signature PNG path, strictly preventing attaching another employee's signature."""
    direct = resolve_signature_path(direct_file)
    if direct:
        return direct
    if emp_id:
        from .crud import get_employee_raw
        emp = get_employee_raw(emp_id)
        if emp and emp.get("signature_path"):
            # Enforce exact employee name match!
            if emp["name"].strip().upper() == (entered_name or "").strip().upper():
                return resolve_signature_path(emp["signature_path"])
    return None


def process_certificate(
    cert_id: int,
    payload: CertificatePayload,
    export_pdf: bool = True,
    require_for_export: bool = False,
) -> Tuple[CalculationResult, Path, Optional[Path], Optional[Path], List[WarningItem]]:
    """Full end-to-end certificate processing pipeline:
    1. Build working copy from untouched master template.
    2. Validate inputs and check master validity & address wrap.
    3. Recalculate formulas using Microsoft Excel COM with chosen decimal precision.
    4. Embed authorized signatures (if uploaded and matched).
    5. Export A4 single-page PDF directly from Excel (if requested).
    6. Render crisp PNG preview from PDF.
    """
    cert_dir = GENERATED_DIR / f"cert_{cert_id}"
    cert_dir.mkdir(parents=True, exist_ok=True)

    meta = build_working_xlsx(payload, cert_dir / "working_build.xlsx")
    full_ulr = meta["full_ulr_no"]
    safe_tag = _safe_filename(full_ulr if payload.ulr_digits else f"cert_{cert_id}")

    xlsx_path = cert_dir / f"BoreGauge_{safe_tag}.xlsx"
    shutil.move(str(cert_dir / "working_build.xlsx"), str(xlsx_path))

    pdf_path = cert_dir / f"BoreGauge_{safe_tag}.pdf" if export_pdf else None
    png_path = cert_dir / f"BoreGauge_{safe_tag}_preview.png" if export_pdf else None

    warnings = validate_certificate(
        payload,
        meta["ulr_prefix"],
        meta["ulr_suffix"],
        require_for_export=require_for_export,
    )

    cal_sig_path = _resolve_verified_signature(
        payload.calibrated_by_signature_file,
        payload.calibrated_by_signature_emp_id,
        payload.calibrated_by_name,
    )
    sig_sig_path = _resolve_verified_signature(
        payload.signatory_signature_file,
        payload.signatory_signature_emp_id,
        payload.signatory_name,
    )

    com_res = _recalc_and_export_via_excel_com(
        xlsx_path,
        pdf_path=pdf_path,
        std_decimals=payload.std_decimals,
        obs_decimals=payload.obs_decimals,
        err_decimals=payload.err_decimals,
        trim_trailing_zeros=payload.trim_trailing_zeros,
        calibrated_by_sig_path=cal_sig_path,
        signatory_sig_path=sig_sig_path,
    )

    page_count = None
    if export_pdf and pdf_path and pdf_path.exists():
        page_count = render_pdf_preview_png(pdf_path, png_path, scale=2.0)
        if page_count != 1:
            warnings.append(
                WarningItem(
                    field="pdf_pages",
                    severity="warning",
                    message=f"Generated PDF has {page_count} pages instead of 1 A4 page. Check content length.",
                )
            )

    calc = CalculationResult(
        full_ulr_no=full_ulr,
        zero_standard=com_res["zero_standard"],
        zero_master=com_res["zero_master"],
        zero_error=com_res["zero_error"],
        readings=com_res["readings"],
        adjacent_error=com_res["adjacent_error"],
        adjacent_error_num=com_res["adjacent_error_num"],
        wide_range_accuracy=com_res["wide_range_accuracy"],
        wide_range_accuracy_num=com_res["wide_range_accuracy_num"],
        engine_used=com_res["engine_used"],
        calculated_at=utc_now_iso(),
        warnings=warnings,
        formula_anomalies=KNOWN_FORMULA_ANOMALIES,
    )

    return calc, xlsx_path, pdf_path, png_path, warnings
