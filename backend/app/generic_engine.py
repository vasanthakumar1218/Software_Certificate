"""Generic multi-template Excel engine for Accurate India Instruments certificates.

Handles External Micrometer with SS, Engineer Square, Air Gauge Unit, Bench Center,
Bevel Protractor, and any future declarative template added to templates_registry.py.
Reuses the exact same lossless ZIP patching, ghost-shape cleanup, Excel COM
recalculation, flexible decimal formatting, signature embedding, single-page A4 PDF
export, and pypdfium2 preview rendering as the Bore Gauge engine.
"""
from __future__ import annotations

import gc
import re
import shutil
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from .config import GENERATED_DIR
from .database import utc_now_iso
from .excel_engine import (
    MAIN_NS,
    _EXCEL_LOCK,
    _build_excel_decimal_format,
    _clear_cell_if_not_formula,
    _embed_signature_in_box,
    _enable_full_calc_on_load,
    _get_cell_raw_value,
    _load_shared_strings_from_zip,
    _remove_calc_chain_ref,
    _resolve_verified_signature,
    _safe_filename,
    _safe_float,
    _set_cell_formula,
    _set_cell_number,
    _set_cell_text,
    _splice_sheet_data,
    _strip_empty_ghost_textboxes,
    file_sha256,
    render_pdf_preview_png,
)
from .models import CalculationResult, CertificatePayload, WarningItem
from .templates_registry import FieldSpec, TemplateSpec, get_template
from .validators import (
    build_full_ulr,
    format_cert_date,
    optional_value,
    parse_any_date,
    split_ulr_template,
    validate_ulr_digits,
    wrap_customer_block,
)


def inspect_generic_template(template_id: str) -> Dict[str, Any]:
    """Read-only metadata inspection of any registered Excel template."""
    spec = get_template(template_id)
    if not spec.path.exists():
        raise FileNotFoundError(f"Template not found: {spec.path}")

    with zipfile.ZipFile(spec.path, "r") as z:
        sst = _load_shared_strings_from_zip(z)
        s1_root = ET.fromstring(z.read("xl/worksheets/sheet1.xml"))
        ulr_raw, _ = _get_cell_raw_value(s1_root, sst, spec.ulr_cell)
        # Strip inline prefix if present (e.g. "ULR No. : CC287826000026462F" or ":  CC2878...")
        clean_ulr = (ulr_raw or "").strip()
        if ":" in clean_ulr:
            clean_ulr = clean_ulr.split(":", 1)[1].strip()
        prefix, sample_digits, suffix = split_ulr_template(clean_ulr)

        masters = []
        for mr in spec.masters:
            inst_v, _ = _get_cell_raw_value(s1_root, sst, mr.instrument_cell)
            make_v, _ = _get_cell_raw_value(s1_root, sst, mr.make_cell)
            id_v, _ = _get_cell_raw_value(s1_root, sst, mr.id_no_cell)
            tr_v, _ = _get_cell_raw_value(s1_root, sst, mr.traceability_cell)
            val_v, _ = _get_cell_raw_value(s1_root, sst, mr.validity_cell)
            # Normalize validity date to ISO YYYY-MM-DD for HTML date input
            vd = parse_any_date((val_v or "").strip())
            masters.append(
                {
                    "slot": mr.slot,
                    "instruments_used": (inst_v or "").strip(),
                    "make": (make_v or "").strip(),
                    "id_no": (id_v or "").strip(),
                    "traceability_no": (tr_v or "").strip(),
                    "validity_date": vd.isoformat() if vd else (val_v or "").strip(),
                }
            )

    def _ser_field(f: FieldSpec) -> Dict[str, Any]:
        return {
            "key": f.key,
            "label": f.label,
            "cell": f.cell,
            "kind": f.kind,
            "optional": f.optional,
            "default": f.default,
            "placeholder": f.placeholder,
            "section": f.section,
        }

    table_dict = None
    if spec.table:
        table_dict = {
            "title": spec.table.title,
            "unit_label": spec.table.unit_label,
            "columns": [
                {
                    "key": c.key,
                    "label": c.label,
                    "col": c.col,
                    "kind": c.kind,
                    "role": c.role,
                    "placeholder": c.placeholder,
                }
                for c in spec.table.columns
            ],
            "zero_row": spec.table.zero_row,
            "zero_defaults": spec.table.zero_defaults,
            "rows": spec.table.rows,
            "row_labels": {str(k): v for k, v in spec.table.row_labels.items()},
            "summary_cells": spec.table.summary_cells,
            "extra_note": spec.table.extra_note,
        }

    return {
        "id": spec.id,
        "name": spec.name,
        "short_name": spec.short_name,
        "category": spec.category,
        "filename": spec.filename,
        "sheet_name": spec.sheet_name,
        "print_area": spec.print_area,
        "default_description": spec.default_description,
        "sha256": file_sha256(spec.path),
        "ulr_template": {
            "raw": clean_ulr,
            "prefix": prefix,
            "sample_digits": sample_digits,
            "suffix": suffix,
        },
        "has_condition": bool(spec.condition_cell),
        "has_location": bool(spec.location_cell),
        "supports_decimals": spec.supports_decimals,
        "default_std_decimals": spec.default_std_decimals,
        "default_obs_decimals": spec.default_obs_decimals,
        "default_err_decimals": spec.default_err_decimals,
        "instrument_fields": [_ser_field(f) for f in spec.instrument_fields],
        "extra_fields": [_ser_field(f) for f in spec.extra_fields],
        "masters": masters,
        "table": table_dict,
    }


def _extract_field_val(payload: CertificatePayload, key: str) -> str:
    # Support standard top-level fields first, then payload.extra_values
    standard_map = {
        "instrument_range": payload.instrument_range,
        "serial_number": payload.serial_number,
        "make": payload.make,
        "identification_no": payload.identification_no,
    }
    if key in standard_map:
        return (standard_map[key] or "").strip()
    raw = (payload.extra_values or {}).get(key, "")
    return "" if raw is None else str(raw).strip()


def _safe_set_text(sheet_data: ET.Element, cell_ref: str, value: str) -> None:
    """Write text only if cell_ref is non-empty and does NOT contain a live Excel formula."""
    if not cell_ref:
        return
    existing = sheet_data.find(f".//{{{MAIN_NS}}}c[@r='{cell_ref}']")
    if existing is not None and existing.find(f"{{{MAIN_NS}}}f") is not None:
        return
    _set_cell_text(sheet_data, cell_ref, value)


def _safe_set_number(sheet_data: ET.Element, cell_ref: str, value: Optional[float]) -> None:
    """Write number only if cell_ref is non-empty and does NOT contain a live Excel formula."""
    if not cell_ref:
        return
    existing = sheet_data.find(f".//{{{MAIN_NS}}}c[@r='{cell_ref}']")
    if existing is not None and existing.find(f"{{{MAIN_NS}}}f") is not None:
        return
    _set_cell_number(sheet_data, cell_ref, value)


def _normalize_thermal_hf_vml(vml_bytes: bytes) -> bytes:
    """Scale ET/Thermal v5/v6 VML header/footer (595.28pt) to match Bore Gauge v4
    width (562.8pt) so the footer text is never clipped at the page edges and the
    header clears the top certificate border cleanly. Keeps exact aspect ratio.
    """
    text = vml_bytes.decode("utf-8", errors="replace")
    text = text.replace("width:595.28pt;height:768.1pt", "width:562.8pt;height:726.2pt")
    text = text.replace("width:595.28pt;height:56.65pt", "width:562.8pt;height:53.6pt")
    return text.encode("utf-8")


def build_generic_working_xlsx(
    spec: TemplateSpec,
    payload: CertificatePayload,
    output_xlsx: Path,
) -> Dict[str, Any]:
    """Populate a separate working copy of any registered template without modifying the original."""
    if not spec.path.exists():
        raise FileNotFoundError(f"Template not found: {spec.path}")

    output_xlsx.parent.mkdir(parents=True, exist_ok=True)
    tmp_xlsx = output_xlsx.with_suffix(".tmp.xlsx")

    with zipfile.ZipFile(spec.path, "r") as zin:
        sst = _load_shared_strings_from_zip(zin)
        s1_bytes = zin.read("xl/worksheets/sheet1.xml")
        s1_root = ET.fromstring(s1_bytes)
        ulr_raw, _ = _get_cell_raw_value(s1_root, sst, spec.ulr_cell)
        clean_ulr = (ulr_raw or "").strip()
        if ":" in clean_ulr:
            clean_ulr = clean_ulr.split(":", 1)[1].strip()
        prefix, _, suffix = split_ulr_template(clean_ulr)
        full_ulr = build_full_ulr(prefix, payload.ulr_digits, suffix)

        sheet_data = s1_root.find(f"{{{MAIN_NS}}}sheetData")
        if sheet_data is None:
            raise RuntimeError(f"Template {spec.filename} sheet1.xml missing <sheetData>.")

        # 1. Clear uncertainty display cells (keep row height & allocated space intact!)
        for uref in spec.uncertainty_clear_cells:
            _clear_cell_if_not_formula(sheet_data, uref)
        for cref in spec.clear_extra_cells:
            _clear_cell_if_not_formula(sheet_data, cref)

        # 2. Certificate Info (preserving any inline prefix inside same merged cell!)
        _set_cell_text(
            sheet_data,
            spec.ulr_cell,
            f"{spec.ulr_prefix_inline}{full_ulr}" if payload.ulr_digits else "",
        )
        if spec.cal_date_cell:
            d = format_cert_date(payload.date_of_calibration)
            _set_cell_text(sheet_data, spec.cal_date_cell, f"{spec.cal_date_prefix}{d}" if d else "")
        if spec.due_date_cell:
            d = format_cert_date(payload.next_calibration_due)
            _set_cell_text(sheet_data, spec.due_date_cell, f"{spec.due_date_prefix}{d}" if d else "")
        if spec.issued_date_cell:
            d = format_cert_date(payload.issued_date)
            _set_cell_text(sheet_data, spec.issued_date_cell, f"{spec.issued_date_prefix}{d}" if d else "")

        # 3. Customer Name & Address (4 fixed rows, no inserted rows)
        addr_lines, addr_warnings = wrap_customer_block(payload.customer_name, payload.customer_address)
        if len(spec.customer_cells) == 1:
            # Vertically merged customer block (e.g. Air Gauge D23, Bench Center C13)
            non_empty = [ln for ln in addr_lines if ln]
            _set_cell_text(sheet_data, spec.customer_cells[0], "\n".join(non_empty))
        else:
            for cell_ref, line in zip(spec.customer_cells, addr_lines):
                _set_cell_text(sheet_data, cell_ref, line)

        # 4. Reference / Receipt / Condition / Location (formula-safe!)
        if spec.dc_no_cell:
            dc_val = optional_value(payload.dc_number)
            _safe_set_text(sheet_data, spec.dc_no_cell, f"{spec.dc_no_prefix}{dc_val}")
        if spec.dc_date_cell:
            _safe_set_text(sheet_data, spec.dc_date_cell, format_cert_date(payload.dc_date, default_if_empty="-"))
        if spec.receipt_date_cell:
            _safe_set_text(sheet_data, spec.receipt_date_cell, format_cert_date(payload.date_of_receipt))
        if spec.srf_cell:
            _safe_set_text(sheet_data, spec.srf_cell, (payload.srf_certificate_no or "").strip())
        if spec.condition_cell:
            _safe_set_text(sheet_data, spec.condition_cell, (payload.condition_of_item or "").strip())
        if spec.location_cell:
            loc = (payload.location or _extract_field_val(payload, "location")).strip()
            if loc:
                _safe_set_text(sheet_data, spec.location_cell, f"{spec.location_prefix}{loc}")

        # 5. Instrument & extra fields (formula-safe!)
        for fspec in spec.instrument_fields + spec.extra_fields:
            raw_v = _extract_field_val(payload, fspec.key)
            if fspec.kind == "number":
                num_v = _safe_float(raw_v)
                _safe_set_number(sheet_data, fspec.cell, num_v)
            else:
                val_to_write = optional_value(raw_v) if fspec.optional else raw_v
                _safe_set_text(sheet_data, fspec.cell, f"{fspec.prefix}{val_to_write}" if val_to_write else "")

        # 6. Master equipment editable fields ONLY
        master_by_slot = {m.slot: m for m in payload.masters}
        for mr in spec.masters:
            m_in = master_by_slot.get(mr.slot)
            if m_in is not None:
                _set_cell_text(sheet_data, mr.traceability_cell, (m_in.traceability_no or "").replace("\r\n", "\n").strip())
                _set_cell_text(sheet_data, mr.validity_cell, format_cert_date(m_in.validity_date, default_if_empty=""))

        # 7. Table readings (preserving formula cells!)
        if spec.table:
            t_spec = spec.table
            # Ensure live formulas on working copy (e.g. G43:G52 = E-C on Ext Mic)
            for fc in t_spec.formula_cells:
                _set_cell_formula(sheet_data, fc["cell"], fc["formula"])

            # Zero row (if present, e.g. Ext Mic row 42)
            if t_spec.zero_row is not None:
                z_vals = payload.zero_values or {}
                for col_spec in t_spec.columns:
                    cref = f"{col_spec.col}{t_spec.zero_row}"
                    if col_spec.kind == "formula":
                        continue  # preserve '0SET'
                    zv = z_vals.get(col_spec.key, t_spec.zero_defaults.get(col_spec.key))
                    if col_spec.kind == "number":
                        _set_cell_number(sheet_data, cref, _safe_float(zv))
                    else:
                        _set_cell_text(sheet_data, cref, "" if zv is None else str(zv))

            rows_map = {str(r.get("row")): r for r in (payload.generic_rows or [])}
            for rn in t_spec.rows:
                rdata = rows_map.get(str(rn), {})
                for col_spec in t_spec.columns:
                    if col_spec.kind == "formula":
                        continue  # NEVER overwrite formula cell!
                    cref = f"{col_spec.col}{rn}"
                    # Extra safety for auto-mapped templates: never overwrite any live formula cell
                    existing_c = sheet_data.find(f".//{{{MAIN_NS}}}c[@r='{cref}']")
                    if existing_c is not None and existing_c.find(f"{{{MAIN_NS}}}f") is not None:
                        continue
                    raw_val = rdata.get(col_spec.key)
                    if col_spec.kind == "number":
                        _set_cell_number(sheet_data, cref, _safe_float(raw_val))
                    else:
                        _set_cell_text(sheet_data, cref, "" if raw_val is None else str(raw_val))

        # 8. Calibrated By & Authorised Signatory (formula-safe!)
        _safe_set_text(sheet_data, spec.cal_by_name_cell, (payload.calibrated_by_name or "").strip().upper())
        _safe_set_text(sheet_data, spec.cal_by_desig_cell, (payload.calibrated_by_designation or "").strip().upper())
        _safe_set_text(sheet_data, spec.sig_name_cell, (payload.signatory_name or "").strip().upper())
        _safe_set_text(sheet_data, spec.sig_desig_cell, (payload.signatory_designation or "").strip().upper())

        new_s1_bytes = _splice_sheet_data(s1_bytes, sheet_data)
        new_wb_bytes = _enable_full_calc_on_load(zin.read("xl/workbook.xml"))

        with zipfile.ZipFile(tmp_xlsx, "w", zipfile.ZIP_DEFLATED) as zout:
            for info in zin.infolist():
                if info.filename == "xl/worksheets/sheet1.xml":
                    zout.writestr(info, new_s1_bytes)
                elif info.filename == "xl/workbook.xml":
                    zout.writestr(info, new_wb_bytes)
                elif info.filename == "xl/drawings/drawing1.xml":
                    cleaned, _ = _strip_empty_ghost_textboxes(zin.read(info.filename))
                    zout.writestr(info, cleaned)
                elif info.filename.startswith("xl/drawings/vmlDrawingHF") and info.filename.endswith(".vml") and spec.id.startswith("et_"):
                    zout.writestr(info, _normalize_thermal_hf_vml(zin.read(info.filename)))
                elif info.filename == "xl/calcChain.xml":
                    continue
                else:
                    zout.writestr(info, zin.read(info.filename))

    shutil.move(str(tmp_xlsx), str(output_xlsx))
    _remove_calc_chain_ref(output_xlsx)

    return {
        "full_ulr_no": full_ulr,
        "ulr_prefix": prefix,
        "ulr_suffix": suffix,
        "addr_warnings": addr_warnings,
    }


def _recalc_generic_via_excel_com(
    spec: TemplateSpec,
    xlsx_path: Path,
    pdf_path: Optional[Path],
    payload: CertificatePayload,
    cal_sig_path: Optional[Path],
    auth_sig_path: Optional[Path],
) -> Dict[str, Any]:
    import pythoncom  # type: ignore
    import win32com.client  # type: ignore

    abs_xlsx = str(xlsx_path.resolve())
    abs_pdf = str(pdf_path.resolve()) if pdf_path else None

    with _EXCEL_LOCK:
        pythoncom.CoInitialize()
        excel = wb = ws = ps = None
        try:
            excel = win32com.client.DispatchEx("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False
            excel.ScreenUpdating = False
            excel.AskToUpdateLinks = False
            excel.EnableEvents = False

            wb = excel.Workbooks.Open(abs_xlsx, UpdateLinks=0, ReadOnly=False, IgnoreReadOnlyRecommended=True)
            excel.Calculation = -4105
            excel.CalculateFullRebuild()

            try:
                ws = wb.Worksheets(spec.sheet_name)
            except Exception:
                # Some legacy workbooks have slightly differing whitespace/case in tab names
                target_norm = re.sub(r"\s+", " ", spec.sheet_name).strip().lower()
                ws = None
                for sh in wb.Worksheets:
                    if re.sub(r"\s+", " ", sh.Name).strip().lower() == target_norm:
                        ws = sh
                        break
                if ws is None:
                    ws = wb.Worksheets(1)

            # Align single merged customer block cleanly to top-left with wrapping
            if len(spec.customer_cells) == 1:
                cc = ws.Range(spec.customer_cells[0])
                cc.WrapText = True
                cc.VerticalAlignment = -4160  # xlTop

            # Apply flexible decimal precision formats if this template uses numeric columns
            if spec.supports_decimals and spec.table:
                std_fmt = _build_excel_decimal_format(payload.std_decimals, payload.trim_trailing_zeros)
                obs_fmt = _build_excel_decimal_format(payload.obs_decimals, payload.trim_trailing_zeros)
                err_fmt = _build_excel_decimal_format(payload.err_decimals, payload.trim_trailing_zeros)
                role_fmt = {"std": std_fmt, "obs": obs_fmt, "err": err_fmt}
                target_rows = list(spec.table.rows)
                if spec.table.zero_row is not None:
                    target_rows.append(spec.table.zero_row)
                for col_spec in spec.table.columns:
                    if col_spec.role in role_fmt:
                        for rn in target_rows:
                            if rn == spec.table.zero_row and col_spec.kind == "formula":
                                continue
                            ws.Range(f"{col_spec.col}{rn}").NumberFormat = role_fmt[col_spec.role]

            ws.Calculate()

            # Read back authoritative Excel values
            table_results: List[Dict[str, Any]] = []
            summary_results: Dict[str, str] = {}
            if spec.table:
                for rn in spec.table.rows:
                    row_out: Dict[str, Any] = {"row": rn}
                    for col_spec in spec.table.columns:
                        rng = ws.Range(f"{col_spec.col}{rn}")
                        txt = str(rng.Text or "").strip()
                        val = _safe_float(rng.Value)
                        if col_spec.role == "err" and val is not None and abs(val) < 1e-12:
                            txt = txt.lstrip("-")
                        row_out[col_spec.key] = txt
                    table_results.append(row_out)

                for sc in spec.table.summary_cells:
                    summary_results[sc["cell"]] = str(ws.Range(sc["cell"]).Text or "").strip()

            # Embed verified signature images (compute box live for auto-mapped templates)
            cal_box = spec.cal_sig_box
            auth_box = spec.auth_sig_box
            if spec.auto_sig_boxes:
                qr_left = None
                try:
                    for shp in ws.Shapes:
                        if "Picture" in shp.Name and shp.Top > 400:
                            if qr_left is None or shp.Left < qr_left:
                                qr_left = float(shp.Left)
                except Exception:
                    pass
                if spec.cal_by_name_cell:
                    rc = ws.Range(spec.cal_by_name_cell)
                    max_w = min(130.0, (qr_left - float(rc.Left) - 8.0)) if qr_left and qr_left > float(rc.Left) + 40 else 125.0
                    cal_box = (float(rc.Left), float(rc.Top) - 35.0, max_w, 33.0)
                if spec.sig_name_cell:
                    rs = ws.Range(spec.sig_name_cell)
                    auth_box = (float(rs.Left), float(rs.Top) - 35.0, 135.0, 33.0)

            if cal_sig_path and cal_sig_path.exists():
                _embed_signature_in_box(ws, cal_sig_path, cal_box, "Sig_CalibratedBy")
            if auth_sig_path and auth_sig_path.exists():
                _embed_signature_in_box(ws, auth_sig_path, auth_box, "Sig_AuthorisedSignatory")

            wb.Save()

            if abs_pdf:
                Path(abs_pdf).parent.mkdir(parents=True, exist_ok=True)
                ps = ws.PageSetup
                if spec.print_area:
                    ps.PrintArea = spec.print_area
                ps.PaperSize = 9       # xlPaperA4
                ps.Orientation = 1     # xlPortrait
                ps.Zoom = False
                ps.FitToPagesWide = 1
                ps.FitToPagesTall = 1
                ps.CenterHorizontally = True
                if spec.id.startswith("et_") and ("thermo" in spec.id or "temp" in spec.id):
                    # Align header/footer breathing room to match Bore Gauge & Pressure Gauge
                    ps.TopMargin = excel.InchesToPoints(1.60)
                    ps.BottomMargin = excel.InchesToPoints(0.92)
                    ps.LeftMargin = excel.InchesToPoints(0.45)
                    ps.RightMargin = excel.InchesToPoints(0.40)
                    ps.HeaderMargin = excel.InchesToPoints(0.08)
                    ps.FooterMargin = excel.InchesToPoints(0.08)
                    # Prevent narrow-cell clipping on "QUALITY MANAGER" / "CALIBRATION ENGINEER"
                    for cref in (spec.cal_by_desig_cell, spec.sig_desig_cell):
                        if cref:
                            try:
                                ws.Range(cref).ShrinkToFit = True
                            except Exception:
                                pass
                for hname in spec.hidden_sheets:
                    try:
                        wb.Worksheets(hname).Visible = 0
                    except Exception:
                        pass
                ws.ExportAsFixedFormat(
                    Type=0,
                    Filename=abs_pdf,
                    Quality=0,
                    IncludeDocProperties=True,
                    IgnorePrintAreas=False,
                    OpenAfterPublish=False,
                )

            return {
                "generic_results": table_results,
                "summary_results": summary_results,
                "engine_used": "Microsoft Excel COM (pywin32)",
            }
        finally:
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


def process_generic_certificate(
    template_id: str,
    cert_id: int,
    payload: CertificatePayload,
    export_pdf: bool = True,
) -> Tuple[CalculationResult, Path, Optional[Path], Optional[Path], List[WarningItem]]:
    spec = get_template(template_id)
    cert_dir = GENERATED_DIR / f"cert_{cert_id}"
    cert_dir.mkdir(parents=True, exist_ok=True)

    meta = build_generic_working_xlsx(spec, payload, cert_dir / "working_build.xlsx")
    full_ulr = meta["full_ulr_no"]
    safe_tag = _safe_filename(full_ulr if payload.ulr_digits else f"{template_id}_{cert_id}")

    xlsx_path = cert_dir / f"{_safe_filename(spec.short_name)}_{safe_tag}.xlsx"
    shutil.move(str(cert_dir / "working_build.xlsx"), str(xlsx_path))
    pdf_path = cert_dir / f"{_safe_filename(spec.short_name)}_{safe_tag}.pdf" if export_pdf else None
    png_path = cert_dir / f"{_safe_filename(spec.short_name)}_{safe_tag}_preview.png" if export_pdf else None

    warnings: List[WarningItem] = list(meta["addr_warnings"])
    u_err = validate_ulr_digits(payload.ulr_digits)
    if u_err:
        if not payload.ulr_digits:
            u_err.severity = "warning"
        warnings.append(u_err)

    cal_d = parse_any_date(payload.date_of_calibration)
    for m in payload.masters:
        vd = parse_any_date(m.validity_date)
        if vd and cal_d and vd < cal_d:
            warnings.append(
                WarningItem(
                    field=f"master_{m.slot}_validity",
                    severity="warning",
                    message=f"{m.instruments_used or f'Master #{m.slot}'} validity does not cover calibration date.",
                )
            )

    cal_sig_path = _resolve_verified_signature(
        payload.calibrated_by_signature_file,
        payload.calibrated_by_signature_emp_id,
        payload.calibrated_by_name,
    )
    auth_sig_path = _resolve_verified_signature(
        payload.signatory_signature_file,
        payload.signatory_signature_emp_id,
        payload.signatory_name,
    )

    com_res = _recalc_generic_via_excel_com(
        spec=spec,
        xlsx_path=xlsx_path,
        pdf_path=pdf_path,
        payload=payload,
        cal_sig_path=cal_sig_path,
        auth_sig_path=auth_sig_path,
    )

    if export_pdf and pdf_path and pdf_path.exists():
        pages = render_pdf_preview_png(pdf_path, png_path, scale=2.0)
        if pages != 1:
            warnings.append(
                WarningItem(
                    field="pdf_pages",
                    severity="warning",
                    message=f"Generated PDF has {pages} pages instead of 1 A4 page.",
                )
            )

    calc = CalculationResult(
        full_ulr_no=full_ulr,
        zero_error="0SET",
        engine_used=com_res["engine_used"],
        calculated_at=utc_now_iso(),
        warnings=warnings,
        generic_results=com_res["generic_results"],
        summary_results=com_res["summary_results"],
    )
    return calc, xlsx_path, pdf_path, png_path, warnings
