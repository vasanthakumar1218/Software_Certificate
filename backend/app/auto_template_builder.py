"""Builds backend/data/auto_templates.json from Accurate India Instruments master folder.

Reads all Excel templates from COATING THICKNESS GAUGE.xlsx (#7) through
EXT MIC WITH SS 75-100 mm - 0.01mm.xlsx (#43) STRICTLY READ-ONLY.
Never modifies or moves any original workbook.
"""
from __future__ import annotations

import hashlib
import json
import os
import re
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

MASTER_NABL_DIR = Path(
    r"d:\downlods v\ACCURATE INDIA INSTRUMENTS - FINAL PRINT READY NABL CERTIFICATES (2)"
    r"\ACCURATE INDIA INSTRUMENTS - FINAL PRINT READY NABL CERTIFICATES"
)
OUT_JSON = Path(__file__).resolve().parent.parent / "data" / "auto_templates.json"
NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}


def norm(s: str) -> str:
    return re.sub(r"\s+", " ", (s or "")).strip()


def col_to_idx(col: str) -> int:
    n = 0
    for ch in col:
        n = n * 26 + (ord(ch) - 64)
    return n


def idx_to_col(n: int) -> str:
    s = ""
    while n > 0:
        n, rem = divmod(n - 1, 26)
        s = chr(65 + rem) + s
    return s


def split_ref(ref: str) -> Tuple[str, int]:
    m = re.fullmatch(r"([A-Z]+)(\d+)", ref)
    return m.group(1), int(m.group(2))


def load_sst(z: zipfile.ZipFile) -> List[str]:
    if "xl/sharedStrings.xml" not in z.namelist():
        return []
    root = ET.fromstring(z.read("xl/sharedStrings.xml"))
    return ["".join(t.text or "" for t in si.findall(".//m:t", NS)) for si in root.findall("m:si", NS)]


def categorize(name: str, rel_folder: str = "") -> str:
    rf = rel_folder.upper()
    u = name.upper()
    if "UPDATED AS ON" in rf:
        if "PRESSURE" in rf or "PRESSURE" in u or "VACCUM" in u or "VACUUM" in u:
            return "Dec 2026 - Pressure"
        if "GRANIT" in rf or "GRAINET" in rf or "GSP" in u:
            return "Dec 2026 - Granite"
        return "Dec 2026 - Updated"
    if "ET&" in rf or "ET &" in rf or "THERMAL" in rf:
        if "PRESSURE" in u:
            return "Pressure Gauge"
        return "ET & Thermal"
    if "GRANITE" in rf:
        return "Granite Surface Plate"
    if "DIG MIC" in u or "EXT MIC" in u or "DEPTH MIC" in u or "INTERNAL MIC" in u or "THREE POINT MIC" in u:
        return "Micrometers"
    if "DVC" in u or "DHG" in u or "VERNIER" in u or "TAPPER SCALE" in u:
        return "Vernier / Height"
    if "DIAL" in u or "DIGIMATIC" in u or "INDICATOR" in u or "ELECTRONIC PROBE" in u or "LEVER DIAL" in u or "PLUNGER DIAL" in u:
        return "Dial / Indicator"
    if "THICKNESS" in u:
        return "Thickness"
    if "TORQUE" in u:
        return "Torque Wrench"
    if "THREAD" in u or "WEAR CHECK" in u:
        return "Thread Gauges"
    if "PLUG" in u or "RING" in u or "SNAP" in u or "PIN" in u:
        return "Plug / Ring / Snap"
    if "SURFACE PLATE" in u or "V-BLOCK" in u or "SPRIT" in u:
        return "Surface / V-Block"
    return "Gauges & Masters"


def make_slug(fn: str, prefix: str = "auto") -> str:
    s = re.sub(r"\.xlsx$", "", fn, flags=re.I)
    s = re.sub(r"[^a-zA-Z0-9]+", "_", s).strip("_").lower()
    return f"{prefix}_{s[:42]}"


def make_display_name(fn: str) -> str:
    s = re.sub(r"\.xlsx$", "", fn, flags=re.I)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def make_short_name(fn: str) -> str:
    s = make_display_name(fn)
    return s if len(s) <= 34 else s[:31] + "..."


def _sha256(p: Path) -> str:
    h = hashlib.sha256()
    with open(p, "rb") as f:
        for ch in iter(lambda: f.read(65536), b""):
            h.update(ch)
    return h.hexdigest()


def parse_template(fp: Path, rel_folder: str = "", slug_prefix: str = "auto") -> Optional[Dict[str, Any]]:
    with zipfile.ZipFile(fp, "r") as z:
        sst = load_sst(z)
        wb = ET.fromstring(z.read("xl/workbook.xml"))
        sheets = [{"name": s.attrib.get("name"), "state": s.attrib.get("state", "visible")} for s in wb.findall(".//m:sheet", NS)]
        if not sheets:
            return None
        sheet0 = sheets[0]["name"]
        hidden_sheets = [s["name"] for s in sheets[1:] if s["state"] != "visible"]
        pa = None
        for dn in wb.findall(".//m:definedName", NS):
            if dn.attrib.get("name") == "_xlnm.Print_Area" and dn.attrib.get("localSheetId") == "0":
                pa = dn.text.split("!")[-1].replace("'", "") if dn.text else None

        s1 = ET.fromstring(z.read("xl/worksheets/sheet1.xml"))
        merges: Dict[str, Tuple[int, int, int, int]] = {}
        for mc in s1.findall(".//m:mergeCell", NS):
            rng = mc.attrib["ref"]
            a, b = rng.split(":")
            c1, r1 = split_ref(a)
            c2, r2 = split_ref(b)
            merges[a] = (col_to_idx(c1), r1, col_to_idx(c2), r2)

        min_pa_col, max_pa_col, min_pa_row, max_pa_row = 1, 20, 1, 90
        if pa and ":" in pa:
            p1, p2 = pa.replace("$", "").split(":")
            pc1, pr1 = split_ref(p1)
            pc2, pr2 = split_ref(p2)
            min_pa_col, min_pa_row, max_pa_col, max_pa_row = col_to_idx(pc1), pr1, col_to_idx(pc2), pr2

        cells: Dict[str, Dict[str, Any]] = {}
        for r in s1.findall(".//m:row", ns if (ns := NS) else {}):
            rn = int(r.attrib["r"])
            if rn > 95:
                continue
            for c in r.findall("m:c", NS):
                ref = c.attrib["r"]
                c_col, _ = split_ref(ref)
                ci = col_to_idx(c_col)
                t = c.attrib.get("t", "")
                f_el = c.find("m:f", NS)
                v_el = c.find("m:v", NS)
                is_el = c.find("m:is", NS)
                val = ""
                is_num = False
                if t == "s" and v_el is not None and v_el.text:
                    idx = int(v_el.text)
                    val = sst[idx] if idx < len(sst) else ""
                elif t == "inlineStr" and is_el is not None:
                    val = "".join(x.text or "" for x in is_el.findall(".//m:t", NS))
                elif v_el is not None and v_el.text is not None:
                    val = v_el.text
                    is_num = True
                formula = None
                if f_el is not None:
                    formula = f_el.text if f_el.text else "<shared>"
                if val != "" or formula is not None:
                    cells[ref] = {"val": val, "norm": norm(val), "formula": formula, "is_num": is_num, "row": rn, "col": ci}

        def in_pa(d: Dict[str, Any]) -> bool:
            return min_pa_row <= d["row"] <= max_pa_row and min_pa_col <= d["col"] <= max_pa_col

        def find_cell(pred):
            for ref in sorted(cells.keys(), key=lambda x: (cells[x]["row"], cells[x]["col"])):
                d = cells[ref]
                if not in_pa(d):
                    continue
                if pred(ref, d["norm"].upper(), d):
                    return ref, d
            return None, None

        def value_right_of(label_ref: Optional[str]) -> Tuple[str, str]:
            if not label_ref:
                return "", ""
            ld = cells[label_ref]
            lr, lc = ld["row"], ld["col"]
            raw_v = ld["val"]
            if ":" in raw_v and raw_v.split(":", 1)[1].strip():
                return label_ref, raw_v.split(":", 1)[0] + ": "
            tl_rng = merges.get(label_ref, (lc, lr, lc, lr))
            start_c = tl_rng[2] + 1
            for ref in sorted(cells.keys(), key=lambda x: cells[x]["col"]):
                d = cells[ref]
                if d["row"] == lr and d["col"] >= start_c and d["col"] <= max_pa_col:
                    sv = d["norm"]
                    if sv == ":":
                        continue
                    if sv.startswith(":"):
                        return ref, ": "
                    return ref, ""
            nxt = f"{idx_to_col(start_c)}{lr}"
            if nxt in cells and cells[nxt]["norm"] == ":":
                c2_end = merges.get(nxt, (start_c, lr, start_c, lr))[2] + 1
                return f"{idx_to_col(c2_end)}{lr}", ""
            return nxt, ""

        # Skip legacy 2012 templates that have no ULR and "Refer page 2"
        ulr_lbl, _ = find_cell(lambda r, u, d: ("ULR" in u or "URL" in u) and "NO" in u)
        if not ulr_lbl:
            # Check if any cell directly contains CC2878
            ulr_direct, _ = find_cell(lambda r, u, d: "CC2878" in u and d["row"] <= min_pa_row + 10)
            if not ulr_direct:
                return {
                    "skipped": True,
                    "filename": fp.name,
                    "reason": "Legacy 2012 certificate (no ULR number, calibration results on page 2).",
                }
            ulr_cell, ulr_pfx = ulr_direct, (": " if ":" in cells[ulr_direct]["val"] else "")
        else:
            ulr_cell, ulr_pfx = value_right_of(ulr_lbl)

        cal_lbl, _ = find_cell(lambda r, u, d: "DATE OF CALIBRATION" in u)
        cal_cell, cal_pfx = value_right_of(cal_lbl)
        due_lbl, _ = find_cell(lambda r, u, d: "NEXT" in u and "DUE" in u)
        due_cell, due_pfx = value_right_of(due_lbl)
        iss_lbl, _ = find_cell(lambda r, u, d: "ISSUED DATE" in u or "ISSUE DATE" in u)
        iss_cell, iss_pfx = value_right_of(iss_lbl)

        # Customer reference / DC / Receipt / SRF / Condition / Location / Uncertainty
        dc_lbl, _ = find_cell(lambda r, u, d: "REFERENCE" in u and ("CUSTOMER" in u or "REF" in u))
        dc_cell = dc_pfx = dc_date_cell = ""
        if dc_lbl:
            lr = cells[dc_lbl]["row"]
            row_items = sorted(
                [(cells[ref]["col"], ref, cells[ref]["norm"]) for ref in cells if cells[ref]["row"] == lr and in_pa(cells[ref])]
            )
            for cidx, ref, val in row_items:
                if cidx <= cells[dc_lbl]["col"]:
                    continue
                vu = val.upper()
                if vu == ":":
                    continue
                if "DATE" in vu:
                    dc_date_cell, _ = value_right_of(ref)
                    break
                if not dc_cell:
                    if "DC" in vu or "D.C" in vu or "P.O" in vu:
                        dc_cell, dc_pfx = value_right_of(ref)
                    else:
                        dc_cell = ref

        rec_lbl, _ = find_cell(lambda r, u, d: "DATE" in u and "RECEIPT" in u)
        rec_cell, _ = value_right_of(rec_lbl)
        srf_lbl, _ = find_cell(lambda r, u, d: "SRF" in u)
        srf_cell, _ = value_right_of(srf_lbl)
        cond_lbl, _ = find_cell(lambda r, u, d: "CONDITION" in u and "ENV" not in u)
        cond_cell, _ = value_right_of(cond_lbl)

        loc_lbl, _ = find_cell(lambda r, u, d: "CALIBRATION AT" in u or u.startswith("LOCATION"))
        loc_cell = loc_pfx = ""
        if loc_lbl:
            lv = cells[loc_lbl]["norm"]
            if "CALIBRATION AT" in lv.upper():
                loc_cell = loc_lbl
                loc_pfx = "Calibration at: "
            else:
                loc_cell, loc_pfx = value_right_of(loc_lbl)

        unc_lbl, _ = find_cell(lambda r, u, d: "UNCERTAINTY" in u and "EVALUATION" not in u)
        unc_clear: List[str] = []
        if unc_lbl:
            ur, uc = cells[unc_lbl]["row"], cells[unc_lbl]["col"]
            for ref in sorted(cells.keys(), key=lambda x: cells[x]["col"]):
                d = cells[ref]
                if d["row"] == ur and d["col"] > uc and d["col"] <= max_pa_col and d["norm"] != ":":
                    if d["formula"] is None:
                        unc_clear.append(ref)
            # Also clear trailing uncertainty value placed one row below (e.g. Coating Thickness Gauge)
            for ref in sorted(cells.keys(), key=lambda x: cells[x]["col"]):
                d = cells[ref]
                if d["row"] == ur + 1 and d["col"] > uc and d["col"] <= max_pa_col:
                    if d["formula"] is None and ("±" in d["val"] or "µM" in d["val"].upper() or "UM" in d["val"].upper()):
                        unc_clear.append(ref)

        # Customer block
        cust_lbl, _ = find_cell(lambda r, u, d: "NAME AND ADDRESS" in u)
        cust_cells: List[str] = []
        if cust_lbl:
            cld = cells[cust_lbl]
            tl_rng = merges.get(cust_lbl, (cld["col"], cld["row"], cld["col"], cld["row"]))
            start_r = tl_rng[3] + 1
            c_col = idx_to_col(cld["col"])
            first_ref = f"{c_col}{start_r}"
            if first_ref in merges and merges[first_ref][3] > merges[first_ref][1]:
                cust_cells = [first_ref]
            else:
                stop_r = cells[dc_lbl]["row"] - 1 if dc_lbl else start_r + 3
                cust_cells = [f"{c_col}{rr}" for rr in range(start_r, min(stop_r + 1, start_r + 4))]

        # Instrument fields (between DESCRIPTION OF INSTRUMENT and Customer Ref)
        desc_lbl, _ = find_cell(lambda r, u, d: "DESCRIPTION" in u and "INSTRUMENT" in u)
        inst_fields: List[Dict[str, Any]] = []
        if desc_lbl and dc_lbl:
            dr_start = cells[desc_lbl]["row"] + 1
            dr_end = cells[dc_lbl]["row"] - 1
            desc_col = cells[desc_lbl]["col"]
            seen_keys = set()
            for rr in range(dr_start, dr_end + 1):
                row_lbls = sorted(
                    [(cells[ref]["col"], ref, cells[ref]["norm"]) for ref in cells if cells[ref]["row"] == rr and cells[ref]["col"] >= desc_col - 1 and cells[ref]["col"] <= max_pa_col]
                )
                if not row_lbls:
                    continue
                _, lref, ltxt = row_lbls[0]
                if not ltxt or ltxt == ":":
                    continue
                lbl_clean = re.sub(r"\s*:\s*.*$", "", ltxt).strip()
                lu = lbl_clean.upper()
                val_ref, val_pfx = value_right_of(lref)
                if not val_ref or (val_ref == lref and not val_pfx):
                    continue
                if "RANGE" in lu or "SIZE" in lu or "CAPACITY" in lu:
                    key = "instrument_range" if "instrument_range" not in seen_keys else f"size_{rr}"
                    opt = False
                elif "RESOLUTION" in lu or "L.C" in lu or "LEAST COUNT" in lu:
                    key = "resolution" if "resolution" not in seen_keys else f"res_{rr}"
                    opt = False
                elif "SL" in lu or "SERIAL" in lu:
                    key, opt = "serial_number", True
                elif "MAKE" in lu:
                    key, opt = "make", True
                elif "ID" in lu or "IDENTIFICATION" in lu:
                    key, opt = "identification_no", True
                elif "TYPE" in lu:
                    key, opt = "inst_type", True
                else:
                    key = re.sub(r"[^a-z0-9]+", "_", lu.lower()).strip("_") or f"inst_{rr}"
                    opt = True
                if key in seen_keys:
                    key = f"{key}_{rr}"
                seen_keys.add(key)
                inst_fields.append({
                    "key": key, "label": lbl_clean, "cell": val_ref, "kind": "text",
                    "optional": opt, "prefix": val_pfx,
                    "placeholder": 'Leave blank for "-"' if opt else f"Enter {lbl_clean}",
                    "section": "instrument",
                })

        # Master equipments column header row (skip "1. Master Equipments Used" title row!)
        m_hdr, _ = find_cell(
            lambda r, u, d: ("INSTRUM" in u or "INSTUM" in u)
            and "USED" in u
            and "MASTER" not in u
            and "EQUIPMENT" not in u
        )
        masters: List[Dict[str, Any]] = []
        res_start, _ = find_cell(
            lambda r, u, d: (not m_hdr or d["row"] > cells[m_hdr]["row"]) and (
                "CALIBRATION RESULT" in u or "RESULT OF CALIBRATION" in u or "MECHANICAL CALIBRATION" in u
            )
        )
        if m_hdr:
            mr_hdr = cells[m_hdr]["row"]
            hdr_cols = sorted([(cells[r]["col"], r, cells[r]["norm"].upper()) for r in cells if cells[r]["row"] == mr_hdr and in_pa(cells[r])])
            c_inst = c_make = c_id = c_tr = c_val = None
            for cidx, _, txt in hdr_cols:
                if "INSTRUM" in txt or "INSTUM" in txt:
                    c_inst = idx_to_col(cidx)
                elif "MAKE" in txt:
                    c_make = idx_to_col(cidx)
                elif "VALID" in txt:
                    c_val = idx_to_col(cidx)
                elif "TRACE" in txt or "CER" in txt or "REF" in txt:
                    c_tr = idx_to_col(cidx)
                elif "ID" in txt:
                    c_id = idx_to_col(cidx)
            stop_r = cells[res_start]["row"] if res_start else mr_hdr + 8
            slot = 1
            if c_inst and c_tr and c_val:
                for rr in range(mr_hdr + 1, stop_r):
                    ref_i = f"{c_inst}{rr}"
                    if ref_i in cells:
                        txt = cells[ref_i]["norm"]
                        if txt and "INSTRUM" not in txt.upper() and "MASTER" not in txt.upper() and len(txt) > 2:
                            masters.append({
                                "slot": slot,
                                "instrument_cell": ref_i,
                                "make_cell": f"{c_make}{rr}" if c_make else ref_i,
                                "id_no_cell": f"{c_id}{rr}" if c_id else ref_i,
                                "traceability_cell": f"{c_tr}{rr}",
                                "validity_cell": f"{c_val}{rr}",
                            })
                            slot += 1

        # Calibrated by / Authorised Signatory strictly inside Print Area
        cb_lbl, _ = find_cell(lambda r, u, d: "CALIBRATED BY" in u)
        as_lbl, _ = find_cell(lambda r, u, d: ("AUTHORISED" in u or "AUTHORIZED" in u) and "SIGNATORY" in u)
        cb_name = cb_desig = as_name = as_desig = ""
        mid_col = (min_pa_col + max_pa_col) // 2
        if cb_lbl:
            cbr = cells[cb_lbl]["row"]
            below = sorted([
                (cells[r]["row"], cells[r]["col"], r)
                for r in cells
                if cbr < cells[r]["row"] <= max_pa_row
                and min_pa_col <= cells[r]["col"] <= mid_col
                and "***" not in cells[r]["norm"]
                and "AII/" not in cells[r]["norm"].upper()
                and "ISSUE" not in cells[r]["norm"].upper()
                and "REV." not in cells[r]["norm"].upper()
                and len(cells[r]["norm"]) >= 2
            ])
            if below:
                cb_name = below[0][2]
            for row_n, _, rf in below[1:]:
                if row_n > cells[cb_name]["row"]:
                    cb_desig = rf
                    break
        if as_lbl:
            asr = cells[as_lbl]["row"]
            below = sorted([
                (cells[r]["row"], cells[r]["col"], r)
                for r in cells
                if asr < cells[r]["row"] <= max_pa_row
                and mid_col <= cells[r]["col"] <= max_pa_col
                and "***" not in cells[r]["norm"]
                and "ISSUE" not in cells[r]["norm"].upper()
                and "DATE" not in cells[r]["norm"].upper()
                and "REV." not in cells[r]["norm"].upper()
                and len(cells[r]["norm"]) >= 2
            ])
            if below:
                as_name = below[0][2]
            for row_n, _, rf in below[1:]:
                if row_n > cells[as_name]["row"]:
                    as_desig = rf
                    break

        # Detect editable Calibration Results table (columns & rows) preserving ALL formulas!
        table_spec = None
        if res_start and cb_lbl:
            rs_r = cells[res_start]["row"]
            cb_r = cells[cb_lbl]["row"]
            # Find data rows containing at least 1 numeric or formula cell (or measurement text) inside PA
            # Skip obvious header/title rows
            cand_rows = []
            for rr in range(rs_r + 1, cb_r):
                items = sorted([
                    (cells[r]["col"], split_ref(r)[0], r, cells[r])
                    for r in cells
                    if cells[r]["row"] == rr and min_pa_col <= cells[r]["col"] <= max_pa_col
                ])
                if not items:
                    continue
                joined = " ".join(it[3]["norm"].upper() for it in items)
                if any(kw in joined for kw in ["UNIT:", "ALL VALUES", "MAXIMUM PERMISSIBLE", "NOTE:", "RESULT OF", "CALIBRATION RESULT", "REFER PAGE", "SETTING STANDARD", "ACCEPTED VALID"]):
                    continue
                has_data = any(it[3]["is_num"] or it[3]["formula"] is not None for it in items)
                # Keep rows that contain numeric or formula values (ignoring pure column header rows)
                if has_data:
                    cand_rows.append((rr, items))

            if cand_rows:
                # Choose dominant column pattern across candidate data rows
                col_meta: Dict[str, Dict[str, Any]] = {}
                for _, items in cand_rows:
                    for cidx, col_ltr, ref, d in items:
                        # Exclude wide side-notes text cells (>30 chars non-numeric)
                        if not d["is_num"] and d["formula"] is None and len(d["norm"]) > 28:
                            continue
                        cm = col_meta.setdefault(col_ltr, {"idx": cidx, "nums": 0, "forms": 0, "texts": 0, "count": 0, "sample": d["norm"][:20]})
                        cm["count"] += 1
                        if d["formula"] is not None:
                            cm["forms"] += 1
                        elif d["is_num"]:
                            cm["nums"] += 1
                        else:
                            cm["texts"] += 1

                # Keep columns that appear in >= 40% of candidate rows (or >= 2 rows)
                min_occ = max(1, int(len(cand_rows) * 0.4))
                active_cols = sorted(
                    [(ltr, meta) for ltr, meta in col_meta.items() if meta["count"] >= min_occ],
                    key=lambda x: x[1]["idx"],
                )
                # Limit to at most 5 columns (avoid stray side notes)
                active_cols = active_cols[:5]

                if active_cols:
                    # Find nearest label row above first data row for column headers
                    first_dr = cand_rows[0][0]
                    hdr_texts: Dict[str, str] = {}
                    for hr in range(max(rs_r + 1, first_dr - 4), first_dr):
                        for ltr, _ in active_cols:
                            href = f"{ltr}{hr}"
                            if href in cells and cells[href]["norm"]:
                                hdr_texts[ltr] = cells[href]["norm"][:28]

                    cols_out = []
                    for i_c, (ltr, meta) in enumerate(active_cols):
                        is_formula = meta["forms"] > 0 and meta["forms"] >= meta["nums"]
                        is_num = meta["nums"] >= meta["texts"]
                        lbl = hdr_texts.get(ltr, f"Col {ltr}")
                        role = "formula" if is_formula else ("err" if "ERROR" in lbl.upper() else ("obs" if "OBS" in lbl.upper() else ("std" if i_c == 0 and is_num else "text")))
                        if is_formula:
                            kind = "formula"
                            role = "err"
                        elif is_num:
                            kind = "number"
                        else:
                            kind = "text"
                        cols_out.append({
                            "key": f"col_{ltr.lower()}",
                            "label": f"{lbl} ({ltr})" if is_formula else lbl,
                            "col": ltr,
                            "kind": kind,
                            "role": role,
                            "placeholder": meta["sample"] if not is_formula else "",
                        })

                    # Collect actual row numbers & labels (if first text col is label, put in row_labels)
                    data_row_nums = [rr for rr, _ in cand_rows]
                    row_labels: Dict[str, str] = {}
                    for rr, items in cand_rows:
                        # Look for a descriptive label on the left that isn't one of our numeric/formula cols
                        active_set = {ltr for ltr, _ in active_cols}
                        left_txt = [it[3]["norm"] for it in items if it[1] not in active_set and not it[3]["is_num"] and it[3]["formula"] is None]
                        if left_txt:
                            row_labels[str(rr)] = left_txt[0][:36]

                    # Record explicit note for formula rows (never overwritten!)
                    table_spec = {
                        "title": "Calibration Results",
                        "unit_label": "Values calculated directly by original Excel workbook formulas",
                        "columns": cols_out,
                        "zero_row": None,
                        "zero_defaults": {},
                        "rows": data_row_nums,
                        "row_labels": row_labels,
                        "summary_cells": [],
                        "formula_cells": [],
                        "extra_note": "Formula cells are read-only and recalculated live by Microsoft Excel.",
                    }

        return {
            "id": make_slug(fp.name, slug_prefix),
            "name": make_display_name(fp.name) + (f" [{rel_folder}]" if rel_folder else ""),
            "short_name": make_short_name(fp.name),
            "category": categorize(fp.name, rel_folder),
            "filename": fp.name,
            "file_path": str(fp),
            "sheet_name": sheet0,
            "print_area": pa or "",
            "hidden_sheets": hidden_sheets,
            "ulr_cell": ulr_cell, "ulr_prefix_inline": ulr_pfx,
            "cal_date_cell": cal_cell, "cal_date_prefix": cal_pfx,
            "due_date_cell": due_cell, "due_date_prefix": due_pfx,
            "issued_date_cell": iss_cell, "issued_date_prefix": iss_pfx,
            "customer_cells": cust_cells,
            "dc_no_cell": dc_cell, "dc_no_prefix": dc_pfx,
            "dc_date_cell": dc_date_cell,
            "receipt_date_cell": rec_cell,
            "srf_cell": srf_cell,
            "condition_cell": cond_cell,
            "location_cell": loc_cell, "location_prefix": loc_pfx,
            "uncertainty_clear_cells": unc_clear,
            "instrument_fields": inst_fields,
            "extra_fields": [],
            "masters": masters,
            "table": table_spec,
            "cal_by_name_cell": cb_name,
            "cal_by_desig_cell": cb_desig,
            "sig_name_cell": as_name,
            "sig_desig_cell": as_desig,
            "supports_decimals": bool(table_spec and any(c["kind"] in ("number", "formula") for c in table_spec["columns"])),
            "default_std_decimals": 2,
            "default_obs_decimals": 3,
            "default_err_decimals": 3,
            "sha256": _sha256(fp),
        }


def build() -> None:
    files = sorted(f for f in os.listdir(MASTER_NABL_DIR) if f.lower().endswith(".xlsx") and os.path.isfile(MASTER_NABL_DIR / f))
    worklist: List[Tuple[Path, str, str]] = [(MASTER_NABL_DIR / fn, "", "auto") for fn in files[6:]]

    # Add ALL subfolder certificates: ET& THERMAL, Granite Surface Plate, Updated as on 1st Dec 2026
    for subdir_name, pfx in [
        ("ET& THERMAL", "et"),
        ("Granite Surface Plate", "gsp"),
        ("Updated as on 1st Dec 2026", "dec26"),
    ]:
        sd = MASTER_NABL_DIR / subdir_name
        if not sd.exists():
            continue
        for root, dirs, subfiles in os.walk(sd):
            dirs.sort()
            for fn in sorted(subfiles):
                if fn.lower().endswith(".xlsx") and not fn.startswith("~$"):
                    fp = Path(root) / fn
                    rel_f = str(Path(root).relative_to(MASTER_NABL_DIR))
                    worklist.append((fp, rel_f, pfx))

    templates: List[Dict[str, Any]] = []
    skipped: List[Dict[str, str]] = []
    seen_ids = set()
    for fp, rel_f, pfx in worklist:
        try:
            rec = parse_template(fp, rel_folder=rel_f, slug_prefix=pfx)
        except Exception as exc:
            skipped.append({"skipped": True, "filename": f"{rel_f}/{fp.name}" if rel_f else fp.name, "reason": str(exc)})
            print(f"ERR  | {fp.name} -> {exc}")
            continue
        if not rec:
            continue
        if rec.get("skipped"):
            skipped.append(rec)
            print(f"SKIP | {rel_f + '/' if rel_f else ''}{fp.name} -> {rec['reason']}")
            continue
        # Special verified overrides discovered during visual QA
        if rec["id"] == "auto_coating_thickness_gauge":
            rec["uncertainty_clear_cells"] = ["I37", "I38", "J37", "J38", "K37", "K38"]
        elif rec["id"] == "auto_thread_plug":
            rec["sheet_name"] = "TPG "
            rec["print_area"] = "$B$11:$Q$69"

        tid = rec["id"]
        if tid in seen_ids:
            tid = f"{tid}_{len(templates)}"
            rec["id"] = tid
        seen_ids.add(tid)
        templates.append(rec)
        t_rows = len(rec["table"]["rows"]) if rec["table"] else 0
        t_cols = len(rec["table"]["columns"]) if rec["table"] else 0
        print(
            f"OK   | {rec['category']:21s} | {fp.name[:34]:34s} | ulr={rec['ulr_cell']:4s} "
            f"| m={len(rec['masters'])} | tbl={t_rows:2d}x{t_cols} | cb={rec['cal_by_name_cell']:4s} as={rec['sig_name_cell']:4s}"
        )

    OUT_JSON.parent.mkdir(parents=True, exist_ok=True)
    OUT_JSON.write_text(json.dumps({"templates": templates, "skipped": skipped}, indent=2, ensure_ascii=False), encoding="utf-8")
    print(f"\nSaved {len(templates)} templates (+ {len(skipped)} skipped legacy) -> {OUT_JSON}")


if __name__ == "__main__":
    build()
