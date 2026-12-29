"""FastAPI application for Accurate India Instruments Bore Gauge Calibration Certificate Automation."""
from contextlib import asynccontextmanager
from pathlib import Path
from typing import List, Literal, Optional

from fastapi import FastAPI, File, HTTPException, Query, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles

from .config import (
    CALIBRATED_BY_DESIGNATIONS,
    DEFAULT_INSTRUMENT_DESCRIPTION,
    FRONTEND_DIST_DIR,
    SIGNATORY_DESIGNATIONS,
)
from .crud import (
    create_certificate,
    create_employee,
    delete_certificate,
    delete_employee,
    get_certificate,
    get_certificate_files,
    get_employee_raw,
    list_certificates,
    list_employees,
    list_master_equipment,
    set_employee_signature,
    update_certificate,
    update_employee,
    update_master_equipment,
)
from .database import init_db
from .excel_engine import inspect_template_metadata, process_certificate
from .generic_engine import inspect_generic_template, process_generic_certificate
from .signatures import delete_signature_file, resolve_signature_path, save_signature_image
from .templates_registry import SKIPPED_LEGACY_TEMPLATES, TEMPLATES, get_template
from .models import (
    CertificatePayload,
    CertificateRecord,
    CertificateSummary,
    EmployeeBase,
    EmployeeRecord,
    MasterEquipmentRecord,
    MasterEquipmentUpdate,
)
from .validators import build_full_ulr

@asynccontextmanager
async def _lifespan(_app: FastAPI):
    init_db()
    yield


app = FastAPI(
    title="Accurate India Instruments — Bore Gauge Calibration Certificate API",
    version="1.0.0",
    description=(
        "Automates Bore Gauge calibration certificate generation from the original "
        "Excel master template using Microsoft Excel COM recalculation and PDF export. "
        "Uncertainty module is intentionally excluded from this version."
    ),
    lifespan=_lifespan,
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


def _get_ulr_parts(template_id: str = "bore_gauge"):
    if template_id == "bore_gauge":
        meta = inspect_template_metadata()
    else:
        meta = inspect_generic_template(template_id)
    u = meta["ulr_template"]
    return u["prefix"], u["suffix"]


_TEMPLATES_CACHE: Optional[List[dict]] = None


@app.get("/api/templates")
def api_list_templates():
    """Return all registered certificate templates (cached for fast UI loading)."""
    global _TEMPLATES_CACHE
    if _TEMPLATES_CACHE is not None:
        # Always keep bore_gauge default masters fresh from DB
        fresh_bg_masters = [m.model_dump() for m in list_master_equipment()]
        for item in _TEMPLATES_CACHE:
            if item["id"] == "bore_gauge":
                item["masters"] = fresh_bg_masters
        return _TEMPLATES_CACHE

    out = []
    for tid, spec in TEMPLATES.items():
        if tid == "bore_gauge":
            bg = inspect_template_metadata()
            out.append({
                "id": "bore_gauge",
                "name": "Bore Gauge",
                "short_name": "Bore Gauge",
                "category": "Core",
                "filename": spec.filename,
                "sheet_name": spec.sheet_name,
                "print_area": bg["print_area"],
                "default_description": spec.default_description,
                "sha256": bg["sha256"],
                "ulr_template": bg["ulr_template"],
                "has_condition": True,
                "has_location": True,
                "supports_decimals": True,
                "default_std_decimals": 1,
                "default_obs_decimals": 4,
                "default_err_decimals": 4,
                "instrument_fields": [],
                "extra_fields": [],
                "masters": [m.model_dump() for m in list_master_equipment()],
                "table": None,
            })
        else:
            try:
                out.append(inspect_generic_template(tid))
            except Exception as exc:
                print(f"[warn] Skipping template {tid}: {exc}")
    _TEMPLATES_CACHE = out
    return out


@app.get("/api/templates/skipped")
def api_list_skipped_templates():
    """Return legacy templates intentionally skipped during auto-mapping."""
    return SKIPPED_LEGACY_TEMPLATES


@app.get("/api/templates/{template_id}")
def api_get_template(template_id: str):
    if template_id not in TEMPLATES:
        raise HTTPException(status_code=404, detail=f"Template '{template_id}' not found.")
    if template_id == "bore_gauge":
        return inspect_template_metadata()
    return inspect_generic_template(template_id)


@app.get("/api/health")
def health():
    return {"status": "ok", "service": "bore-gauge-calibration-api"}


@app.get("/api/config")
def get_app_config():
    meta = inspect_template_metadata()
    return {
        "ulr_template": meta["ulr_template"],
        "default_instrument_description": DEFAULT_INSTRUMENT_DESCRIPTION,
        "calibrated_by_designations": CALIBRATED_BY_DESIGNATIONS,
        "signatory_designations": SIGNATORY_DESIGNATIONS,
        "print_area": meta["print_area"],
        "uncertainty_excluded": True,
        "template_sha256": meta["sha256"],
    }


@app.get("/api/template/audit")
def get_template_audit():
    """Return full read-only audit of master template sheets, formulas, and anomalies."""
    return inspect_template_metadata()


# ---- Master Equipment ----

@app.get("/api/masters", response_model=List[MasterEquipmentRecord])
def api_list_masters():
    return list_master_equipment()


@app.put("/api/masters/{slot}", response_model=MasterEquipmentRecord)
def api_update_master(slot: int, data: MasterEquipmentUpdate):
    updated = update_master_equipment(slot, data)
    if not updated:
        raise HTTPException(status_code=404, detail=f"Master equipment slot {slot} not found.")
    return updated


# ---- Employees & Authorised Signatories ----

@app.get("/api/employees", response_model=List[EmployeeRecord])
def api_list_employees(active_only: bool = Query(default=False)):
    return list_employees(active_only=active_only)


@app.post("/api/employees", response_model=EmployeeRecord)
def api_create_employee(data: EmployeeBase):
    return create_employee(data)


@app.put("/api/employees/{emp_id}", response_model=EmployeeRecord)
def api_update_employee(emp_id: int, data: EmployeeBase):
    updated = update_employee(emp_id, data)
    if not updated:
        raise HTTPException(status_code=404, detail="Employee not found.")
    return updated


@app.delete("/api/employees/{emp_id}")
def api_delete_employee(emp_id: int):
    existing = get_employee_raw(emp_id)
    if not delete_employee(emp_id):
        raise HTTPException(status_code=404, detail="Employee not found.")
    if existing and existing.get("signature_path"):
        delete_signature_file(existing["signature_path"])
    return {"deleted": True}


@app.post("/api/employees/{emp_id}/signature", response_model=EmployeeRecord)
async def api_upload_employee_signature(emp_id: int, file: UploadFile = File(...)):
    existing = get_employee_raw(emp_id)
    if not existing:
        raise HTTPException(status_code=404, detail="Employee not found.")
    raw = await file.read()
    try:
        out_path = save_signature_image(raw, f"emp_{emp_id}.png")
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))
    updated = set_employee_signature(emp_id, out_path.name)
    return updated


@app.get("/api/employees/{emp_id}/signature")
def api_get_employee_signature(emp_id: int):
    existing = get_employee_raw(emp_id)
    if not existing or not existing.get("signature_path"):
        raise HTTPException(status_code=404, detail="No signature uploaded for this employee.")
    p = resolve_signature_path(existing["signature_path"])
    if not p:
        raise HTTPException(status_code=404, detail="Signature file not found.")
    return FileResponse(str(p), media_type="image/png", headers={"Cache-Control": "no-store"})


@app.delete("/api/employees/{emp_id}/signature", response_model=EmployeeRecord)
def api_delete_employee_signature(emp_id: int):
    existing = get_employee_raw(emp_id)
    if not existing:
        raise HTTPException(status_code=404, detail="Employee not found.")
    if existing.get("signature_path"):
        delete_signature_file(existing["signature_path"])
    return set_employee_signature(emp_id, None)


# ---- Direct per-certificate signature upload (PNG, JPG, JPEG, WEBP, BMP, GIF) ----

@app.post("/api/signatures/upload")
async def api_upload_certificate_signature(
    role: Literal["calibrated_by", "signatory"] = Query(...),
    file: UploadFile = File(...),
):
    import uuid
    raw = await file.read()
    fname = f"sig_{role}_{uuid.uuid4().hex[:10]}.png"
    try:
        out_path = save_signature_image(raw, fname)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))
    return {"filename": out_path.name, "url": f"/api/signatures/{out_path.name}"}


@app.get("/api/signatures/{filename}")
def api_get_signature_file(filename: str):
    p = resolve_signature_path(filename)
    if not p:
        raise HTTPException(status_code=404, detail="Signature file not found.")
    return FileResponse(str(p), media_type="image/png", headers={"Cache-Control": "no-store"})


@app.delete("/api/signatures/{filename}")
def api_delete_signature_file(filename: str):
    return {"deleted": delete_signature_file(filename)}


# ---- Certificates ----

@app.get("/api/certificates", response_model=List[CertificateSummary])
def api_list_certificates(search: str = Query(default=""), limit: int = Query(default=100, ge=1, le=500)):
    return list_certificates(search=search, limit=limit)


@app.get("/api/certificates/{cert_id}", response_model=CertificateRecord)
def api_get_certificate(cert_id: int):
    rec = get_certificate(cert_id)
    if not rec:
        raise HTTPException(status_code=404, detail="Certificate not found.")
    return rec


@app.post("/api/certificates", response_model=CertificateRecord)
def api_create_certificate(payload: CertificatePayload):
    tid = payload.template_id or "bore_gauge"
    if tid not in TEMPLATES:
        raise HTTPException(status_code=400, detail=f"Unknown template_id: {tid}")
    prefix, suffix = _get_ulr_parts(tid)
    full_ulr = build_full_ulr(prefix, payload.ulr_digits, suffix) if payload.ulr_digits else ""
    payload.status = "draft"
    return create_certificate(payload, full_ulr)


@app.put("/api/certificates/{cert_id}", response_model=CertificateRecord)
def api_update_certificate(cert_id: int, payload: CertificatePayload):
    tid = payload.template_id or "bore_gauge"
    if tid not in TEMPLATES:
        raise HTTPException(status_code=400, detail=f"Unknown template_id: {tid}")
    prefix, suffix = _get_ulr_parts(tid)
    full_ulr = build_full_ulr(prefix, payload.ulr_digits, suffix) if payload.ulr_digits else ""
    rec = update_certificate(cert_id, payload, full_ulr, status="draft")
    if not rec:
        raise HTTPException(status_code=404, detail="Certificate not found.")
    return rec


@app.delete("/api/certificates/{cert_id}")
def api_delete_certificate(cert_id: int):
    if not delete_certificate(cert_id):
        raise HTTPException(status_code=404, detail="Certificate not found.")
    return {"deleted": True}


@app.post("/api/certificates/{cert_id}/calculate", response_model=CertificateRecord)
def api_calculate_certificate(
    cert_id: int,
    payload: CertificatePayload,
    generate_pdf: bool = Query(default=True),
):
    """Save payload, populate working Excel copy, recalculate via Excel COM,
    export single-page A4 PDF & render PNG preview.
    """
    existing = get_certificate(cert_id)
    if not existing:
        raise HTTPException(status_code=404, detail="Certificate not found.")

    tid = payload.template_id or existing.template_id or "bore_gauge"
    if tid not in TEMPLATES:
        raise HTTPException(status_code=400, detail=f"Unknown template_id: {tid}")

    # Hydrate read-only master fields from DB (bore_gauge) or template (others)
    if tid == "bore_gauge":
        db_masters = {m.slot: m for m in list_master_equipment()}
        for m in payload.masters:
            if m.slot in db_masters:
                m.instruments_used = db_masters[m.slot].instruments_used
                m.make = db_masters[m.slot].make
                m.id_no = db_masters[m.slot].id_no
        try:
            calc, xlsx_path, pdf_path, png_path, _ = process_certificate(
                cert_id=cert_id,
                payload=payload,
                export_pdf=generate_pdf,
                require_for_export=False,
            )
        except Exception as exc:
            raise HTTPException(status_code=500, detail=f"Excel processing error: {exc}")
    else:
        tmeta = inspect_generic_template(tid)
        tm_map = {m["slot"]: m for m in tmeta["masters"]}
        for m in payload.masters:
            if m.slot in tm_map:
                m.instruments_used = tm_map[m.slot]["instruments_used"]
                m.make = tm_map[m.slot]["make"]
                m.id_no = tm_map[m.slot]["id_no"]
        try:
            calc, xlsx_path, pdf_path, png_path, _ = process_generic_certificate(
                template_id=tid,
                cert_id=cert_id,
                payload=payload,
                export_pdf=generate_pdf,
            )
        except Exception as exc:
            raise HTTPException(status_code=500, detail=f"Excel processing error: {exc}")

    payload.status = "calculated"
    rec = update_certificate(
        cert_id=cert_id,
        payload=payload,
        full_ulr_no=calc.full_ulr_no if payload.ulr_digits else "",
        calculation=calc,
        xlsx_path=str(xlsx_path),
        pdf_path=str(pdf_path) if pdf_path else None,
        preview_path=str(png_path) if png_path else None,
        status="calculated",
    )
    return rec


@app.get("/api/certificates/{cert_id}/export/excel")
def api_export_excel(cert_id: int):
    files = get_certificate_files(cert_id)
    if not files:
        raise HTTPException(status_code=404, detail="Certificate not found.")
    path_str = files.get("xlsx_path")
    if not path_str or not Path(path_str).exists():
        # Attempt on-demand generation from saved payload
        rec = get_certificate(cert_id)
        if not rec:
            raise HTTPException(status_code=404, detail="Certificate not found.")
        if rec.template_id == "bore_gauge":
            calc, xlsx_path, pdf_path, png_path, _ = process_certificate(
                cert_id=cert_id, payload=rec.payload, export_pdf=False, require_for_export=False
            )
        else:
            calc, xlsx_path, pdf_path, png_path, _ = process_generic_certificate(
                template_id=rec.template_id, cert_id=cert_id, payload=rec.payload, export_pdf=False
            )
        update_certificate(
            cert_id, rec.payload, calc.full_ulr_no, calc, str(xlsx_path), None, None, "exported"
        )
        path_str = str(xlsx_path)

    p = Path(path_str)
    return FileResponse(
        path=str(p),
        filename=p.name,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.get("/api/certificates/{cert_id}/export/pdf")
def api_export_pdf(cert_id: int, inline: bool = Query(default=False)):
    files = get_certificate_files(cert_id)
    if not files:
        raise HTTPException(status_code=404, detail="Certificate not found.")
    path_str = files.get("pdf_path")
    if not path_str or not Path(path_str).exists():
        rec = get_certificate(cert_id)
        if not rec:
            raise HTTPException(status_code=404, detail="Certificate not found.")
        if rec.template_id == "bore_gauge":
            calc, xlsx_path, pdf_path, png_path, _ = process_certificate(
                cert_id=cert_id, payload=rec.payload, export_pdf=True, require_for_export=False
            )
        else:
            calc, xlsx_path, pdf_path, png_path, _ = process_generic_certificate(
                template_id=rec.template_id, cert_id=cert_id, payload=rec.payload, export_pdf=True
            )
        update_certificate(
            cert_id,
            rec.payload,
            calc.full_ulr_no,
            calc,
            str(xlsx_path),
            str(pdf_path) if pdf_path else None,
            str(png_path) if png_path else None,
            "exported",
        )
        path_str = str(pdf_path)

    p = Path(path_str)
    headers = (
        {"Content-Disposition": f'inline; filename="{p.name}"'}
        if inline
        else {"Content-Disposition": f'attachment; filename="{p.name}"'}
    )
    return FileResponse(
        path=str(p),
        media_type="application/pdf",
        headers=headers,
    )


@app.get("/api/certificates/{cert_id}/preview")
def api_get_preview_png(cert_id: int):
    files = get_certificate_files(cert_id)
    if not files:
        raise HTTPException(status_code=404, detail="Certificate not found.")
    path_str = files.get("preview_path")
    if not path_str or not Path(path_str).exists():
        raise HTTPException(status_code=404, detail="Preview image not generated yet. Click Calculate & Preview.")
    return FileResponse(path=path_str, media_type="image/png", headers={"Cache-Control": "no-store"})


# Serve production React build if present
if FRONTEND_DIST_DIR.exists():
    assets_dir = FRONTEND_DIST_DIR / "assets"
    if assets_dir.exists():
        app.mount("/assets", StaticFiles(directory=str(assets_dir)), name="assets")

    @app.get("/")
    def serve_spa_index():
        return FileResponse(str(FRONTEND_DIST_DIR / "index.html"))
