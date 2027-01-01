"""Comprehensive verification tests for Bore Gauge Calibration Certificate Automation.

Tests every requirement in Section 20 of the specification:
- Master template SHA-256 unchanged
- Original Excel formulas preserved (not replaced by hardcoded values)
- Missing formulas (M41, M57) cleared & reported for technical verification
- Positive, negative, and zero calibration readings recalculated by Excel COM
- Missing optional fields represented by hyphen (-)
- Long customer address wraps within C15:C18 without inserting rows & warns
- Header/footer VML assets, logos, QR code, and hidden UNC (2) sheet preserved
- Previous customer data (KNITVEL, uncertainty 2.4, M41/M57 old values) never leaks
- PDF exported directly from Excel is strictly 1 A4 page with identical content
- Master equipment validity expiration / coverage warnings
- Full FastAPI CRUD + Calculate + Export Excel/PDF endpoints
"""
from __future__ import annotations

import shutil
import sys
import zipfile
from pathlib import Path

import openpyxl
import pypdfium2 as pdfium
import pytest
from fastapi.testclient import TestClient

BACKEND_DIR = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(BACKEND_DIR))

from app.config import GENERATED_DIR, MASTER_TEMPLATE_PATH
from app.excel_engine import file_sha256, inspect_template_metadata, process_certificate
from app.main import app
from app.models import CertificatePayload, MasterEquipmentInput, ReadingInput
from app.validators import split_ulr_template, validate_ulr_digits, wrap_customer_block

ORIGINAL_TEMPLATE_SHA256 = "857f0a1007029068c15326ea73e1d4ed52e556a93cb878033736feeee0382367"


@pytest.fixture(scope="module")
def sample_payload() -> CertificatePayload:
    return CertificatePayload(
        ulr_digits="000042",
        date_of_calibration="2026-11-10",
        next_calibration_due="2027-11-10",
        issued_date="2026-11-11",
        customer_name="M/S. ALPHA PRECISION COMPONENTS PVT. LTD.",
        customer_address=(
            "SURVEY NO. 128/2, INDUSTRIAL ESTATE, PHASE III,\n"
            "HOSUR - 635126, KRISHNAGIRI DIST., TAMIL NADU."
        ),
        dc_number="",  # optional -> '-'
        dc_date="",    # optional -> '-'
        date_of_receipt="2026-11-09",
        instrument_description="Bore Gauge",
        instrument_range="18 - 35 mm",
        serial_number="",       # optional -> '-'
        make="",                # optional -> '-'
        identification_no="",   # optional -> '-'
        srf_certificate_no="SER/26-27/1301 /1",
        condition_of_item="GOOD",
        masters=[
            MasterEquipmentInput(
                slot=1,
                traceability_no="Lab.No.CC2231\nCer No:TSC/25-26/25082-1",
                validity_date="2027-05-06",
            ),
            MasterEquipmentInput(
                slot=2,
                traceability_no="Lab.No.CC3859\nCer No:SBE/2526/1230/DL-01",
                validity_date="2026-11-01",  # Expired BEFORE calibration date!
            ),
        ],
        zero_standard=0.0,
        readings=[
            ReadingInput(row=39, standard_indicator=0.1, master_equipment=0.1003),  # +0.0003
            ReadingInput(row=41, standard_indicator=0.2, master_equipment=0.2006),  # missing formula
            ReadingInput(row=43, standard_indicator=0.3, master_equipment=0.2998),  # -0.0002 (negative!)
            ReadingInput(row=45, standard_indicator=0.4, master_equipment=0.4000),  #  0.0000 (zero!)
            ReadingInput(row=47, standard_indicator=0.5, master_equipment=0.5005),
            ReadingInput(row=49, standard_indicator=0.6, master_equipment=0.6008),
            ReadingInput(row=51, standard_indicator=0.7, master_equipment=0.7010),
            ReadingInput(row=53, standard_indicator=0.8, master_equipment=0.8012),
            ReadingInput(row=55, standard_indicator=0.9, master_equipment=0.9015),
            ReadingInput(row=57, standard_indicator=1.0, master_equipment=1.0020),  # missing formula
        ],
        calibrated_by_name="R. KARTHIK",
        calibrated_by_designation="SENIOR CALIBRATION ENGINEER",
        signatory_name="S.VAIDHEGI",
        signatory_designation="TM",
    )


def test_template_integrity_and_ulr_split():
    sha_before = file_sha256(MASTER_TEMPLATE_PATH)
    meta = inspect_template_metadata()
    assert meta["sha256"] == sha_before
    prefix, digits, suffix = split_ulr_template(meta["ulr_template"]["raw"])
    assert prefix == "CC287826000"
    assert digits == "016030"
    assert suffix == "F"
    assert validate_ulr_digits("000042") is None
    assert validate_ulr_digits("12345") is not None
    assert validate_ulr_digits("12AB56") is not None


def test_long_customer_address_wrapping_and_warning():
    lines, warnings = wrap_customer_block(
        "M/S. VERY LONG PRECISION AEROSPACE MANUFACTURING COMPANY PRIVATE LIMITED",
        (
            "BUILDING NO. 45, SECTOR 7, SIPCOT INDUSTRIAL COMPLEX PHASE II,\n"
            "NEAR NATIONAL HIGHWAY 44, HOSUR TALUK,\n"
            "KRISHNAGIRI DISTRICT - 635126, TAMIL NADU, INDIA."
        ),
    )
    assert len(lines) == 4  # never inserts extra rows
    assert any(w.field == "customer_address" and w.severity == "warning" for w in warnings)


def test_end_to_end_excel_and_pdf_generation(sample_payload: CertificatePayload):
    test_id = 9998
    cert_dir = GENERATED_DIR / f"cert_{test_id}"
    if cert_dir.exists():
        shutil.rmtree(cert_dir)

    try:
        sha_before = file_sha256(MASTER_TEMPLATE_PATH)
        calc, xlsx_path, pdf_path, png_path, warns = process_certificate(
            test_id, sample_payload, export_pdf=True
        )

        # 1. Master template untouched
        assert file_sha256(MASTER_TEMPLATE_PATH) == sha_before

        # 2. Leading zeros preserved in ULR
        assert calc.full_ulr_no == "CC287826000000042F"

        # 3. Positive, negative, and zero Excel formula results (default 4 decimals: 0.0000)
        by_row = {r.row: r for r in calc.readings}
        assert by_row[39].bore_gauge_error == "0.0003"
        assert by_row[41].bore_gauge_error == "0.0006"
        assert by_row[43].bore_gauge_error == "-0.0002"
        assert by_row[45].bore_gauge_error == "0.0000"
        assert by_row[57].bore_gauge_error == "0.0020"
        assert calc.zero_error == "0SET"
        assert calc.adjacent_error == "0.0003"
        assert calc.wide_range_accuracy == "0.0020"

        # 4. Master validity expiry warning raised
        warn_fields = {w.field for w in warns}
        assert "master_2_validity" in warn_fields

        # 5. Inspect exported .xlsx formulas, hyphens, no stale data, assets preserved
        wb_f = openpyxl.load_workbook(str(xlsx_path), data_only=False)
        ws_f = wb_f["FRONT"]
        assert ws_f["H37"].value == "=E37"
        assert ws_f["M39"].value == "=H39-E39"
        assert ws_f["M41"].value == "=H41-E41"
        assert ws_f["M43"].value == "=H43-E43"
        assert ws_f["M45"].value == "=H45-E45"
        assert ws_f["M47"].value == "=H47-E47"
        assert ws_f["M49"].value == "=H49-E49"
        assert ws_f["M51"].value == "=H51-E51"
        assert ws_f["M53"].value == "=H53-E53"
        assert ws_f["M55"].value == "=H55-E55"
        assert ws_f["M57"].value == "=H57-E57"
        assert ws_f["M62"].value == "=FRONT!M39"
        assert ws_f["M63"].value == "=FRONT!M57"
        # Optional missing fields become '-'
        assert ws_f["K20"].value == "-"
        assert ws_f["P20"].value == "-"
        assert ws_f["P16"].value == "-"
        assert ws_f["P17"].value == "-"
        assert ws_f["P18"].value == "-"
        # Uncertainty value cleared (no previous customer's 2.4 leaking!)
        assert ws_f["J25"].value in (None, "")
        # Fixed master equipment unchanged
        assert "DIAL CALIBRATION TESTER" in str(ws_f["C29"].value)
        assert "AII-RS-02" in str(ws_f["J29"].value)
        assert "PLUNGER DIAL GAUGE" in str(ws_f["C31"].value)
        assert "AII-RS-09" in str(ws_f["J31"].value)
        # Hidden UNC sheet preserved and hidden
        assert "UNC (2)" in wb_f.sheetnames
        assert wb_f["UNC (2)"].sheet_state == "hidden"
        wb_f.close()

        # Verify cached values saved by Excel COM
        wb_v = openpyxl.load_workbook(str(xlsx_path), data_only=True)
        ws_v = wb_v["FRONT"]
        assert abs(float(ws_v["M39"].value) - 0.0003) < 1e-9
        assert abs(float(ws_v["M41"].value) - 0.0006) < 1e-9
        assert abs(float(ws_v["M43"].value) - (-0.0002)) < 1e-9
        assert abs(float(ws_v["M45"].value) - 0.0) < 1e-9
        assert abs(float(ws_v["M57"].value) - 0.0020) < 1e-9
        assert abs(float(ws_v["M63"].value) - 0.0020) < 1e-9
        wb_v.close()

        # Verify visual assets (header, footer, QR code, VML) preserved inside xlsx zip
        # Note: Excel COM normalizes custom media filenames (e.g. aii_hdr_wm.png -> image2.png) on save
        with zipfile.ZipFile(xlsx_path, "r") as z:
            names = set(z.namelist())
            png_sizes = sorted(
                z.getinfo(n).file_size for n in names if n.startswith("xl/media/") and n.endswith(".png")
            )
            assert len(png_sizes) >= 3  # QR code + header/watermark + footer
            assert png_sizes[-1] > 500_000  # High-res header/watermark PNG preserved
            assert any(n.startswith("xl/drawings/vmlDrawing") and n.endswith(".vml") for n in names)
            assert b"Picture 1" in z.read("xl/drawings/drawing1.xml")
            # No previous customer name anywhere in sheet1.xml or sharedStrings.xml
            s1_txt = z.read("xl/worksheets/sheet1.xml").decode("utf-8", errors="ignore")
            assert "KNITVEL" not in s1_txt
            if "xl/sharedStrings.xml" in names:
                ss_txt = z.read("xl/sharedStrings.xml").decode("utf-8", errors="ignore")
                assert "KNITVEL" not in ss_txt

        # 6. Verify PDF is strictly 1 A4 page (210x297 mm Portrait) with matching values
        assert pdf_path is not None and pdf_path.exists()
        assert png_path is not None and png_path.exists()
        pdf = pdfium.PdfDocument(str(pdf_path))
        try:
            assert len(pdf) == 1
            w_pt, h_pt = pdf[0].get_size()
            w_mm = w_pt * 25.4 / 72.0
            h_mm = h_pt * 25.4 / 72.0
            assert abs(w_mm - 210.0) < 2.0
            assert abs(h_mm - 297.0) < 2.0
            textpage = pdf[0].get_textpage()
            pdf_text = textpage.get_text_range()
            assert "CC287826000000042F" in pdf_text
            assert "ALPHA PRECISION" in pdf_text
            assert "-0.0002" in pdf_text
            assert "0.0003" in pdf_text
            assert "0SET" in pdf_text
            assert "KNITVEL" not in pdf_text
            assert "2.40" not in pdf_text
        finally:
            pdf.close()
    finally:
        if cert_dir.exists():
            shutil.rmtree(cert_dir)


def _get_admin_headers() -> dict:
    from app.auth import create_access_token
    from app.database import get_conn

    with get_conn() as conn:
        row = conn.execute(
            "SELECT id, username, role FROM users WHERE role = 'admin' AND is_active = 1 ORDER BY id ASC LIMIT 1"
        ).fetchone()
    assert row is not None, "Expected at least one active admin user after lifespan init"
    token = create_access_token(row["id"], row["username"], row["role"])
    return {"Authorization": f"Bearer {token}"}


def test_fastapi_endpoints():
    with TestClient(app) as client:
        r = client.get("/api/health")
        assert r.status_code == 200
        assert r.json()["status"] == "ok"

        # Unauthenticated requests to protected endpoints must return 401
        assert client.get("/api/config").status_code == 401
        assert client.get("/api/masters").status_code == 401
        assert client.get("/api/employees").status_code == 401
        assert client.get("/api/certificates").status_code == 401

        # Invalid JWT must return 401
        assert client.get("/api/config", headers={"Authorization": "Bearer invalid.jwt.token"}).status_code == 401

        headers = _get_admin_headers()

        cfg = client.get("/api/config", headers=headers)
        assert cfg.status_code == 200
        assert cfg.json()["uncertainty_excluded"] is True
        assert cfg.json()["ulr_template"]["prefix"] == "CC287826000"

        audit = client.get("/api/template/audit", headers=headers)
        assert audit.status_code == 200
        assert any(a["cell"] == "M41" for a in audit.json()["known_anomalies"])
        assert any(a["cell"] == "M57" for a in audit.json()["known_anomalies"])

        masters = client.get("/api/masters", headers=headers)
        assert masters.status_code == 200
        assert len(masters.json()) == 2

        emps = client.get("/api/employees", headers=headers)
        assert emps.status_code == 200
        assert len(emps.json()) >= 2

        # Verify all 127 instrument templates load cleanly
        tpls = client.get("/api/templates", headers=headers)
        assert tpls.status_code == 200
        assert len(tpls.json()) == 127

        # Create & delete a draft cert
        payload = CertificatePayload(customer_name="SMOKE TEST CUSTOMER", ulr_digits="099999")
        created = client.post("/api/certificates", json=payload.model_dump(), headers=headers)
        assert created.status_code == 200
        cid = created.json()["id"]
        assert created.json()["full_ulr_no"] == "CC287826000099999F"

        listed = client.get("/api/certificates?search=SMOKE", headers=headers)
        assert listed.status_code == 200
        assert any(c["id"] == cid for c in listed.json())

        deleted = client.delete(f"/api/certificates/{cid}", headers=headers)
        assert deleted.status_code == 200

        # Login rate limiting: 5 failed attempts -> 6th returns 429
        for _ in range(5):
            resp = client.post("/api/auth/login", json={"username": "nonexistent_rate_test", "password": "wrong"})
            assert resp.status_code == 401
        blocked = client.post("/api/auth/login", json={"username": "nonexistent_rate_test", "password": "wrong"})
        assert blocked.status_code == 429


def test_flexible_decimals_and_signature_upload(sample_payload: CertificatePayload):
    import io
    from PIL import Image, ImageDraw
    from app.excel_engine import _build_excel_decimal_format, _resolve_verified_signature
    from app.signatures import delete_signature_file, save_signature_image

    # 1. Verify flexible decimal format builder
    assert _build_excel_decimal_format(0, False) == "0"
    assert _build_excel_decimal_format(1, False) == "0.0"
    assert _build_excel_decimal_format(2, False) == "0.00"
    assert _build_excel_decimal_format(3, False) == "0.000"
    assert _build_excel_decimal_format(4, False) == "0.0000"
    assert _build_excel_decimal_format(5, False) == "0.00000"
    assert _build_excel_decimal_format(4, True) == "0.00##"
    assert _build_excel_decimal_format(5, True) == "0.00###"

    # 2. Verify JPEG signature upload converts cleanly to PNG and embeds into Excel/PDF
    img = Image.new("RGB", (320, 100), (255, 255, 255))
    d = ImageDraw.Draw(img)
    d.line([(20, 75), (90, 25), (150, 70), (220, 30), (300, 65)], fill=(15, 35, 130), width=5)
    buf = io.BytesIO()
    img.save(buf, format="JPEG")
    jpg_bytes = buf.getvalue()

    with TestClient(app) as client:
        headers = _get_admin_headers()
        up1 = client.post(
            "/api/signatures/upload?role=calibrated_by",
            files={"file": ("cal_sig.jpg", jpg_bytes, "image/jpeg")},
            headers=headers,
        )
        assert up1.status_code == 200
        sig_file_1 = up1.json()["filename"]
        assert sig_file_1.endswith(".png")

        # Test employee signature ownership guard
        emps = client.get("/api/employees", headers=headers).json()
        emp = emps[0]
        up_emp = client.post(
            f"/api/employees/{emp['id']}/signature",
            files={"file": ("emp_sig.jpg", jpg_bytes, "image/jpeg")},
            headers=headers,
        )
        assert up_emp.status_code == 200
        # Different name MUST NOT receive emp's signature!
        assert _resolve_verified_signature(None, emp["id"], "DIFFERENT PERSON") is None
        # Matching name MUST receive emp's signature!
        assert _resolve_verified_signature(None, emp["id"], emp["name"]) is not None
        client.delete(f"/api/employees/{emp['id']}/signature", headers=headers)

    test_id = 9997
    cert_dir = GENERATED_DIR / f"cert_{test_id}"
    try:
        p = sample_payload.model_copy(deep=True)
        p.err_decimals = 2
        p.obs_decimals = 2
        p.calibrated_by_signature_file = sig_file_1
        p.signatory_signature_file = sig_file_1
        calc, xlsx_path, pdf_path, png_path, _ = process_certificate(test_id, p, export_pdf=True)
        by_row = {r.row: r for r in calc.readings}
        assert by_row[45].bore_gauge_error == "0.00"
        assert by_row[57].bore_gauge_error == "0.00"
        assert png_path is not None and png_path.exists()
        # Verify both signatures were added inside drawing1.xml
        with zipfile.ZipFile(xlsx_path, "r") as z:
            dr = z.read("xl/drawings/drawing1.xml")
            assert b"Sig_CalibratedBy" in dr
            assert b"Sig_AuthorisedSignatory" in dr
    finally:
        delete_signature_file(sig_file_1)
        if cert_dir.exists():
            shutil.rmtree(cert_dir)
