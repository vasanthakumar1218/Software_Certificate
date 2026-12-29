# Bore Gauge Calibration Certificate Automation Software
**Accurate India Instruments**

A full-stack automation web application that generates **Bore Gauge Calibration Certificates** directly from the original `inputs/BORE GAUGE.xlsx` master template using **Microsoft Excel COM (`pywin32`)** as the authoritative formula calculation and A4 PDF rendering engine.

> **Scope Note:** Measurement uncertainty data entry and calculation are **explicitly excluded** from this version. The hidden `UNC (2)` worksheet and its formulas remain untouched in the master workbook, and the uncertainty display value on generated certificates is left blank while preserving the row's exact allocated space.

---

## Architecture & Tech Stack

| Layer | Technology |
|---|---|
| **Frontend** | React 18, TypeScript, Vite, Lucide Icons, Responsive CSS (light-blue editable fields) |
| **Backend** | Python 3.14, FastAPI, Uvicorn, Pydantic v2 |
| **Excel Engine** | ZIP-safe surgical XML updater (preserves 100% of VML headers/footers, logos, QR code, styles, borders, merged cells, rich text, hidden `UNC (2)` sheet) + **Microsoft Excel COM (`pywin32`)** for authoritative formula recalculation & single-page A4 PDF export |
| **Preview Engine** | `pypdfium2` rendering page 1 directly from the Excel-exported PDF |
| **Database** | SQLite (`backend/data/bore_gauge.db`) — structured for straightforward PostgreSQL migration |

---

## Key Template Integrity Guarantees

1. **Untouched Master Template:** `inputs/BORE GAUGE.xlsx` is opened strictly read-only (`SHA-256: 857f0a1007029068c15326ea73e1d4ed52e556a93cb878033736feeee0382367`). Every certificate creates a separate working copy under `backend/generated/cert_<id>/`.
2. **Ghost Shape Cleanup (Working Copy Only):** The original template's `xl/drawings/drawing1.xml` contains **35,760 duplicated empty (`<a:t>`-less) Text Box ghost shapes** (~50 MB uncompressed). On each *working copy*, only those zero-text ghost boxes are removed, reducing XML size from 50 MB to ~8 KB while preserving all **6 black divider `Line` shapes** and the **QR code (`Picture 1`)**.
3. **100% Header/Footer & Asset Preservation:** Original VML legacy header/footer images (`xl/media/aii_hdr_wm.png`, `xl/media/aii_ftr.png`), QR code (`xl/media/image1.png`), OLE objects, styles, merged cells, row heights, column widths, and print area (`FRONT!$C$7:$S$79`, A4 Portrait 1×1 page) are preserved byte-for-byte.
4. **No Frontend Math Override:** All Bore Gauge Error, Adjacent Error, and Wide Range Accuracy results are read straight back from Microsoft Excel after `CalculateFullRebuild()`.

---

## Formula Audit Findings in Original `inputs/BORE GAUGE.xlsx`

Per project policy, **no existing formula was silently changed**. The following anomalies were detected in the original master template and are transparently surfaced in both the API (`GET /api/template/audit`) and the UI **Formula Audit** modal:

| Cell | Field | Finding in Master Template | App Behavior |
|---|---|---|---|
| `M41` | Bore Gauge Error (Row 41 / 0.2 mm) | **MISSING FORMULA** — contains hardcoded `0.0006` | Previous sample value cleared on new certificates; flagged for technical verification |
| `M57` | Bore Gauge Error (Row 57 / 1.0 mm) | **MISSING FORMULA** — contains hardcoded `0.0024` (while sample `H57=1.2004`, `E57=1.0`) | Previous sample value cleared on new certificates; flagged for technical verification |
| `M62` | Adjacent Error | Formula `=FRONT!M39` (references only the first reading row) | Preserved unchanged; flagged for technical verification |
| `M63` | Wide Range Accuracy | Formula `=FRONT!M57` (depends on `M57`, which lacks a formula) | Preserved unchanged; evaluates to `0.0000` until template `M57` is fixed |

All other error cells (`H37`, `M39`, `M43`, `M45`, `M47`, `M49`, `M51`, `M53`, `M55`) retain their original live Excel formulas (`=E37`, `=H39-E39`, etc.).

---

## Verified Cell Mapping (`FRONT` Sheet)

| Section | Field | Cell / Range | Notes |
|---|---|---|---|
| Title | Instrument Description | `C7` | Rich text preserved for default `Bore Gauge` |
| Certificate Info | ULR Number | `P8` (`P8:R9`) | Prefix `CC287826000` + 6 digits (leading zeros kept) + suffix `F` |
| Certificate Info | Date of Calibration | `P10` (`P10:Q10`) | Text format `DD.MM.YYYY` |
| Certificate Info | Next Calibration Due | `P11` (`P11:R11`) | Text format `DD.MM.YYYY` |
| Certificate Info | Issued Date | `P12` (`P12:Q12`) | Text format `DD.MM.YYYY` |
| Customer Info | Name & Address | `C15:C18` | Auto-wrapped across cols `C:J`, max 4 rows (overflow warning emitted, no rows inserted) |
| Customer Info | DC Number | `K20` (`K20:N20`) | Optional → `-` if blank |
| Customer Info | DC Date | `P20` (`P20:Q20`) | Optional → `-` if blank |
| Customer Info | Date of Receipt | `I21` (`I21:L21`) | `DD.MM.YYYY` |
| Instrument Info | Range | `P15` | Mandatory |
| Instrument Info | Serial Number (SL NO.) | `P16` | Optional → `-` if blank |
| Instrument Info | Make | `P17` | Optional → `-` if blank |
| Instrument Info | Identification No | `P18` (`P18:Q18`) | Optional → `-` if blank |
| Instrument Info | SRF / Certificate No | `P21` (`P21:Q21`) | Mandatory |
| Instrument Info | Condition of Item | `I22` | Mandatory (`K22` space cleared) |
| Uncertainty | Uncertainty Display | `I25:K25` | Cleared in draft output; row 25 space preserved |
| Master #1 | Traceability / Validity | `M29` / `Q29` | Multiline traceability; `C29/G29/J29` locked |
| Master #2 | Traceability / Validity | `M31` / `Q31` | Multiline traceability; `C31/G31/J31` locked |
| Readings | Zero Setting | `E37` / `H37` / `M37` | `H37` (`=E37`), `M37` (`0SET`) preserved |
| Readings | 10 Reading Rows | `E{r}` / `H{r}` / `M{r}` | Rows `39, 41, 43, 45, 47, 49, 51, 53, 55, 57` |
| Summary | Adjacent Error | `M62` (`M62:O62`) | Read-only Excel formula `=FRONT!M39` |
| Summary | Wide Range Accuracy | `M63` (`M63:O63`) | Read-only Excel formula `=FRONT!M57` |
| Calibrated By | Name / Designation | `C76` / `C77` | Left-aligned clear of QR code |
| Authorised Signatory | Name / Designation | `N76` / `O77` | Right-aligned above footer |

---

## Installation & Running

### Prerequisites
- Windows 10/11 with **Microsoft Excel** installed (Office 2016/2019/2021/365)
- **Python 3.11+**
- **Node.js 18+** (only needed if rebuilding/developing the frontend)

### 1. Install Backend Dependencies
```powershell
cd "d:\downlods v\backend"
pip install -r requirements.txt
```

### 2. Install & Build Frontend (Already Built in `frontend/dist`)
```powershell
cd "d:\downlods v\frontend"
npm install
npm run build
```

### 3. Run the Application
Double-click **`start_backend.bat`** (or run from terminal):
```powershell
cd "d:\downlods v\backend"
python -m uvicorn app.main:app --host 127.0.0.1 --port 8000
```
Open **http://127.0.0.1:8000** in your browser. Both the REST API (`/api/*`) and the compiled React UI (`/`) are served from one server!

For frontend hot-reload development, also run `start_frontend_dev.bat` and open **http://localhost:5173**.

---

## Running Automated Verification Tests

```powershell
cd "d:\downlods v"
python -m pytest -v backend/tests/test_automation.py
```

The suite verifies:
- Master template SHA-256 unchanged
- Live Excel formulas intact & cached values updated via real Microsoft Excel COM
- Positive, negative, and zero readings accurately calculated
- Optional missing fields default to `-`
- Long addresses wrap within `C15:C18` without inserting Excel rows & emit warning
- No previous customer data (`KNITVEL`, `2.40`, `0.0006`, `0.0024`) leaks into new outputs
- Header/footer PNGs, VML drawings, QR code, and hidden `UNC (2)` sheet preserved
- Exported PDF is strictly 1 A4 page (210×297 mm Portrait) matching Excel results
- Master validity expiration / coverage warnings
- FastAPI CRUD, audit, and export endpoints

---

## API Endpoints Summary

- `GET /api/health` — Service health check
- `GET /api/config` — ULR template prefix/suffix, designations, template SHA-256
- `GET /api/template/audit` — Read-only formula & sheet audit
- `GET /api/masters` | `PUT /api/masters/{slot}` — Manage master equipment traceability & validity
- `GET /api/employees` | `POST /api/employees` | `PUT /api/employees/{id}` | `DELETE /api/employees/{id}` — Manage authorized employees & signatories
- `GET /api/certificates?search=` — List/search certificates
- `POST /api/certificates` | `GET /api/certificates/{id}` | `PUT /api/certificates/{id}` | `DELETE /api/certificates/{id}` — Draft CRUD
- `POST /api/certificates/{id}/calculate` — Populate Excel working copy, recalculate via COM, export A4 PDF & PNG preview
- `GET /api/certificates/{id}/export/excel` — Download completed `.xlsx`
- `GET /api/certificates/{id}/export/pdf` — Download (or `?inline=true` view/print) A4 `.pdf`
- `GET /api/certificates/{id}/preview` — Fetch rendered preview PNG

---

## Future Extensibility
- Add additional instruments (e.g. Micrometer, Vernier Caliper, Height Gauge) by adding a declarative mapping module alongside `backend/app/cell_mapping.py`.
- Switch from SQLite to PostgreSQL by pointing `DATABASE_URL` to your PostgreSQL instance.
- Plug in a separate Uncertainty Evaluation module later without refactoring the certificate engine.
