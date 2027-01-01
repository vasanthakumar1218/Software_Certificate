"""Application configuration and file paths."""
from pathlib import Path
import os

# Root workspace is SOFTWARE_CERTIFICATE/ (parent of backend/); original untouched
# calibration templates may live in WORKSPACE_DIR/inputs or the parent folder's inputs/.
BACKEND_DIR = Path(__file__).resolve().parent.parent
WORKSPACE_DIR = BACKEND_DIR.parent

# Original untouched reference files (NEVER overwrite these!)
_LOCAL_INPUTS_DIR = WORKSPACE_DIR / "inputs"
_PARENT_INPUTS_DIR = WORKSPACE_DIR.parent / "inputs"


def _resolve_inputs_dir() -> Path:
    env_dir = os.getenv("INPUTS_DIR")
    if env_dir:
        return Path(env_dir)
    if (_LOCAL_INPUTS_DIR / "BORE GAUGE.xlsx").exists():
        return _LOCAL_INPUTS_DIR
    if (_PARENT_INPUTS_DIR / "BORE GAUGE.xlsx").exists():
        return _PARENT_INPUTS_DIR
    if _LOCAL_INPUTS_DIR.exists():
        return _LOCAL_INPUTS_DIR
    if _PARENT_INPUTS_DIR.exists():
        return _PARENT_INPUTS_DIR
    return _LOCAL_INPUTS_DIR


INPUTS_DIR = _resolve_inputs_dir()
MASTER_TEMPLATE_PATH = Path(
    os.getenv("BORE_GAUGE_TEMPLATE_PATH", str(INPUTS_DIR / "BORE GAUGE.xlsx"))
)
REFERENCE_PDF_PATH = Path(
    os.getenv("BORE_GAUGE_REFERENCE_PDF", str(INPUTS_DIR / "BORE GAUGE.pdf"))
)

# Runtime data & generated outputs
DATA_DIR = BACKEND_DIR / "data"
GENERATED_DIR = BACKEND_DIR / "generated"
SIGNATURES_DIR = DATA_DIR / "signatures"
SQLITE_DB_PATH = DATA_DIR / "bore_gauge.db"

# Future PostgreSQL support via env var (SQLite used by default)
DATABASE_URL = os.getenv("DATABASE_URL", f"sqlite:///{SQLITE_DB_PATH.as_posix()}")

# Frontend static build directory (served optionally by FastAPI)
FRONTEND_DIST_DIR = WORKSPACE_DIR / "frontend" / "dist"

# Ensure runtime directories exist
DATA_DIR.mkdir(parents=True, exist_ok=True)
GENERATED_DIR.mkdir(parents=True, exist_ok=True)
SIGNATURES_DIR.mkdir(parents=True, exist_ok=True)

# Uncertainty display setting:
# Prompt Section 9: leave uncertainty value blank in draft output while keeping
# the row's allocated space unchanged.
# If True, clears only J25 (value). If False, clears I25:K25 so no dangling '± µm' appears.
UNCERTAINTY_CLEAR_VALUE_ONLY = False

# Excel template constants
CERT_SHEET_NAME = "FRONT"
HIDDEN_UNC_SHEET_NAME = "UNC (2)"
PRINT_AREA_ADDRESS = "$C$7:$S$79"

# Date format used in original certificate
CERT_DATE_FORMAT = "%d.%m.%Y"

# Default certificate instrument description
DEFAULT_INSTRUMENT_DESCRIPTION = "Bore Gauge"

# Designation dropdown presets
CALIBRATED_BY_DESIGNATIONS = [
    "CALIBRATION ENGINEER",
    "TECHNICAL ENGINEER",
    "SENIOR CALIBRATION ENGINEER",
    "OTHER",
]

SIGNATORY_DESIGNATIONS = [
    "TEAM LEADER",
    "QUALITY MANAGER",
    "TECHNICAL MANAGER",
    "TM",
    "OTHER",
]
