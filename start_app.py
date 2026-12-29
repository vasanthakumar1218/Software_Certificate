"""One-click launcher for Accurate India Instruments Bore Gauge Calibration Software.

Starts the FastAPI server (which serves both the REST API and the built React UI)
on http://127.0.0.1:8000 and opens the browser automatically.
"""
import sys
import threading
import time
import webbrowser
from pathlib import Path

ROOT = Path(__file__).resolve().parent
BACKEND_DIR = ROOT / "backend"
sys.path.insert(0, str(BACKEND_DIR))

import uvicorn  # noqa: E402


def _open_browser() -> None:
    time.sleep(1.5)
    webbrowser.open("http://127.0.0.1:8000")


if __name__ == "__main__":
    print("=" * 68)
    print("  Accurate India Instruments - Bore Gauge Calibration Certificate App")
    print("  Open in browser: http://127.0.0.1:8000")
    print("  Press Ctrl+C to stop.")
    print("=" * 68)
    threading.Thread(target=_open_browser, daemon=True).start()
    uvicorn.run("app.main:app", host="127.0.0.1", port=8000, app_dir=str(BACKEND_DIR))
