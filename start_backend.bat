@echo off
title Accurate India Instruments - Bore Gauge Calibration Server
echo ========================================================================
echo   Accurate India Instruments - Bore Gauge Calibration Certificate App
echo ========================================================================
echo.
echo Starting FastAPI backend + built React UI at http://127.0.0.1:8000
echo Keep this window open while using the software. Press Ctrl+C to stop.
echo.
cd /d "%~dp0backend"
"C:\Users\Vasanathakumar\AppData\Local\Python\bin\python.exe" -m uvicorn app.main:app --host 127.0.0.1 --port 8000
if errorlevel 1 (
  echo.
  echo Trying system python...
  python -m uvicorn app.main:app --host 127.0.0.1 --port 8000
)
pause
