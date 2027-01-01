@echo off
title Accurate India Instruments - Online Backend + Cloudflare Tunnel
cd /d "%~dp0"

echo ========================================================================
echo   Accurate India Instruments - Start Windows Backend + HTTPS Tunnel
echo ========================================================================
echo.

if not exist "inputs\BORE GAUGE.xlsx" (
  echo [WARNING] inputs\BORE GAUGE.xlsx not found inside Software_Certificate\
  if exist "..\inputs\BORE GAUGE.xlsx" (
    echo [INFO] Found ..\inputs\BORE GAUGE.xlsx - copying inputs folder here...
    xcopy /E /I /Y "..\inputs" "inputs" >nul
  ) else (
    echo [WARNING] Please copy your "inputs" folder into "%~dp0inputs"
    echo.
  )
)

echo [1/3] Checking cloudflared.exe...
if exist "cloudflared.exe" goto have_cf
if exist "cloudflared-windows-amd64.exe" (
  copy /Y "cloudflared-windows-amd64.exe" "cloudflared.exe" >nul
  goto have_cf
)
if exist "%USERPROFILE%\Downloads\cloudflared-windows-amd64.exe" (
  echo       Found in Downloads - copying to project folder...
  copy /Y "%USERPROFILE%\Downloads\cloudflared-windows-amd64.exe" "cloudflared.exe" >nul
  goto have_cf
)
echo       Downloading cloudflared-windows-amd64.exe from Cloudflare GitHub...
powershell -NoProfile -ExecutionPolicy Bypass -Command "[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12; Invoke-WebRequest -Uri 'https://github.com/cloudflare/cloudflared/releases/latest/download/cloudflared-windows-amd64.exe' -OutFile 'cloudflared.exe'"
if not exist "cloudflared.exe" (
  echo [ERROR] Download failed. Save cloudflared-windows-amd64.exe into "%~dp0" and run again.
  pause
  exit /b 1
)

:have_cf
echo       cloudflared.exe ready.
echo.

echo [2/3] Ensuring Pillow is installed for backend...
if exist "C:\Users\Vasanathakumar\AppData\Local\Python\bin\python.exe" (
  "C:\Users\Vasanathakumar\AppData\Local\Python\bin\python.exe" -m pip install -q "Pillow>=10.0.0"
) else (
  python -m pip install -q "Pillow>=10.0.0"
)
echo.

echo [3/3] Starting FastAPI backend in a new window...
start "AII FastAPI Backend" "%~dp0start_backend.bat"
timeout /t 4 /nobreak >nul

echo.
echo ========================================================================
echo   Starting Cloudflare HTTPS Tunnel to http://127.0.0.1:8000
echo   Copy the https://....trycloudflare.com URL shown below,
echo   add /api at the end, and set it as VITE_API_BASE_URL in Vercel!
echo   Keep BOTH windows open while using the live website.
echo ========================================================================
echo.
"%~dp0cloudflared.exe" tunnel --url http://127.0.0.1:8000
pause
