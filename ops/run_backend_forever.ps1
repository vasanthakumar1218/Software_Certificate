$ErrorActionPreference = "Continue"

$RepoRoot = Split-Path -Parent $PSScriptRoot
$BackendDir = Join-Path $RepoRoot "backend"
$LogFile = Join-Path $BackendDir "data\server.log"
New-Item -ItemType Directory -Path (Split-Path -Parent $LogFile) -Force | Out-Null
$PythonExe = "C:\Users\Vasanathakumar\AppData\Local\Python\bin\python.exe"
if (-not (Test-Path $PythonExe)) {
    $PythonExe = "python"
}

function Write-Log([string]$Msg) {
    $ts = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
    "$ts [backend-watchdog] $Msg" | Out-File -FilePath $LogFile -Append -Encoding utf8
}

Set-Location $BackendDir
Write-Log "Backend watchdog started (port 8001)."

while ($true) {
    $listening = Get-NetTCPConnection -LocalPort 8001 -State Listen -ErrorAction SilentlyContinue
    if ($listening) {
        Start-Sleep -Seconds 15
        continue
    }

    Write-Log "Starting FastAPI uvicorn on 127.0.0.1:8001..."
    try {
        & $PythonExe -m uvicorn app.main:app --host 127.0.0.1 --port 8001 *>> $LogFile
        Write-Log "uvicorn exited with code $LASTEXITCODE. Restarting in 5s..."
    }
    catch {
        Write-Log "uvicorn launch error: $($_.Exception.Message). Retrying in 5s..."
    }
    Start-Sleep -Seconds 5
}
