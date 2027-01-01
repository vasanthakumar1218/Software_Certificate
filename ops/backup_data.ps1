$ErrorActionPreference = "Stop"

$RepoRoot = Split-Path -Parent $PSScriptRoot
$DataDir = Join-Path $RepoRoot "backend\data"
$GeneratedDir = Join-Path $RepoRoot "backend\generated"
$DbPath = Join-Path $DataDir "bore_gauge.db"

$BackupRoot = if ($env:BACKUP_ROOT) { $env:BACKUP_ROOT } else { "D:\downlods v\SOFTWARE_CERTIFICATE_BACKUPS" }
$Stamp = (Get-Date).ToString("yyyy-MM-dd_HHmmss")
$DestDir = Join-Path $BackupRoot $Stamp
New-Item -ItemType Directory -Path $DestDir -Force | Out-Null

# Restrict backup folder permissions to current user, SYSTEM, and Administrators
$IcaclsExe = Join-Path $env:SystemRoot "System32\icacls.exe"
if (-not (Test-Path $IcaclsExe)) { $IcaclsExe = "icacls" }
& $IcaclsExe $BackupRoot /inheritance:r /grant:r "${env:USERNAME}:(OI)(CI)F" "SYSTEM:(OI)(CI)F" "Administrators:(OI)(CI)F" | Out-Null

$PythonExe = "C:\Users\Vasanathakumar\AppData\Local\Python\bin\python.exe"
if (-not (Test-Path $PythonExe)) {
    $PythonExe = "python"
}

# 1. Safe hot-backup of SQLite database (works while FastAPI is running)
if (Test-Path $DbPath) {
    $DbBackup = Join-Path $DestDir "bore_gauge.db"
    & $PythonExe -c "import sqlite3; src=sqlite3.connect(r'$DbPath'); dst=sqlite3.connect(r'$DbBackup'); src.backup(dst); dst.close(); src.close()"
}

# 2. Backup signatures & auth secret (if present)
$SigDir = Join-Path $DataDir "signatures"
if (Test-Path $SigDir) {
    Copy-Item -Path $SigDir -Destination (Join-Path $DestDir "signatures") -Recurse -Force
}
$SecretFile = Join-Path $DataDir ".auth_secret"
if (Test-Path $SecretFile) {
    Copy-Item -Path $SecretFile -Destination (Join-Path $DestDir ".auth_secret") -Force
}

# 3. Backup generated Excel & PDF certificates
if (Test-Path $GeneratedDir) {
    Copy-Item -Path $GeneratedDir -Destination (Join-Path $DestDir "generated") -Recurse -Force
}

# 4. Retain latest 30 backups
$AllBackups = Get-ChildItem -Path $BackupRoot -Directory | Sort-Object Name -Descending
if ($AllBackups.Count -gt 30) {
    $AllBackups | Select-Object -Skip 30 | Remove-Item -Recurse -Force
}

Write-Output "Backup completed: $DestDir"
