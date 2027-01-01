$ErrorActionPreference = "Stop"

$OpsDir = $PSScriptRoot
$BackendScript = Join-Path $OpsDir "run_backend_forever.ps1"
$TunnelScript = Join-Path $OpsDir "run_tunnel_forever.ps1"
$BackupScript = Join-Path $OpsDir "backup_data.ps1"

$Principal = New-ScheduledTaskPrincipal -UserId $env:USERNAME -LogonType Interactive -RunLevel Limited
$Settings = New-ScheduledTaskSettingsSet `
    -AllowStartIfOnBatteries `
    -DontStopIfGoingOnBatteries `
    -RestartCount 999 `
    -RestartInterval (New-TimeSpan -Minutes 1) `
    -ExecutionTimeLimit (New-TimeSpan -Days 3650) `
    -StartWhenAvailable

$PSExe = Join-Path $env:SystemRoot "System32\WindowsPowerShell\v1.0\powershell.exe"
if (-not (Test-Path $PSExe)) { $PSExe = "powershell.exe" }

# 1. FastAPI Backend (port 8001) on logon
$BackendAction = New-ScheduledTaskAction -Execute $PSExe -Argument "-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File `"$BackendScript`""
$LogonTrigger = New-ScheduledTaskTrigger -AtLogOn -User $env:USERNAME
Register-ScheduledTask -TaskName "AII_Backend_8001" -Action $BackendAction -Trigger $LogonTrigger -Principal $Principal -Settings $Settings -Force | Out-Null

# 2. Permanent Tunnel Watchdog on logon
$TunnelAction = New-ScheduledTaskAction -Execute $PSExe -Argument "-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File `"$TunnelScript`""
Register-ScheduledTask -TaskName "AII_Tunnel_Permanent" -Action $TunnelAction -Trigger $LogonTrigger -Principal $Principal -Settings $Settings -Force | Out-Null

# 3. Daily Backup at 23:00
$BackupAction = New-ScheduledTaskAction -Execute $PSExe -Argument "-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File `"$BackupScript`""
$DailyTrigger = New-ScheduledTaskTrigger -Daily -At 11:00PM
Register-ScheduledTask -TaskName "AII_Daily_Backup" -Action $BackupAction -Trigger $DailyTrigger -Principal $Principal -Settings $Settings -Force | Out-Null

Write-Output "Registered Windows Scheduled Tasks: AII_Backend_8001, AII_Tunnel_Permanent, AII_Daily_Backup"
