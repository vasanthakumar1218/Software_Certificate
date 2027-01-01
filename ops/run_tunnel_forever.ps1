$ErrorActionPreference = "Continue"

$RepoRoot = Split-Path -Parent $PSScriptRoot
$EnvFile = Join-Path $PSScriptRoot "tunnel.env"
$LogFile = Join-Path $RepoRoot "backend\data\tunnel.log"
New-Item -ItemType Directory -Path (Split-Path -Parent $LogFile) -Force | Out-Null

function Write-Log([string]$Msg) {
    $ts = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
    "$ts [tunnel-watchdog] $Msg" | Out-File -FilePath $LogFile -Append -Encoding utf8
}

if (-not (Test-Path $EnvFile)) {
    Write-Log "Missing ops\tunnel.env. Copy ops\tunnel.env.example to ops\tunnel.env and configure TUNNEL_MODE."
    exit 1
}

$cfg = @{}
Get-Content $EnvFile | ForEach-Object {
    $line = $_.Trim()
    if ($line -and -not $line.StartsWith("#") -and $line.Contains("=")) {
        $parts = $line.Split("=", 2)
        $cfg[$parts[0].Trim()] = $parts[1].Trim()
    }
}

$mode = ($cfg["TUNNEL_MODE"] | ForEach-Object { $_.ToLower() })
Write-Log "Tunnel watchdog started in mode '$mode'."

while ($true) {
    try {
        if ($mode -eq "tailscale") {
            $tsExe = if ($cfg["TAILSCALE_EXE"]) { $cfg["TAILSCALE_EXE"] } else { "tailscale" }
            & $tsExe funnel --bg 8001 *>> $LogFile
            Write-Log "Verified Tailscale Funnel -> http://127.0.0.1:8001."
            Start-Sleep -Seconds 60
        }
        elseif ($mode -eq "ngrok") {
            $ngExe = if ($cfg["NGROK_EXE"]) { $cfg["NGROK_EXE"] } else { "ngrok" }
            $domain = $cfg["NGROK_DOMAIN"]
            if (-not $domain) {
                Write-Log "NGROK_DOMAIN is empty in ops\tunnel.env."
                Start-Sleep -Seconds 30
                continue
            }
            Write-Log "Starting ngrok static domain $domain -> 127.0.0.1:8001..."
            & $ngExe http 8001 --domain=$domain --log=stdout *>> $LogFile
            Write-Log "ngrok exited ($LASTEXITCODE). Restarting in 5s..."
            Start-Sleep -Seconds 5
        }
        elseif ($mode -eq "cloudflare") {
            $cfExe = if ($cfg["CLOUDFLARED_EXE"]) { $cfg["CLOUDFLARED_EXE"] } else { "cloudflared" }
            $tName = $cfg["CF_TUNNEL_NAME"]
            if (-not $tName) {
                Write-Log "CF_TUNNEL_NAME is empty in ops\tunnel.env."
                Start-Sleep -Seconds 30
                continue
            }
            Write-Log "Starting Cloudflare Named Tunnel '$tName'..."
            & $cfExe tunnel run $tName *>> $LogFile
            Write-Log "cloudflared exited ($LASTEXITCODE). Restarting in 5s..."
            Start-Sleep -Seconds 5
        }
        else {
            Write-Log "Unsupported TUNNEL_MODE '$mode'. Use tailscale, ngrok, or cloudflare."
            Start-Sleep -Seconds 30
        }
    }
    catch {
        Write-Log "Tunnel error: $($_.Exception.Message). Retrying in 10s..."
        Start-Sleep -Seconds 10
    }
}
