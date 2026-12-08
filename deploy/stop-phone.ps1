<#
.SYNOPSIS
    Stop the PO Tracker dev server and the Cloudflare quick tunnel started by start-phone.
#>
[CmdletBinding()]
param()

$ErrorActionPreference = "SilentlyContinue"

$projectDir = Split-Path -Parent $PSScriptRoot
$runDir     = Join-Path $projectDir ".run"
$pidFile    = Join-Path $runDir "pids.json"
$urlFile    = Join-Path $runDir "phone-url.txt"

Write-Host ""
Write-Host "  Stopping PO Tracker and its tunnel..." -ForegroundColor Yellow

if (Test-Path -LiteralPath $pidFile) {
    try {
        $pids = Get-Content -LiteralPath $pidFile -Raw | ConvertFrom-Json
        foreach ($id in @($pids.django, $pids.tunnel)) {
            if ($id) { Stop-Process -Id $id -Force -ErrorAction SilentlyContinue }
        }
    } catch { }
}

Get-CimInstance Win32_Process -Filter "Name='python.exe'" -ErrorAction SilentlyContinue |
    Where-Object { $_.CommandLine -match 'manage\.py\s+runserver' } |
    ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }

Get-CimInstance Win32_Process -Filter "Name='cloudflared.exe'" -ErrorAction SilentlyContinue |
    Where-Object { $_.CommandLine -match '--url\s+http' } |
    ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }

Remove-Item -LiteralPath $pidFile -Force -ErrorAction SilentlyContinue
Remove-Item -LiteralPath $urlFile -Force -ErrorAction SilentlyContinue

Start-Sleep -Milliseconds 500

$port = Get-NetTCPConnection -LocalPort 8000 -State Listen -ErrorAction SilentlyContinue
if ($port) {
    Write-Host "  Something is still listening on port 8000 (PID $($port.OwningProcess))." -ForegroundColor Red
} else {
    Write-Host "  Stopped. Port 8000 is free and the phone link no longer works." -ForegroundColor Green
}
Write-Host ""
