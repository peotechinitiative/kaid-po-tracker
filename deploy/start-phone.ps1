<#
.SYNOPSIS
    Start the PO Tracker and a Cloudflare quick tunnel, then print the URL for your phone.

.DESCRIPTION
    Double-click start-phone.bat instead of running this directly.

    The tunnel URL changes every time this starts, because it is an account-less
    "quick tunnel". The URL is printed, copied to the clipboard, saved to
    .run\phone-url.txt and opened in your browser.

    The window stays open while both processes run. Press Q (or close the window)
    to stop them. If you close the window without stopping, run stop-phone.bat.

.PARAMETER DebugMode
    Run with DEBUG=1. Django then shows detailed error pages - handy while
    working, but do not leave it on for a public tunnel.

.PARAMETER NoBrowser
    Do not open the URL in the default browser.

.PARAMETER Port
    Local port for the Django server. Default 8000.
#>
[CmdletBinding()]
param(
    [switch]$DebugMode,
    [switch]$NoBrowser,
    [int]$Port = 8000
)

$ErrorActionPreference = "Stop"

$projectDir = Split-Path -Parent $PSScriptRoot
Set-Location $projectDir

$runDir     = Join-Path $projectDir ".run"
$djangoLog  = Join-Path $runDir "django.log"
$djangoErr  = Join-Path $runDir "django-error.log"
$tunnelLog  = Join-Path $runDir "tunnel.log"
$tunnelErr  = Join-Path $runDir "tunnel-error.log"
$urlFile    = Join-Path $runDir "phone-url.txt"
$pidFile    = Join-Path $runDir "pids.json"
New-Item -ItemType Directory -Force -Path $runDir | Out-Null

function Write-Step($text) {
    Write-Host ("  " + $text)
}

function Get-CloudflaredPath {
    $candidates = @(
        (Join-Path ${env:ProgramFiles(x86)} "cloudflared\cloudflared.exe"),
        (Join-Path $env:ProgramFiles "cloudflared\cloudflared.exe"),
        (Join-Path $env:LOCALAPPDATA "Microsoft\WinGet\Links\cloudflared.exe")
    )
    foreach ($candidate in $candidates) {
        if ($candidate -and (Test-Path -LiteralPath $candidate)) { return $candidate }
    }
    $command = Get-Command cloudflared.exe -ErrorAction SilentlyContinue
    if ($command) { return $command.Source }
    return $null
}

function Stop-OldProcesses {
    # Only the dev server and quick tunnels: a named tunnel service is left alone.
    Get-CimInstance Win32_Process -Filter "Name='python.exe'" -ErrorAction SilentlyContinue |
        Where-Object { $_.CommandLine -match 'manage\.py\s+runserver' } |
        ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }

    Get-CimInstance Win32_Process -Filter "Name='cloudflared.exe'" -ErrorAction SilentlyContinue |
        Where-Object { $_.CommandLine -match '--url\s+http' } |
        ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }

    Start-Sleep -Milliseconds 800
}

function Wait-ForHealth($url, $seconds) {
    $deadline = (Get-Date).AddSeconds($seconds)
    while ((Get-Date) -lt $deadline) {
        try {
            $response = Invoke-WebRequest -Uri $url -UseBasicParsing -TimeoutSec 3
            if ($response.StatusCode -eq 200) { return $true }
        } catch {
            Start-Sleep -Milliseconds 600
        }
    }
    return $false
}

function Find-TunnelUrl {
    foreach ($file in @($tunnelLog, $tunnelErr)) {
        if (-not (Test-Path -LiteralPath $file)) { continue }
        $match = Select-String -LiteralPath $file -Pattern 'https://[a-z0-9-]+\.trycloudflare\.com' -AllMatches -ErrorAction SilentlyContinue |
            Select-Object -First 1
        if ($match) { return $match.Matches[0].Value }
    }
    return $null
}

function Show-LogTail($path, $lines = 12) {
    if (Test-Path -LiteralPath $path) {
        Write-Host ""
        Write-Host "  Last lines of $path" -ForegroundColor DarkGray
        Get-Content -LiteralPath $path -Tail $lines | ForEach-Object { Write-Host ("  | " + $_) -ForegroundColor DarkGray }
    }
}

Write-Host ""
Write-Host "  PO Tracker - phone access" -ForegroundColor Cyan
Write-Host "  =========================" -ForegroundColor DarkGray
Write-Host ""

$python = Join-Path $projectDir ".venv\Scripts\python.exe"
if (-not (Test-Path -LiteralPath $python)) {
    Write-Host "  The virtual environment is missing: $python" -ForegroundColor Red
    Write-Host "  Create it first:" -ForegroundColor Yellow
    Write-Host "    python -m venv .venv"
    Write-Host "    .\.venv\Scripts\python.exe -m pip install -r requirements.txt"
    exit 1
}

$cloudflared = Get-CloudflaredPath
if (-not $cloudflared) {
    Write-Host "  cloudflared was not found." -ForegroundColor Red
    Write-Host "  Install it once with:  winget install --id Cloudflare.cloudflared" -ForegroundColor Yellow
    exit 1
}

Write-Step "Project:    $projectDir"
Write-Step "cloudflared: $cloudflared"

Write-Step "Stopping any previous server or tunnel..."
Stop-OldProcesses

$debug = if ($DebugMode) { "1" } else { "0" }
$env:DEBUG = $debug
$env:ALLOWED_HOSTS = "*"
$env:CSRF_TRUSTED_ORIGINS = "https://*.trycloudflare.com,https://po-tracker.ermine-solfege.ts.net,http://100.96.215.42:$Port,http://127.0.0.1:$Port,http://localhost:$Port"
$env:LOG_LEVEL = if ($DebugMode) { "INFO" } else { "WARNING" }

function Invoke-PythonStep($arguments, $logName) {
    # Start-Process instead of "&": PS 5.1 turns native stderr into terminating
    # errors while $ErrorActionPreference is Stop.
    $out = Join-Path $runDir "$logName.log"
    $err = Join-Path $runDir "$logName-error.log"
    $process = Start-Process -FilePath $python -ArgumentList $arguments `
        -WorkingDirectory $projectDir -WindowStyle Hidden -PassThru -Wait `
        -RedirectStandardOutput $out -RedirectStandardError $err
    return @{ Code = $process.ExitCode; Out = $out; Err = $err }
}

Write-Step "Applying database migrations..."
$migrate = Invoke-PythonStep @("manage.py", "migrate", "--noinput") "migrate"
if ($migrate.Code -ne 0) {
    Write-Host "  Migration failed. See .run\migrate.log" -ForegroundColor Red
    Show-LogTail $migrate.Err 20
    Show-LogTail $migrate.Out 20
    exit 1
}

if ($debug -eq "0") {
    Write-Step "Rebuilding static files..."
    $collect = Invoke-PythonStep @("manage.py", "collectstatic", "--noinput") "collectstatic"
    if ($collect.Code -ne 0) {
        Write-Host "  collectstatic failed. See .run\collectstatic.log" -ForegroundColor Red
        Show-LogTail $collect.Err 20
        exit 1
    }
}

Write-Step "Starting Django on 127.0.0.1:$Port ..."
$django = Start-Process -FilePath $python `
    -ArgumentList @("manage.py", "runserver", "127.0.0.1:$Port", "--noreload") `
    -WorkingDirectory $projectDir -WindowStyle Hidden -PassThru `
    -RedirectStandardOutput $djangoLog -RedirectStandardError $djangoErr

if (-not (Wait-ForHealth "http://127.0.0.1:$Port/health" 45)) {
    Write-Host "  Django did not answer on port $Port." -ForegroundColor Red
    Show-LogTail $djangoErr 20
    Show-LogTail $djangoLog 20
    Stop-Process -Id $django.Id -Force -ErrorAction SilentlyContinue
    exit 1
}

Write-Step "Opening the Cloudflare tunnel..."
$tunnel = Start-Process -FilePath $cloudflared `
    -ArgumentList @("tunnel", "--url", "http://127.0.0.1:$Port", "--no-autoupdate") `
    -WorkingDirectory $projectDir -WindowStyle Hidden -PassThru `
    -RedirectStandardOutput $tunnelLog -RedirectStandardError $tunnelErr

$url = $null
$deadline = (Get-Date).AddSeconds(45)
while ((Get-Date) -lt $deadline -and -not $url) {
    Start-Sleep -Milliseconds 700
    $url = Find-TunnelUrl
}

if (-not $url) {
    Write-Host "  The tunnel did not report a URL." -ForegroundColor Red
    Show-LogTail $tunnelErr 20
    Show-LogTail $tunnelLog 20
    Stop-Process -Id $tunnel.Id -Force -ErrorAction SilentlyContinue
    Stop-Process -Id $django.Id -Force -ErrorAction SilentlyContinue
    exit 1
}

Write-Step "Checking the public address (can take a minute)..."
$reachable = Wait-ForHealth "$url/health" 90

Set-Content -LiteralPath $urlFile -Value $url -Encoding utf8
try { Set-Clipboard -Value $url } catch { }

@{ django = $django.Id; tunnel = $tunnel.Id; url = $url; started = (Get-Date).ToString("s") } |
    ConvertTo-Json | Set-Content -LiteralPath $pidFile -Encoding utf8

Write-Host ""
Write-Host "  ---------------------------------------------" -ForegroundColor DarkGray
Write-Host "   Open this on your phone:" -ForegroundColor Green
Write-Host ""
Write-Host "   $url" -ForegroundColor White
Write-Host ""
Write-Host "  ---------------------------------------------" -ForegroundColor DarkGray
if ($reachable) {
    Write-Host "   Address is live and answering." -ForegroundColor Green
} else {
    Write-Host "   Tunnel is up but has not answered yet - give it a minute." -ForegroundColor Yellow
}
Write-Host "   URL copied to the clipboard and saved in .run\phone-url.txt" -ForegroundColor DarkGray
Write-Host "   This link changes every time you start. It is public: anyone" -ForegroundColor DarkGray
Write-Host "   with it sees the login page, so keep it to yourself." -ForegroundColor DarkGray
Write-Host ""

if (-not $NoBrowser) {
    try { Start-Process $url } catch { }
}

Write-Host "  Keep this window open while you use the app." -ForegroundColor Cyan
Write-Host "  Press Q to stop the app and the tunnel." -ForegroundColor Cyan
Write-Host ""

$stoppedByUser = $false
$canReadKeys = $true
while ($true) {
    $django.Refresh()
    $tunnel.Refresh()

    if ($django.HasExited) {
        Write-Host "  Django has stopped (stop-phone.bat was run, or it crashed)." -ForegroundColor Red
        Show-LogTail $djangoErr 15
        break
    }
    if ($tunnel.HasExited) {
        Write-Host "  The tunnel stopped unexpectedly." -ForegroundColor Red
        Show-LogTail $tunnelErr 15
        break
    }
    if ($canReadKeys) {
        try {
            if ([Console]::KeyAvailable) {
                $key = [Console]::ReadKey($true)
                if ($key.Key -eq [ConsoleKey]::Q -or $key.Key -eq [ConsoleKey]::Escape) {
                    $stoppedByUser = $true
                    break
                }
            }
        } catch {
            # No console attached (run from a script or IDE): stop-phone.bat still works.
            $canReadKeys = $false
        }
    }
    Start-Sleep -Milliseconds 800
}

Write-Host ""
Write-Host "  Stopping..." -ForegroundColor Yellow
Stop-Process -Id $tunnel.Id -Force -ErrorAction SilentlyContinue
Stop-Process -Id $django.Id -Force -ErrorAction SilentlyContinue
Remove-Item -LiteralPath $pidFile -Force -ErrorAction SilentlyContinue
if ($stoppedByUser) { Remove-Item -LiteralPath $urlFile -Force -ErrorAction SilentlyContinue }

Write-Host "  Stopped. The phone link no longer works." -ForegroundColor Yellow
Write-Host ""
