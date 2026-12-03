param(
    [string]$BindHost = "127.0.0.1",
    [int]$Port = 8765,
    [double]$RetentionHours = 6
)

$ErrorActionPreference = "Stop"
$Root = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $Root

function Resolve-Cloudflared {
    $cmd = Get-Command cloudflared -ErrorAction SilentlyContinue
    if ($cmd) { return $cmd.Source }

    $candidates = @(
        (Join-Path $Root "bin\cloudflared.exe"),
        "C:\Program Files (x86)\cloudflared\cloudflared.exe",
        "C:\Program Files\cloudflared\cloudflared.exe",
        (Join-Path $env:LOCALAPPDATA "Microsoft\WinGet\Links\cloudflared.exe")
    )
    foreach ($c in $candidates) {
        if (Test-Path -LiteralPath $c) { return $c }
    }
    throw "cloudflared.exe not found on PATH, in bin\, or in standard install directories."
}

function Resolve-Python {
    $cmd = Get-Command python -ErrorAction SilentlyContinue
    if ($cmd) { return $cmd.Source }
    if (Test-Path "C:\Python315\python.exe") { return "C:\Python315\python.exe" }
    throw "python.exe not found."
}

$cfExe = Resolve-Cloudflared
$pyExe = Resolve-Python

$tunnelLog = Join-Path $Root "tunnel.log"
$urlFile = Join-Path $Root "public_url.txt"
$serverOutLog = Join-Path $Root "server.out.log"
$serverErrLog = Join-Path $Root "server.err.log"

Remove-Item -Force -ErrorAction SilentlyContinue $tunnelLog, $urlFile

Write-Host "Starting PDFtoDOCX web server on http://$BindHost`:$Port ..."
$serverProc = Start-Process -FilePath $pyExe `
    -ArgumentList @("-u", "server.py", "--host", $BindHost, "--port", "$Port", "--retention-hours", "$RetentionHours") `
    -WorkingDirectory $Root `
    -RedirectStandardOutput $serverOutLog `
    -RedirectStandardError $serverErrLog `
    -PassThru `
    -WindowStyle Hidden

Start-Sleep -Milliseconds 800
if ($serverProc.HasExited) {
    $errText = if (Test-Path $serverErrLog) { Get-Content $serverErrLog -Raw } else { "" }
    throw "server.py exited unexpectedly: $errText"
}

Write-Host "Starting Cloudflare Quick Tunnel..."
$cfProc = Start-Process -FilePath $cfExe `
    -ArgumentList @("tunnel", "--url", "http://$BindHost`:$Port") `
    -WorkingDirectory $Root `
    -RedirectStandardError $tunnelLog `
    -PassThru `
    -WindowStyle Hidden

$publicUrl = $null
$deadline = (Get-Date).AddSeconds(45)
while ((Get-Date) -lt $deadline) {
    if ($cfProc.HasExited) {
        $tlog = if (Test-Path $tunnelLog) { Get-Content $tunnelLog -Raw } else { "" }
        Stop-Process -Id $serverProc.Id -Force -ErrorAction SilentlyContinue
        throw "cloudflared exited unexpectedly: $tlog"
    }
    if (Test-Path $tunnelLog) {
        $raw = Get-Content $tunnelLog -Raw -ErrorAction SilentlyContinue
        if ($raw -match 'https://[a-z0-9-]+\.trycloudflare\.com') {
            $publicUrl = $Matches[0]
            break
        }
    }
    Start-Sleep -Milliseconds 500
}

if (-not $publicUrl) {
    Stop-Process -Id $cfProc.Id -Force -ErrorAction SilentlyContinue
    Stop-Process -Id $serverProc.Id -Force -ErrorAction SilentlyContinue
    throw "Timed out waiting for trycloudflare.com URL in tunnel.log"
}

Set-Content -Path $urlFile -Value $publicUrl -Encoding UTF8 -NoNewline
Write-Host ""
Write-Host "PDFtoDOCX Web App is live!" -ForegroundColor Green
Write-Host "  Local URL : http://$BindHost`:$Port"
Write-Host "  Public URL: $publicUrl" -ForegroundColor Cyan
Write-Host "  Saved URL : $urlFile"
Write-Host ""
Write-Host "Keep this window open to keep the site online. Press Ctrl+C to stop."

try {
    while (-not $serverProc.HasExited -and -not $cfProc.HasExited) {
        Start-Sleep -Seconds 2
    }
}
finally {
    if (-not $cfProc.HasExited) { Stop-Process -Id $cfProc.Id -Force -ErrorAction SilentlyContinue }
    if (-not $serverProc.HasExited) { Stop-Process -Id $serverProc.Id -Force -ErrorAction SilentlyContinue }
    Write-Host "Stopped server and tunnel."
}
