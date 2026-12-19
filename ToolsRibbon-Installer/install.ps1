# ToolsRibbon installer - copies the ribbon template and its data files
# into Word's STARTUP folder so the "My Tools" tab loads in every document.
$ErrorActionPreference = 'Stop'
$here    = Split-Path -Parent $MyInvocation.MyCommand.Path
$payload = Join-Path $here 'Payload'

function Fail($msg) {
    Write-Host ""
    Write-Host "INSTALL FAILED: $msg" -ForegroundColor Red
    exit 1
}

Write-Host "=== ToolsRibbon installer ===" -ForegroundColor Cyan

# 1. Payload sanity check
foreach ($f in 'toolsRibbon.dotm', 'abbrev_lookup.txt', 'abbrevIso\abbreviate.js') {
    if (-not (Test-Path (Join-Path $payload $f))) {
        Fail "Missing file in Payload folder: $f  (was the zip fully extracted?)"
    }
}

# 2. Word must be closed (it locks files in STARTUP while running)
if (Get-Process WINWORD -ErrorAction SilentlyContinue) {
    Fail "Microsoft Word is open. Save your work, close ALL Word windows, then run the installer again."
}

# 3. Find Word's STARTUP folder (honours a customised path if one is set)
$startup = Join-Path $env:APPDATA 'Microsoft\Word\STARTUP'
foreach ($ver in '16.0', '15.0', '14.0') {
    $custom = (Get-ItemProperty "HKCU:\Software\Microsoft\Office\$ver\Word\Options" -ErrorAction SilentlyContinue).'STARTUP-PATH'
    if ($custom) { $startup = [Environment]::ExpandEnvironmentVariables($custom); break }
}
Write-Host "Installing to: $startup"
if (-not (Test-Path $startup)) { New-Item -ItemType Directory -Path $startup -Force | Out-Null }

# 4. Back up an existing install, then copy
$dotm = Join-Path $startup 'toolsRibbon.dotm'
if (Test-Path $dotm) {
    Copy-Item $dotm "$dotm.bak" -Force
    Write-Host "Existing version backed up as toolsRibbon.dotm.bak"
}
try {
    Copy-Item (Join-Path $payload 'toolsRibbon.dotm')  $startup -Force
    Copy-Item (Join-Path $payload 'abbrev_lookup.txt') $startup -Force
    $engine = Join-Path $startup 'abbrevIso'
    if (Test-Path $engine) { Remove-Item $engine -Recurse -Force }
    Copy-Item (Join-Path $payload 'abbrevIso') $startup -Recurse -Force
} catch {
    Fail "Could not copy files: $($_.Exception.Message)"
}

# 5. Remove the "downloaded from the internet" flag, otherwise Word blocks the macros
Get-ChildItem $startup -Recurse -File | ForEach-Object { Unblock-File -Path $_.FullName -ErrorAction SilentlyContinue }
Write-Host "Files copied and unblocked." -ForegroundColor Green

# 6. Node.js (only the 'Abbreviate' button needs it)
if (Get-Command node -ErrorAction SilentlyContinue) {
    Write-Host "Node.js found: $(node --version)" -ForegroundColor Green
} else {
    Write-Host ""
    Write-Host "Node.js is NOT installed. Everything except the 'Abbreviate' button works without it." -ForegroundColor Yellow
    if (Get-Command winget -ErrorAction SilentlyContinue) {
        $ans = Read-Host "Install Node.js (LTS) now using winget? (Y/N)"
        if ($ans -match '^[Yy]') {
            winget install --id OpenJS.NodeJS.LTS -e --accept-package-agreements --accept-source-agreements
        }
    } else {
        Write-Host "To use it, install the LTS version from https://nodejs.org"
    }
}

Write-Host ""
Write-Host "DONE. Open Word - a 'My Tools' tab should appear on the ribbon." -ForegroundColor Cyan
Write-Host "(If Node.js was just installed, restart your PC or at least sign out/in so Word can see it.)"
