# Removes ToolsRibbon from Word's STARTUP folder.
$ErrorActionPreference = 'Stop'
if (Get-Process WINWORD -ErrorAction SilentlyContinue) {
    Write-Host "Close ALL Word windows first, then run this again." -ForegroundColor Red; exit 1
}
$startup = Join-Path $env:APPDATA 'Microsoft\Word\STARTUP'
foreach ($ver in '16.0', '15.0', '14.0') {
    $custom = (Get-ItemProperty "HKCU:\Software\Microsoft\Office\$ver\Word\Options" -ErrorAction SilentlyContinue).'STARTUP-PATH'
    if ($custom) { $startup = [Environment]::ExpandEnvironmentVariables($custom); break }
}
foreach ($f in 'toolsRibbon.dotm', 'toolsRibbon.dotm.bak', 'abbrev_lookup.txt') {
    $p = Join-Path $startup $f
    if (Test-Path $p) { Remove-Item $p -Force; Write-Host "Removed $f" }
}
$engine = Join-Path $startup 'abbrevIso'
if (Test-Path $engine) { Remove-Item $engine -Recurse -Force; Write-Host "Removed abbrevIso folder" }
Write-Host "Uninstalled. Reopen Word." -ForegroundColor Green
