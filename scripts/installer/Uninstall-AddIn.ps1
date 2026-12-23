#Requires -Version 5.1
$ErrorActionPreference = 'Stop'

$addInName = 'ExportSlidesWithDPI'
$version = '@VERSION@'
$wpsWhitelistName = 'ResearchFlow Lab.ExportSlidesWithDPI'
$installRoot = Join-Path $env:LOCALAPPDATA "ResearchFlow Lab\ExportSlidesWithDPI\$version"

Write-Host "=== ExportSlidesWithDPI Uninstall ===" -ForegroundColor Cyan

$ppt = Get-Process POWERPNT, wpp -ErrorAction SilentlyContinue
if ($ppt) {
    throw "Please close PowerPoint and WPS Presentation, then run the uninstaller again."
}

# Only remove registrations owned by this version. Leave unrelated trust settings intact.
if ($version -notmatch '^\d+\.\d+\.\d+$') { throw 'Invalid release version' }
$base = [IO.Path]::GetFullPath((Join-Path $env:LOCALAPPDATA 'ResearchFlow Lab\ExportSlidesWithDPI'))
$installRoot = [IO.Path]::GetFullPath($installRoot)
if ((Split-Path -Parent $installRoot) -ne $base) { throw 'Invalid installation path' }
$expected = 'file:///' + (Join-Path $installRoot 'ExportSlidesWithDPI.vsto').Replace('\','/') + '|vstolocal'
foreach ($regPath in @("HKCU:\Software\Microsoft\Office\PowerPoint\Addins\$addInName",
                       "HKCU:\Software\Kingsoft\Office\WPP\Addins\$addInName")) {
    if ((Get-ItemProperty -LiteralPath $regPath -Name Manifest -ErrorAction SilentlyContinue).Manifest -eq $expected) {
        Remove-Item -LiteralPath $regPath -Recurse -Force
        if ($regPath -like '*Kingsoft*') {
            Remove-ItemProperty -LiteralPath 'HKCU:\Software\Kingsoft\Office\WPP\AddinsWL' -Name $wpsWhitelistName -Force -ErrorAction SilentlyContinue
        }
    }
}
if (Test-Path -LiteralPath $installRoot) {
    Remove-Item -LiteralPath $installRoot -Recurse -Force
    Write-Host "Removed files: $installRoot"
}

Write-Host "Uninstall complete." -ForegroundColor Green
