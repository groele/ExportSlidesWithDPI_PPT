#Requires -Version 5.1
$ErrorActionPreference = 'Stop'

$addInName = 'ExportSlidesWithDPI'
$legacyAddInName = 'ExportSlidesWithDPIDoing'
$version = '8.1.0'
$wpsWhitelistName = 'ResearchFlow Lab.ExportSlidesWithDPI'
$installRoot = Join-Path $env:LOCALAPPDATA "ResearchFlow Lab\ExportSlidesWithDPI\$version"

Write-Host "=== ExportSlidesWithDPI Uninstall ===" -ForegroundColor Cyan

$ppt = Get-Process POWERPNT, wpp -ErrorAction SilentlyContinue
if ($ppt) {
    throw "Please close PowerPoint and WPS Presentation, then run the uninstaller again."
}

$keys = @(
    "HKCU:\Software\Microsoft\Office\PowerPoint\Addins\$addInName",
    "HKCU:\Software\Microsoft\Office\PowerPoint\Addins\$legacyAddInName",
    "HKCU:\Software\Kingsoft\Office\WPP\Addins\$addInName",
    "HKCU:\Software\Kingsoft\Office\WPP\Addins\$legacyAddInName"
)
foreach ($regPath in $keys) {
    if (Test-Path $regPath) {
        Remove-Item -Path $regPath -Recurse -Force
        Write-Host "Removed registry: $regPath"
    }
}

$wpsWhitelist = 'HKCU:\Software\Kingsoft\Office\WPP\AddinsWL'
if (Test-Path $wpsWhitelist) {
    Remove-ItemProperty -Path $wpsWhitelist -Name $wpsWhitelistName -Force -ErrorAction SilentlyContinue
}

$inclRoot = 'HKCU:\Software\Microsoft\VSTO\Security\InclusionList'
if (Test-Path $inclRoot) {
    Get-Item $inclRoot | Select-Object -ExpandProperty Property | ForEach-Object {
        if ($_ -like '*ExportSlidesWithDPI*') {
            Remove-ItemProperty -Path $inclRoot -Name $_ -Force -ErrorAction SilentlyContinue
            Write-Host "Removed InclusionList: $_"
        }
    }
}

if (Test-Path $installRoot) {
    Remove-Item -Path $installRoot -Recurse -Force
    Write-Host "Removed files: $installRoot"
}

$parent = Split-Path $installRoot -Parent
if ((Test-Path $parent) -and -not (Get-ChildItem $parent -Force -ErrorAction SilentlyContinue)) {
    Remove-Item $parent -Force -ErrorAction SilentlyContinue
}

Write-Host "Uninstall complete." -ForegroundColor Green
