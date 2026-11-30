#Requires -Version 5.1
<#
.SYNOPSIS
  Per-user install for ExportSlidesWithDPI PowerPoint VSTO add-in (v8.1.0).
.NOTES
  Close PowerPoint and WPS Presentation before running. No admin elevation required.
  The registry key matches the signed manifest keyName: ExportSlidesWithDPI.
#>
$ErrorActionPreference = 'Stop'

$addInName = 'ExportSlidesWithDPI'
$legacyAddInName = 'ExportSlidesWithDPIDoing'
$friendlyName = 'ExportSlidesWithDPI — 幻灯片科研导出'
$description = '真矢量 / 高 DPI 科研图件导出（ResearchFlow Lab）'
$version = '8.1.0'
$wpsWhitelistName = 'ResearchFlow Lab.ExportSlidesWithDPI'

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$installRoot = Join-Path $env:LOCALAPPDATA "ResearchFlow Lab\ExportSlidesWithDPI\$version"

Write-Host "=== ExportSlidesWithDPI v$version Installer ===" -ForegroundColor Cyan
Write-Host "Source : $scriptDir"
Write-Host "Target : $installRoot"

$ppt = Get-Process POWERPNT, wpp -ErrorAction SilentlyContinue
if ($ppt) {
    throw "Please close PowerPoint and WPS Presentation, then run the installer again."
}

New-Item -ItemType Directory -Path $installRoot -Force | Out-Null
Get-ChildItem -Path $scriptDir -Force | Where-Object {
    $_.Name -notin @('Install-AddIn.ps1', 'Uninstall-AddIn.ps1', 'setup.cmd', 'setup.exe', '安装说明.txt', 'README.md')
} | ForEach-Object {
    Copy-Item -Path $_.FullName -Destination (Join-Path $installRoot $_.Name) -Recurse -Force
}
Write-Host "Files copied."

$vsto = Get-ChildItem $installRoot -Filter '*.vsto' -ErrorAction SilentlyContinue |
    Sort-Object Length -Descending |
    Select-Object -First 1
if (-not $vsto) { throw "ExportSlidesWithDPI.vsto was not found in the package." }

$full = $vsto.FullName.Replace('\', '/')
if (-not $full.StartsWith('/')) { $full = '/' + $full }
$manifestUri = "file://$full|vstolocal"

function Register-AddInKey([string]$regPath) {
    New-Item -Path $regPath -Force | Out-Null
    New-ItemProperty -Path $regPath -Name 'FriendlyName' -Value $friendlyName -PropertyType String -Force | Out-Null
    New-ItemProperty -Path $regPath -Name 'Description' -Value $description -PropertyType String -Force | Out-Null
    New-ItemProperty -Path $regPath -Name 'LoadBehavior' -Value 3 -PropertyType DWord -Force | Out-Null
    New-ItemProperty -Path $regPath -Name 'Manifest' -Value $manifestUri -PropertyType String -Force | Out-Null
}

$officeKey = "HKCU:\Software\Microsoft\Office\PowerPoint\Addins\$addInName"
Register-AddInKey $officeKey

$legacyOffice = "HKCU:\Software\Microsoft\Office\PowerPoint\Addins\$legacyAddInName"
if (Test-Path $legacyOffice) {
    Remove-Item -Path $legacyOffice -Recurse -Force
    Write-Host "Removed legacy registry key: $legacyOffice"
}

$wpsKey = "HKCU:\Software\Kingsoft\Office\WPP\Addins\$addInName"
Register-AddInKey $wpsKey

$wpsWhitelist = 'HKCU:\Software\Kingsoft\Office\WPP\AddinsWL'
New-Item -Path $wpsWhitelist -Force | Out-Null
New-ItemProperty -Path $wpsWhitelist -Name $wpsWhitelistName -Value '' -PropertyType String -Force | Out-Null

Write-Host ""
Write-Host "Install complete." -ForegroundColor Green
Write-Host "1) .NET Framework 4.7.2 and the VSTO 2010 Runtime must be installed."
Write-Host "2) Start PowerPoint or WPS Presentation and open the ribbon tab 「幻灯片导出」."
Write-Host "3) To uninstall, run Uninstall-AddIn.ps1"
Write-Host ""
Write-Host "Manifest: $manifestUri"
