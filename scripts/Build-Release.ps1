param(
    [Parameter(Mandatory = $false)]
    [string]$Version = ""
)

$ErrorActionPreference = "Stop"

$repoRoot = Split-Path -Parent $PSScriptRoot
$csproj = Join-Path $repoRoot "ExportSlidesWithDPI\ExportSlidesWithDPIDoing.csproj"
$testsCsproj = Join-Path $repoRoot "ExportSlidesWithDPI.Tests\ExportSlidesWithDPI.Tests.csproj"
$relDir = Join-Path $repoRoot "ExportSlidesWithDPI\bin\Release"

if ([string]::IsNullOrWhiteSpace($Version)) {
    [xml]$projXml = Get-Content $csproj -Encoding UTF8
    $appVer = ($projXml.Project.PropertyGroup | ForEach-Object { $_.ApplicationVersion } | Where-Object { $_ } | Select-Object -First 1)
    if ($appVer -match "^(\d+\.\d+\.\d+)") {
        $Version = $Matches[1]
    } else {
        throw "Unable to infer Version from $csproj. Pass -Version x.y.z explicitly."
    }
}

Write-Host "=== Building ExportSlidesWithDPI v$Version ===" -ForegroundColor Cyan

# 1. Locate full Visual Studio MSBuild (with VSTO manifest signing targets)
$vswhere = "${env:ProgramFiles(x86)}\Microsoft Visual Studio\Installer\vswhere.exe"
$msbuild = $null
if (Test-Path $vswhere) {
    $vsPaths = & $vswhere -all -products * -property installationPath
    foreach ($p in $vsPaths) {
        if ($p -notmatch "BuildTools") {
            $cand = Join-Path $p "MSBuild\Current\Bin\MSBuild.exe"
            if (Test-Path $cand) { $msbuild = $cand; break }
        }
    }
}
if (-not $msbuild) {
    throw "Full Visual Studio MSBuild with VSTO targets not found."
}
Write-Host "MSBuild : $msbuild"

# 2. Build Debug & Release
& $msbuild $csproj /t:Restore,Build /p:Configuration=Debug /v:minimal
if ($LASTEXITCODE -ne 0) { throw "Debug build failed." }
& $msbuild $csproj /t:Build /p:Configuration=Release /v:minimal
if ($LASTEXITCODE -ne 0) { throw "Release build failed." }

# 3. Verify signed VSTO manifests
$mage = Get-ChildItem "${env:ProgramFiles(x86)}\Microsoft SDKs\Windows" -Recurse -Filter "mage.exe" -ErrorAction SilentlyContinue | Select-Object -First 1 -ExpandProperty FullName
if (-not $mage) { throw "mage.exe not found in Windows SDK." }

& $mage -Verify (Join-Path $relDir "ExportSlidesWithDPI.dll.manifest")
if ($LASTEXITCODE -ne 0) { throw "App manifest signature verification failed." }
& $mage -Verify (Join-Path $relDir "ExportSlidesWithDPI.vsto")
if ($LASTEXITCODE -ne 0) { throw "Deployment manifest signature verification failed." }

# 4. Run unit test suite
dotnet build $testsCsproj --no-dependencies -v minimal
if ($LASTEXITCODE -ne 0) { throw "Tests build failed." }
& (Join-Path $repoRoot "ExportSlidesWithDPI.Tests\bin\Debug\net472\ExportSlidesWithDPI.Tests.exe")
if ($LASTEXITCODE -ne 0) { throw "Unit tests failed." }

# 5. Stage publish folder and build single-file setup.exe
$publishRoot = Join-Path $repoRoot "publish"
$dst = Join-Path $publishRoot ("ExportSlidesWithDPI_v" + $Version)
if (Test-Path $dst) { Remove-Item $dst -Recurse -Force }
New-Item -ItemType Directory -Path $dst | Out-Null

$payloadFiles = @(
    "ExportSlidesWithDPI.dll",
    "ExportSlidesWithDPI.dll.manifest",
    "ExportSlidesWithDPI.vsto",
    "Microsoft.Office.Tools.Common.v4.0.Utilities.dll",
    "PdfSharp.Charting.dll",
    "PdfSharp.dll",
    "PdfToSvg.dll"
)
foreach ($f in $payloadFiles) {
    Copy-Item (Join-Path $relDir $f) (Join-Path $dst $f) -Force
}
if (Test-Path (Join-Path $relDir "de")) {
    Copy-Item (Join-Path $relDir "de") (Join-Path $dst "de") -Recurse -Force
}

$templateDir = Get-ChildItem $publishRoot -Directory -Filter "ExportSlidesWithDPI_v*" |
    Where-Object { $_.FullName -ne $dst } |
    Sort-Object LastWriteTime -Descending |
    Select-Object -First 1 -ExpandProperty FullName

if ($templateDir) {
    $prevVersion = $null
    if ((Split-Path -Leaf $templateDir) -match "ExportSlidesWithDPI_v(\d+\.\d+\.\d+)") {
        $prevVersion = $Matches[1]
    }
    foreach ($doc in @("Install-AddIn.ps1", "Uninstall-AddIn.ps1", "setup.cmd", "README.md", "安装说明.txt")) {
        $srcDoc = Join-Path $templateDir $doc
        if (Test-Path $srcDoc) {
            $content = Get-Content $srcDoc -Raw -Encoding UTF8
            if ($prevVersion) {
                $content = $content -replace [regex]::Escape($prevVersion), $Version
            }
            $content = $content -replace "\.NET Framework \d+\.\d+\.\d+", ".NET Framework 4.7.2"
            if ($doc -eq "安装说明.txt") {
                $content = $content -replace "「导出」", "「立即导出」"
                $content = $content -replace "「选择文件夹」", "「选择目录」"
                $content = $content -replace "「另存为」", "「另存导出」"
            }
            Set-Content (Join-Path $dst $doc) -Value $content -Encoding UTF8 -NoNewline
        }
    }
}

$csc = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
$resArgs = @()
foreach ($f in $payloadFiles) {
    $resArgs += "/resource:$dst\$f,payload.$f"
}
foreach ($locDll in @("PdfSharp.Charting.resources.dll", "PdfSharp.resources.dll")) {
    $locPath = Join-Path $dst ("de\" + $locDll)
    if (Test-Path $locPath) {
        $resArgs += "/resource:$locPath,payload.de/$locDll"
    }
}
& $csc /nologo /target:winexe /optimize+ /out:"$dst\setup.exe" /r:System.Windows.Forms.dll @resArgs (Join-Path $repoRoot "tools\SingleFileSetup\Setup.cs")
if ($LASTEXITCODE -ne 0) { throw "setup.exe compilation failed." }

$zipPath = Join-Path $publishRoot ("ExportSlidesWithDPI_v" + $Version + "_Setup.zip")
if (Test-Path $zipPath) { Remove-Item $zipPath -Force }
Compress-Archive -Path "$dst\*" -DestinationPath $zipPath -Force

Write-Host "=== Release v$Version ready ===" -ForegroundColor Green
Write-Host "Installer : $dst\setup.exe"
Write-Host "Archive   : $zipPath"
