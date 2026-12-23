param(
    [Parameter(Mandatory = $false)]
    [string]$Version = ""
)

$ErrorActionPreference = "Stop"

$repoRoot = Split-Path -Parent $PSScriptRoot
$csproj = Join-Path $repoRoot "ExportSlidesWithDPI\ExportSlidesWithDPIDoing.csproj"
$testsCsproj = Join-Path $repoRoot "ExportSlidesWithDPI.Tests\ExportSlidesWithDPI.Tests.csproj"
$relDir = Join-Path $repoRoot "ExportSlidesWithDPI\bin\Release"

[xml]$projXml = Get-Content $csproj -Raw -Encoding UTF8
$appVer = ($projXml.Project.PropertyGroup.ApplicationVersion | Where-Object { $_ } | Select-Object -First 1)
if ($appVer -notmatch '^(\d+\.\d+\.\d+)\.0$') { throw 'Invalid application version.' }
if (!$Version) { $Version = $Matches[1] }
if ("$Version.0" -ne $appVer) { throw 'Release version does not match the project.' }
$thumb = ($projXml.Project.PropertyGroup.ManifestCertificateThumbprint | Where-Object { $_ } | Select-Object -First 1)
if (!$thumb -or !(Test-Path "Cert:\CurrentUser\My\$thumb")) { throw 'Release signing certificate not found.' }
$setupSource = Join-Path $repoRoot "tools\SingleFileSetup\Setup.cs"
if (!(Get-Content $setupSource -Raw -Encoding UTF8).Contains('const string Version = "' + $Version + '"')) {
    throw 'Installer version does not match the project.'
}

# Office freezes SizeString before Ribbon.Load. Compiling the code and testing
# the export services alone will not catch this VSTO startup exception.
$ribbonPath = Split-Path -Parent $csproj
$runtimeWidths = Get-ChildItem -LiteralPath $ribbonPath -Filter 'Ribbon1*.cs' -File |
    Where-Object { $_.Name -ne 'Ribbon1.Designer.cs' } |
    Select-String -Pattern '^\s*(?:this\.)?\w+\.SizeString\s*=(?!=)'
if ($runtimeWidths) {
    $site = $runtimeWidths[0]
    throw "Set SizeString in InitializeComponent before Ribbon.Load ($($site.Filename) line $($site.LineNumber))."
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
& $msbuild $csproj /t:Restore,Build /p:Configuration=Debug /p:SkipOfficeRegistration=true /v:minimal
if ($LASTEXITCODE -ne 0) { throw "Debug build failed." }
& $msbuild $csproj /t:Build /p:Configuration=Release /p:SkipOfficeRegistration=true /v:minimal
if ($LASTEXITCODE -ne 0) { throw "Release build failed." }

# 3. Verify signed VSTO manifests
$mage = Get-ChildItem "${env:ProgramFiles(x86)}\Microsoft SDKs\Windows" -Recurse -Filter "mage.exe" -ErrorAction SilentlyContinue | Select-Object -First 1 -ExpandProperty FullName
if (-not $mage) { throw "mage.exe not found in Windows SDK." }

# The Office build target defaults to the computer vendor. Set the publisher
# without losing VSTO compatibleFrameworks, then sign the deployment manifest again.
$vsto = Join-Path $relDir "ExportSlidesWithDPI.vsto"
[xml]$deployment = Get-Content $vsto -Raw -Encoding UTF8
$deployment.assembly.description.publisher = 'ResearchFlow Lab'
$deployment.Save($vsto)
& $mage -Sign $vsto -CertHash $thumb -Algorithm sha256RSA
if ($LASTEXITCODE -ne 0) { throw "Deployment signing failed." }
& $mage -Verify (Join-Path $relDir "ExportSlidesWithDPI.dll.manifest")
if ($LASTEXITCODE -ne 0) { throw "App manifest signature verification failed." }
& $mage -Verify (Join-Path $relDir "ExportSlidesWithDPI.vsto")
if ($LASTEXITCODE -ne 0) { throw "Deployment manifest signature verification failed." }

# 4. Run unit test suite
& $msbuild $testsCsproj /restore /p:Configuration=Release /p:BuildProjectReferences=false /p:SkipOfficeRegistration=true /v:minimal
if ($LASTEXITCODE -ne 0) { throw "Tests build failed." }
$testedDll = Join-Path $repoRoot "ExportSlidesWithDPI.Tests\bin\Release\net472\ExportSlidesWithDPI.dll"
if ((Get-FileHash $testedDll).Hash -ne (Get-FileHash (Join-Path $relDir "ExportSlidesWithDPI.dll")).Hash) {
    throw "Tests do not reference the release assembly."
}
& (Join-Path $repoRoot "ExportSlidesWithDPI.Tests\bin\Release\net472\ExportSlidesWithDPI.Tests.exe")
if ($LASTEXITCODE -ne 0) { throw "Unit tests failed." }

# 5. Stage publish folder and build single-file setup.exe
$publishRoot = Join-Path $repoRoot "publish"
$dst = Join-Path $publishRoot ("ExportSlidesWithDPI_v" + $Version)
$zipPath = $dst + "_Setup.zip"
if ((Test-Path $dst) -or (Test-Path $zipPath)) { throw "Version already staged. Use a fresh workspace." }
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

$templateDir = Join-Path $PSScriptRoot "installer"
foreach ($doc in @("Install-AddIn.ps1", "Uninstall-AddIn.ps1", "setup.cmd", "README.md", "安装说明.txt")) {
    $content = Get-Content (Join-Path $templateDir $doc) -Raw -Encoding UTF8
    $content = $content.Replace('@VERSION@', $Version).Replace('@SIGNER@', $thumb)
    $encoding = if ($doc -eq 'setup.cmd') { 'ASCII' } else { 'UTF8' }
    Set-Content (Join-Path $dst $doc) -Value $content -Encoding $encoding -NoNewline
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

$signTool = Get-ChildItem "${env:ProgramFiles(x86)}\Windows Kits\10\bin\*\x64\signtool.exe" |
    Sort-Object { [version]$_.Directory.Parent.Name } -Descending | Select-Object -First 1 -ExpandProperty FullName
if (!$signTool) { throw "SignTool not found." }
& $signTool sign /fd SHA256 /sha1 $thumb "$dst\setup.exe"
if ($LASTEXITCODE -ne 0) { throw "Installer signing failed." }
$signature = Get-AuthenticodeSignature -FilePath "$dst\setup.exe"
if ($signature.SignerCertificate.Thumbprint -ne $thumb -or $signature.Status -eq 'HashMismatch') {
    throw "Unexpected installer signature."
}

Compress-Archive -Path "$dst\*" -DestinationPath $zipPath -Force

Write-Host "=== Release v$Version ready ===" -ForegroundColor Green
Write-Host "Installer : $dst\setup.exe"
Write-Host "Archive   : $zipPath"
