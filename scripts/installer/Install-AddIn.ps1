#Requires -Version 5.1
$ErrorActionPreference = 'Stop'
$setup = Join-Path $PSScriptRoot 'setup.exe'
if ((Get-AuthenticodeSignature -FilePath $setup).SignerCertificate.Thumbprint -ne '@SIGNER@') {
    throw 'Unexpected installer signer.'
}
& $setup | Out-Null
exit $LASTEXITCODE
