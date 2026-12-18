# Checks Assert-M365AppsOdtSignature both ways:
#  1. the genuine setup.exe from the Microsoft CDN passes (Save-M365AppsOfficeDeploymentTool calls it)
#  2. an unsigned file is rejected and deleted
# Runs in Windows PowerShell 5.1, the host the installers use on client machines.
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
. (Join-Path $root 'M365AppsCore.ps1')

$work = Join-Path $env:TEMP "oai-test-$([guid]::NewGuid().ToString('N'))"
New-Item -ItemType Directory -Path $work | Out-Null
try {
    $genuine = Join-Path $work 'setup.exe'
    Save-M365AppsOfficeDeploymentTool -DestinationPath $genuine
    Write-Host "PASS genuine setup.exe accepted: $((Get-AuthenticodeSignature -LiteralPath $genuine).SignerCertificate.Subject)"

    $fake = Join-Path $work 'fake-setup.exe'
    Copy-Item -LiteralPath $genuine -Destination $fake
    $bytes = [System.IO.File]::ReadAllBytes($fake)
    $bytes[$bytes.Length - 1000] = $bytes[$bytes.Length - 1000] -bxor 0xFF
    [System.IO.File]::WriteAllBytes($fake, $bytes)

    $rejected = $false
    try { Assert-M365AppsOdtSignature -Path $fake } catch { $rejected = $true; Write-Host "PASS tampered file rejected: $($_.Exception.Message)" }
    if (-not $rejected) { throw 'Tampered setup.exe was accepted.' }
    if (Test-Path -LiteralPath $fake) { throw 'Rejected file was not deleted.' }
} finally {
    Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue
}
