# Checks Assert-M365AppsOdtSignature both ways:
#  1. the genuine setup.exe from the Microsoft CDN passes (Save-M365AppsOfficeDeploymentTool calls it)
#  2. a tampered copy and an unsigned file are both rejected and deleted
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
    # Flip a byte inside the first section (offset 0x1000). The tail of the file holds the
    # signature blob itself, which the Authenticode hash excludes, so tampering there proves nothing.
    $bytes = [System.IO.File]::ReadAllBytes($fake)
    $bytes[0x1000] = $bytes[0x1000] -bxor 0xFF
    [System.IO.File]::WriteAllBytes($fake, $bytes)

    $unsigned = Join-Path $work 'unsigned-setup.exe'
    [System.IO.File]::WriteAllBytes($unsigned, [byte[]](1..200KB | ForEach-Object { 0 }))

    foreach ($case in @(@{ Name = 'tampered'; Path = $fake }, @{ Name = 'unsigned'; Path = $unsigned })) {
        $rejected = $false
        try { Assert-M365AppsOdtSignature -Path $case.Path } catch { $rejected = $true; Write-Host "PASS $($case.Name) file rejected: $($_.Exception.Message)" }
        if (-not $rejected) { throw "The $($case.Name) setup.exe was accepted." }
        if (Test-Path -LiteralPath $case.Path) { throw "The rejected $($case.Name) file was not deleted." }
    }
} finally {
    Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue
}
