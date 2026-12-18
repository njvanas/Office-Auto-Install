# Fails if any .ps1 in the repo has a syntax error.
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$failed = 0
Get-ChildItem -Path $root -Filter *.ps1 -Recurse | ForEach-Object {
    $tokens = $null; $errors = $null
    [System.Management.Automation.Language.Parser]::ParseFile($_.FullName, [ref]$tokens, [ref]$errors) | Out-Null
    if ($errors) {
        $failed++
        $errors | ForEach-Object { Write-Host "$($_.Extent.File):$($_.Extent.StartLineNumber) $($_.Message)" -ForegroundColor Red }
    } else {
        Write-Host "OK  $($_.Name)"
    }
}
if ($failed) { throw "$failed script(s) failed to parse." }
