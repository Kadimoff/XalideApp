param(
    [string]$SourceDir = "Release",
    [string]$OutputZip = "1.zip"
)

$ErrorActionPreference = "Stop"
Set-Location (Resolve-Path (Join-Path $PSScriptRoot "..\.."))

if (-not (Test-Path $SourceDir)) {
    throw "Source directory not found: $SourceDir"
}

if (Test-Path $OutputZip) {
    Remove-Item $OutputZip -Force
}

Compress-Archive -Path (Join-Path $SourceDir "*") -DestinationPath $OutputZip -Force

Write-Host "Archive complete: $OutputZip"
