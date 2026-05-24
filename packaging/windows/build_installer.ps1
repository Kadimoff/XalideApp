param(
    [switch]$SkipAppBuild
)

$ErrorActionPreference = "Stop"
Set-Location (Resolve-Path (Join-Path $PSScriptRoot "..\.."))

function Find-ISCC {
    $candidates = @(
        "${env:ProgramFiles(x86)}\Inno Setup 6\ISCC.exe",
        "${env:ProgramFiles}\Inno Setup 6\ISCC.exe",
        "${env:ProgramFiles(x86)}\Inno Setup 5\ISCC.exe",
        "${env:ProgramFiles}\Inno Setup 5\ISCC.exe"
    )
    foreach ($candidate in $candidates) {
        if (Test-Path $candidate) { return $candidate }
    }
    $cmd = Get-Command iscc.exe -ErrorAction SilentlyContinue
    if ($cmd) { return $cmd.Source }
    return $null
}

if (-not $SkipAppBuild) {
    & (Join-Path $PSScriptRoot "build_windows.ps1")
}

$iscc = Find-ISCC
if (-not $iscc) {
    throw "Inno Setup bulunamadı. ISCC.exe kurulu olmalı."
}

& $iscc /Qp packaging\windows\eoffice.iss

Write-Host ""
Write-Host "Installer complete: Release\Setup.exe"
