param(
    [switch]$SkipPythonInstall
)

$ErrorActionPreference = "Stop"
Set-Location (Resolve-Path (Join-Path $PSScriptRoot "..\.."))

function Get-Python {
    foreach ($cmd in @("py", "python", "python3")) {
        try {
            $ver = & $cmd --version 2>&1
            if ($ver -match "Python 3") { return $cmd }
        } catch {}
    }
    $patterns = @(
        "$env:LOCALAPPDATA\Programs\Python\Python3*\python.exe",
        "$env:LOCALAPPDATA\Programs\Python\Python31*\python.exe",
        "C:\Python3*\python.exe",
        "$env:ProgramFiles\Python3*\python.exe"
    )
    foreach ($pattern in $patterns) {
        $found = Get-Item $pattern -ErrorAction SilentlyContinue |
                 Sort-Object Name -Descending | Select-Object -First 1
        if ($found) { return $found.FullName }
    }
    return $null
}

$pyCmd = Get-Python

if (-not $pyCmd) {
    if ($SkipPythonInstall) {
        throw "Python 3 not found. Install from https://www.python.org/downloads/windows/ (check 'Add to PATH')"
    }
    if (Get-Command winget -ErrorAction SilentlyContinue) {
        winget install --id Python.Python.3.12 -e --silent
        $env:Path = [System.Environment]::GetEnvironmentVariable("Path","Machine") + ";" +
                    [System.Environment]::GetEnvironmentVariable("Path","User")
        $pyCmd = Get-Python
    }
    if (-not $pyCmd) {
        throw "Python 3 not found. Install from https://www.python.org/downloads/windows/ (check 'Add to PATH')"
    }
}

Write-Host "Using Python: $pyCmd"

$workbook = Get-ChildItem -Path . -Filter "Ofisl*.xlsx" -File | Select-Object -First 1
if (-not $workbook) {
    throw "Excel template not found: Ofisl*.xlsx"
}
Write-Host "Using Excel template: $($workbook.Name)"

if (Test-Path ".venv") {
    Remove-Item ".venv" -Recurse -Force
}
& $pyCmd -m venv .venv

$python = Join-Path $PWD ".venv\Scripts\python.exe"
& $python -m pip install --upgrade pip
& $python -m pip install -r requirements.txt -r requirements-build.txt
& $python -m PyInstaller `
    --noconfirm `
    --clean `
    --onefile `
    --windowed `
    --name EOffice `
    --add-data "$($workbook.FullName);." `
    --collect-all PySide6 `
    main.py

Write-Host ""
Write-Host "Build complete: dist\EOffice.exe"
