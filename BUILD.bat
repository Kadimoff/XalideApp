@echo off
setlocal EnableDelayedExpansion
cd /d "%~dp0"

echo ============================================
echo  E-Office Build Script
echo ============================================
echo.

:: --- Python tap ---
set PYTHON=

:: PATH-de WindowsApps olmayan real pythonu axtar
for %%c in (py.exe python.exe python3.exe) do (
    if "!PYTHON!"=="" (
        for /f "delims=" %%p in ('where %%c 2^>nul') do (
            echo %%p | findstr /i "WindowsApps" >nul 2>&1
            if errorlevel 1 (
                if "!PYTHON!"=="" set PYTHON=%%p
            )
        )
    )
)

:: AppData-de axtar (winget ile qurulmus Python)
if "!PYTHON!"=="" (
    for /d %%d in ("%LOCALAPPDATA%\Programs\Python\Python3*") do (
        if exist "%%d\python.exe" set PYTHON=%%d\python.exe
    )
)

:: C:\ kökunde axtar
if "!PYTHON!"=="" (
    for /d %%d in ("C:\Python3*") do (
        if exist "%%d\python.exe" set PYTHON=%%d\python.exe
    )
)

if "!PYTHON!"=="" (
    echo [XETA] Python tapilmadi!
    echo https://www.python.org/downloads/windows/ adresinden Python 3.12 yukleyin
    echo Qurarkən "Add Python to PATH" secenegini isaretle!
    pause
    exit /b 1
)

echo [OK] Python: !PYTHON!
echo.

:: --- Köhnə venv sil ---
if exist .venv (
    echo Köhne .venv silinir...
    rmdir /s /q .venv
)

:: --- Yeni venv yarat ---
echo Virtual muhit yaradilir...
"!PYTHON!" -m venv .venv
if errorlevel 1 (
    echo [XETA] venv yaradila bilmedi
    pause
    exit /b 1
)

:: --- Asılılıqları yüklə ---
echo.
echo Paketler yuklenir...
.venv\Scripts\python.exe -m pip install --upgrade pip --quiet
.venv\Scripts\python.exe -m pip install -r requirements.txt -r requirements-build.txt
if errorlevel 1 (
    echo [XETA] pip install ugursuz oldu
    pause
    exit /b 1
)

:: --- PyInstaller ---
echo.
echo EOffice.exe build edilir... (5-10 deqiqe cekebiler)
.venv\Scripts\python.exe -m PyInstaller ^
    --noconfirm ^
    --clean ^
    --onefile ^
    --windowed ^
    --name EOffice ^
    --add-data "Ofisler.xlsx;." ^
    --collect-all PySide6 ^
    main.py

if not exist "dist\EOffice.exe" (
    :: Azerbaycan faylı ilə cəhd et
    .venv\Scripts\python.exe -m PyInstaller ^
        --noconfirm ^
        --clean ^
        --onefile ^
        --windowed ^
        --name EOffice ^
        --add-data "Ofislər.xlsx;." ^
        --collect-all PySide6 ^
        main.py
)

if not exist "dist\EOffice.exe" (
    echo [XETA] EOffice.exe yaradila bilmedi
    pause
    exit /b 1
)
echo [OK] dist\EOffice.exe hazirdir

:: --- Inno Setup tap ---
set ISCC=
for %%p in (
    "%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe"
    "%ProgramFiles%\Inno Setup 6\ISCC.exe"
    "%ProgramFiles(x86)%\Inno Setup 5\ISCC.exe"
    "%ProgramFiles%\Inno Setup 5\ISCC.exe"
) do (
    if exist %%p if "!ISCC!"=="" set ISCC=%%p
)

if "!ISCC!"=="" (
    echo.
    echo [XETA] Inno Setup tapilmadi!
    echo https://jrsoftware.org/isdl.php adresinden Inno Setup 6 yukleyin
    echo Sonra bu skripti yeniden isledin
    pause
    exit /b 1
)

:: --- Setup.exe yarat ---
echo.
echo Setup.exe yaradilir...
if not exist Release mkdir Release
"!ISCC!" /Qp packaging\windows\eoffice.iss
if errorlevel 1 (
    echo [XETA] Inno Setup ugursuz oldu
    pause
    exit /b 1
)

echo.
echo ============================================
echo  HAZIRDIR: Release\Setup.exe
echo ============================================
pause
