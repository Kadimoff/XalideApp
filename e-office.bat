@echo off
setlocal EnableExtensions EnableDelayedExpansion

cd /d "%~dp0"

set "VENV=%CD%\.venv"

if not exist "%VENV%\Scripts\python.exe" (
    call "%CD%\install-windows.bat"
    if errorlevel 1 exit /b 1
) else (
    "%VENV%\Scripts\python.exe" -c "import PySide6" >nul 2>nul
    if errorlevel 1 (
        call "%CD%\install-windows.bat"
        if errorlevel 1 exit /b 1
    )
)

for /f "usebackq delims=" %%I in (`powershell -NoProfile -ExecutionPolicy Bypass -Command "if ($env:LOCALAPPDATA) { Join-Path $env:LOCALAPPDATA 'EOffice' } elseif ($env:APPDATA) { Join-Path $env:APPDATA 'EOffice' } else { Join-Path $HOME 'EOffice' }"`) do set "EOFFICE_DATA=%%I"
if not defined EOFFICE_DATA (
    echo Windows veri klasoru bulunamadi.
    pause
    exit /b 1
)

if not exist "%EOFFICE_DATA%" mkdir "%EOFFICE_DATA%"
if not exist "%EOFFICE_DATA%\backups" mkdir "%EOFFICE_DATA%\backups"

if not exist "%EOFFICE_DATA%\eoffice.db" (
    if exist "%CD%\eoffice.db" (
        echo Ilk calistirma: proje klasorundeki eoffice.db Windows veri klasorune kopyalaniyor.
        copy /Y "%CD%\eoffice.db" "%EOFFICE_DATA%\eoffice.db" >nul
        if errorlevel 1 (
            echo eoffice.db kopyalanamadi.
            pause
            exit /b 1
        )
    )
)

if exist "%EOFFICE_DATA%\eoffice.db" (
    echo DB yedegi aliniyor...
    "%VENV%\Scripts\python.exe" -c "from app.database import backup_db; path = backup_db(label='run'); print(path if path else 'Yedek alinacak DB bulunamadi.')"
    if errorlevel 1 (
        echo DB yedegi alinamadi.
        pause
        exit /b 1
    )
)

echo Program aciliyor...
"%VENV%\Scripts\python.exe" main.py
exit /b %ERRORLEVEL%
