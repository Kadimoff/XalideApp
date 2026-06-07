@echo off
setlocal EnableExtensions

cd /d "%~dp0"

set "VENV=%CD%\.venv"
set "PYTHON_CMD="

where py >nul 2>nul && set "PYTHON_CMD=py -3"

if not defined PYTHON_CMD (
    where python >nul 2>nul && set "PYTHON_CMD=python"
)

if not defined PYTHON_CMD (
    echo Python bulunamadi. Lutfen Python 3.11 veya daha yeni surumu kurun.
    echo Indirme: https://www.python.org/downloads/windows/
    pause
    exit /b 1
)

if not exist "%VENV%\Scripts\python.exe" (
    echo Sanal ortam olusturuluyor: %VENV%
    %PYTHON_CMD% -m venv "%VENV%"
    if errorlevel 1 (
        echo Sanal ortam olusturulamadi.
        pause
        exit /b 1
    )
)

echo pip guncelleniyor...
"%VENV%\Scripts\python.exe" -m pip install --upgrade pip
if errorlevel 1 (
    echo pip guncellenemedi.
    pause
    exit /b 1
)

echo Kutuphaneler yukleniyor...
"%VENV%\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 (
    echo Kutuphaneler yuklenemedi. Internet baglantisini kontrol edin.
    pause
    exit /b 1
)

echo Kurulum tamamlandi.
exit /b 0
