# E-Office Desktop

Python/PySide6 desktop app for migrating the `Ofislər.xlsx` workbook into a local SQLite debt and trade ledger.

## Run in Development

```bash
python3 main.py
```

On first run the app creates the database automatically. On Windows, runtime data is stored under `%LOCALAPPDATA%\EOffice`:
- `eoffice.db`
- `backups/`
- `exports/`

## Smoke Check

```bash
python3 smoke_test.py
```

## Windows EXE Build

Use the PowerShell script on a Windows machine:

```powershell
Set-ExecutionPolicy -Scope Process Bypass -Force
.\packaging\windows\build_windows.ps1
```

The script will:
1. Install Python 3.12 with `winget` if `py` is missing and `winget` is available.
2. Create `.venv`.
3. Install runtime and build dependencies.
4. Build a single-file `dist\EOffice.exe` with PyInstaller.

## Windows Setup.exe

After the EXE build, create the installer with Inno Setup on a Windows machine:

```powershell
Set-ExecutionPolicy -Scope Process Bypass -Force
.\packaging\windows\build_installer.ps1
```

This produces `Release\Setup.exe`.
The installer bundles only the built `EOffice.exe`; the workbook is already embedded in that EXE, so the end user needs just the single `Setup.exe` file.

To make the upload archive:

```powershell
Set-ExecutionPolicy -Scope Process Bypass -Force
.\packaging\windows\make_1zip.ps1
```

This produces `1.zip` from the `Release` folder.

If you only need the packaging command, the script runs:

```powershell
py -3 -m PyInstaller --onefile --windowed --name EOffice --add-data "Ofislər.xlsx;." --collect-all PySide6 main.py
```

## Notes

- `Ofislər.xlsx` is bundled into the executable build and also discovered from the project root during development.
- The app uses the user profile directory on Windows so it can write the database without admin rights.
