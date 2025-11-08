@echo off
setlocal

REM Build standalone EXE using PyInstaller
REM Requires: pip install pyinstaller python-docx

where pyinstaller >nul 2>nul
if %errorlevel% neq 0 (
  echo PyInstaller not found. Installing...
  pip install --upgrade pyinstaller || goto :error
)

echo Building IncidentFiller.exe...
pyinstaller --noconfirm --clean incident_filler_gui.spec || goto :error

echo.
echo Build complete. EXE at: dist\IncidentFiller\IncidentFiller.exe
exit /b 0

:error
echo Build failed.
exit /b 1

