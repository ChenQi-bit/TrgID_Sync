@echo off
setlocal EnableExtensions
cd /d "%~dp0"
title TrgID Sync V1.0.1 TEST

rem ============================================================
rem  TrgID Sync V1.0.1 TEST portable launcher (ASCII only)
rem  - Locates TrgID_Sync.py next to this BAT file
rem  - Tries py -3 / py / python / python3, probing each for real
rem  - Requires tkinter and openpyxl to be importable
rem  - Never downloads or installs dependencies automatically
rem ============================================================

if not exist "TrgID_Sync.py" (
  echo [ERROR] TrgID_Sync.py was not found next to this BAT file.
  echo Please put TrgID_Sync.py and this BAT file in the same folder.
  echo.
  pause
  exit /b 1
)

set "PYCMD="
call :probe "py -3"   && goto :have
call :probe "py"      && goto :have
for /f "delims=" %%P in ('where python python3 2^>nul') do (
  call :probe_path "%%P" && goto :have
)

echo [ERROR] No usable Python environment was found.
echo.
echo Requirements:
echo   1. Python 3.8 or newer, including tkinter.
echo   2. openpyxl (install with: python -m pip install openpyxl).
echo.
echo Tried: py -3, py, python, python3.
echo.
pause
exit /b 1

:have
%PYCMD% "TrgID_Sync.py"
set "RC=%ERRORLEVEL%"
if not "%RC%"=="0" (
  echo.
  echo [INFO] Program exited with code %RC%.
  pause
)
exit /b 0

:probe
set "PYCMD="
for /f "usebackq delims=" %%i in (`%~1 -c "import sys; print(sys.executable)" 2^>nul`) do set "PYCMD=%~1"
if not defined PYCMD exit /b 1
%~1 -c "import tkinter, openpyxl" >nul 2>nul
if errorlevel 1 (
  set "PYCMD="
  exit /b 1
)
exit /b 0

:probe_path
for %%F in ("%~1") do if %%~zF EQU 0 exit /b 1
"%~1" -c "import tkinter, openpyxl" >nul 2>nul
if errorlevel 1 exit /b 1
set PYCMD="%~1"
exit /b 0
