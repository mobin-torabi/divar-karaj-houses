@echo off
setlocal EnableExtensions
chcp 65001 >nul
cd /d "%~dp0"
title Divar House Scraper

echo(
echo  ===================================================
echo    Divar House Scraper  -  any Iranian city
echo  ===================================================
echo(

REM --- 1) Locate a working Python interpreter ---------------------------------
set "PY="
py -3 -c "import sys" >nul 2>nul && set "PY=py -3"
if not defined PY ( python -c "import sys" >nul 2>nul && set "PY=python" )
if not defined PY ( python3 -c "import sys" >nul 2>nul && set "PY=python3" )

if not defined PY (
  echo Python 3 was not found on this PC.
  echo Attempting to install it automatically via winget...
  echo(
  winget install -e --id Python.Python.3.12 --accept-source-agreements --accept-package-agreements
  echo(
  echo --------------------------------------------------------------------
  echo  Python has been installed. Please CLOSE this window and double-click
  echo  run.bat again so the new Python is detected.
  echo --------------------------------------------------------------------
  echo(
  pause
  exit /b 0
)
echo Using Python: %PY%

REM --- 2) Create a local virtual environment (first run only) -----------------
if not exist ".venv\Scripts\python.exe" (
  echo Setting up a local environment ^(first run only^)...
  %PY% -m venv .venv
  if errorlevel 1 (
    echo Could not create the virtual environment.
    pause
    exit /b 1
  )
)
set "VPY=.venv\Scripts\python.exe"

REM --- 3) Install dependencies (first run only) -------------------------------
if not exist ".venv\.deps_ok" (
  echo Installing dependencies ^(first run only, needs internet^)...
  "%VPY%" -m pip install --upgrade pip
  "%VPY%" -m pip install -r requirements.txt
  if errorlevel 1 (
    echo(
    echo Could not install dependencies. Check your internet connection and retry.
    pause
    exit /b 1
  )
  echo ok>".venv\.deps_ok"
)

REM --- 4) Run the scraper (it asks which city, then scrapes) ------------------
set "PYTHONIOENCODING=utf-8"
set "PYTHONUTF8=1"
echo(
"%VPY%" divar_scraper.py
echo(
echo Finished. Your Excel file ( ^<City^> - ^<date^>.xlsx ) is in this folder:
echo   %CD%
echo(
pause
endlocal
