@echo off
setlocal
cd /d "%~dp0"
title Dead Stock - Dead Stock Report
set "PY="
where py >nul 2>nul && set "PY=py"
if not defined PY (where python >nul 2>nul && set "PY=python")
if not defined PY (
  echo.
  echo   Python is not installed on this PC.
  echo   1^) Install Python 3 from https://www.python.org/downloads/windows/
  echo   2^) During setup tick: Add python.exe to PATH
  echo   3^) Double-click this file again.
  echo.
  pause
  exit /b 1
)
%PY% -c "import openpyxl" >nul 2>nul
if errorlevel 1 (
  echo Installing openpyxl, needs internet once ...
  %PY% -m pip install --quiet openpyxl
)
%PY% -c "import webview" >nul 2>nul
if errorlevel 1 (
  echo Installing pywebview, needs internet once ...
  %PY% -m pip install --quiet pywebview
)
%PY% app.py
if errorlevel 1 pause
