@echo off
chcp 65001 >nul
setlocal EnableExtensions
cd /d "%~dp0"
title Build DeadStock.exe and put the icon on the Desktop

set "PY="
where py >nul 2>nul && set "PY=py"
if not defined PY (
  where python >nul 2>nul && set "PY=python"
)
if not defined PY goto no_python

%PY% -m pip --version >nul 2>nul
if errorlevel 1 goto no_pip

echo Installing PyInstaller, openpyxl and pywebview, needs internet once ...
%PY% -m pip install --upgrade --quiet pyinstaller openpyxl pywebview
if errorlevel 1 goto pip_failed

%PY% -c "import webview" >nul 2>nul
if errorlevel 1 echo Note: pywebview is not usable on this PC, the app will open in the browser instead.

echo Building DeadStock.exe ...
%PY% -m PyInstaller --noconfirm --clean --onefile --windowed --icon "DeadStock.ico" --name DeadStock --add-data "deadstock.py;." --hidden-import webview --collect-all webview --distpath "build_out" app.py
if not exist "build_out\DeadStock.exe" goto build_failed

if not exist "dist" mkdir "dist"
copy /y "build_out\DeadStock.exe" "dist\DeadStock.exe" >nul
if errorlevel 1 goto exe_in_use
copy /y "DeadStock.ico" "dist\" >nul
copy /y "current_report.xlsx" "dist\" >nul
copy /y "dead_stock.db" "dist\" >nul
copy /y "config.json" "dist\" >nul

echo Putting the icon on your Desktop ...
powershell -NoProfile -ExecutionPolicy Bypass -Command "$p=[IO.Path]::Combine([Environment]::GetFolderPath('Desktop'),'Dead Stock.lnk'); $s=(New-Object -ComObject WScript.Shell).CreateShortcut($p); $s.TargetPath='%CD%\dist\DeadStock.exe'; $s.WorkingDirectory='%CD%\dist'; $s.IconLocation='%CD%\dist\DeadStock.ico'; $s.Description='Dead Stock report'; $s.Save(); if (Test-Path $p) { exit 0 } else { exit 1 }"
if errorlevel 1 goto shortcut_failed

echo.
echo DONE. Look on your Desktop for the icon "Dead Stock".
echo Double-click it and the report opens in its own window.
echo The program itself is dist\DeadStock.exe and DeadStock.bat still works too.
echo.
pause
exit /b 0

:no_python
echo Python is not installed. Install Python 3 from python.org, tick "Add python.exe to PATH" in the setup, then run this file again.
echo Nothing was changed.
pause
exit /b 1

:no_pip
echo Python is installed but pip is missing. Reinstall Python 3 with "pip" ticked in the setup, then run this file again.
echo Nothing was changed.
pause
exit /b 1

:pip_failed
echo Could not install PyInstaller. Check the internet connection and run this file again.
echo Nothing was changed. DeadStock.bat still works.
pause
exit /b 1

:build_failed
echo The build failed. Read the messages above.
echo Nothing was changed. DeadStock.bat and any older dist\DeadStock.exe still work.
pause
exit /b 1

:exe_in_use
echo The new program was built but the old dist\DeadStock.exe is open, so it could not be replaced.
echo Close the app window, then run this file again.
echo Your old launcher still works.
pause
exit /b 1

:shortcut_failed
echo The program was built, but the Desktop shortcut could not be created.
echo Open the folder and use DeadStock.bat, or run dist\DeadStock.exe.
pause
exit /b 1
