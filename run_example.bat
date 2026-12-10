@echo off
chcp 65001 >nul
cd /d "%~dp0"
REM ============================================================
REM  Edit the file names on the python line below, then save.
REM  First file  = new M3 export (xlsx)
REM  Second file = previous dead stock report (xlsx)
REM ============================================================
python deadstock.py --export "export.xlsx" --prev "dead stock.xlsx" --out "Dead_Stock_Report.xlsx"
echo.
echo Done. Press any key to close.
pause
