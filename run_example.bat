@echo off
chcp 65001 >nul
cd /d "%~dp0"
REM ============================================================
REM  عدّل أسماء الملفات في السطر اللي تحت وبعدين احفظ الملف
REM  الملف الأول   = تصدير M3 الجديد
REM  الملف التاني  = تقرير الديد ستوك القديم
REM ============================================================
python deadstock.py --export "export.xlsx" --prev "dead stock.xlsx" --out "Dead_Stock_Report.xlsx"
echo.
echo خلص. اضغط أي زرار.
pause
