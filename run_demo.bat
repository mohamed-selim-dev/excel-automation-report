@echo off
cd /d "%~dp0"
set PY=python
if exist "%USERPROFILE%\anaconda3\python.exe" set PY="%USERPROFILE%\anaconda3\python.exe"
%PY% generate_sample_data.py
%PY% excel_report.py
echo.
echo Done. Open sales_report.xlsx in this folder.
pause
