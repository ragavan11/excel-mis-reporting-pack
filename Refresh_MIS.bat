@echo off
REM Refresh_MIS.bat - one-click monthly refresh of the MIS pack
REM 1) save the new branch CSV files in data\branch_exports\
REM 2) close the workbook in WPS / Excel
REM 3) double-click this file
cd /d "%~dp0"
echo Refreshing workbook\Iowa_Spirits_MIS_Pack.xlsx ...
py scripts\refresh_mis.py
if errorlevel 1 (
  echo.
  echo *** Refresh finished with a problem - read the messages above. ***
) else (
  echo.
  echo Refresh OK. Open the workbook in WPS Spreadsheets and check the Control sheet.
)
pause
