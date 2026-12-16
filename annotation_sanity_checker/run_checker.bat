@echo off
rem Option 1: drag one Excel workbook onto this file.
rem Option 2: double-click this file to check every .xlsx in the "input" folder.
rem Checked workbooks go to "output", HTML reports go to "report".
cd /d "%~dp0"
where py >nul 2>nul
if %errorlevel%==0 (set PY=py) else (set PY=python)
if "%~1"=="" (
    %PY% sanity_checker.py --live
) else (
    %PY% sanity_checker.py "%~1" --live
)
echo.
pause
