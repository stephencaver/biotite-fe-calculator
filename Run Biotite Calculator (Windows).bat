@echo off
rem Double-click to run on Windows, or drag a JEOL export onto this file.
cd /d "%~dp0"
set "PY=python"
where py >nul 2>nul && set "PY=py -3"
%PY% -c "import openpyxl" 2>nul
if errorlevel 1 (
  echo Installing the openpyxl package ^(one time only^)...
  %PY% -m pip install --user -r requirements.txt
)
if "%~1"=="" (
  %PY% biotite_calc.py
) else (
  %PY% biotite_calc.py --open %*
)
if errorlevel 1 pause
