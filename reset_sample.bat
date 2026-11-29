@echo off
REM Put the sample data back to its initial state (everything under sample\ is rebuilt).
pushd "%~dp0"
set "PY="
python -c "import sys" >nul 2>nul
if %errorlevel%==0 set "PY=python"
if not defined PY (
  py -3 -c "import sys" >nul 2>nul
  if not errorlevel 1 set "PY=py -3"
)
if not defined PY (
  echo Python was not found. Please install Python 3.10 or later first.
  popd
  pause
  exit /b 1
)
%PY% tools\make_sample_data.py
popd
pause
