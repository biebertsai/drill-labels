@echo off
setlocal
cd /d "%~dp0"
set "APP_PYTHON=.venv\Scripts\python.exe"
if not exist "%APP_PYTHON%" (
    py -3 -m venv .venv
    if errorlevel 1 goto failed
)
"%APP_PYTHON%" -c "import xlrd, openpyxl, reportlab" >nul 2>&1
if errorlevel 1 (
    "%APP_PYTHON%" -m pip install --disable-pip-version-check -r requirements.txt
    if errorlevel 1 goto failed
)
"%APP_PYTHON%" app.py %*
if not errorlevel 1 exit /b 0
:failed
echo Startup failed. See the error above.
pause
exit /b 1
