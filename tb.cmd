@echo off
rem Wrapper to run Toolbox CLI from any folder, using the same Python as install.bat
setlocal
set "PYTHON_CMD=python"
python -c "" >nul 2>nul
if %errorlevel% equ 0 goto :run

set "PYTHON_CMD="
for /d %%d in ("%LocalAppData%\Programs\Python\Python*") do (
    if exist "%%d\python.exe" set "PYTHON_CMD=%%d\python.exe"
)
if not defined PYTHON_CMD (
    echo [ERROR] Python 3.8+ was not detected. / Python 3.8+ no fue detectado.
    exit /b 1
)

:run
"%PYTHON_CMD%" "%~dp0toolbox_cli\toolbox.py" %*
