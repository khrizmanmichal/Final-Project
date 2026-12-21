@echo off
setlocal
set "PROJECT_DIR=%~dp0"
set "PYTHON=%PROJECT_DIR%.venv\Scripts\python.exe"

if not exist "%PYTHON%" (
    echo The project Python environment was not found.
    echo Please follow the setup instructions in README.md first.
    pause
    exit /b 1
)

"%PYTHON%" "%PROJECT_DIR%qpcr_analysis.py"
if errorlevel 1 (
    echo.
    echo The qPCR analysis stopped with an error. See the message above.
    pause
)
