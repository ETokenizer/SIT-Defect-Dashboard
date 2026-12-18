@echo off
setlocal
cd /d "%~dp0"
title CALM Defect Status Dashboard - Launcher
set "PY="
python --version >nul 2>&1 && set "PY=python"
if not defined PY (
    py -3 --version >nul 2>&1 && set "PY=py -3"
)
if not defined PY (
    echo [ERROR] Python was not found on this computer.
    echo         Please install Python 3 ^(Microsoft Store or Software Center^), then run this file again.
    echo.
    pause
    exit /b 1
)
%PY% -c "import openpyxl" >nul 2>&1
if errorlevel 1 (
    echo Installing required package openpyxl for the current user ...
    %PY% -m pip install --user openpyxl
    %PY% -c "import openpyxl" >nul 2>&1
    if errorlevel 1 (
        echo [ERROR] openpyxl could not be installed. Please run:  %PY% -m pip install --user openpyxl
        echo.
        pause
        exit /b 1
    )
)
rem Port 8767 (SIT2 Defect Quality Check uses 8766 - both can run together).
rem If an older version of THIS dashboard is running, it is replaced automatically.
echo Starting CALM Defect Status Dashboard V2.3 ...
start "CALM Defect Status Dashboard Server V2.3" /min %PY% calm_defect_server.py
timeout /t 4 /nobreak >nul
exit /b 0
