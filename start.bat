@echo off
chcp 65001 >nul
title Thesis Workbench - Local Server
cd /d "%~dp0"

echo ============================================
echo   Thesis Workbench (Local) Starting...
echo ============================================
echo.

if not exist "server.py" (
    echo [ERROR] server.py not found!
    echo Please UNZIP the entire thesis_workbench.zip folder first, then double-click start.bat.
    echo.
    pause
    exit /b 1
)

set "PY_CMD="
where py >nul 2>nul && (py -3 --version >nul 2>nul && set "PY_CMD=py -3")
if not defined PY_CMD (
    where python >nul 2>nul && (python --version >nul 2>nul && set "PY_CMD=python")
)
if not defined PY_CMD (
    where python3 >nul 2>nul && (python3 --version >nul 2>nul && set "PY_CMD=python3")
)

if not defined PY_CMD (
    echo [ERROR] Python 3 is not installed or not in PATH.
    echo Please install Python 3 from https://www.python.org/downloads/
    echo IMPORTANT: Check "Add python.exe to PATH" during installation.
    echo.
    pause
    exit /b 1
)

echo [1/3] Found Python: %PY_CMD%
%PY_CMD% --version

echo [2/3] Checking dependencies (python-docx, pypdf)...
%PY_CMD% -c "import docx, pypdf" 2>nul
if errorlevel 1 (
    echo Installing python-docx and pypdf via Tsinghua mirror...
    %PY_CMD% -m pip install -r requirements.txt -i https://pypi.tuna.tsinghua.edu.cn/simple
    if errorlevel 1 (
        echo Retrying with default PyPI...
        %PY_CMD% -m pip install -r requirements.txt
    )
)

echo [3/3] Starting server at http://127.0.0.1:8765 ...
echo If browser does not open automatically, open http://127.0.0.1:8765 manually.
echo Keep this window open while using the workbench.
echo.
%PY_CMD% server.py %*
echo.
pause
