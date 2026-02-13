@echo off
setlocal

REM Simple double-click launcher for non-technical users.
REM It assumes you have a real Python installed (python.org recommended).
REM First run will auto-create a venv and install deps.

cd /d "%~dp0"
set LOGFILE=%~dp0freeredline_ui.log

if exist ".venv\Scripts\python.exe" (
  set PYEXE=.venv\Scripts\python.exe
) else (
  set PYEXE=python
)

%PYEXE% -c "import sys; print(sys.version)" >nul 2>&1
if errorlevel 1 (
  echo Python is not available, or you are hitting the Microsoft Store stub.
  echo Please install Python 3.10+ from python.org and check "Add python.exe to PATH".
  echo If you already installed Python, restart VS Code / PowerShell and try again.
  echo Tip: run "where python" and avoid ...\\Microsoft\\WindowsApps\\python.exe
  pause
  exit /b 1
)

if not exist ".venv\Scripts\python.exe" (
  echo [1/3] Creating virtual environment...
  python -m venv .venv
  if errorlevel 1 (
    echo Failed to create .venv. Check your Python installation and try again.
    pause
    exit /b 1
  )
)

set PYEXE=.venv\Scripts\python.exe

echo [2/3] Installing dependencies...
%PYEXE% -m pip install -U pip
%PYEXE% -m pip install -e ".[ui,ocr,pdf,word]"
if errorlevel 1 (
  echo Failed to install dependencies.
  echo You can retry by running this file again, or run:
  echo   .\.venv\Scripts\python -m pip install -e ".[ui,ocr,pdf,word]"
  pause
  exit /b 1
)

REM Start the local web UI
echo [3/3] Starting FreeRedline UI...
echo -------------------------------------------------- > "%LOGFILE%"
echo [%date% %time%] Starting UI... >> "%LOGFILE%"
%PYEXE% -m freeredline.webapp >> "%LOGFILE%" 2>&1
if errorlevel 1 (
  echo FreeRedline UI failed to start.
  echo See log: "%LOGFILE%"
  pause
  exit /b 1
)
endlocal
