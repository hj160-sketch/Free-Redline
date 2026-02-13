@echo off
setlocal

REM Double-click launcher for the desktop app wrapper (WebView window).
REM First run will auto-create a venv and install deps.

cd /d "%~dp0"
set LOGFILE=%~dp0freeredline_app.log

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
echo Installing desktop embedded UI runtime...
%PYEXE% -m pip install --no-deps pywebview==6.1 QtPy PyQt6 PyQt6-WebEngine bottle proxy_tools
%PYEXE% -m pip install PyQt6-Qt6 PyQt6-sip PyQt6-WebEngine-Qt6
if errorlevel 1 (
  echo Failed to install embedded desktop UI runtime.
  echo Try manually:
  echo   .\.venv\Scripts\python -m pip install --no-deps pywebview==6.1 QtPy PyQt6 PyQt6-WebEngine bottle proxy_tools
  echo   .\.venv\Scripts\python -m pip install PyQt6-Qt6 PyQt6-sip PyQt6-WebEngine-Qt6
  pause
  exit /b 1
)

echo [3/3] Starting FreeRedline App...
echo -------------------------------------------------- > "%LOGFILE%"
echo [%date% %time%] Starting desktop app... >> "%LOGFILE%"
%PYEXE% -m freeredline.desktop_app >> "%LOGFILE%" 2>&1
if errorlevel 1 (
  echo FreeRedline App failed to start.
  echo See log: "%LOGFILE%"
  pause
  exit /b 1
)
endlocal
