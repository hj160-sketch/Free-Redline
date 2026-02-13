$ErrorActionPreference = "Stop"

Write-Host "== FreeRedline Windows EXE build =="

if (-not (Get-Command python -ErrorAction SilentlyContinue)) {
  throw "Python not found in PATH. Install Python 3.10+ from python.org."
}

$buildVenv = ".venv-build"
if (-not (Test-Path $buildVenv)) {
  python -m venv $buildVenv
}

. "$buildVenv\\Scripts\\Activate.ps1"
python -m pip install -U pip

# Build deps + runtime deps.
# Install web stack + OCR/PDF/Word deps.
python -m pip install -e ".[ui,ocr,pdf,word]"
# Install desktop embedded UI runtime without pythonnet.
python -m pip install --no-deps pywebview==6.1 QtPy PyQt6 PyQt6-WebEngine bottle proxy_tools
python -m pip install PyQt6-Qt6 PyQt6-sip PyQt6-WebEngine-Qt6
python -m pip install pyinstaller

if (Test-Path "dist\\FreeRedline") { Remove-Item -Recurse -Force "dist\\FreeRedline" }
if (Test-Path "build") { Remove-Item -Recurse -Force "build" }

Write-Host "Building desktop EXE (embedded WebView mode)..."

pyinstaller `
  --noconfirm `
  --clean `
  --windowed `
  --onedir `
  --name "FreeRedline" `
  --icon "freeredline\\assets\\freeredline_logo_option2.ico" `
  --hidden-import "win32timezone" `
  --hidden-import "webview.platforms.qt" `
  "freeredline\\desktop_app.py"

Write-Host ""
Write-Host "Built: dist\\FreeRedline\\FreeRedline.exe"
Write-Host "Tip: copy the whole dist\\FreeRedline folder for portable use."
