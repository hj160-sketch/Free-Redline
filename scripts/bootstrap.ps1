$ErrorActionPreference = "Stop"

if (-not (Get-Command python -ErrorAction SilentlyContinue)) {
  throw "Python not found in PATH. Please install Python 3.10+ from python.org and check 'Add to PATH'."
}

$pyver = ""
try {
  $pyver = & python -c "import sys; print('%d.%d.%d' % sys.version_info[:3])" 2>$null
} catch {
  $pyver = ""
}
if (-not $pyver) {
  throw "python.exe is present but not runnable. On Windows this is often the Microsoft Store stub. Please install Python 3.10+ from python.org and check 'Add to PATH'."
}

if (-not (Test-Path ".venv")) {
  python -m venv .venv
}

$venvPython = ".\\.venv\\Scripts\\python.exe"
if (-not (Test-Path $venvPython)) {
  throw "Virtualenv was not created correctly (.venv\\Scripts\\python.exe missing). Check your Python installation and try again."
}

# Avoid relying on Activate.ps1 (often blocked by policy). Call the venv python directly.
& $venvPython -m pip install -U pip
& $venvPython -m pip install -e ".[dev]"

Write-Host "Done. Try: freeredline --help"
