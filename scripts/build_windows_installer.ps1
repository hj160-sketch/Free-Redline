$ErrorActionPreference = "Stop"

Write-Host "== FreeRedline Windows Installer build =="

# Step 1: build the app folder (dist\FreeRedline\...).
& "$PSScriptRoot\build_windows_exe.ps1"

# Step 2: compile Inno Setup script into a setup EXE.
$iscc = Get-Command iscc -ErrorAction SilentlyContinue
if (-not $iscc) {
  $fallbackPaths = @(
    "$env:LOCALAPPDATA\Programs\Inno Setup 6\ISCC.exe",
    "$env:ProgramFiles\Inno Setup 6\ISCC.exe",
    "${env:ProgramFiles(x86)}\Inno Setup 6\ISCC.exe"
  )
  $isccPath = $fallbackPaths | Where-Object { Test-Path $_ } | Select-Object -First 1
  if (-not $isccPath) {
    throw "Inno Setup Compiler (iscc) not found. Install Inno Setup, then rerun this script."
  }
  $iscc = [pscustomobject]@{ Source = $isccPath }
}

$issPath = Join-Path $PSScriptRoot "..\installer\FreeRedline.iss"
& $iscc.Source $issPath
if ($LASTEXITCODE -ne 0) {
  throw "Inno Setup compilation failed."
}

Write-Host ""
Write-Host "Installer build done."
Write-Host "Check output near the .iss script folder (usually installer\Output\FreeRedline_Setup.exe)."
