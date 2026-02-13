$ErrorActionPreference = "Stop"

# FreeRedline OCR dependency installer (Windows).
# Goal: install Tesseract silently during app setup, then ensure PATH is usable.

function Test-TesseractInstalled {
  if (Get-Command tesseract -ErrorAction SilentlyContinue) {
    return $true
  }
  $candidates = @(
    "$env:ProgramFiles\Tesseract-OCR\tesseract.exe",
    "${env:ProgramFiles(x86)}\Tesseract-OCR\tesseract.exe"
  )
  foreach ($candidate in $candidates) {
    if (Test-Path $candidate) {
      return $true
    }
  }
  return $false
}

function Get-TesseractInstallDir {
  $cmd = Get-Command tesseract -ErrorAction SilentlyContinue
  if ($cmd -and $cmd.Source) {
    return Split-Path -Parent $cmd.Source
  }
  $candidates = @(
    "$env:ProgramFiles\Tesseract-OCR",
    "${env:ProgramFiles(x86)}\Tesseract-OCR"
  )
  foreach ($candidate in $candidates) {
    if (Test-Path (Join-Path $candidate "tesseract.exe")) {
      return $candidate
    }
  }
  return $null
}

function Add-DirToPathIfMissing {
  param(
    [Parameter(Mandatory = $true)]
    [string]$DirPath
  )

  if (-not (Test-Path $DirPath)) {
    return
  }

  $machinePath = [Environment]::GetEnvironmentVariable("Path", "Machine")
  $parts = @()
  if ($machinePath) {
    $parts = $machinePath -split ";" | Where-Object { $_ -ne "" }
  }
  $exists = $false
  foreach ($part in $parts) {
    if ($part.TrimEnd("\") -ieq $DirPath.TrimEnd("\")) {
      $exists = $true
      break
    }
  }
  if (-not $exists) {
    $newPath = if ($machinePath) { "$machinePath;$DirPath" } else { $DirPath }
    [Environment]::SetEnvironmentVariable("Path", $newPath, "Machine")
  }
}

if (Test-TesseractInstalled) {
  $dir = Get-TesseractInstallDir
  if ($dir) {
    Add-DirToPathIfMissing -DirPath $dir
  }
  exit 0
}

# Preferred route: winget package (quiet mode).
$winget = Get-Command winget -ErrorAction SilentlyContinue
if ($winget) {
  try {
    & $winget.Source install --id UB-Mannheim.TesseractOCR --exact --silent `
      --accept-package-agreements --accept-source-agreements
    if ($LASTEXITCODE -eq 0 -and (Test-TesseractInstalled)) {
      $dir = Get-TesseractInstallDir
      if ($dir) {
        Add-DirToPathIfMissing -DirPath $dir
      }
      exit 0
    }
  }
  catch {
    # Continue to direct-download fallback.
  }
}

# Fallback route: download known UB Mannheim installer builds and run silently.
$downloadUrls = @(
  "https://digi.bib.uni-mannheim.de/tesseract/tesseract-ocr-w64-setup-5.5.0.20241111.exe",
  "https://digi.bib.uni-mannheim.de/tesseract/tesseract-ocr-w64-setup-5.4.0.20240606.exe"
)

$installed = $false
foreach ($url in $downloadUrls) {
  $tmpExe = Join-Path $env:TEMP ("freeredline_tesseract_" + [guid]::NewGuid().ToString("N") + ".exe")
  try {
    Invoke-WebRequest -Uri $url -OutFile $tmpExe -UseBasicParsing
    Start-Process -FilePath $tmpExe -ArgumentList "/S" -Wait
    if (Test-TesseractInstalled) {
      $installed = $true
      break
    }
  }
  catch {
    # Try next URL.
  }
  finally {
    if (Test-Path $tmpExe) {
      Remove-Item $tmpExe -Force -ErrorAction SilentlyContinue
    }
  }
}

if (-not $installed) {
  throw "Failed to install Tesseract OCR automatically."
}

$finalDir = Get-TesseractInstallDir
if ($finalDir) {
  Add-DirToPathIfMissing -DirPath $finalDir
}

exit 0
