# Windows Installer (Inno Setup)

## One-click build (recommended)

```powershell
.\scripts\build_windows_installer.ps1
```

This script will:
- build `dist/FreeRedline/FreeRedline.exe`
- compile `installer/FreeRedline.iss`
- produce installer EXE (usually `installer/Output/FreeRedline_Setup.exe`)

## Manual build

1) Build the app folder:

```powershell
.\scripts\build_windows_exe.ps1
```

This produces `dist/FreeRedline/FreeRedline.exe` plus runtime files.

2) Install Inno Setup (Windows)

3) Open `installer/FreeRedline.iss` in Inno Setup Compiler and click **Compile**.

Output: `FreeRedline_Setup.exe`

## OCR 自动安装（Tesseract）

安装向导里新增了可选项：
- `Install Tesseract OCR (recommended for scanned PDFs)`

勾选后，安装包会在安装阶段自动尝试安装 Tesseract（优先 `winget`，失败则回退到官方安装包下载）。
