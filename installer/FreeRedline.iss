; Inno Setup script (builds a standard Windows installer).
; Requires Inno Setup to be installed.

#define AppName "FreeRedline"
#define AppVersion "0.1.1"
#define AppPublisher "FreeRedline"
#define AppExeName "FreeRedline.exe"

[Setup]
AppId={{6D8B63E4-0B64-4F55-A8B5-3E2C7D4E79B0}}
AppName={#AppName}
AppVersion={#AppVersion}
AppPublisher={#AppPublisher}
DefaultDirName={autopf}\{#AppName}
DefaultGroupName={#AppName}
OutputBaseFilename=FreeRedline_Setup_0_1_1
Compression=lzma
SolidCompression=yes
WizardStyle=modern

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Messages]
WizardSelectTasks=Select Additional Tasks / 选择附加任务
SelectTasksDesc=Which additional tasks should be performed? / 需要执行哪些附加任务？
SelectTasksLabel2=Select the additional tasks you would like Setup to perform while installing [name], then click Next. / 请选择安装 [name] 时要执行的附加任务，然后点击“下一步”。

[Tasks]
Name: "desktopicon"; Description: "Create a desktop shortcut / 创建桌面快捷方式"; GroupDescription: "Additional shortcuts / 附加快捷方式："; Flags: unchecked
Name: "installtesseract"; Description: "Install Tesseract OCR (recommended for scanned PDFs) / 安装 Tesseract OCR（推荐用于扫描版 PDF）"; GroupDescription: "Optional components / 可选组件："; Flags: unchecked

[Files]
; Build first: scripts\build_windows_exe.ps1 -> dist\FreeRedline\...
Source: "..\dist\FreeRedline\*"; DestDir: "{app}"; Flags: recursesubdirs ignoreversion
Source: "..\scripts\install_tesseract.ps1"; DestDir: "{tmp}"; Flags: ignoreversion deleteafterinstall

[Icons]
Name: "{group}\{#AppName}"; Filename: "{app}\{#AppExeName}"
Name: "{autodesktop}\{#AppName}"; Filename: "{app}\{#AppExeName}"; Tasks: desktopicon

[Run]
Filename: "powershell.exe"; Parameters: "-NoProfile -ExecutionPolicy Bypass -File ""{tmp}\install_tesseract.ps1"""; StatusMsg: "Installing Tesseract OCR..."; Flags: runhidden waituntilterminated; Tasks: installtesseract
Filename: "{app}\{#AppExeName}"; Description: "Launch {#AppName}"; Flags: nowait postinstall skipifsilent
