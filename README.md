# FreeRedline

一个轻量的“法律红线对比”工具：对比两个 **Word（.docx）**、**PDF（.pdf）** 或 **Excel（.xlsx/.xlsm/.csv）** 文件，生成清晰的 redline（新增/删减/替换）报告（输出为 DOCX 或 PDF，可用不同颜色标注）。

## 功能（MVP）

- 支持 `.docx`、`.pdf`、`.xlsx/.xlsm/.csv`（基于文本提取；扫描件 PDF 不含 OCR）
- 支持两种对比引擎：
  - `highlight`：文本级高亮（适配所有输入类型）
  - `word_track_changes`：Word 原生 Track Changes（仅 DOCX vs DOCX，最大限度保留格式）
- 生成：
  - `DOCX` 报告（新增/删减用颜色 + 底色标注）
  - `PDF` 报告（由 DOCX 转换）
  - `Markdown` 报告（`.md`）
  - `HTML` 报告（可选）
- 每个 redline 输出末尾自动附加 `Redline Summary`（新增/删减统计）
- PDF/DOCX 中发生改动的段落，左侧会加竖线标记，便于法务快速扫读
- 新增可选项：识别 DOCX 的“仅格式变化”（文字不变），并用绿色高亮标注
- 提供命令行 + 简易桌面 GUI（Tk）

## 安装

### 1) 安装 Python（Windows）

需要先安装 **Python 3.10+**（建议从 python.org 安装，并勾选 “Add python.exe to PATH”）。

### 2) 安装依赖

在本目录执行（推荐创建虚拟环境）：

```powershell
.\scripts\bootstrap.ps1
```

或手动安装：

```powershell
python -m pip install -e .[dev]
```

提示：如果不方便激活虚拟环境，也可以直接用虚拟环境里的 Python，例如：

```powershell
.\.venv\Scripts\python -m pip install -e ".[dev,ui,desktop]"
```

### 3) （可选）启用 OCR（用于扫描件 PDF / 图片）

1) 安装 Tesseract OCR（并把 `tesseract` 加到 PATH；如需中文识别请安装语言包 `chi_sim`）。
2) 安装 OCR 依赖：

```powershell
python -m pip install -e ".[dev,ocr]"
```

### 4) （可选）启用 PDF 输出

PDF 输出需要下面任一环境：

- Windows + 已安装 Microsoft Word：安装 `docx2pdf`
- 或已安装 LibreOffice（`soffice` 在 PATH）

安装依赖：

```powershell
python -m pip install -e ".[dev,pdf]"
```

## 使用（命令行）

```powershell
freeredline compare old.docx new.docx --out redline.html
freeredline compare old.docx new.docx --out redline.md
freeredline compare old.pdf  new.pdf  --out redline.docx
freeredline compare old.xlsx new.xlsx --out redline.docx
freeredline compare old.xlsx new.xlsx --out redline.pdf
freeredline compare old.docx new.docx --engine word_track_changes --format docx --out redline_tc.docx
freeredline compare old.docx new.docx --engine word_track_changes --format pdf --pdf-pages changed --out changed_pages.pdf
freeredline compare old.docx new.docx --engine word_track_changes --format docx --docx-pages changed --out changed_pages.docx
```

不写 `--out` 时会自动生成默认输出文件名。
默认文件名规则：使用 **New file（修改稿）** 的文件名作为前缀，例如 `NewDoc_redline.docx`。

### OCR 输出与参数

- 当输入是扫描件 PDF 或图片（`.png/.jpg/...`）时，会先 OCR，把识别到的文本写到 `ocr_text/` 下面，再进行对比。
- 常用参数：
  - `--ocr auto|off|on`（默认 `auto`：提取不到文字时才 OCR）
  - `--ocr-dir ocr_text`（OCR 文本缓存目录）
  - `--ocr-lang eng`（例如 `eng+chi_sim`）

### 颜色选择

- `--ins-color #1a73e8`（新增颜色）
- `--del-color #d93025`（删减颜色）

### DOCX 修订（Tracked Changes）

如果输入的 Word 本身带“修订/跟踪更改”，默认按 **最终版（Final）** 提取可见文本再对比。需要按“原始版（Original）”对比时：

- `--docx-revision final|original`（默认 `final`）

### Word 原生 Track Changes（保留格式）

- `--engine word_track_changes`：调用 Microsoft Word 原生对比，输出是真正修订文档。
- `--engine highlight`：使用文本高亮引擎（原有模式）。
- 仅支持 `DOCX vs DOCX`。
- 建议输出 `docx` 或 `pdf`（`html` 不适用于该引擎）。

### PDF 页面范围（仅 Word Track Changes 引擎）

- `--pdf-pages all`：导出全部页面（默认）
- `--pdf-pages changed`：仅导出发生修订的页面

### DOCX 页面范围（仅 Word Track Changes 引擎）

- `--docx-pages all`：导出全部页面（默认）
- `--docx-pages changed`：仅导出发生修订的页面

## 使用（桌面 GUI）

```powershell
freeredline-gui
```

## 使用（网页 UI，推荐给非技术用户）

直接双击：`Start_FreeRedline_UI.bat`（首次会自动创建 `.venv` 并安装依赖）

启动（会自动打开浏览器）：

```powershell
freeredline-ui
```

或直接双击：`Start_FreeRedline_UI.bat`

如果窗口一闪而过，请直接从终端运行 `.\Start_FreeRedline_UI.bat`，或查看日志：`freeredline_ui.log`。

网页 UI 新增选项：
- `Compare engine`：默认 `Auto`（使用 Highlight）；需要 Word 原生修订时手动切到 `Word Track Changes`
 - `Pages`：可选 `All pages` / `Changed pages only`（用于 DOCX/PDF 导出）
- `Git Diff` 页支持导出 `HTML / DOCX / PDF`
- 右上角 `Language`：支持 `English / 中文 / 日本語`（切换后按钮与说明即时翻译）

## 使用（桌面 App UI，像普通软件一样打开）

直接双击：`Start_FreeRedline_App.bat`（首次会自动创建 `.venv` 并安装依赖）

启动（会打开一个桌面窗口，不需要命令行）：

```powershell
freeredline-app
```

或直接双击：`Start_FreeRedline_App.bat`

如果桌面窗口没弹出，请查看日志：`freeredline_app.log`。
说明：如果系统里无法安装 `pywebview`，App 会自动切换到原生 Tk 桌面界面，不会闪退。
桌面 App 顶部右侧也提供语言切换（English / 中文 / 日本語）。

## 打包成 EXE / 安装包（Windows）

- 一键构建安装包 EXE：`.\scripts\build_windows_installer.ps1`
- 仅构建桌面 EXE：`.\scripts\build_windows_exe.ps1`
- 手动 Inno Setup 方式：`installer/FreeRedline.iss`（见 `installer/README.md`）
- 安装包中可勾选自动安装 Tesseract（用于 OCR）

## 使用说明（Word）

见：`docs/FreeRedline_User_Guide_v5.docx`（含最新界面截图，已修复乱码）

## 说明与限制

- `.docx`：目前按“段落/表格行”为单位对齐，再在段落内做细粒度 diff；不保证完全保留原始排版与样式。
- `.pdf`：目前以文本提取为主，适合“可复制文本”的 PDF；如果 PDF 是扫描图片，需先 OCR。
- `.xlsx/.xlsm/.csv`：按“工作表 + 行”提取文本并对比，输出为红线文档；暂不支持 `.xls`（请先另存为 `.xlsx`）。

## 下一步（如果你希望更像 Litera）

- 保留原 Word 样式/编号/脚注/批注
- 更智能的段落对齐（移动/重排检测）
- PDF 视觉层对比（高亮标注）与 OCR
