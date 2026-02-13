# FreeRedline 使用说明（安装与操作）v8

生成时间：2026-02-13 13:31

本手册包含：安装步骤、OCR 组件安装、文件对比、Track Changes 导出、超时处理。

## 一、安装前准备

- Windows 10/11（64 位）。
- 建议关闭可能拦截安装的安全软件白名单外阻断。
- 如需 OCR，请在安装时允许下载 Tesseract 组件。

## 二.1 第 1 步：解压安装包

先把收到的压缩包完整解压到固定目录，再执行安装程序。

- 推荐目录：D:\FreeRedline 或 C:\Tools\FreeRedline。
- 不要在压缩包内直接双击运行。
- 目录名尽量简短，避免特殊字符。

![第 1 步：解压安装包](screenshots/01_unpack_package.png)

## 二.2 第 2 步：确认关键文件不要删除

如果你使用便携目录（dist\FreeRedline），请保留完整结构。

- 必须保留 FreeRedline.exe。
- 必须保留 _internal 文件夹及全部子文件。
- 不要只拷贝 exe 单文件到别的位置。

![第 2 步：确认关键文件不要删除](screenshots/02_keep_files.png)

## 二.3 第 3 步：运行安装程序

双击安装程序 FreeRedline_Setup_0_1_1.exe，按向导继续。

- 如果被 Windows 拦截，请选择“仍要运行”。
- 建议使用默认安装目录。

![第 3 步：运行安装程序](screenshots/03_create_shortcut.png)

## 二.4 第 4 步：选择附加任务

在 Additional Tasks 页面建议勾选桌面图标和 OCR 组件。

- 勾选 Create a desktop icon，方便日常使用。
- 勾选 Install Tesseract OCR（用于扫描版 PDF）。
- OCR 组件安装时需要联网下载，请允许网络访问。

![第 4 步：选择附加任务](screenshots/04_install_tesseract.png)

## 二.5 第 5 步：安装完成后首次启动

点击桌面 FreeRedline 图标启动软件，确认首页正常显示。

- 首次启动可能略慢，等待 10~30 秒属正常。
- 若打不开，请先用管理员权限运行一次。

![第 5 步：安装完成后首次启动](screenshots/05_open_app.png)

## 二.6 第 6 步：切换界面语言（可选）

右上角 Language 可切换中文 / English / 日本語。

- 切换后按钮和说明会即时翻译。
- 下次启动会记住你的语言选择。

![第 6 步：切换界面语言（可选）](screenshots/01_home_en.png)

## 二.7 第 7 步：选择 Old file / New file

可直接拖拽文件到左侧区域，或点击选择文件。

- 支持 Word、PDF、Excel 文件。
- 默认输出名会自动生成 Redline_文件名。
- 输出路径默认保存到 New file 所在目录。

![第 7 步：选择 Old file / New file](screenshots/06_select_files.png)

## 二.8 第 8 步：先 Compare，再 Export

点击 Compare 先生成预览，再在左侧选择导出格式。

- Compare 只负责预览，不直接落盘最终文件。
- 导出前可调整页面范围：All pages / Changed pages only。

![第 8 步：先 Compare，再 Export](screenshots/07_compare_done.png)

## 二.9 第 9 步：导出 Track Changes 文档

Export 选 DOCX 后，Word track changes 可选 Yes。

- Track Changes speed 选 Fast（推荐）可显著降低超时概率。
- 若要保留更多细节可选 Full，但速度更慢。
- 导出后状态栏会显示 Saved to 的完整路径。

![第 9 步：导出 Track Changes 文档](screenshots/08_export_track_changes.png)

## 二.10 第 10 步：导出完成与下载

导出成功后左侧出现下载链接，点击即可保存。

- 可导出 DOCX 或 PDF。
- PDF 右上角会自动加入对比文件名和生成时间。

![第 10 步：导出完成与下载](screenshots/09_export_done.png)

## 二.11 第 11 步：OCR 标签页单独使用

OCR 标签支持单独上传扫描 PDF，导出文本或 Word。

- OCR 语言可选：自动 / 英文 / 中文 / 中英混合。
- 可下载 TXT 与 DOCX 结果，并在右侧预览文本。

![第 11 步：OCR 标签页单独使用](screenshots/10_ocr_tab.png)

## 二.12 第 12 步：导出超时处理

如果 Track Changes 导出超过 4 分钟，系统会自动报错并给出诊断。

- 先关闭任务管理器里的 WINWORD 进程，再重试。
- 优先使用 Fast + Changed pages only。
- 仍超时时可切换为颜色高亮导出。

![第 12 步：导出超时处理](screenshots/09_export_done.png)

## 三、常见问题

### 1) 导出的文件在哪里？
- 默认在 New file 所在目录，文件名默认为 `Redline_文件名`。
- 若手动填写 Output path，则优先保存到该目录。

### 2) 为什么 Track Changes 导出慢？
- Word 原生对比会调用 Word COM，文档越大越慢。
- 建议先用 `Fast` 模式和 `Changed pages only`。

### 3) OCR 无法使用怎么办？
- 重新运行安装包并勾选 `Install Tesseract OCR`。
- 或手动运行 `scripts\install_tesseract.ps1`。
