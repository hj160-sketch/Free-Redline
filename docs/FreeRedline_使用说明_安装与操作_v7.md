# FreeRedline 使用说明（安装与操作，v7）

生成时间：2026-02-13 07:23

本说明覆盖：安装包解压、安装注意事项、桌面快捷方式、OCR 组件、文件对比与导出。

## 1. 步骤 1：解压安装包

拿到压缩包后，先解压到一个固定目录（例如 D:\FreeRedline）。不要直接在压缩包内运行。

- 推荐目录：D:\FreeRedline 或 C:\Tools\FreeRedline
- 避免路径包含特殊字符，减少第三方组件报错概率

![步骤 1：解压安装包](docs/screenshots/01_unpack_package.png)

## 2. 步骤 2：确认关键文件不要删除

如果你使用便携版（dist\FreeRedline），请保留整个目录结构，尤其是 _internal 文件夹。

- 不要删除：FreeRedline.exe
- 不要删除：_internal 文件夹及其子文件
- 不要只单独拷贝 exe（会导致无法启动）

![步骤 2：确认关键文件不要删除](docs/screenshots/02_keep_files.png)

## 3. 步骤 3：安装版创建桌面快捷方式

运行 FreeRedline_Setup.exe 时，勾选“Create a desktop icon”即可自动创建桌面图标。

- 若安装时未勾选，可到开始菜单中右键 FreeRedline -> 更多 -> 打开文件位置 -> 发送到桌面快捷方式

![步骤 3：安装版创建桌面快捷方式](docs/screenshots/03_create_shortcut.png)

## 4. 步骤 4：OCR 额外组件（Tesseract）

OCR 识别扫描版 PDF 需要 Tesseract。安装器中可勾选“Install Tesseract OCR”。

- 首次安装建议勾选 OCR 组件
- 安装过程需要联网下载额外内容，请允许下载
- 若未安装成功，可单独运行 scripts\install_tesseract.ps1

![步骤 4：OCR 额外组件（Tesseract）](docs/screenshots/04_install_tesseract.png)

## 5. 步骤 5：打开软件

双击 FreeRedline 图标后，主界面会打开。默认在 Compare 页签。

![步骤 5：打开软件](docs/screenshots/05_open_app.png)

## 6. 步骤 6：选择 Old/New 文件

可拖拽文件到 Old file / New file，或者点击区域选择文件。

- 支持 DOCX/PDF/Excel 等输入
- 默认输出名会按 Redline_文件名 生成

![步骤 6：选择 Old/New 文件](docs/screenshots/06_select_files.png)

## 7. 步骤 7：执行 Compare

点击 Compare，右侧预览会展示 redline 结果。

- 先 Compare 再 Export（当前版本流程）

![步骤 7：执行 Compare](docs/screenshots/07_compare_done.png)

## 8. 步骤 8：导出 Word/PDF（可选 Track Changes）

在 Export after compare 区域选择导出类型，Word 可选择是否启用 Track Changes。

- DOCX + Track Changes=on：用 Word 修订记录增删
- PDF：自动加页眉（原文 compared to 新文 + 生成时间）

![步骤 8：导出 Word/PDF（可选 Track Changes）](docs/screenshots/08_export_track_changes.png)

## 9. 步骤 9：导出完成并下载

点击 Export 后，左侧会出现下载链接，点击即可保存导出文件。

![步骤 9：导出完成并下载](docs/screenshots/09_export_done.png)

## 10. 步骤 10：OCR 专用页签

在 OCR 页签中可单独上传 PDF，输出文本/Word 文件。

- OCR 语言可选：自动识别、英文、中文、中英混合

![步骤 10：OCR 专用页签](docs/screenshots/10_ocr_tab.png)

## 安装包发给他人的建议

- 优先发送：`installer/Output/FreeRedline_Setup.exe`（标准安装）
- 备选发送：`dist/FreeRedline` 整个文件夹（便携版）

## OCR 说明

- OCR 识别扫描件需要 Tesseract。
- 安装器可勾选自动安装；也可后续手动安装。
- 识别语言可在 OCR 下拉中选择自动/英文/中文/中英混合。
