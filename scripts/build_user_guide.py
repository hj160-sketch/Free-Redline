from __future__ import annotations

import datetime as dt
import subprocess
import textwrap
import zipfile
from pathlib import Path

import fitz
from docx import Document
from docx.shared import Inches
from PIL import Image, ImageDraw, ImageFont

from freeredline.export_pdf import docx_to_pdf


# Repository paths.
ROOT = Path(__file__).resolve().parents[1]
DOCS_DIR = ROOT / "docs"
SHOTS_DIR = DOCS_DIR / "screenshots"

# Output files.
MD_PATH = DOCS_DIR / "FreeRedline_使用说明_安装与操作_v7.md"
DOCX_PATH = DOCS_DIR / "FreeRedline_使用说明_安装与操作_v7.docx"
PDF_PATH = DOCS_DIR / "FreeRedline_使用说明_安装与操作_v7.pdf"


# Step-by-step user guide content.
GUIDE_STEPS: list[dict[str, object]] = [
    {
        "title": "步骤 1：解压安装包",
        "desc": "拿到压缩包后，先解压到一个固定目录（例如 D:\\FreeRedline）。不要直接在压缩包内运行。",
        "image": SHOTS_DIR / "01_unpack_package.png",
        "details": [
            "推荐目录：D:\\FreeRedline 或 C:\\Tools\\FreeRedline",
            "避免路径包含特殊字符，减少第三方组件报错概率",
        ],
    },
    {
        "title": "步骤 2：确认关键文件不要删除",
        "desc": "如果你使用便携版（dist\\FreeRedline），请保留整个目录结构，尤其是 _internal 文件夹。",
        "image": SHOTS_DIR / "02_keep_files.png",
        "details": [
            "不要删除：FreeRedline.exe",
            "不要删除：_internal 文件夹及其子文件",
            "不要只单独拷贝 exe（会导致无法启动）",
        ],
    },
    {
        "title": "步骤 3：安装版创建桌面快捷方式",
        "desc": "运行 FreeRedline_Setup.exe 时，勾选“Create a desktop icon”即可自动创建桌面图标。",
        "image": SHOTS_DIR / "03_create_shortcut.png",
        "details": [
            "若安装时未勾选，可到开始菜单中右键 FreeRedline -> 更多 -> 打开文件位置 -> 发送到桌面快捷方式",
        ],
    },
    {
        "title": "步骤 4：OCR 额外组件（Tesseract）",
        "desc": "OCR 识别扫描版 PDF 需要 Tesseract。安装器中可勾选“Install Tesseract OCR”。",
        "image": SHOTS_DIR / "04_install_tesseract.png",
        "details": [
            "首次安装建议勾选 OCR 组件",
            "安装过程需要联网下载额外内容，请允许下载",
            "若未安装成功，可单独运行 scripts\\install_tesseract.ps1",
        ],
    },
    {
        "title": "步骤 5：打开软件",
        "desc": "双击 FreeRedline 图标后，主界面会打开。默认在 Compare 页签。",
        "image": SHOTS_DIR / "05_open_app.png",
        "details": [],
    },
    {
        "title": "步骤 6：选择 Old/New 文件",
        "desc": "可拖拽文件到 Old file / New file，或者点击区域选择文件。",
        "image": SHOTS_DIR / "06_select_files.png",
        "details": [
            "支持 DOCX/PDF/Excel 等输入",
            "默认输出名会按 Redline_文件名 生成",
        ],
    },
    {
        "title": "步骤 7：执行 Compare",
        "desc": "点击 Compare，右侧预览会展示 redline 结果。",
        "image": SHOTS_DIR / "07_compare_done.png",
        "details": [
            "先 Compare 再 Export（当前版本流程）",
        ],
    },
    {
        "title": "步骤 8：导出 Word/PDF（可选 Track Changes）",
        "desc": "在 Export after compare 区域选择导出类型，Word 可选择是否启用 Track Changes。",
        "image": SHOTS_DIR / "08_export_track_changes.png",
        "details": [
            "DOCX + Track Changes=on：用 Word 修订记录增删",
            "PDF：自动加页眉（原文 compared to 新文 + 生成时间）",
        ],
    },
    {
        "title": "步骤 9：导出完成并下载",
        "desc": "点击 Export 后，左侧会出现下载链接，点击即可保存导出文件。",
        "image": SHOTS_DIR / "09_export_done.png",
        "details": [],
    },
    {
        "title": "步骤 10：OCR 专用页签",
        "desc": "在 OCR 页签中可单独上传 PDF，输出文本/Word 文件。",
        "image": SHOTS_DIR / "10_ocr_tab.png",
        "details": [
            "OCR 语言可选：自动识别、英文、中文、中英混合",
        ],
    },
]


def _assert_text_clean(text: str, *, where: str) -> None:
    # Replace-character U+FFFD usually means mojibake/encoding corruption.
    if "\ufffd" in text:
        raise RuntimeError(f"{where} 存在乱码字符 U+FFFD")


def _pick_font(size: int) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    # Prefer CJK-capable fonts on Windows.
    candidates = [
        Path(r"C:\Windows\Fonts\msyh.ttc"),
        Path(r"C:\Windows\Fonts\msyhbd.ttc"),
        Path(r"C:\Windows\Fonts\simhei.ttf"),
        Path(r"C:\Windows\Fonts\simsun.ttc"),
    ]
    for path in candidates:
        if path.exists():
            return ImageFont.truetype(str(path), size=size)
    return ImageFont.load_default()


def _draw_wrapped_text(
    draw: ImageDraw.ImageDraw,
    *,
    text: str,
    font,
    x: int,
    y: int,
    max_width: int,
    line_spacing: int = 8,
    fill=(232, 238, 252),
) -> int:
    # Manual wrapping gives predictable layout in screenshots.
    words = list(text)
    lines: list[str] = []
    buffer = ""
    for ch in words:
        candidate = buffer + ch
        bbox = draw.textbbox((0, 0), candidate, font=font)
        if bbox[2] <= max_width:
            buffer = candidate
        else:
            if buffer:
                lines.append(buffer)
            buffer = ch
    if buffer:
        lines.append(buffer)

    cursor_y = y
    for line in lines:
        draw.text((x, cursor_y), line, font=font, fill=fill)
        lh = draw.textbbox((0, 0), line, font=font)[3]
        cursor_y += lh + line_spacing
    return cursor_y


def _create_instruction_card(image_path: Path, title: str, body: str, bullets: list[str]) -> None:
    image_path.parent.mkdir(parents=True, exist_ok=True)
    img = Image.new("RGB", (1600, 900), (11, 18, 32))
    draw = ImageDraw.Draw(img)

    title_font = _pick_font(54)
    body_font = _pick_font(32)
    bullet_font = _pick_font(30)

    # Main title + description block.
    draw.text((70, 70), title, font=title_font, fill=(111, 178, 255))
    y = _draw_wrapped_text(
        draw,
        text=body,
        font=body_font,
        x=70,
        y=170,
        max_width=1460,
        line_spacing=10,
        fill=(225, 235, 255),
    )

    # Bullet points section.
    y += 20
    for item in bullets:
        y = _draw_wrapped_text(
            draw,
            text=f"• {item}",
            font=bullet_font,
            x=90,
            y=y,
            max_width=1430,
            line_spacing=8,
            fill=(196, 214, 245),
        )
        y += 8

    # Footer line.
    draw.line((70, 840, 1530, 840), fill=(68, 104, 156), width=2)
    draw.text((70, 852), "FreeRedline 安装与使用说明（自动生成）", font=_pick_font(22), fill=(126, 156, 204))
    img.save(str(image_path))


def _ensure_install_cards() -> None:
    # Generate non-UI screenshots for installation-focused steps.
    cards = [
        (
            SHOTS_DIR / "01_unpack_package.png",
            "解压安装包",
            "先把压缩包完整解压到固定目录，再运行安装程序或可执行文件。",
            [
                "不要在压缩包内直接双击运行。",
                "推荐目录：D:\\FreeRedline。",
            ],
        ),
        (
            SHOTS_DIR / "02_keep_files.png",
            "关键文件不要删除",
            "便携版必须保留完整目录结构，尤其是 _internal 文件夹。",
            [
                "保留 FreeRedline.exe。",
                "保留 _internal 及其所有子文件。",
                "不要只拷贝 exe 单文件。",
            ],
        ),
        (
            SHOTS_DIR / "03_create_shortcut.png",
            "创建桌面快捷方式",
            "安装版可在安装向导勾选创建桌面图标；也可安装后手动创建。",
            [
                "安装时勾选 Create a desktop icon。",
                "或从开始菜单右键发送到桌面快捷方式。",
            ],
        ),
        (
            SHOTS_DIR / "04_install_tesseract.png",
            "OCR 需要额外组件",
            "扫描版 PDF 的 OCR 依赖 Tesseract，安装时需要允许联网下载。",
            [
                "推荐安装器勾选 Install Tesseract OCR。",
                "若漏装，可运行 scripts\\install_tesseract.ps1。",
            ],
        ),
    ]
    for image_path, title, body, bullets in cards:
        _create_instruction_card(image_path, title, body, bullets)


def _run_ui_capture() -> None:
    # Best effort capture of live UI screenshots.
    cmd = [str(Path(__file__).resolve().parents[1] / ".venv-build" / "Scripts" / "python.exe"), str(ROOT / "scripts" / "capture_ui_screenshots.py")]
    if not Path(cmd[0]).exists():
        cmd = ["py", str(ROOT / "scripts" / "capture_ui_screenshots.py")]
    subprocess.run(cmd, cwd=ROOT, check=True)


def _ensure_required_images() -> None:
    # Ensure generated card screenshots exist first.
    _ensure_install_cards()

    try:
        _run_ui_capture()
    except Exception:
        # If Playwright/capture fails, create placeholders so the guide still builds.
        for step in GUIDE_STEPS:
            image_path = step["image"]
            assert isinstance(image_path, Path)
            if image_path.exists():
                continue
            _create_instruction_card(
                image_path,
                f"{step['title']}（待补截图）",
                str(step["desc"]),
                ["当前环境未能自动截图，请后续手工替换本图。"],
            )

    missing = [str(step["image"]) for step in GUIDE_STEPS if not Path(step["image"]).exists()]
    if missing:
        raise RuntimeError("仍缺少截图文件：\n" + "\n".join(missing))


def _build_markdown() -> None:
    now = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
    lines = [
        "# FreeRedline 使用说明（安装与操作，v7）",
        "",
        f"生成时间：{now}",
        "",
        "本说明覆盖：安装包解压、安装注意事项、桌面快捷方式、OCR 组件、文件对比与导出。",
        "",
    ]

    for idx, step in enumerate(GUIDE_STEPS, start=1):
        title = str(step["title"])
        desc = str(step["desc"])
        image = Path(step["image"])
        details = [str(x) for x in step.get("details", [])]
        rel_img = image.relative_to(ROOT).as_posix()

        lines.extend([f"## {idx}. {title}", "", desc, ""])
        for detail in details:
            lines.append(f"- {detail}")
        if details:
            lines.append("")
        lines.extend([f"![{title}]({rel_img})", ""])

    lines.extend(
        [
            "## 安装包发给他人的建议",
            "",
            "- 优先发送：`installer/Output/FreeRedline_Setup.exe`（标准安装）",
            "- 备选发送：`dist/FreeRedline` 整个文件夹（便携版）",
            "",
            "## OCR 说明",
            "",
            "- OCR 识别扫描件需要 Tesseract。",
            "- 安装器可勾选自动安装；也可后续手动安装。",
            "- 识别语言可在 OCR 下拉中选择自动/英文/中文/中英混合。",
            "",
        ]
    )

    content = "\n".join(lines)
    _assert_text_clean(content, where="Markdown 内容")
    MD_PATH.write_text(content, encoding="utf-8")


def _build_docx() -> None:
    doc = Document()
    doc.add_heading("FreeRedline 使用说明（安装与操作，v7）", level=0)
    doc.add_paragraph(f"生成时间：{dt.datetime.now():%Y-%m-%d %H:%M}")
    doc.add_paragraph("本说明覆盖安装、OCR、对比、导出与常见操作。")

    for idx, step in enumerate(GUIDE_STEPS, start=1):
        doc.add_heading(f"{idx}. {step['title']}", level=2)
        doc.add_paragraph(str(step["desc"]))
        for detail in step.get("details", []):
            doc.add_paragraph(str(detail), style="List Bullet")
        doc.add_picture(str(step["image"]), width=Inches(6.6))
        doc.add_paragraph("")

    doc.add_heading("安装包发给他人的建议", level=2)
    doc.add_paragraph("优先发送 installer\\Output\\FreeRedline_Setup.exe（标准安装）。", style="List Bullet")
    doc.add_paragraph("备选发送 dist\\FreeRedline 整个目录（便携版）。", style="List Bullet")

    doc.add_heading("OCR 说明", level=2)
    doc.add_paragraph("OCR 识别扫描件依赖 Tesseract。", style="List Bullet")
    doc.add_paragraph("安装时允许联网下载额外组件。", style="List Bullet")
    doc.add_paragraph("可在 OCR 页签选择自动/英文/中文/中英混合。", style="List Bullet")

    doc.save(str(DOCX_PATH))


def _check_docx_clean(path: Path) -> None:
    with zipfile.ZipFile(path, "r") as zf:
        for name in zf.namelist():
            if not (name.startswith("word/") and name.endswith(".xml")):
                continue
            xml = zf.read(name).decode("utf-8", errors="replace")
            _assert_text_clean(xml, where=f"DOCX({name})")


def _render_pdf_fallback() -> None:
    # Build PDF directly when DOCX->PDF converter is not available.
    pdf = fitz.open()
    font_candidates = [
        Path(r"C:\Windows\Fonts\msyh.ttc"),
        Path(r"C:\Windows\Fonts\simhei.ttf"),
        Path(r"C:\Windows\Fonts\simsun.ttc"),
    ]
    font_file = next((p for p in font_candidates if p.exists()), None)
    font_name = "helv"

    def new_page(title: str, desc: str, image: Path | None = None, bullets: list[str] | None = None) -> None:
        nonlocal font_name
        page = pdf.new_page(width=595, height=842)  # A4
        if font_file and font_name != "fr_cjk":
            page.insert_font(fontname="fr_cjk", fontfile=str(font_file))
            font_name = "fr_cjk"
        page.insert_textbox(fitz.Rect(36, 30, 560, 90), title, fontsize=18, fontname=font_name)
        page.insert_textbox(fitz.Rect(36, 90, 560, 170), desc, fontsize=11, fontname=font_name)
        if bullets:
            y = 165
            for bullet in bullets:
                page.insert_textbox(fitz.Rect(48, y, 560, y + 28), f"• {bullet}", fontsize=10.5, fontname=font_name)
                y += 22
        if image and image.exists():
            page.insert_image(fitz.Rect(36, 240, 560, 805), filename=str(image), keep_proportion=True)

    new_page(
        "FreeRedline 使用说明（安装与操作，v7）",
        f"生成时间：{dt.datetime.now():%Y-%m-%d %H:%M}",
        bullets=["本 PDF 自动生成，包含安装与使用全流程截图。"],
    )

    for idx, step in enumerate(GUIDE_STEPS, start=1):
        new_page(
            f"{idx}. {step['title']}",
            str(step["desc"]),
            image=Path(step["image"]),
            bullets=[str(x) for x in step.get("details", [])],
        )

    new_page(
        "补充说明",
        "安装包分发建议与 OCR 注意事项。",
        bullets=[
            r"优先发送 installer\Output\FreeRedline_Setup.exe。",
            r"便携版请发送 dist\FreeRedline 整个目录。",
            "OCR 依赖 Tesseract，安装时需允许联网下载。",
        ],
    )
    pdf.save(str(PDF_PATH))
    pdf.close()


def _build_pdf() -> None:
    try:
        docx_to_pdf(DOCX_PATH, PDF_PATH)
    except Exception:
        _render_pdf_fallback()


def main() -> None:
    SHOTS_DIR.mkdir(parents=True, exist_ok=True)
    _ensure_required_images()
    _build_markdown()
    _build_docx()
    _check_docx_clean(DOCX_PATH)
    _build_pdf()

    print(f"Markdown: {MD_PATH}")
    print(f"DOCX: {DOCX_PATH}")
    print(f"PDF: {PDF_PATH}")
    print("乱码检查：通过")


if __name__ == "__main__":
    main()
