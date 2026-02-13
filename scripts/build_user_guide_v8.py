from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Iterable
import zipfile

import fitz
from docx import Document
from docx.shared import Inches


ROOT = Path(__file__).resolve().parents[1]
DOCS_DIR = ROOT / "docs"
SHOTS_DIR = DOCS_DIR / "screenshots"

MD_PATH = DOCS_DIR / "FreeRedline_使用说明_安装与操作_v8.md"
DOCX_PATH = DOCS_DIR / "FreeRedline_使用说明_安装与操作_v8.docx"
PDF_PATH = DOCS_DIR / "FreeRedline_使用说明_安装与操作_v8.pdf"


@dataclass(frozen=True)
class GuideStep:
    title: str
    description: str
    actions: tuple[str, ...]
    screenshot: str


STEPS: tuple[GuideStep, ...] = (
    GuideStep(
        title="第 1 步：解压安装包",
        description="先把收到的压缩包完整解压到固定目录，再执行安装程序。",
        actions=(
            "推荐目录：D:\\FreeRedline 或 C:\\Tools\\FreeRedline。",
            "不要在压缩包内直接双击运行。",
            "目录名尽量简短，避免特殊字符。",
        ),
        screenshot="01_unpack_package.png",
    ),
    GuideStep(
        title="第 2 步：确认关键文件不要删除",
        description="如果你使用便携目录（dist\\FreeRedline），请保留完整结构。",
        actions=(
            "必须保留 FreeRedline.exe。",
            "必须保留 _internal 文件夹及全部子文件。",
            "不要只拷贝 exe 单文件到别的位置。",
        ),
        screenshot="02_keep_files.png",
    ),
    GuideStep(
        title="第 3 步：运行安装程序",
        description="双击安装程序 FreeRedline_Setup_0_1_1.exe，按向导继续。",
        actions=(
            "如果被 Windows 拦截，请选择“仍要运行”。",
            "建议使用默认安装目录。",
        ),
        screenshot="03_create_shortcut.png",
    ),
    GuideStep(
        title="第 4 步：选择附加任务",
        description="在 Additional Tasks 页面建议勾选桌面图标和 OCR 组件。",
        actions=(
            "勾选 Create a desktop icon，方便日常使用。",
            "勾选 Install Tesseract OCR（用于扫描版 PDF）。",
            "OCR 组件安装时需要联网下载，请允许网络访问。",
        ),
        screenshot="04_install_tesseract.png",
    ),
    GuideStep(
        title="第 5 步：安装完成后首次启动",
        description="点击桌面 FreeRedline 图标启动软件，确认首页正常显示。",
        actions=(
            "首次启动可能略慢，等待 10~30 秒属正常。",
            "若打不开，请先用管理员权限运行一次。",
        ),
        screenshot="05_open_app.png",
    ),
    GuideStep(
        title="第 6 步：切换界面语言（可选）",
        description="右上角 Language 可切换中文 / English / 日本語。",
        actions=(
            "切换后按钮和说明会即时翻译。",
            "下次启动会记住你的语言选择。",
        ),
        screenshot="01_home_en.png",
    ),
    GuideStep(
        title="第 7 步：选择 Old file / New file",
        description="可直接拖拽文件到左侧区域，或点击选择文件。",
        actions=(
            "支持 Word、PDF、Excel 文件。",
            "默认输出名会自动生成 Redline_文件名。",
            "输出路径默认保存到 New file 所在目录。",
        ),
        screenshot="06_select_files.png",
    ),
    GuideStep(
        title="第 8 步：先 Compare，再 Export",
        description="点击 Compare 先生成预览，再在左侧选择导出格式。",
        actions=(
            "Compare 只负责预览，不直接落盘最终文件。",
            "导出前可调整页面范围：All pages / Changed pages only。",
        ),
        screenshot="07_compare_done.png",
    ),
    GuideStep(
        title="第 9 步：导出 Track Changes 文档",
        description="Export 选 DOCX 后，Word track changes 可选 Yes。",
        actions=(
            "Track Changes speed 选 Fast（推荐）可显著降低超时概率。",
            "若要保留更多细节可选 Full，但速度更慢。",
            "导出后状态栏会显示 Saved to 的完整路径。",
        ),
        screenshot="08_export_track_changes.png",
    ),
    GuideStep(
        title="第 10 步：导出完成与下载",
        description="导出成功后左侧出现下载链接，点击即可保存。",
        actions=(
            "可导出 DOCX 或 PDF。",
            "PDF 右上角会自动加入对比文件名和生成时间。",
        ),
        screenshot="09_export_done.png",
    ),
    GuideStep(
        title="第 11 步：OCR 标签页单独使用",
        description="OCR 标签支持单独上传扫描 PDF，导出文本或 Word。",
        actions=(
            "OCR 语言可选：自动 / 英文 / 中文 / 中英混合。",
            "可下载 TXT 与 DOCX 结果，并在右侧预览文本。",
        ),
        screenshot="10_ocr_tab.png",
    ),
    GuideStep(
        title="第 12 步：导出超时处理",
        description="如果 Track Changes 导出超过 4 分钟，系统会自动报错并给出诊断。",
        actions=(
            "先关闭任务管理器里的 WINWORD 进程，再重试。",
            "优先使用 Fast + Changed pages only。",
            "仍超时时可切换为颜色高亮导出。",
        ),
        screenshot="09_export_done.png",
    ),
)


def assert_clean_text(text: str, where: str) -> None:
    bad_tokens = ("\ufffd", "锟")
    for token in bad_tokens:
        if token in text:
            raise RuntimeError(f"{where} 发现乱码标记：{token}")


def ensure_images_exist(steps: Iterable[GuideStep]) -> None:
    missing: list[str] = []
    for step in steps:
        p = SHOTS_DIR / step.screenshot
        if not p.exists():
            missing.append(str(p))
    if missing:
        raise FileNotFoundError("缺少截图文件：\n" + "\n".join(missing))


def build_markdown(steps: Iterable[GuideStep]) -> None:
    now = datetime.now().strftime("%Y-%m-%d %H:%M")
    lines = [
        "# FreeRedline 使用说明（安装与操作）v8",
        "",
        f"生成时间：{now}",
        "",
        "本手册包含：安装步骤、OCR 组件安装、文件对比、Track Changes 导出、超时处理。",
        "",
        "## 一、安装前准备",
        "",
        "- Windows 10/11（64 位）。",
        "- 建议关闭可能拦截安装的安全软件白名单外阻断。",
        "- 如需 OCR，请在安装时允许下载 Tesseract 组件。",
        "",
    ]

    for idx, step in enumerate(steps, start=1):
        lines.extend(
            [
                f"## 二.{idx} {step.title}",
                "",
                step.description,
                "",
            ]
        )
        for item in step.actions:
            lines.append(f"- {item}")
        lines.extend(
            [
                "",
                f"![{step.title}](screenshots/{step.screenshot})",
                "",
            ]
        )

    lines.extend(
        [
            "## 三、常见问题",
            "",
            "### 1) 导出的文件在哪里？",
            "- 默认在 New file 所在目录，文件名默认为 `Redline_文件名`。",
            "- 若手动填写 Output path，则优先保存到该目录。",
            "",
            "### 2) 为什么 Track Changes 导出慢？",
            "- Word 原生对比会调用 Word COM，文档越大越慢。",
            "- 建议先用 `Fast` 模式和 `Changed pages only`。",
            "",
            "### 3) OCR 无法使用怎么办？",
            "- 重新运行安装包并勾选 `Install Tesseract OCR`。",
            "- 或手动运行 `scripts\\install_tesseract.ps1`。",
            "",
        ]
    )

    content = "\n".join(lines)
    assert_clean_text(content, "Markdown 内容")
    MD_PATH.write_text(content, encoding="utf-8")


def build_docx(steps: Iterable[GuideStep]) -> None:
    doc = Document()
    doc.add_heading("FreeRedline 使用说明（安装与操作）v8", level=0)
    doc.add_paragraph(f"生成时间：{datetime.now():%Y-%m-%d %H:%M}")
    doc.add_paragraph("本手册覆盖从安装到导出的完整流程，并附每一步截图。")

    doc.add_heading("一、安装前准备", level=1)
    doc.add_paragraph("Windows 10/11（64 位）", style="List Bullet")
    doc.add_paragraph("建议在安装时允许 OCR 组件联网下载", style="List Bullet")
    doc.add_paragraph("首次启动较慢属于正常情况", style="List Bullet")

    for idx, step in enumerate(steps, start=1):
        doc.add_heading(f"二.{idx} {step.title}", level=1)
        doc.add_paragraph(step.description)
        for item in step.actions:
            doc.add_paragraph(item, style="List Bullet")
        doc.add_picture(str(SHOTS_DIR / step.screenshot), width=Inches(6.3))
        doc.add_paragraph("")

    doc.add_heading("三、常见问题", level=1)
    doc.add_paragraph("导出位置：默认在 New file 同目录，或你设置的 Output path。", style="List Bullet")
    doc.add_paragraph("Track Changes 速度建议：Fast + Changed pages only。", style="List Bullet")
    doc.add_paragraph("OCR 失败：重新安装并勾选 Tesseract OCR。", style="List Bullet")

    doc.save(str(DOCX_PATH))


def check_docx_clean(docx_path: Path) -> None:
    with zipfile.ZipFile(docx_path, "r") as zf:
        for name in zf.namelist():
            if not name.startswith("word/") or not name.endswith(".xml"):
                continue
            xml = zf.read(name).decode("utf-8", errors="replace")
            assert_clean_text(xml, f"DOCX {name}")


def _fit_rect_keep_ratio(page_rect: fitz.Rect, img_w: int, img_h: int) -> fitz.Rect:
    x0, y0, x1, y1 = page_rect
    box_w = x1 - x0
    box_h = y1 - y0
    if img_w <= 0 or img_h <= 0:
        return page_rect
    ratio = min(box_w / img_w, box_h / img_h)
    w = img_w * ratio
    h = img_h * ratio
    cx = (x0 + x1) / 2
    cy = (y0 + y1) / 2
    return fitz.Rect(cx - w / 2, cy - h / 2, cx + w / 2, cy + h / 2)


def build_pdf(steps: Iterable[GuideStep]) -> None:
    pdf = fitz.open()
    font_path = next(
        (
            p
            for p in (
                Path(r"C:\Windows\Fonts\msyh.ttc"),
                Path(r"C:\Windows\Fonts\simhei.ttf"),
                Path(r"C:\Windows\Fonts\simsun.ttc"),
            )
            if p.exists()
        ),
        None,
    )
    default_font = "helv"

    def ensure_font(page: fitz.Page) -> str:
        if font_path:
            page.insert_font(fontname="fr_cjk", fontfile=str(font_path))
            return "fr_cjk"
        return default_font

    cover = pdf.new_page(width=595, height=842)
    fnt = ensure_font(cover)
    cover.insert_textbox(fitz.Rect(36, 60, 560, 120), "FreeRedline 使用说明（安装与操作）v8", fontsize=22, fontname=fnt)
    cover.insert_textbox(fitz.Rect(36, 120, 560, 180), f"生成时间：{datetime.now():%Y-%m-%d %H:%M}", fontsize=12, fontname=fnt)
    cover.insert_textbox(
        fitz.Rect(36, 190, 560, 320),
        "本手册包含安装流程、OCR 组件、对比导出、Track Changes 加速建议，并附截图。",
        fontsize=12,
        fontname=fnt,
    )

    for idx, step in enumerate(steps, start=1):
        page = pdf.new_page(width=595, height=842)
        fnt = ensure_font(page)
        page.insert_textbox(fitz.Rect(36, 28, 560, 70), f"二.{idx} {step.title}", fontsize=16, fontname=fnt)
        page.insert_textbox(fitz.Rect(36, 72, 560, 140), step.description, fontsize=11.5, fontname=fnt)

        bullet_text = "\n".join(f"• {item}" for item in step.actions)
        page.insert_textbox(fitz.Rect(48, 140, 560, 255), bullet_text, fontsize=10.5, fontname=fnt)

        img_path = SHOTS_DIR / step.screenshot
        img_rect = fitz.Rect(36, 265, 560, 808)
        pix = fitz.Pixmap(str(img_path))
        target = _fit_rect_keep_ratio(img_rect, pix.width, pix.height)
        page.insert_image(target, filename=str(img_path), keep_proportion=True)

    pdf.save(str(PDF_PATH))
    pdf.close()


def check_pdf_clean(pdf_path: Path) -> None:
    doc = fitz.open(str(pdf_path))
    try:
        text = "".join(page.get_text("text") for page in doc)
    finally:
        doc.close()
    assert_clean_text(text, "PDF 文本抽取")


def main() -> None:
    ensure_images_exist(STEPS)
    build_markdown(STEPS)
    build_docx(STEPS)
    build_pdf(STEPS)

    assert_clean_text(MD_PATH.read_text(encoding="utf-8"), "Markdown 文件")
    check_docx_clean(DOCX_PATH)
    check_pdf_clean(PDF_PATH)

    print("Done:")
    print(MD_PATH)
    print(DOCX_PATH)
    print(PDF_PATH)


if __name__ == "__main__":
    main()
