from __future__ import annotations

import os
import shutil
import tkinter as tk
from pathlib import Path
from tempfile import TemporaryDirectory
from tkinter import colorchooser, filedialog, messagebox, ttk

try:
    # Optional drag-and-drop support for desktop UI.
    from tkinterdnd2 import DND_FILES, TkinterDnD  # type: ignore

    _TK_DND_AVAILABLE = True
except Exception:
    DND_FILES = None  # type: ignore
    TkinterDnD = None  # type: ignore
    _TK_DND_AVAILABLE = False

if __package__ in {None, ""}:
    # Allow running as a direct script (e.g. PyInstaller entry script path).
    from freeredline.diff import diff_blocks
    from freeredline.extract import extract_blocks, extract_pdf_blocks
    from freeredline.export_pdf import docx_to_pdf
    from freeredline.render_docx import render_docx
    from freeredline.render_html import render_html
    from freeredline.render_markdown import render_markdown
else:
    from .diff import diff_blocks
    from .extract import extract_blocks, extract_pdf_blocks
    from .export_pdf import docx_to_pdf
    from .render_docx import render_docx
    from .render_html import render_html
    from .render_markdown import render_markdown


_I18N: dict[str, dict[str, str]] = {
    "en": {
        "app_title": "FreeRedline",
        "nav_dashboard": "Dashboard",
        "nav_documents": "Documents",
        "nav_compare": "Compare",
        "nav_track_changes": "Track Changes",
        "nav_ocr": "OCR",
        "nav_export": "Export",
        "nav_settings": "Settings",
        "search_placeholder": "Search [CTRL + K]",
        "lang_label": "Language",
        "workspace_title": "Legal Redline Workspace",
        "workspace_subtitle": "Litera-like compare flow with Track Changes + OCR",
        "card_files_title": "Files",
        "card_files_hint": "DOCX / PDF / Excel",
        "old_file": "Old file",
        "new_file": "New file",
        "output": "Output",
        "browse": "Browse",
        "save_as": "Save As",
        "card_options_title": "Compare Options",
        "format": "Format",
        "engine": "Engine",
        "pdf_pages": "PDF pages",
        "docx_pages": "DOCX pages",
        "docx_revision": "DOCX revision",
        "ocr_auto": "OCR auto for image-based PDFs",
        "card_colors_title": "Markup Colors",
        "insert_color": "Insert color",
        "delete_color": "Delete color",
        "pick": "Pick",
        "card_run_title": "Run",
        "compare_now": "Compare Now",
        "ready": "Ready",
        "card_activity_title": "Activity",
        "insertions": "Insertions",
        "deletions": "Deletions",
        "changed_pages": "Changed pages",
        "card_output_title": "Output & Log",
        "card_output_hint": "Desktop mode",
        "execution_log": "Execution log",
        "open_output_file": "Open Output File",
        "open_output_folder": "Open Output Folder",
        "warn_output_file": "Output file not found yet.",
        "warn_output_folder": "Output folder not available yet.",
        "choose_both_files": "Please choose both old and new files.",
        "choose_output_path": "Please choose an output path.",
        "status_extracting": "Extracting text blocks...",
        "status_diffing": "Diffing...",
        "status_rendering": "Rendering output...",
        "status_word_compare": "Comparing in Microsoft Word...",
        "done": "Done",
        "error": "Error",
        "word_docx_only": "Word Track Changes mode only supports DOCX vs DOCX.",
        "word_no_html": "Word Track Changes mode does not output HTML/Markdown. Please choose DOCX or PDF.",
        "word_no_changed_docx": "No changed pages detected; changed-pages DOCX was not generated.",
        "word_no_changed_pdf": "No changed pages detected; changed-pages PDF was not generated.",
        "word_unsupported_fmt": "Unsupported format for Word Track Changes: {fmt}",
        "revisions": "Revisions",
    },
    "zh": {
        "app_title": "FreeRedline",
        "nav_dashboard": "仪表盘",
        "nav_documents": "文档",
        "nav_compare": "对比",
        "nav_track_changes": "修订",
        "nav_ocr": "OCR识别",
        "nav_export": "导出",
        "nav_settings": "设置",
        "search_placeholder": "搜索 [CTRL + K]",
        "lang_label": "语言",
        "workspace_title": "法律红线工作台",
        "workspace_subtitle": "类似 Litera 的对比流程（含 Track Changes + OCR）",
        "card_files_title": "文件",
        "card_files_hint": "DOCX / PDF / Excel",
        "old_file": "旧版本文件",
        "new_file": "新版本文件",
        "output": "输出文件",
        "browse": "选择",
        "save_as": "另存为",
        "card_options_title": "对比选项",
        "format": "输出格式",
        "engine": "对比引擎",
        "pdf_pages": "PDF页面",
        "docx_pages": "DOCX页面",
        "docx_revision": "DOCX修订视图",
        "ocr_auto": "图片型PDF自动OCR",
        "card_colors_title": "标注颜色",
        "insert_color": "新增颜色",
        "delete_color": "删除颜色",
        "pick": "选择",
        "card_run_title": "运行",
        "compare_now": "开始对比",
        "ready": "准备就绪",
        "card_activity_title": "统计",
        "insertions": "新增数",
        "deletions": "删除数",
        "changed_pages": "变更页数",
        "card_output_title": "输出与日志",
        "card_output_hint": "桌面模式",
        "execution_log": "执行日志",
        "open_output_file": "打开输出文件",
        "open_output_folder": "打开输出目录",
        "warn_output_file": "尚未找到输出文件。",
        "warn_output_folder": "尚未可用输出目录。",
        "choose_both_files": "请先选择旧文件和新文件。",
        "choose_output_path": "请选择输出路径。",
        "status_extracting": "正在提取文本块...",
        "status_diffing": "正在对比...",
        "status_rendering": "正在生成输出...",
        "status_word_compare": "正在使用 Microsoft Word 对比...",
        "done": "完成",
        "error": "错误",
        "word_docx_only": "Word Track Changes 模式只支持 DOCX 对 DOCX。",
        "word_no_html": "Word Track Changes 模式不支持 HTML 输出，请选择 DOCX 或 PDF。",
        "word_no_changed_docx": "未检测到变更页，未生成变更页 DOCX。",
        "word_no_changed_pdf": "未检测到变更页，未生成变更页 PDF。",
        "word_unsupported_fmt": "Word Track Changes 不支持该格式：{fmt}",
        "revisions": "修订数",
    },
    "ja": {
        "app_title": "FreeRedline",
        "nav_dashboard": "ダッシュボード",
        "nav_documents": "ドキュメント",
        "nav_compare": "比較",
        "nav_track_changes": "変更履歴",
        "nav_ocr": "OCR",
        "nav_export": "エクスポート",
        "nav_settings": "設定",
        "search_placeholder": "検索 [CTRL + K]",
        "lang_label": "言語",
        "workspace_title": "リーガル赤入れワークスペース",
        "workspace_subtitle": "Track Changes + OCR を備えた Litera 風の比較フロー",
        "card_files_title": "ファイル",
        "card_files_hint": "DOCX / PDF / Excel",
        "old_file": "旧版ファイル",
        "new_file": "新版ファイル",
        "output": "出力先",
        "browse": "参照",
        "save_as": "名前を付けて保存",
        "card_options_title": "比較オプション",
        "format": "形式",
        "engine": "比較エンジン",
        "pdf_pages": "PDFページ",
        "docx_pages": "DOCXページ",
        "docx_revision": "DOCX表示モード",
        "ocr_auto": "画像PDFでOCR自動実行",
        "card_colors_title": "マーク色",
        "insert_color": "追加色",
        "delete_color": "削除色",
        "pick": "選択",
        "card_run_title": "実行",
        "compare_now": "比較開始",
        "ready": "準備完了",
        "card_activity_title": "集計",
        "insertions": "追加件数",
        "deletions": "削除件数",
        "changed_pages": "変更ページ数",
        "card_output_title": "出力とログ",
        "card_output_hint": "デスクトップモード",
        "execution_log": "実行ログ",
        "open_output_file": "出力ファイルを開く",
        "open_output_folder": "出力フォルダを開く",
        "warn_output_file": "出力ファイルがまだ見つかりません。",
        "warn_output_folder": "出力フォルダがまだ利用できません。",
        "choose_both_files": "旧版と新版の両方を選択してください。",
        "choose_output_path": "出力パスを選択してください。",
        "status_extracting": "テキストブロックを抽出中...",
        "status_diffing": "比較中...",
        "status_rendering": "出力を生成中...",
        "status_word_compare": "Microsoft Wordで比較中...",
        "done": "完了",
        "error": "エラー",
        "word_docx_only": "Word Track Changes モードは DOCX 同士のみ対応です。",
        "word_no_html": "Word Track Changes モードでは HTML 出力できません。DOCX または PDF を選択してください。",
        "word_no_changed_docx": "変更ページが検出されないため、変更ページDOCXを生成できませんでした。",
        "word_no_changed_pdf": "変更ページが検出されないため、変更ページPDFを生成できませんでした。",
        "word_unsupported_fmt": "Word Track Changes で未対応の形式です: {fmt}",
        "revisions": "修正数",
    },
}


def main() -> None:
    app = _App()
    app.root.mainloop()


class _App:
    def __init__(self) -> None:
        # Use TkinterDnD root when available so users can drop files directly.
        self.root = TkinterDnD.Tk() if _TK_DND_AVAILABLE else tk.Tk()
        self.lang_code = "en"
        self._lang_display_to_code = {"English": "en", "中文": "zh", "日本語": "ja"}
        self._lang_code_to_display = {v: k for k, v in self._lang_display_to_code.items()}
        self.lang_select_var = tk.StringVar(value=self._lang_code_to_display[self.lang_code])

        self.root.title(self._tr("app_title"))
        self.root.geometry("1320x820")
        self.root.minsize(1120, 720)
        self.root.configure(bg="#f4f5fb")

        self.old_var = tk.StringVar()
        self.new_var = tk.StringVar()
        self.out_var = tk.StringVar()
        self.fmt_var = tk.StringVar(value="docx")
        self.compare_engine_var = tk.StringVar(value="auto")
        self.pdf_pages_var = tk.StringVar(value="all")
        self.docx_pages_var = tk.StringVar(value="all")
        self.ocr_var = tk.BooleanVar(value=True)
        self.ins_color_var = tk.StringVar(value="#1a73e8")
        self.del_color_var = tk.StringVar(value="#d93025")
        self.ins_color_swatch: tk.Canvas | None = None
        self.ins_color_swatch_id: int | None = None
        self.del_color_swatch: tk.Canvas | None = None
        self.del_color_swatch_id: int | None = None
        self.docx_rev_var = tk.StringVar(value="final")
        self.status_var = tk.StringVar(value=self._tr("ready"))
        self.latest_output_path: Path | None = None
        self.metric_insertions = 0
        self.metric_deletions = 0
        self.metric_changed_pages = 0
        self.log_buffer: list[str] = [self._tr("ready")]

        self._configure_style()
        self._build_layout()
        self._bind_file_drop_targets()
        self._update_page_option_state()

    def _tr(self, key: str) -> str:
        return _I18N.get(self.lang_code, _I18N["en"]).get(key, _I18N["en"].get(key, key))

    def _on_language_changed(self, _event=None) -> None:
        selected = self.lang_select_var.get().strip()
        self.lang_code = self._lang_display_to_code.get(selected, "en")
        self._rebuild_layout()

    def _rebuild_layout(self) -> None:
        self.root.title(self._tr("app_title"))
        for child in self.root.winfo_children():
            child.destroy()
        self._build_layout()
        self._update_page_option_state()
        if self.latest_output_path and self.latest_output_path.exists():
            self.open_file_btn.configure(state="normal")
            self.open_folder_btn.configure(state="normal")

    def _configure_style(self) -> None:
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass

        style.configure("Card.TFrame", background="#ffffff")
        style.configure("Title.TLabel", background="#ffffff", foreground="#2a3145", font=("Segoe UI", 11, "bold"))
        style.configure("Hint.TLabel", background="#ffffff", foreground="#8a92a8", font=("Segoe UI", 9))
        style.configure("SideTitle.TLabel", background="#ececf7", foreground="#59617a", font=("Segoe UI", 10, "bold"))
        style.configure("Body.TLabel", background="#ffffff", foreground="#4d5670", font=("Segoe UI", 9))

    def _build_layout(self) -> None:
        self.root.grid_columnconfigure(1, weight=1)
        self.root.grid_rowconfigure(0, weight=1)

        self._build_sidebar()
        self._build_main_area()

    def _build_sidebar(self) -> None:
        side = tk.Frame(self.root, bg="#ececf7", width=220)
        side.grid(row=0, column=0, sticky="ns")
        side.grid_propagate(False)

        brand = tk.Label(
            side,
            text=self._tr("app_title"),
            bg="#ececf7",
            fg="#6a6ff5",
            font=("Segoe UI", 20, "bold"),
            anchor="w",
        )
        brand.pack(fill="x", padx=18, pady=(18, 12))

        nav_items = [
            "nav_dashboard",
            "nav_documents",
            "nav_compare",
            "nav_track_changes",
            "nav_ocr",
            "nav_export",
            "nav_settings",
        ]
        for idx, item in enumerate(nav_items):
            bg = "#dde2ff" if idx == 2 else "#ececf7"
            fg = "#4d5eff" if idx == 2 else "#737d95"
            nav = tk.Label(
                side,
                text=f"  {self._tr(item)}",
                bg=bg,
                fg=fg,
                font=("Segoe UI", 11, "bold" if idx == 2 else "normal"),
                anchor="w",
                padx=8,
                pady=8,
            )
            nav.pack(fill="x", padx=12, pady=3)

    def _build_main_area(self) -> None:
        main = tk.Frame(self.root, bg="#f4f5fb")
        main.grid(row=0, column=1, sticky="nsew")
        main.grid_columnconfigure(0, weight=1)
        main.grid_rowconfigure(2, weight=1)

        topbar = tk.Frame(main, bg="#ffffff", height=66, highlightthickness=1, highlightbackground="#e5e8f2")
        topbar.grid(row=0, column=0, sticky="ew")
        topbar.grid_propagate(False)
        search = ttk.Entry(topbar)
        search.insert(0, self._tr("search_placeholder"))
        search.pack(side="left", fill="x", expand=True, padx=(18, 12), pady=14)

        lang_wrap = tk.Frame(topbar, bg="#ffffff")
        lang_wrap.pack(side="right", padx=(0, 18), pady=12)
        ttk.Label(lang_wrap, text=self._tr("lang_label")).pack(side="left", padx=(0, 8))
        lang_box = ttk.Combobox(
            lang_wrap,
            textvariable=self.lang_select_var,
            values=list(self._lang_display_to_code.keys()),
            width=10,
            state="readonly",
        )
        lang_box.pack(side="left")
        lang_box.bind("<<ComboboxSelected>>", self._on_language_changed)

        header = tk.Frame(main, bg="#f4f5fb")
        header.grid(row=1, column=0, sticky="ew", padx=20, pady=(14, 0))
        tk.Label(
            header,
            text=self._tr("workspace_title"),
            bg="#f4f5fb",
            fg="#2a3145",
            font=("Segoe UI", 16, "bold"),
            anchor="w",
        ).pack(side="left")
        tk.Label(
            header,
            text=self._tr("workspace_subtitle"),
            bg="#f4f5fb",
            fg="#8a92a8",
            font=("Segoe UI", 10),
            anchor="w",
        ).pack(side="left", padx=10, pady=5)
        ttk.Button(header, text=self._tr("compare_now"), command=self._compare).pack(side="right")

        workspace = tk.Frame(main, bg="#f4f5fb")
        workspace.grid(row=2, column=0, sticky="nsew", padx=20, pady=14)
        workspace.grid_columnconfigure(0, weight=0)
        workspace.grid_columnconfigure(1, weight=1)
        workspace.grid_rowconfigure(0, weight=1)

        # Left panel can grow tall on smaller screens, so make it scrollable.
        left_container = tk.Frame(workspace, bg="#f4f5fb", width=490)
        left_container.grid(row=0, column=0, sticky="nsew")
        left_container.grid_propagate(False)
        left_container.grid_rowconfigure(0, weight=1)
        left_container.grid_columnconfigure(0, weight=1)

        left_canvas = tk.Canvas(left_container, bg="#f4f5fb", highlightthickness=0, bd=0)
        left_scroll = ttk.Scrollbar(left_container, orient="vertical", command=left_canvas.yview)
        left_canvas.configure(yscrollcommand=left_scroll.set)
        left_canvas.grid(row=0, column=0, sticky="nsew")
        left_scroll.grid(row=0, column=1, sticky="ns")

        left = tk.Frame(left_canvas, bg="#f4f5fb")
        left_window = left_canvas.create_window((0, 0), window=left, anchor="nw")

        def _sync_left_scroll_region(_event=None):
            left_canvas.configure(scrollregion=left_canvas.bbox("all"))

        def _sync_left_width(event):
            left_canvas.itemconfigure(left_window, width=event.width)

        def _on_mousewheel(event):
            left_canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

        left.bind("<Configure>", _sync_left_scroll_region)
        left_canvas.bind("<Configure>", _sync_left_width)
        left.bind("<Enter>", lambda _e: left_canvas.bind_all("<MouseWheel>", _on_mousewheel))
        left.bind("<Leave>", lambda _e: left_canvas.unbind_all("<MouseWheel>"))

        right = tk.Frame(workspace, bg="#f4f5fb")
        right.grid(row=0, column=1, sticky="nsew", padx=(14, 0))
        right.grid_columnconfigure(0, weight=1)
        right.grid_rowconfigure(1, weight=1)

        self._build_files_card(left).pack(fill="x", pady=(0, 12))
        self._build_options_card(left).pack(fill="x", pady=(0, 12))
        self._build_color_card(left).pack(fill="x", pady=(0, 12))
        self._build_action_card(left).pack(fill="x")

        self._build_metrics_card(right).grid(row=0, column=0, sticky="ew", pady=(0, 12))
        self._build_output_card(right).grid(row=1, column=0, sticky="nsew")

    def _create_card(self, parent: tk.Widget, *, title: str, hint: str | None = None) -> ttk.Frame:
        card = ttk.Frame(parent, style="Card.TFrame")
        card.configure(padding=(14, 12))
        ttk.Label(card, text=title, style="Title.TLabel").grid(row=0, column=0, sticky="w")
        if hint:
            ttk.Label(card, text=hint, style="Hint.TLabel").grid(row=0, column=1, sticky="e")
        card.grid_columnconfigure(0, weight=1)
        return card

    def _build_files_card(self, parent: tk.Widget) -> ttk.Frame:
        card = self._create_card(parent, title=self._tr("card_files_title"), hint=self._tr("card_files_hint"))

        ttk.Label(card, text=self._tr("old_file"), style="Body.TLabel").grid(row=1, column=0, sticky="w", pady=(10, 4))
        self.old_entry = ttk.Entry(card, textvariable=self.old_var)
        self.old_entry.grid(row=2, column=0, sticky="ew")
        ttk.Button(card, text=self._tr("browse"), command=self._pick_old).grid(row=2, column=1, padx=(8, 0))

        ttk.Label(card, text=self._tr("new_file"), style="Body.TLabel").grid(row=3, column=0, sticky="w", pady=(10, 4))
        self.new_entry = ttk.Entry(card, textvariable=self.new_var)
        self.new_entry.grid(row=4, column=0, sticky="ew")
        ttk.Button(card, text=self._tr("browse"), command=self._pick_new).grid(row=4, column=1, padx=(8, 0))

        ttk.Label(card, text=self._tr("output"), style="Body.TLabel").grid(row=5, column=0, sticky="w", pady=(10, 4))
        ttk.Entry(card, textvariable=self.out_var).grid(row=6, column=0, sticky="ew")
        ttk.Button(card, text=self._tr("save_as"), command=self._pick_out).grid(row=6, column=1, padx=(8, 0))

        card.grid_columnconfigure(0, weight=1)
        return card

    def _build_options_card(self, parent: tk.Widget) -> ttk.Frame:
        card = self._create_card(parent, title=self._tr("card_options_title"))

        ttk.Label(card, text=self._tr("format"), style="Body.TLabel").grid(row=1, column=0, sticky="w", pady=(10, 4))
        fmt_box = ttk.Combobox(
            card,
            textvariable=self.fmt_var,
            values=["docx", "pdf", "markdown", "html"],
            state="readonly",
        )
        fmt_box.grid(row=2, column=0, sticky="ew")
        fmt_box.bind("<<ComboboxSelected>>", lambda _e: self._on_format_changed())

        ttk.Label(card, text=self._tr("engine"), style="Body.TLabel").grid(row=3, column=0, sticky="w", pady=(10, 4))
        self.engine_box = ttk.Combobox(
            card,
            textvariable=self.compare_engine_var,
            values=["auto", "word_track_changes", "highlight"],
            state="readonly",
        )
        self.engine_box.grid(row=4, column=0, sticky="ew")

        ttk.Label(card, text=self._tr("pdf_pages"), style="Body.TLabel").grid(row=5, column=0, sticky="w", pady=(10, 4))
        self.pdf_pages_box = ttk.Combobox(
            card,
            textvariable=self.pdf_pages_var,
            values=["all", "changed"],
            state="readonly",
        )
        self.pdf_pages_box.grid(row=6, column=0, sticky="ew")

        ttk.Label(card, text=self._tr("docx_pages"), style="Body.TLabel").grid(row=7, column=0, sticky="w", pady=(10, 4))
        self.docx_pages_box = ttk.Combobox(
            card,
            textvariable=self.docx_pages_var,
            values=["all", "changed"],
            state="readonly",
        )
        self.docx_pages_box.grid(row=8, column=0, sticky="ew")

        ttk.Label(card, text=self._tr("docx_revision"), style="Body.TLabel").grid(row=9, column=0, sticky="w", pady=(10, 4))
        ttk.Combobox(card, textvariable=self.docx_rev_var, values=["final", "original"], state="readonly").grid(
            row=10, column=0, sticky="ew"
        )

        ttk.Checkbutton(card, text=self._tr("ocr_auto"), variable=self.ocr_var).grid(
            row=11, column=0, sticky="w", pady=(10, 0)
        )

        card.grid_columnconfigure(0, weight=1)
        return card

    def _build_color_card(self, parent: tk.Widget) -> ttk.Frame:
        card = self._create_card(parent, title=self._tr("card_colors_title"))

        ttk.Label(card, text=self._tr("insert_color"), style="Body.TLabel").grid(row=1, column=0, sticky="w", pady=(10, 4))
        ins_row = tk.Frame(card, bg="#ffffff")
        ins_row.grid(row=2, column=0, columnspan=2, sticky="w")
        self.ins_color_swatch = tk.Canvas(
            ins_row,
            width=24,
            height=24,
            bg="#ffffff",
            bd=0,
            highlightthickness=1,
            highlightbackground="#d7deef",
            cursor="hand2",
        )
        self.ins_color_swatch.pack(side="left")
        self.ins_color_swatch_id = self.ins_color_swatch.create_rectangle(3, 3, 21, 21, outline="", fill="#1a73e8")
        self.ins_color_swatch.bind("<Button-1>", lambda _e: self._pick_ins_color())
        ttk.Button(ins_row, text=self._tr("pick"), command=self._pick_ins_color).pack(side="left", padx=(8, 0))
        self._refresh_color_swatch("insert")

        ttk.Label(card, text=self._tr("delete_color"), style="Body.TLabel").grid(row=3, column=0, sticky="w", pady=(10, 4))
        del_row = tk.Frame(card, bg="#ffffff")
        del_row.grid(row=4, column=0, columnspan=2, sticky="w")
        self.del_color_swatch = tk.Canvas(
            del_row,
            width=24,
            height=24,
            bg="#ffffff",
            bd=0,
            highlightthickness=1,
            highlightbackground="#d7deef",
            cursor="hand2",
        )
        self.del_color_swatch.pack(side="left")
        self.del_color_swatch_id = self.del_color_swatch.create_rectangle(3, 3, 21, 21, outline="", fill="#d93025")
        self.del_color_swatch.bind("<Button-1>", lambda _e: self._pick_del_color())
        ttk.Button(del_row, text=self._tr("pick"), command=self._pick_del_color).pack(side="left", padx=(8, 0))
        self._refresh_color_swatch("delete")

        card.grid_columnconfigure(0, weight=1)
        return card

    def _build_action_card(self, parent: tk.Widget) -> ttk.Frame:
        card = self._create_card(parent, title=self._tr("card_run_title"))
        ttk.Button(card, text=self._tr("compare_now"), command=self._compare).grid(row=1, column=0, sticky="ew", pady=(10, 8))
        ttk.Label(card, textvariable=self.status_var, style="Body.TLabel").grid(row=2, column=0, sticky="w")
        return card

    def _build_metrics_card(self, parent: tk.Widget) -> ttk.Frame:
        card = self._create_card(parent, title=self._tr("card_activity_title"))

        grid = tk.Frame(card, bg="#ffffff")
        grid.grid(row=1, column=0, sticky="ew", pady=(12, 0))
        grid.grid_columnconfigure((0, 1, 2), weight=1)

        self.metric_vars = {
            "inserted": tk.StringVar(value=str(self.metric_insertions)),
            "deleted": tk.StringVar(value=str(self.metric_deletions)),
            "changed": tk.StringVar(value=str(self.metric_changed_pages)),
        }
        self._metric_box(grid, 0, self._tr("insertions"), self.metric_vars["inserted"], "#4d5eff")
        self._metric_box(grid, 1, self._tr("deletions"), self.metric_vars["deleted"], "#ff4d4f")
        self._metric_box(grid, 2, self._tr("changed_pages"), self.metric_vars["changed"], "#ffa726")
        return card

    def _metric_box(self, parent: tk.Widget, col: int, title: str, var: tk.StringVar, color: str) -> None:
        box = tk.Frame(parent, bg="#f7f8ff", highlightthickness=1, highlightbackground="#e5e8f2")
        box.grid(row=0, column=col, padx=5, sticky="nsew")
        tk.Label(box, text=title, bg="#f7f8ff", fg="#8a92a8", font=("Segoe UI", 9)).pack(anchor="w", padx=10, pady=(8, 2))
        tk.Label(box, textvariable=var, bg="#f7f8ff", fg=color, font=("Segoe UI", 18, "bold")).pack(
            anchor="w", padx=10, pady=(0, 8)
        )

    def _build_output_card(self, parent: tk.Widget) -> ttk.Frame:
        card = self._create_card(parent, title=self._tr("card_output_title"), hint=self._tr("card_output_hint"))
        card.grid_rowconfigure(2, weight=1)
        card.grid_columnconfigure(0, weight=1)

        ttk.Label(card, text=self._tr("execution_log"), style="Body.TLabel").grid(row=1, column=0, sticky="w", pady=(10, 6))
        self.log_text = tk.Text(
            card,
            height=12,
            bg="#fbfcff",
            fg="#4d5670",
            relief="solid",
            bd=1,
            highlightthickness=0,
            font=("Consolas", 10),
            wrap="word",
        )
        self.log_text.grid(row=2, column=0, sticky="nsew")
        for line in self.log_buffer:
            self.log_text.insert("end", f"{line}\n")
        self.log_text.configure(state="disabled")

        button_row = tk.Frame(card, bg="#ffffff")
        button_row.grid(row=3, column=0, sticky="ew", pady=(10, 0))
        self.open_file_btn = ttk.Button(
            button_row, text=self._tr("open_output_file"), command=self._open_output_file, state="disabled"
        )
        self.open_folder_btn = ttk.Button(
            button_row, text=self._tr("open_output_folder"), command=self._open_output_folder, state="disabled"
        )
        self.open_file_btn.pack(side="left")
        self.open_folder_btn.pack(side="left", padx=(8, 0))
        return card

    def _pick_old(self) -> None:
        p = filedialog.askopenfilename(
            filetypes=[
                ("Documents", "*.docx *.pdf *.xlsx *.xlsm *.csv *.txt *.png *.jpg *.jpeg *.tif *.tiff *.bmp"),
                ("All", "*.*"),
            ]
        )
        if p:
            self.old_var.set(p)
            self._maybe_suggest_out()

    def _pick_new(self) -> None:
        p = filedialog.askopenfilename(
            filetypes=[
                ("Documents", "*.docx *.pdf *.xlsx *.xlsm *.csv *.txt *.png *.jpg *.jpeg *.tif *.tiff *.bmp"),
                ("All", "*.*"),
            ]
        )
        if p:
            self.new_var.set(p)
            self._maybe_suggest_out()

    def _pick_out(self) -> None:
        fmt = self.fmt_var.get()
        ext = ".md" if fmt == "markdown" else (".html" if fmt == "html" else (".pdf" if fmt == "pdf" else ".docx"))
        p = filedialog.asksaveasfilename(defaultextension=ext, filetypes=[(fmt.upper(), f"*{ext}")])
        if p:
            self.out_var.set(p)

    def _bind_file_drop_targets(self) -> None:
        # Desktop EXE users can drag files directly into old/new file boxes.
        if not _TK_DND_AVAILABLE:
            return

        for widget, setter in (
            (getattr(self, "old_entry", None), self._on_old_file_dropped),
            (getattr(self, "new_entry", None), self._on_new_file_dropped),
        ):
            if widget is None:
                continue
            if not hasattr(widget, "drop_target_register") or not hasattr(widget, "dnd_bind"):
                continue
            try:
                widget.drop_target_register(DND_FILES)
                widget.dnd_bind("<<Drop>>", setter)
            except Exception:
                continue

    def _on_old_file_dropped(self, event) -> None:
        path = self._first_dropped_path(getattr(event, "data", ""))
        if not path:
            return
        self.old_var.set(path)
        self._maybe_suggest_out()

    def _on_new_file_dropped(self, event) -> None:
        path = self._first_dropped_path(getattr(event, "data", ""))
        if not path:
            return
        self.new_var.set(path)
        self._maybe_suggest_out()

    def _first_dropped_path(self, raw_data: str) -> str | None:
        # tkdnd uses Tcl list-like payload, sometimes wrapped with braces.
        if not raw_data:
            return None
        parts: list[str]
        try:
            parts = list(self.root.tk.splitlist(raw_data))
        except Exception:
            parts = [raw_data]
        for item in parts:
            value = str(item).strip()
            if value.startswith("{") and value.endswith("}"):
                value = value[1:-1]
            value = value.strip().strip('"')
            if value:
                return value
        return None

    def _maybe_suggest_out(self) -> None:
        if self.out_var.get().strip():
            return
        old_p = Path(self.old_var.get()) if self.old_var.get().strip() else None
        new_p = Path(self.new_var.get()) if self.new_var.get().strip() else None
        if not old_p or not new_p:
            return
        fmt = self.fmt_var.get()
        # Default output name follows the "modified" (new) document name.
        stem = f"{new_p.stem}_redline"
        ext = ".md" if fmt == "markdown" else (".html" if fmt == "html" else (".pdf" if fmt == "pdf" else ".docx"))
        self.out_var.set(str(Path.cwd() / f"{stem}{ext}"))

    def _maybe_adjust_out_ext(self) -> None:
        out = self.out_var.get().strip()
        if not out:
            self._maybe_suggest_out()
            return
        p = Path(out)
        fmt = self.fmt_var.get().strip()
        desired = ".md" if fmt == "markdown" else (".html" if fmt == "html" else (".pdf" if fmt == "pdf" else ".docx"))
        if p.suffix.lower() in {".html", ".md", ".docx", ".pdf"} and p.suffix.lower() != desired:
            self.out_var.set(str(p.with_suffix(desired)))

    def _on_format_changed(self) -> None:
        self._maybe_adjust_out_ext()
        self._update_page_option_state()

    def _update_page_option_state(self) -> None:
        fmt = self.fmt_var.get().strip().lower()
        # These selectors only matter when exporting the matching format.
        self.pdf_pages_box.configure(state="readonly" if fmt == "pdf" else "disabled")
        self.docx_pages_box.configure(state="readonly" if fmt == "docx" else "disabled")

    def _pick_ins_color(self) -> None:
        _, hx = colorchooser.askcolor(title="Pick insertion color", initialcolor=self.ins_color_var.get())
        if hx:
            self.ins_color_var.set(hx)
            self._refresh_color_swatch("insert")

    def _pick_del_color(self) -> None:
        _, hx = colorchooser.askcolor(title="Pick deletion color", initialcolor=self.del_color_var.get())
        if hx:
            self.del_color_var.set(hx)
            self._refresh_color_swatch("delete")

    def _refresh_color_swatch(self, swatch_type: str) -> None:
        # Show selected color as a solid square (Word-like) instead of exposing hex text.
        if swatch_type == "insert":
            canvas = self.ins_color_swatch
            rect_id = self.ins_color_swatch_id
            color = self.ins_color_var.get().strip()
            fallback = "#1a73e8"
        else:
            canvas = self.del_color_swatch
            rect_id = self.del_color_swatch_id
            color = self.del_color_var.get().strip()
            fallback = "#d93025"

        if canvas is None or rect_id is None:
            return

        for candidate in (color, fallback):
            try:
                canvas.itemconfigure(rect_id, fill=candidate, outline=candidate)
                return
            except tk.TclError:
                continue

    def _log(self, message: str) -> None:
        self.log_buffer.append(message)
        self.log_text.configure(state="normal")
        self.log_text.insert("end", f"{message}\n")
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def _set_status(self, message: str) -> None:
        self.status_var.set(message)
        self._log(message)
        self.root.update_idletasks()

    def _set_metrics(self, *, inserted: int = 0, deleted: int = 0, changed: int = 0) -> None:
        self.metric_insertions = inserted
        self.metric_deletions = deleted
        self.metric_changed_pages = changed
        if hasattr(self, "metric_vars"):
            self.metric_vars["inserted"].set(str(inserted))
            self.metric_vars["deleted"].set(str(deleted))
            self.metric_vars["changed"].set(str(changed))

    def _set_last_output(self, out_path: Path) -> None:
        self.latest_output_path = out_path
        self.open_file_btn.configure(state="normal")
        self.open_folder_btn.configure(state="normal")

    def _open_output_file(self) -> None:
        if not self.latest_output_path or not self.latest_output_path.exists():
            messagebox.showwarning(self._tr("app_title"), self._tr("warn_output_file"))
            return
        os.startfile(str(self.latest_output_path))

    def _open_output_folder(self) -> None:
        if not self.latest_output_path:
            messagebox.showwarning(self._tr("app_title"), self._tr("warn_output_folder"))
            return
        os.startfile(str(self.latest_output_path.parent))

    def _compare(self) -> None:
        old_file = self.old_var.get().strip()
        new_file = self.new_var.get().strip()
        out_file = self.out_var.get().strip()
        fmt = self.fmt_var.get().strip()
        ins_color = self.ins_color_var.get().strip()
        del_color = self.del_color_var.get().strip()
        docx_rev = self.docx_rev_var.get().strip() or "final"
        compare_engine = self.compare_engine_var.get().strip() or "auto"

        if not old_file or not new_file:
            messagebox.showerror(self._tr("app_title"), self._tr("choose_both_files"))
            return
        if not out_file:
            self._maybe_suggest_out()
            out_file = self.out_var.get().strip()
        if not out_file:
            messagebox.showerror(self._tr("app_title"), self._tr("choose_output_path"))
            return

        try:
            out_path = Path(out_file)
            old_path = Path(old_file)
            new_path = Path(new_file)

            # Auto engine mirrors web/CLI behavior:
            # Keep default behavior predictable: highlight engine.
            # Users can explicitly choose word_track_changes if needed.
            engine = compare_engine
            if engine == "auto":
                engine = "highlight"

            if engine == "word_track_changes":
                self._compare_word_track_changes(
                    old_path=old_path,
                    new_path=new_path,
                    out_path=out_path,
                    fmt=fmt,
                )
                return

            self._set_status(self._tr("status_extracting"))

            ocr_mode = "auto" if self.ocr_var.get() else "off"
            old_blocks = _extract(old_path, ocr=ocr_mode, docx_revision=docx_rev)
            new_blocks = _extract(new_path, ocr=ocr_mode, docx_revision=docx_rev)

            self._set_status(self._tr("status_diffing"))

            diffs = diff_blocks(old_blocks, new_blocks)

            inserted = sum(1 for d in diffs if d.tag == "insert")
            deleted = sum(1 for d in diffs if d.tag == "delete")
            replaced = sum(1 for d in diffs if d.tag == "replace")

            self._set_metrics(inserted=inserted, deleted=deleted, changed=replaced)
            self._set_status(self._tr("status_rendering"))

            if fmt == "html":
                html_doc, _ = render_html(
                    diffs, title="FreeRedline Report", insert_color=ins_color, delete_color=del_color
                )
                out_path.write_text(html_doc, encoding="utf-8")
            elif fmt == "markdown":
                md_text, _ = render_markdown(diffs, title="FreeRedline Report")
                out_path.write_text(md_text, encoding="utf-8")
            elif fmt == "pdf":
                from tempfile import TemporaryDirectory

                with TemporaryDirectory(prefix="freeredline_") as td:
                    tmp_docx = Path(td) / "redline.docx"
                    doc, _ = render_docx(
                        diffs,
                        title="FreeRedline Report",
                        insert_color=ins_color,
                        delete_color=del_color,
                    )
                    doc.save(str(tmp_docx))
                    docx_to_pdf(tmp_docx, out_path)
            else:
                doc, _ = render_docx(
                    diffs, title="FreeRedline Report", insert_color=ins_color, delete_color=del_color
                )
                doc.save(str(out_path))

            self._set_last_output(out_path)
            self._set_status(f"{self._tr('done')}: {out_path}")
            messagebox.showinfo(self._tr("app_title"), f"{self._tr('done')}:\n{out_path}")
        except Exception as e:
            self._set_status(f"{self._tr('error')}: {e}")
            messagebox.showerror(self._tr("app_title"), str(e))

    def _compare_word_track_changes(
        self,
        *,
        old_path: Path,
        new_path: Path,
        out_path: Path,
        fmt: str,
    ) -> None:
        if old_path.suffix.lower() != ".docx" or new_path.suffix.lower() != ".docx":
            raise RuntimeError(self._tr("word_docx_only"))
        if fmt in {"html", "markdown"}:
            raise RuntimeError(self._tr("word_no_html"))

        # Keep imports resilient for both:
        # 1) package run: `python -m freeredline.desktop_app`
        # 2) direct script/EXE entry: `gui_tk.py` / PyInstaller fallback
        try:
            from freeredline.word_compare import (
                RedlineSummary,
                append_summary_page_docx,
                compare_docx_with_track_changes,
                export_changed_pages_docx,
                export_changed_pages_pdf,
                export_docx_to_pdf_with_word,
            )
        except ModuleNotFoundError as e:
            # Only fall back when package name resolution failed.
            missing = (getattr(e, "name", "") or "").strip()
            if missing not in {"freeredline", "freeredline.word_compare"}:
                raise
            if __package__ in {None, ""}:
                raise
            from .word_compare import (
                RedlineSummary,
                append_summary_page_docx,
                compare_docx_with_track_changes,
                export_changed_pages_docx,
                export_changed_pages_pdf,
                export_docx_to_pdf_with_word,
            )

        self._set_status(self._tr("status_word_compare"))

        with TemporaryDirectory(prefix="freeredline_wordcompare_") as td:
            full_docx = Path(td) / "compare_redline_full.docx"
            result = compare_docx_with_track_changes(old_path, new_path, full_docx)
            summary = RedlineSummary(
                insert_blocks=result.stats.insert_blocks,
                delete_blocks=result.stats.delete_blocks,
                replace_blocks=result.stats.replace_blocks,
                revision_count=result.stats.revision_count,
                changed_pages=len(result.changed_pages),
            )
            append_summary_page_docx(full_docx, summary=summary)

            if fmt == "docx":
                if self.docx_pages_var.get().strip() == "changed":
                    ok = export_changed_pages_docx(full_docx, out_path, result.changed_pages)
                    if not ok:
                        raise RuntimeError(self._tr("word_no_changed_docx"))
                    append_summary_page_docx(out_path, summary=summary)
                else:
                    shutil.copy2(full_docx, out_path)
            elif fmt == "pdf":
                if self.pdf_pages_var.get().strip() == "changed":
                    ok = export_changed_pages_pdf(full_docx, out_path, result.changed_pages, summary=summary)
                    if not ok:
                        raise RuntimeError(self._tr("word_no_changed_pdf"))
                else:
                    export_docx_to_pdf_with_word(full_docx, out_path)
            else:
                raise RuntimeError(self._tr("word_unsupported_fmt").format(fmt=fmt))

        self._set_metrics(
            inserted=result.stats.insert_blocks,
            deleted=result.stats.delete_blocks,
            changed=len(result.changed_pages),
        )
        self._set_last_output(out_path)
        self._set_status(
            f"{self._tr('done')}: {out_path} | {self._tr('revisions')}={result.stats.revision_count} "
            f"| {self._tr('changed_pages')}={len(result.changed_pages)}"
        )
        messagebox.showinfo(
            self._tr("app_title"),
            f"{self._tr('done')}:\n"
            f"{out_path}\n\n"
            f"{self._tr('revisions')}: {result.stats.revision_count}\n"
            f"{self._tr('changed_pages')}: {len(result.changed_pages)}",
        )


def _extract(path: Path, *, ocr: str, docx_revision: str) -> list[str]:
    if path.suffix.lower() == ".pdf":
        return extract_pdf_blocks(path, include_page_markers=True, ocr=ocr)
    return extract_blocks(str(path), ocr=ocr, docx_revision=docx_revision)


if __name__ == "__main__":
    main()
