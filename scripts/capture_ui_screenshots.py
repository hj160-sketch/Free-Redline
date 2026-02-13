from __future__ import annotations

import contextlib
import socket
import threading
from pathlib import Path
from tempfile import TemporaryDirectory

from docx import Document
from werkzeug.serving import make_server

from freeredline.webapp import create_app


def _pick_free_port(host: str = "127.0.0.1") -> int:
    s = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    try:
        s.bind((host, 0))
        return int(s.getsockname()[1])
    finally:
        s.close()


def _make_sample_docx(path: Path, title: str, body_lines: list[str]) -> None:
    doc = Document()
    doc.add_heading(title, level=1)
    for line in body_lines:
        doc.add_paragraph(line)
    doc.save(str(path))


def _wait_for_done_status(page, timeout_ms: int = 90_000) -> None:
    page.wait_for_function(
        """
        () => {
          const s = document.getElementById('status');
          if (!s) return false;
          const key = (s.getAttribute('data-status-key') || '').toLowerCase();
          const txt = (s.textContent || '').toLowerCase();
          if (key === 'done' || key === 'compare_failed') return true;
          return txt.includes('done') || txt.includes('error') || txt.includes('failed');
        }
        """,
        timeout=timeout_ms,
    )


def _wait_for_export_done_status(page, timeout_ms: int = 120_000) -> None:
    page.wait_for_function(
        """
        () => {
          const s = document.getElementById('status');
          if (!s) return false;
          const txt = (s.textContent || '').toLowerCase();
          return txt.includes('export completed')
            || txt.includes('导出完成')
            || txt.includes('エクスポート完了')
            || txt.includes('error')
            || txt.includes('failed');
        }
        """,
        timeout=timeout_ms,
    )


def main() -> None:
    out_dir = Path("docs") / "screenshots"
    out_dir.mkdir(parents=True, exist_ok=True)

    app = create_app()
    host = "127.0.0.1"
    port = _pick_free_port(host)
    base_url = f"http://{host}:{port}/"

    server = make_server(host, port, app)
    thread = threading.Thread(target=server.serve_forever, daemon=True, name="freeredline-shot-server")
    thread.start()

    try:
        from playwright.sync_api import sync_playwright
    except Exception as e:  # pragma: no cover
        raise SystemExit(
            "Playwright is not installed. Run:\n"
            "  .\\.venv\\Scripts\\python -m pip install playwright\n"
            "  .\\.venv\\Scripts\\python -m playwright install chromium"
        ) from e

    with TemporaryDirectory(prefix="freeredline_shots_") as td:
        td_path = Path(td)
        old_doc = td_path / "old.docx"
        new_doc = td_path / "new.docx"

        _make_sample_docx(
            old_doc,
            "Services Agreement (Old)",
            [
                "The Supplier shall deliver the services within 30 days.",
                "Payment term is net 30 days from invoice date.",
                "Governing law: New York.",
            ],
        )
        _make_sample_docx(
            new_doc,
            "Services Agreement (New)",
            [
                "The Supplier shall deliver the services within 20 days.",
                "Payment term is net 20 days from invoice date.",
                "Governing law: New York.",
                "Confidentiality obligations survive for 3 years.",
            ],
        )

        with sync_playwright() as pw:
            browser = pw.chromium.launch(headless=True)
            page = browser.new_page(viewport={"width": 1680, "height": 1000})

            page.goto(base_url, wait_until="networkidle")
            page.screenshot(path=str(out_dir / "05_open_app.png"), full_page=True)

            page.set_input_files("#oldFile", str(old_doc))
            page.set_input_files("#newFile", str(new_doc))
            page.fill("#outputName", "Redline_new")
            page.wait_for_timeout(300)
            page.screenshot(path=str(out_dir / "06_select_files.png"), full_page=True)

            page.click("#runBtn")
            _wait_for_done_status(page)
            page.wait_for_timeout(800)
            page.screenshot(path=str(out_dir / "07_compare_done.png"), full_page=True)

            page.select_option("#exportFormat", "docx")
            page.select_option("#docxTrackChanges", "on")
            page.wait_for_timeout(300)
            page.screenshot(path=str(out_dir / "08_export_track_changes.png"), full_page=True)

            page.click("#exportBtn")
            _wait_for_export_done_status(page)
            page.wait_for_timeout(800)
            page.screenshot(path=str(out_dir / "09_export_done.png"), full_page=True)

            page.click("#tabOcr")
            page.wait_for_timeout(500)
            page.screenshot(path=str(out_dir / "10_ocr_tab.png"), full_page=True)
            browser.close()

    with contextlib.suppress(Exception):
        server.shutdown()

    print(f"Screenshots saved to: {out_dir.resolve()}")


if __name__ == "__main__":
    main()
