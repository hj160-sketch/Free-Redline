from __future__ import annotations

"""
Windows desktop "app" wrapper.

This gives a native EXE experience while reusing the web UI:
  - run a local Flask server on a random localhost port
  - open it inside a WebView window (Edge WebView2)

Why this approach:
  - fast iteration (UI is just HTML/CSS/JS)
  - packaging is straightforward with PyInstaller
  - users get a familiar "install -> launch app" flow
"""

import socket
import threading


def main() -> None:
    # EXE mode: always prefer embedded desktop window (no external browser UI).
    try:
        _run_webview_app()
        return
    except Exception as e:
        _show_desktop_error(str(e))
        raise


def _run_webview_app() -> None:
    try:
        import webview  # pywebview
    except Exception as e:  # pragma: no cover
        raise RuntimeError("pywebview not installed") from e

    try:
        from werkzeug.serving import make_server
    except Exception as e:  # pragma: no cover
        raise RuntimeError("Flask/Werkzeug not available") from e

    create_app = _import_webapp_factory()

    app = create_app()
    host = "127.0.0.1"
    port = _pick_free_port(host)
    url = f"http://{host}:{port}/"

    server = make_server(host, port, app)
    thread = threading.Thread(target=server.serve_forever, name="freeredline-http", daemon=True)
    thread.start()
    try:
        # `webview.start()` blocks until the window is closed.
        # Force Qt backend to avoid pythonnet/WinForms issues on newer Python.
        webview.create_window(
            "FreeRedline",
            url,
            width=1200,
            height=820,
            background_color="#0f1a30",
        )
        try:
            webview.start(gui="qt")
        except Exception:
            webview.start()
    finally:
        server.shutdown()


def _show_desktop_error(reason: str) -> None:
    # Keep "EXE-only" behavior: if embedded engine fails, show actionable error.
    try:
        import tkinter as tk
        from tkinter import messagebox
    except Exception:  # pragma: no cover
        return

    root = tk.Tk()
    root.withdraw()
    messagebox.showerror(
        "FreeRedline",
        "Failed to start embedded desktop window.\n\n"
        "Please reinstall app runtime (Qt WebView backend).\n\n"
        f"Reason: {reason}",
    )
    root.destroy()


def _import_webapp_factory():
    if __package__ in {None, ""}:
        from freeredline.webapp import create_app
    else:
        from .webapp import create_app
    return create_app


def _pick_free_port(host: str) -> int:
    # Bind to port 0 to let the OS pick an available ephemeral port.
    s = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    try:
        s.bind((host, 0))
        return int(s.getsockname()[1])
    finally:
        s.close()


if __name__ == "__main__":
    main()
