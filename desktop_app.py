"""
Desktop launcher for Internship Endorsement Manager.

Runs the local FastAPI engine on the loopback interface (127.0.0.1 only) in a
background thread and shows the app in its own native window (Microsoft Edge
WebView2, built into Windows 10/11). Closing the window stops the engine.

This is the entry point of the portable InternshipEndorsementManager.exe, and
can also be run from source:  .venv\\Scripts\\python.exe desktop_app.py
"""
import ctypes
import os
import socket
import sys
import threading
import time
import traceback
from pathlib import Path

APP_TITLE = "Internship Endorsement Manager"
PREFERRED_PORT = 8000
_MUTEX_NAME = "Local\\InternshipEndorsementManager_SingleInstance"


def _show_message(text: str, title: str = APP_TITLE, error: bool = False) -> None:
    flags = 0x10 if error else 0x40  # MB_ICONERROR / MB_ICONINFORMATION
    try:
        ctypes.windll.user32.MessageBoxW(None, text, title, flags)
    except Exception:
        print(f"{title}: {text}")


def _redirect_output_to_log() -> Path:
    """A windowed .exe has no console; send logs to the private data folder instead."""
    from backend.config import get_data_dir

    log_dir = get_data_dir() / "logs"
    log_dir.mkdir(parents=True, exist_ok=True)
    log_path = log_dir / "app.log"
    if log_path.exists() and log_path.stat().st_size > 2_000_000:
        log_path.unlink(missing_ok=True)
    stream = open(log_path, "a", encoding="utf-8", buffering=1)
    if sys.stdout is None or getattr(sys, "frozen", False):
        sys.stdout = stream
    if sys.stderr is None or getattr(sys, "frozen", False):
        sys.stderr = stream
    print(f"\n===== {time.strftime('%Y-%m-%d %H:%M:%S')} starting {APP_TITLE} =====")
    return log_path


def _acquire_single_instance_lock():
    kernel32 = ctypes.windll.kernel32
    handle = kernel32.CreateMutexW(None, False, _MUTEX_NAME)
    if kernel32.GetLastError() == 183:  # ERROR_ALREADY_EXISTS
        return None
    return handle


def _pick_port() -> int:
    for port in (PREFERRED_PORT, 0):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            try:
                s.bind(("127.0.0.1", port))
                return s.getsockname()[1]
            except OSError:
                continue
    raise RuntimeError("No free local port is available.")


def _unblock_bundled_dlls() -> None:
    """
    When the portable .zip is downloaded (Drive, Messenger, email) and extracted,
    Windows tags every file with a "Mark of the Web" (Zone.Identifier stream).
    .NET Framework then refuses to load pythonnet's Python.Runtime.dll and the
    WebView2 interop DLLs, so the app window cannot open. Remove that tag from our
    own bundled DLLs before .NET is loaded. Must run before importing webview.
    """
    if not getattr(sys, "frozen", False):
        return
    bundle_dir = Path(getattr(sys, "_MEIPASS", Path(sys.executable).resolve().parent))
    removed = 0
    for sub in ("pythonnet", "webview", "clr_loader"):
        root = bundle_dir / sub
        if not root.is_dir():
            continue
        for dll in root.rglob("*.dll"):
            try:
                os.remove(f"{dll}:Zone.Identifier")
                removed += 1
            except FileNotFoundError:
                pass
            except OSError as exc:
                print(f"Could not unblock {dll}: {exc}")
    if removed:
        print(f"Removed download block from {removed} bundled DLL(s).")


def _run_in_browser_fallback(url: str, log_path: Path) -> None:
    """If the native window cannot open, keep the app usable in the default browser."""
    import webbrowser

    print("Falling back to the default web browser.")
    webbrowser.open(url)
    _show_message(
        "The app's own window could not be opened on this computer, so it was opened "
        "in your web browser instead:\n\n"
        f"{url}\n\n"
        "Keep this message open while you work.\n"
        "Click OK when you are finished to close the app.\n\n"
        f"(Technical details: {log_path})"
    )


def main() -> int:
    if getattr(sys, "frozen", False):
        # Make sure relative imports / resources resolve from the bundle.
        os.chdir(Path(sys.executable).resolve().parent)

    lock = _acquire_single_instance_lock()
    if lock is None:
        _show_message(f"{APP_TITLE} is already open.\n\nPlease use the window that is already running.")
        return 0

    log_path = _redirect_output_to_log()

    try:
        _unblock_bundled_dlls()
    except Exception:
        traceback.print_exc()

    try:
        import uvicorn
        import webview
        from backend.main import app
    except Exception:
        traceback.print_exc()
        _show_message(f"The app could not start.\n\nDetails were saved to:\n{log_path}", error=True)
        return 1

    port = _pick_port()
    config = uvicorn.Config(
        app,
        host="127.0.0.1",  # loopback only: never reachable from other computers
        port=port,
        log_config=None,
        log_level="warning",
        access_log=False,
    )
    server = uvicorn.Server(config)
    startup_error: list = []

    def run_server() -> None:
        try:
            server.run()
        except BaseException as exc:  # noqa: BLE001
            startup_error.append(exc)
            traceback.print_exc()

    thread = threading.Thread(target=run_server, name="iem-engine", daemon=True)
    thread.start()

    deadline = time.time() + 60
    while not server.started and thread.is_alive() and time.time() < deadline:
        time.sleep(0.1)
    if not server.started:
        _show_message(
            f"The app's local engine did not start.\n\nDetails were saved to:\n{log_path}",
            error=True,
        )
        return 1

    url = f"http://127.0.0.1:{port}/"
    print(f"Engine running at {url}")

    webview.settings["ALLOW_DOWNLOADS"] = True
    webview.settings["OPEN_EXTERNAL_LINKS_IN_BROWSER"] = True

    try:
        import webview.platforms.winforms as wf

        orig_bf_init = wf.BrowserView.BrowserForm.__init__

        def _logged_bf_init(self_form, *a, **kw):
            try:
                return orig_bf_init(self_form, *a, **kw)
            except BaseException:
                traceback.print_exc()
                raise

        wf.BrowserView.BrowserForm.__init__ = _logged_bf_init
    except Exception:
        traceback.print_exc()

    from backend.config import get_resource_root

    icon_path = get_resource_root() / "packaging" / "app_icon.ico"
    webview.create_window(
        APP_TITLE,
        url,
        width=1440,
        height=920,
        min_size=(1024, 700),
        confirm_close=False,
        text_select=True,
        zoomable=True,
    )
    try:
        webview.start(
            private_mode=False,
            storage_path=str(Path(log_path).parent.parent / "webview"),
            icon=str(icon_path) if icon_path.is_file() else None,
        )
    except Exception:
        traceback.print_exc()
        _run_in_browser_fallback(url, log_path)
    finally:
        server.should_exit = True
        thread.join(timeout=10)
        print("Engine stopped.")
    return 0


if __name__ == "__main__":
    code = main()
    sys.stdout.flush() if sys.stdout else None
    os._exit(code)
