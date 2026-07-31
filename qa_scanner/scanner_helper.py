import socket
import sys
import time
from pathlib import Path

import keyboard
import ctypes


def _log(message: str) -> None:
    log_dir = Path(__file__).resolve().parent.parent / "data"
    log_dir.mkdir(parents=True, exist_ok=True)
    log_file = log_dir / "scanner_helper.log"
    with log_file.open("a", encoding="utf-8") as handle:
        handle.write(f"{time.strftime('%Y-%m-%d %H:%M:%S')} | {message}\n")


def _is_focus_in_our_app() -> bool:
    """Check if the current foreground window belongs to our application."""
    try:
        user32 = ctypes.windll.user32
        foreground_hwnd = user32.GetForegroundWindow()
        if foreground_hwnd == 0:
            return False
        
        # Get window title (max 256 chars)
        title_buffer = ctypes.create_unicode_buffer(256)
        user32.GetWindowTextW(foreground_hwnd, title_buffer, 256)
        window_title = title_buffer.value
        
        # Check if the window title contains our app name
        return "QA Sample Scanner" in window_title
    except Exception:
        return False


def run(port: int, stop_event=None) -> None:
    client = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    client.connect(("127.0.0.1", port))
    client.sendall(b"HELLO\n")
    buffer = ""
    last_key_time = 0.0
    max_gap_seconds = 0.08

    def flush_buffer() -> None:
        nonlocal buffer
        if len(buffer) == 10:
            try:
                client.sendall((f"SCAN:{buffer}\n").encode("utf-8"))
                _log(f"SCAN:{buffer}")
            except OSError:
                pass
        buffer = ""

    def on_event(event) -> None:
        nonlocal buffer, last_key_time

        if event.event_type != "down":
            return

        # Capture all keystrokes for scanning (suppress=False means they go to active app too)
        now = time.perf_counter()
        if now - last_key_time > max_gap_seconds:
            flush_buffer()
        last_key_time = now

        key_name = (event.name or "").lower()
        if key_name in {"enter", "return", "tab"}:
            flush_buffer()
            return

        if key_name in {
            "shift",
            "right shift",
            "left shift",
            "ctrl",
            "right ctrl",
            "left ctrl",
            "alt",
            "right alt",
            "left alt",
            "tab",
            "caps lock",
        }:
            return

        if len(key_name) == 1 and key_name.isalnum():
            buffer += key_name.upper()
            if len(buffer) == 10:
                flush_buffer()
            elif len(buffer) > 10:
                buffer = key_name.upper()
        else:
            flush_buffer()

    try:
        _log("Helper started")
        # Use suppress=False - keystrokes go to the active application
        # Scanner monitors but doesn't block input
        keyboard.hook(on_event, suppress=False)
        # Use a loop with sleep so we can check stop_event
        import time
        while not (stop_event and stop_event.is_set()):
            time.sleep(0.1)
    except Exception as error:
        _log(f"ERROR: {error}")
        try:
            client.sendall((f"ERROR:{error}\n").encode("utf-8", errors="ignore"))
        except OSError:
            pass
        raise
    finally:
        try:
            keyboard.unhook_all()
        except Exception:
            pass
        client.close()


if __name__ == "__main__":
    if len(sys.argv) != 2:
        raise SystemExit("Usage: python -m qa_scanner.scanner_helper <port>")

    run(int(sys.argv[1]))
