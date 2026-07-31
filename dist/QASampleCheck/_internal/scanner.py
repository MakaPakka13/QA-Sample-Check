#!/usr/bin/env python
"""
Scanner helper script - standalone version for EXE mode.
This file is executed by the main app when in packaged EXE mode.
"""
import socket
import sys
import time
from pathlib import Path

import keyboard


def _log(message: str) -> None:
    """Write log message to file."""
    # In EXE mode, the script is in _internal folder, so data is in parent
    if getattr(sys, 'frozen', False):
        # Running as EXE - use the executable's directory
        exe_dir = Path(sys.executable).parent
        log_dir = exe_dir / "data"
    else:
        # Running as script
        log_dir = Path(__file__).resolve().parent / "data"
    
    log_dir.mkdir(parents=True, exist_ok=True)
    log_file = log_dir / "scanner_helper.log"
    with log_file.open("a", encoding="utf-8") as handle:
        handle.write(f"{time.strftime('%Y-%m-%d %H:%M:%S')} | {message}\n")


def run(port: int) -> None:
    """Main scanner helper function."""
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
        keyboard.hook(on_event, suppress=False)
        keyboard.wait()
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
        raise SystemExit("Usage: python scanner.py <port>")
    
    run(int(sys.argv[1]))
