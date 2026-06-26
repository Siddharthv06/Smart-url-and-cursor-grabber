import time
import os
import signal
import sys
from datetime import datetime

import pyautogui
import win32gui
import win32com.client
from supabase import create_client


# --- Config ---
CURSOR_INTERVAL = 10   # seconds
URL_INTERVAL = 10      # seconds
SCREENSHOT_INTERVAL = 10  # seconds

SUPABASE_URL = "https://vssujgvkofmlzhgqyrcz.supabase.co"
SUPABASE_KEY = "eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJpc3MiOiJzdXBhYmFzZSIsInJlZiI6InZzc3VqZ3Zrb2ZtbHpoZ3F5cmN6Iiwicm9sZSI6InNlcnZpY2Vfcm9sZSIsImlhdCI6MTc4MTQxMTk3NSwiZXhwIjoyMDk2OTg3OTc1fQ.iF89EZXO9APDl4wnunbs6FmEKORrUQQXgzUfftOYbRA"

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
SCREENSHOT_DIR = os.path.join(BASE_DIR, "screenshots")

running = True


def signal_handler(sig, frame):
    global running
    running = False


signal.signal(signal.SIGINT, signal_handler)
signal.signal(signal.SIGTERM, signal_handler)

# --- Supabase client ---
sb = create_client(SUPABASE_URL, SUPABASE_KEY)


def upload_cursor(x, y, timestamp):
    sb.table("cursor_data").insert({"timestamp": timestamp, "x": x, "y": y}).execute()


def upload_url(url, timestamp):
    sb.table("url_data").insert({"timestamp": timestamp, "url": url}).execute()


def upload_screenshot(filepath, timestamp):
    filename = os.path.basename(filepath)
    with open(filepath, "rb") as f:
        sb.storage.from_("screenshots").upload(filename, f, {"content-type": "image/png"})
    file_url = sb.storage.from_("screenshots").get_public_url(filename)
    sb.table("screenshot_data").insert({"timestamp": timestamp, "file_url": file_url}).execute()
    return file_url


# --- Helpers ---
def get_active_window_url():
    try:
        window = win32gui.GetForegroundWindow()
        title = win32gui.GetWindowText(window)
        shell = win32com.client.Dispatch("Shell.Application")
        for window_item in shell.Windows():
            if title and title in str(window_item.FullName):
                return window_item.LocationURL
    except Exception:
        pass
    try:
        title = win32gui.GetWindowText(win32gui.GetForegroundWindow())
        return title if title else "Unknown"
    except Exception:
        return "Unknown"


def get_cursor_position():
    return pyautogui.position()


def take_screenshot():
    os.makedirs(SCREENSHOT_DIR, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    filepath = os.path.join(SCREENSHOT_DIR, f"ss_{timestamp}.png")
    pyautogui.screenshot(filepath)
    return filepath


# --- Main loop ---
def main():
    global running
    os.makedirs(SCREENSHOT_DIR, exist_ok=True)

    print("URL Grabber started (Supabase):")
    print(f"  Cursor     — every {CURSOR_INTERVAL}s")
    print(f"  URL        — every {URL_INTERVAL}s")
    print(f"  Screenshot — every {SCREENSHOT_INTERVAL}s")
    print("Press Ctrl+C to stop.\n")

    last_cursor = 0.0
    last_url = 0.0
    last_ss = 0.0

    while running:
        now = time.time()
        timestamp = datetime.now().isoformat()

        if not running:
            break

        if now - last_cursor >= CURSOR_INTERVAL:
            x, y = get_cursor_position()
            try:
                upload_cursor(x, y, timestamp)
                print(f"[{timestamp}] Cursor: ({x}, {y}) -> Supabase")
            except Exception as e:
                print(f"[{timestamp}] Cursor: ({x}, {y}) -> ERROR: {e}")
            last_cursor = now

        if not running:
            break

        if now - last_url >= URL_INTERVAL:
            url = get_active_window_url()
            try:
                upload_url(url, timestamp)
                print(f"[{timestamp}] URL: {url} -> Supabase")
            except Exception as e:
                print(f"[{timestamp}] URL: {url} -> ERROR: {e}")
            last_url = now

        if not running:
            break

        if now - last_ss >= SCREENSHOT_INTERVAL:
            filepath = take_screenshot()
            try:
                file_url = upload_screenshot(filepath, timestamp)
                print(f"[{timestamp}] Screenshot -> Supabase")
            except Exception as e:
                print(f"[{timestamp}] Screenshot -> ERROR: {e}")
            last_ss = now

        for _ in range(10):
            if not running:
                break
            time.sleep(0.1)

    print("\nStopped cleanly.")
    sys.exit(0)


if __name__ == "__main__":
    main()
