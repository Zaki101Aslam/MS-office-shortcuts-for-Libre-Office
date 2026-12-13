"""Shared helpers for the GUI verification scripts.

These scripts drive a real LibreOffice instance with pyautogui, so they
need a graphical desktop, LibreOffice in PATH, and:
    pip install -r requirements.txt
"""
import os
import shutil
import subprocess
import sys
import time

# Sibling imports (from test_utils import ...) must work from any cwd.
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TEST_DIR = os.path.join(REPO_ROOT, "test-output")


def check_deps():
    try:
        import pyautogui  # noqa: F401
        from odf import text, teletype, table, draw  # noqa: F401
        from odf.opendocument import load  # noqa: F401
    except ImportError:
        print("Error: Missing required libraries.")
        print("Please install them using: pip install -r requirements.txt")
        sys.exit(1)


def get_executable():
    executable = shutil.which("libreoffice") or shutil.which("soffice")
    if not executable:
        print("Error: LibreOffice executable not found in PATH.")
        sys.exit(1)
    return executable


def test_output_path(name):
    os.makedirs(TEST_DIR, exist_ok=True)
    return os.path.join(TEST_DIR, name)


def launch_app(app_type):
    """app_type: 'writer', 'calc', or 'impress'. Returns the Popen handle."""
    check_deps()
    import pyautogui

    print(f"\nLaunching LibreOffice {app_type.capitalize()}...")
    executable = get_executable()
    proc = subprocess.Popen(
        [executable, f"--{app_type}", "--nologo", "--nodefault"])
    print("Waiting 10 seconds for LibreOffice to load...")
    time.sleep(10)
    screen_width, screen_height = pyautogui.size()
    pyautogui.click(screen_width // 2, screen_height // 2)
    time.sleep(1)
    return proc


def save_and_close(output_file, proc):
    import pyautogui

    print(f"Saving to {output_file}...")
    if os.path.exists(output_file):
        os.remove(output_file)
    pyautogui.hotkey("ctrl", "s")
    time.sleep(2)
    pyautogui.write(output_file, interval=0.1)
    time.sleep(1)
    pyautogui.press("enter")
    time.sleep(3)
    pyautogui.press("enter")  # confirm overwrite, if asked
    time.sleep(1)
    print("Closing LibreOffice...")
    pyautogui.hotkey("ctrl", "q")
    time.sleep(2)
    if proc.poll() is None:
        proc.terminate()
    if not os.path.exists(output_file):
        print(f"FAILED: Output file {output_file} was not created.")
        sys.exit(1)
    print(f"File {output_file} created successfully.")
