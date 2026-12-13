"""Shared helpers for the GUI verification scripts.

These scripts drive a real LibreOffice instance with pyautogui, so they
need a graphical desktop session (they will not work headless/SSH), the
LibreOffice binary discoverable (PATH or the standard install location
for the OS), and:
    pip install -r requirements.txt
"""
import platform
import shutil
import subprocess
import sys
import time
from pathlib import Path

# Sibling imports (from test_utils import ...) must work from any cwd.
sys.path.insert(0, str(Path(__file__).resolve().parent))

REPO_ROOT = Path(__file__).resolve().parent.parent
TEST_DIR = REPO_ROOT / "test-output"

# pyautogui key name for LibreOffice's mod1 ("primary" shortcut key):
# Ctrl on Windows/Linux and inside LibreOffice on macOS (mod1 *is* Cmd
# there, but pyautogui's "command" keypress is what LibreOffice sees as
# mod1). On macOS we send "command" so ⌘S/⌘Z/... fire the bindings.
PRIMARY_KEY = "command" if sys.platform == "darwin" else "ctrl"


def check_deps():
    try:
        import pyautogui  # noqa: F401
        from odf import text, teletype, table, draw  # noqa: F401
        from odf.opendocument import load  # noqa: F401
    except ImportError:
        print("Error: Missing required libraries.")
        print("Please install them using: pip install -r requirements.txt")
        sys.exit(1)


def _candidate_executables():
    """Yield likely LibreOffice binary paths for the current OS."""
    system = sys.platform
    if system == "win32":
        for env in ("ProgramFiles", "ProgramFiles(x86)"):
            base = Path(__import__("os").environ.get(env, ""))
            if str(base):
                yield base / "LibreOffice" / "program" / "soffice.exe"
        yield Path(r"C:\Program Files\LibreOffice\program\soffice.exe")
        yield Path(r"C:\Program Files (x86)\LibreOffice\program\soffice.exe")
    elif system == "darwin":
        yield Path("/Applications/LibreOffice.app/Contents/MacOS/soffice")
        yield Path.home() / "Applications/LibreOffice.app/Contents/MacOS/soffice"
    else:  # Linux and others: rely on PATH.
        return


def get_executable():
    found = (shutil.which("libreoffice") or shutil.which("soffice")
             or shutil.which("soffice.exe"))
    if found:
        return found
    for candidate in _candidate_executables():
        if candidate.is_file():
            return str(candidate)
    print("Error: LibreOffice executable not found.")
    print("Install LibreOffice, or put soffice/libreoffice on PATH "
          f"(checked: PATH, standard {platform.system()} locations).")
    sys.exit(1)


def test_output_path(name):
    TEST_DIR.mkdir(parents=True, exist_ok=True)
    return str(TEST_DIR / name)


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
    try:
        screen_width, screen_height = pyautogui.size()
    except Exception as exc:  # headless / no DISPLAY
        proc.terminate()
        print(f"Error: no graphical display available ({exc}). "
              "Run this on a desktop session.")
        sys.exit(1)
    pyautogui.click(screen_width // 2, screen_height // 2)
    time.sleep(1)
    return proc


def save_and_close(output_file, proc):
    import pyautogui

    print(f"Saving to {output_file}...")
    if Path(output_file).exists():
        Path(output_file).unlink()
    pyautogui.hotkey(PRIMARY_KEY, "s")
    time.sleep(2)
    pyautogui.write(output_file, interval=0.1)
    time.sleep(1)
    pyautogui.press("enter")
    time.sleep(3)
    pyautogui.press("enter")  # confirm overwrite, if asked
    time.sleep(1)
    print("Closing LibreOffice...")
    pyautogui.hotkey(PRIMARY_KEY, "q")
    time.sleep(2)
    if proc.poll() is None:
        proc.terminate()
    if not Path(output_file).exists():
        print(f"FAILED: Output file {output_file} was not created.")
        sys.exit(1)
    print(f"File {output_file} created successfully.")
