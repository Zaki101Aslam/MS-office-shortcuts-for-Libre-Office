"""Shared helpers for the GUI verification scripts.

These scripts drive a real LibreOffice instance with pyautogui, so they
need a graphical desktop session (they will not work headless/SSH), the
LibreOffice binary discoverable (PATH or the standard install location
for the OS), and:
    pip install -r requirements.txt

Each run uses an **isolated user profile** with the shipped .cfg installed
into it, so the scripts actually exercise our bindings (not LibreOffice
defaults, and not whatever the user happened to load) and never touch the
real profile. On macOS, pyautogui additionally needs the terminal/your
editor to have Accessibility permission (System Settings > Privacy &
Security > Accessibility).
"""
import os
import platform
import shutil
import subprocess
import sys
import time
import zipfile
from pathlib import Path
from urllib.parse import quote

# Sibling imports (from test_utils import ...) must work from any cwd.
sys.path.insert(0, str(Path(__file__).resolve().parent))

REPO_ROOT = Path(__file__).resolve().parent.parent
TEST_DIR = REPO_ROOT / "test-output"

# pyautogui key name for LibreOffice's mod1 ("primary" shortcut key):
# Ctrl on Windows/Linux; on macOS mod1 is Cmd.
PRIMARY_KEY = "command" if sys.platform == "darwin" else "ctrl"

# app -> (LibreOffice module identifier, shipped .cfg in dist/)
APP_CONFIGS = {
    "writer": ("com.sun.star.text.TextDocument",
               "Word_Shortcuts_for_Writer.cfg"),
    "calc": ("com.sun.star.sheet.SpreadsheetDocument",
             "Excel_Shortcuts_for_Calc.cfg"),
    "impress": ("com.sun.star.presentation.PresentationDocument",
                "PowerPoint_Shortcuts_for_Impress.cfg"),
}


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
    if sys.platform == "win32":
        for env in ("ProgramFiles", "ProgramFiles(x86)"):
            base = os.environ.get(env, "")
            if base:
                yield Path(base) / "LibreOffice" / "program" / "soffice.exe"
        yield Path(r"C:\Program Files\LibreOffice\program\soffice.exe")
        yield Path(r"C:\Program Files (x86)\LibreOffice\program\soffice.exe")
    elif sys.platform == "darwin":
        yield Path("/Applications/LibreOffice.app/Contents/MacOS/soffice")
        yield Path.home() / "Applications/LibreOffice.app/Contents/MacOS/soffice"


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


def _profile_url(profile_dir):
    """file:// URL for -env:UserInstallation (percent-encode spaces etc.)."""
    abs_path = str(Path(profile_dir).resolve())
    if sys.platform == "win32":
        abs_path = "/" + abs_path.replace("\\", "/")
    return "file://" + quote(abs_path, safe="/:")


def _install_cfg_into_profile(profile_dir, app_type):
    """Install the shipped accelerator config for app_type into the
    isolated profile at user/config/<module>/accelerator/current.xml
    (the preset handler's modules/<ModuleIdentifier>/ + accelerator/
    current path). LibreOffice merges missing defaults from its share
    layer on load, exactly as after a Tools>Customize>Load import."""
    module, cfg_name = APP_CONFIGS[app_type]
    cfg_path = REPO_ROOT / "dist" / cfg_name
    if not cfg_path.is_file():
        print(f"Error: {cfg_path} not found. Run "
              "python src/generate_config.py first.")
        sys.exit(1)
    target_dir = (Path(profile_dir) / "user" / "config" / module
                  / "accelerator")
    target_dir.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(cfg_path) as zf:
        xml_bytes = zf.read("Configurations2/accelerator/current.xml")
    (target_dir / "current.xml").write_bytes(xml_bytes)
    print(f"Installed {cfg_name} into isolated profile "
          f"({module}/accelerator/current.xml)")


def isolated_profile(app_type):
    """Return (profile_dir Path, env-arg) with the shipped cfg installed."""
    profile_dir = TEST_DIR / f"profile-{app_type}"
    if profile_dir.exists():
        shutil.rmtree(profile_dir)
    (profile_dir / "user").mkdir(parents=True)
    _install_cfg_into_profile(profile_dir, app_type)
    return profile_dir, f"-env:UserInstallation={_profile_url(profile_dir)}"


def launch_app(app_type):
    """app_type: 'writer', 'calc', or 'impress'. Returns the Popen handle.

    Launches against an isolated profile with the shipped .cfg installed.
    """
    check_deps()
    import pyautogui

    print(f"\nLaunching LibreOffice {app_type.capitalize()}...")
    executable = get_executable()
    _, env_arg = isolated_profile(app_type)
    proc = subprocess.Popen(
        [executable, env_arg, f"--{app_type}", "--nologo", "--nodefault"])
    _wait_for_window(pyautogui, proc)
    return proc


def _wait_for_window(pyautogui, proc, timeout=60):
    """Poll until LibreOffice responds (first run in a fresh profile can
    be slow), instead of sleeping a fixed 10s and hoping."""
    try:
        size = pyautogui.size()
    except Exception as exc:  # headless / no DISPLAY
        proc.terminate()
        print(f"Error: no graphical display available ({exc}). "
              "Run this on a desktop session.")
        sys.exit(1)
    deadline = time.time() + timeout
    while time.time() < deadline:
        if proc.poll() is not None:
            print("Error: LibreOffice exited during startup "
                  f"(code {proc.returncode}).")
            sys.exit(1)
        time.sleep(1)
        # A responding window manager/screen is our readiness signal;
        # pyautogui.size() succeeding plus a click that doesn't raise
        # means the desktop is usable.
        try:
            pyautogui.click(size.width // 2, size.height // 2)
            time.sleep(1)
            return
        except Exception:  # noqa: BLE001 - retry until timeout
            continue
    proc.terminate()
    print(f"Error: LibreOffice did not become ready within {timeout}s.")
    sys.exit(1)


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
