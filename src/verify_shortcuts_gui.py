"""Comprehensive GUI verification for Writer shortcuts.

Drives a real LibreOffice Writer instance with pyautogui and verifies the
resulting document. See test_utils.py for prerequisites.
"""
import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_utils import (PRIMARY_KEY, check_deps, get_executable,  # noqa: E402
                        test_output_path)

import subprocess


def verify_shortcuts_gui():
    check_deps()
    import pyautogui
    from odf import teletype, text
    from odf.opendocument import load

    print("Starting Comprehensive GUI Verification for LibreOffice Shortcuts...")
    print("WARNING: This script will take control of your mouse and keyboard.")
    print("Please do not touch anything until it finishes.")

    print("\nLaunching LibreOffice Writer...")
    executable = get_executable()
    proc = subprocess.Popen([executable, "--writer", "--nologo", "--nodefault"])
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

    def type_and_enter(text_to_type, wait=0.5):
        pyautogui.write(text_to_type, interval=0.1)
        time.sleep(wait)
        pyautogui.press("enter")
        time.sleep(0.5)

    # Test 1: Backspace — "StartTest" -4 + "Passed" => "StartPassed"
    print("Running Test 1: Backspace...")
    pyautogui.write("StartTest", interval=0.1)
    time.sleep(0.5)
    for _ in range(4):
        pyautogui.press("backspace")
        time.sleep(0.1)
    pyautogui.write("Passed", interval=0.1)
    pyautogui.press("enter")
    time.sleep(0.5)

    # Test 2: Enter — "Line1", Enter, "Line2"
    print("Running Test 2: Enter...")
    type_and_enter("Line1")
    type_and_enter("Line2")

    # Test 3: Delete — "DeleteThis", Home, Delete x6 => "This"
    print("Running Test 3: Delete...")
    pyautogui.write("DeleteThis", interval=0.1)
    time.sleep(0.5)
    pyautogui.press("home")
    time.sleep(0.5)
    for _ in range(6):
        pyautogui.press("delete")
        time.sleep(0.1)
    pyautogui.press("end")
    pyautogui.press("enter")
    time.sleep(0.5)

    # Test 4: Selection (primary+Shift+Left) replaces word => "Replaced"
    print("Running Test 4: Selection (primary+Shift+Left)...")
    pyautogui.write("SelectWord", interval=0.1)
    time.sleep(0.5)
    pyautogui.hotkey(PRIMARY_KEY, "shift", "left")
    time.sleep(0.5)
    pyautogui.write("Replaced", interval=0.1)
    time.sleep(0.5)
    pyautogui.press("enter")

    print("Saving test results...")
    output_file = test_output_path("test_result.odt")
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

    print("\nVerifying Document Content...")
    if not Path(output_file).exists():
        print(f"FAILED: Output file {output_file} was not created.")
        sys.exit(1)

    try:
        doc = load(output_file)
        paragraphs = []
        for p in doc.getElementsByType(text.P):
            content = teletype.extractText(p).strip()
            if content:
                paragraphs.append(content)
    except Exception as exc:  # noqa: BLE001 - report and fail
        print(f"Error analyzing document: {exc}")
        sys.exit(1)

    print(f"Read Paragraphs: {paragraphs}")
    expected = ["StartPassed", "Line1", "Line2", "This", "Replaced"]
    errors = []
    if len(paragraphs) != len(expected):
        errors.append(f"Paragraph count mismatch: Expected {len(expected)}, "
                      f"Got {len(paragraphs)} (expected {expected})")
    else:
        for i, (got, exp) in enumerate(zip(paragraphs, expected)):
            if got != exp:
                errors.append(f"Line {i + 1}: Expected '{exp}', Got '{got}'")

    if errors:
        print("FAILURE: Verification Failed!")
        for e in errors:
            print(f"  - {e}")
        sys.exit(1)
    print("SUCCESS: All key binding tests passed!")


if __name__ == "__main__":
    verify_shortcuts_gui()
