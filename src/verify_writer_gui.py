"""GUI verification for Writer shortcuts (drives a real LibreOffice)."""
import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_utils import (PRIMARY_KEY, launch_app, save_and_close,  # noqa: E402
                        test_output_path)

import pyautogui
from odf import teletype, text
from odf.opendocument import load


def verify_writer_gui():
    print("Starting Writer GUI Verification...")
    proc = launch_app("writer")

    print("Test: Backspace")
    pyautogui.write("BackTest", interval=0.1)
    time.sleep(0.5)
    for _ in range(4):
        pyautogui.press("backspace")
        time.sleep(0.1)
    pyautogui.write("Pass", interval=0.1)
    pyautogui.press("enter")

    # Heading 1 in the shipped config is primary+Alt+1 (Office-style);
    # primary+1 alone is Single Spacing (SpacePara1) in mappings/writer.json,
    # so the old test passed on LibreOffice defaults, not on our .cfg.
    print("Test: Styles (primary+Alt+1 Heading 1)")
    pyautogui.write("HeadingText", interval=0.1)
    if PRIMARY_KEY == "command":
        # macOS: mod1=Cmd, mod2=Option — pyautogui spells it "alt".
        pyautogui.hotkey("command", "alt", "1")
    else:
        pyautogui.hotkey(PRIMARY_KEY, "alt", "1")
    pyautogui.press("enter")

    print("Test: Undo/Redo (primary+Z/Y)")
    pyautogui.write("Mistake", interval=0.1)
    time.sleep(0.5)
    pyautogui.hotkey(PRIMARY_KEY, "z")  # Undo "Mistake"
    time.sleep(0.5)
    pyautogui.write("Correct", interval=0.1)
    pyautogui.press("enter")

    print("Test: Selection (primary+Shift+Left) & Delete")
    pyautogui.write("DelWord", interval=0.1)
    time.sleep(0.5)
    pyautogui.hotkey(PRIMARY_KEY, "shift", "left")
    time.sleep(0.5)
    pyautogui.press("delete")
    time.sleep(0.5)
    pyautogui.write("Gone", interval=0.1)
    pyautogui.press("enter")

    print("Test: Bold (primary+B)")
    pyautogui.hotkey(PRIMARY_KEY, "b")
    pyautogui.write("BoldText", interval=0.1)
    pyautogui.hotkey(PRIMARY_KEY, "b")  # Toggle off
    pyautogui.press("enter")

    output_file = test_output_path("test_writer.odt")
    save_and_close(output_file, proc)

    print("Verifying content...")
    doc = load(output_file)
    all_text_content = []
    for p in doc.getElementsByType(text.P):
        t = teletype.extractText(p).strip()
        if t:
            all_text_content.append(t)
    for h in doc.getElementsByType(text.H):
        t = teletype.extractText(h).strip()
        if t:
            all_text_content.append(f"H: {t}")

    print(f"Collected Content: {all_text_content}")

    expected_items = {
        "BackPass": "Backspace Test",
        "H: HeadingText": "Heading Style Test",
        "Correct": "Undo/Redo Test",
        "Gone": "Selection/Delete Test",
        "BoldText": "Bold Test",
    }
    errors = []
    for exp, desc in expected_items.items():
        if exp not in all_text_content:
            errors.append(f"Missing expected content: '{exp}' ({desc})")

    if errors:
        print("FAILURE: Writer Verification Failed!")
        for err in errors:
            print(f"  - {err}")
        sys.exit(1)
    print("SUCCESS: Writer Verification Passed.")


if __name__ == "__main__":
    verify_writer_gui()
