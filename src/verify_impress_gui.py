"""GUI verification for Impress shortcuts (drives a real LibreOffice)."""
import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_utils import (PRIMARY_KEY, launch_app, save_and_close,  # noqa: E402
                        test_output_path)

import pyautogui
from odf import draw, teletype
from odf.opendocument import load


def verify_impress_gui():
    print("Starting Impress GUI Verification...")
    proc = launch_app("impress")

    print("Test: New Slide (primary+M)")
    pyautogui.hotkey(PRIMARY_KEY, "m")  # usually starts with 1 slide
    time.sleep(1)

    print("Test: Duplicate Slide (primary+Shift+D)")
    pyautogui.hotkey(PRIMARY_KEY, "shift", "d")
    time.sleep(1)

    print("Test: Type Text on Slide 3")
    pyautogui.press("f2")  # edit text
    time.sleep(0.5)
    pyautogui.write("Slide3Text", interval=0.1)
    pyautogui.press("esc")

    output_file = test_output_path("test_impress.odp")
    save_and_close(output_file, proc)

    print("Verifying content...")
    doc = load(output_file)
    slides = doc.getElementsByType(draw.Page)
    print(f"Slide Count: {len(slides)}")

    if len(slides) < 3:
        print(f"FAILURE: Expected at least 3 slides, got {len(slides)}. "
              "(New Slide or Duplicate Slide failed)")
        sys.exit(1)

    slide_text = ""
    for frame in slides[-1].getElementsByType(draw.Frame):
        slide_text += teletype.extractText(frame).strip()
    print(f"Text on last slide: '{slide_text}'")

    if "Slide3Text" not in slide_text:
        print("FAILURE: Text 'Slide3Text' not found on last slide.")
        sys.exit(1)

    print("SUCCESS: Impress Verification Passed.")


if __name__ == "__main__":
    verify_impress_gui()
