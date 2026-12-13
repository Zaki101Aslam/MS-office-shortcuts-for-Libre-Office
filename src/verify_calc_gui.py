"""GUI verification for Calc shortcuts (drives a real LibreOffice)."""
import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_utils import (PRIMARY_KEY, launch_app, save_and_close,  # noqa: E402
                        test_output_path)

import pyautogui
from odf import table, teletype
from odf.opendocument import load


def _sheet_data(doc):
    content_map = {}
    for sheet in doc.getElementsByType(table.Table):
        rows = []
        for row in sheet.getElementsByType(table.TableRow):
            row_data = []
            for cell in row.getElementsByType(table.TableCell):
                repeat = int(cell.getAttribute("numbercolumnsrepeated") or 1)
                text_content = teletype.extractText(cell).strip()
                row_data.extend([text_content] * repeat)
            rows.append(row_data)
        content_map[sheet.getAttribute("name")] = rows
    return content_map


def _cell(data, row, col):
    if row < len(data) and col < len(data[row]):
        return data[row][col]
    return None


def verify_calc_gui():
    print("Starting Calc GUI Verification...")
    proc = launch_app("calc")

    print("Test: Data Entry & Arrows")
    pyautogui.write("ValA1", interval=0.1)
    pyautogui.press("right")
    time.sleep(0.5)
    pyautogui.write("ValB1", interval=0.1)
    pyautogui.press("enter")  # usually moves down to B2
    time.sleep(0.5)

    print("Test: Home Key")
    pyautogui.press("home")  # should go to A2
    time.sleep(0.5)
    pyautogui.write("ValA2", interval=0.1)
    pyautogui.press("right")  # B2
    time.sleep(0.5)

    print("Test: Fill Down (primary+D)")
    pyautogui.write("FillSource", interval=0.1)
    pyautogui.press("enter")  # B3
    time.sleep(0.5)
    pyautogui.press("up")  # back to B2
    time.sleep(0.5)
    pyautogui.hotkey("shift", "down")  # select B2:B3
    time.sleep(0.5)
    pyautogui.hotkey(PRIMARY_KEY, "d")
    time.sleep(0.5)

    print("Test: New Sheet (Shift+F11)")
    pyautogui.hotkey("shift", "f11")
    time.sleep(1)
    pyautogui.press("enter")  # confirm any insert-sheet dialog
    time.sleep(1)
    pyautogui.write("Sheet2Data", interval=0.1)
    pyautogui.press("enter")

    output_file = test_output_path("test_calc.ods")
    save_and_close(output_file, proc)

    print("Verifying content...")
    doc = load(output_file)
    content_map = _sheet_data(doc)

    if len(content_map) < 2:
        print(f"FAILURE: Expected at least 2 sheets, got {len(content_map)}")
        sys.exit(1)

    sheet2_found = any(
        _cell(data, 0, 0) == "Sheet2Data" for data in content_map.values())
    if not sheet2_found:
        print("FAILURE: 'Sheet2Data' not found (New Sheet shortcut failed?)")
        sys.exit(1)

    sheet1 = None
    for name, data in content_map.items():
        if _cell(data, 0, 0) == "ValA1":
            sheet1 = (name, data)
            break
    if sheet1 is None:
        print("FAILURE: Sheet1 data (A1='ValA1') not found.")
        sys.exit(1)
    name, data = sheet1
    print(f"Found Sheet1 data in {name}")

    checks = [
        (_cell(data, 0, 1), "ValB1", "B1"),
        (_cell(data, 1, 0), "ValA2", "A2"),
        (_cell(data, 2, 1), "FillSource", "B3 (Fill Down)"),
    ]
    for got, expected, label in checks:
        if got != expected:
            print(f"FAILURE: {label} mismatch. Expected {expected!r}, got {got!r}")
            sys.exit(1)

    print("SUCCESS: Calc Verification Passed.")


if __name__ == "__main__":
    verify_calc_gui()
