"""Verify generated .cfg accelerator packages.

Checks (errors fail the run; warnings are printed but pass):
* valid zip containing Configurations2/accelerator/current.xml and
  META-INF/manifest.xml that parses as XML
* accelerator namespace present
* every item has accel:code + xlink:href, the code is a real KEY_* code
  (against LibreOffice's keymapping.cxx / keycodes.hxx tables), and the
  command starts with .uno:
* no keyboard shortcut is bound twice (exact code+modifiers tuple)
* warnings: commands with a literal space (should be %20), KEY_LESS /
  KEY_GREATER bindings (German-layout keys), and missing "critical"
  shortcuts (arrows/Home/End/Backspace/Delete/Tab/Enter/Esc, Ctrl+C/X/V/Z/Y/S/A)
  — critical ones are warnings, not errors, because a deliberate minimal
  config may omit them.

Exit code 0 = all packages valid, 1 = at least one error.
"""
import re
import sys
import zipfile
from pathlib import Path
import xml.etree.ElementTree as ET

sys.path.insert(0, str(Path(__file__).resolve().parent))
from generate_config import VALID_KEY_CODES, REPO_ROOT  # noqa: E402

ACCEL_NS = "http://openoffice.org/2001/accel"
XLINK_NS = "http://www.w3.org/1999/xlink"

CRITICAL_KEYS = {
    "KEY_BACKSPACE": "Backspace",
    "KEY_DELETE": "Delete",
    "KEY_RETURN": "Enter",
    "KEY_ESCAPE": "Escape",
    "KEY_TAB": "Tab",
    "KEY_UP": "Up Arrow",
    "KEY_DOWN": "Down Arrow",
    "KEY_LEFT": "Left Arrow",
    "KEY_RIGHT": "Right Arrow",
    "KEY_HOME": "Home",
    "KEY_END": "End",
    "KEY_PAGEUP": "Page Up",
    "KEY_PAGEDOWN": "Page Down",
}

CTRL_SHORTCUTS = {
    "KEY_C": "Ctrl+C (Copy)",
    "KEY_X": "Ctrl+X (Cut)",
    "KEY_V": "Ctrl+V (Paste)",
    "KEY_Z": "Ctrl+Z (Undo)",
    "KEY_Y": "Ctrl+Y (Redo)",
    "KEY_S": "Ctrl+S (Save)",
    "KEY_A": "Ctrl+A (Select All)",
}

_UNO_RE = re.compile(r"^\.uno:[A-Za-z][A-Za-z0-9_.]*(\?.*)?$")


def _items(root):
    return root.findall(f".//{{{ACCEL_NS}}}item")


def _signature(item):
    def flag(name):
        return item.get(f"{{{ACCEL_NS}}}{name}") == "true"
    return (
        item.get(f"{{{ACCEL_NS}}}code"),
        flag("shift"), flag("mod1"), flag("mod2"), flag("mod3"),
    )


def verify_cfg(cfg_path):
    """Return (errors, warnings) for one .cfg package."""
    errors, warnings = [], []
    print(f"Verifying {cfg_path}...")
    try:
        with zipfile.ZipFile(cfg_path) as zf:
            names = zf.namelist()
            if "Configurations2/accelerator/current.xml" not in names:
                errors.append("Missing Configurations2/accelerator/current.xml")
                return errors, warnings
            if "META-INF/manifest.xml" not in names:
                errors.append("Missing META-INF/manifest.xml")
            try:
                ET.fromstring(zf.read("META-INF/manifest.xml"))
            except (KeyError, ET.ParseError) as exc:
                errors.append(f"Manifest is not valid XML: {exc}")
            xml_bytes = zf.read("Configurations2/accelerator/current.xml")
    except zipfile.BadZipFile:
        return ["Invalid Zip File"], warnings
    except OSError as exc:
        return [f"Cannot read file: {exc}"], warnings

    try:
        root = ET.fromstring(xml_bytes)
    except ET.ParseError as exc:
        return [f"XML Parse Error: {exc}"], warnings

    if root.tag != f"{{{ACCEL_NS}}}acceleratorlist":
        warnings.append(f"Unexpected root element: {root.tag}")

    seen = {}
    for item in _items(root):
        code = item.get(f"{{{ACCEL_NS}}}code")
        command = item.get(f"{{{XLINK_NS}}}href")
        if not code:
            errors.append(f"Item missing accel:code: "
                          f"{ET.tostring(item, encoding='unicode').strip()}")
            continue
        if code not in VALID_KEY_CODES:
            errors.append(f"Invalid key code {code!r} (not a LibreOffice KEY_* code)")
        if not command:
            errors.append(f"Item {code} missing xlink:href command")
            continue
        if not _UNO_RE.match(command):
            errors.append(f"Invalid command format (must start with .uno:): {command}")
        elif " " in command:
            warnings.append(f"Command contains a literal space (use %20): {command}")
        if code in ("KEY_LESS", "KEY_GREATER"):
            warnings.append(
                f"{code} is a German-layout key; on US layouts < > are "
                f"Shift+, / Shift+. — bound to {command}")
        sig = _signature(item)
        if sig in seen:
            errors.append(
                f"Duplicate key assignment: {code} "
                f"(shift={sig[1]}, mod1={sig[2]}, mod2={sig[3]}, mod3={sig[4]}) "
                f"assigned to both {seen[sig]} and {command}")
        else:
            seen[sig] = command

    present = set(seen)
    for key_code, name in CRITICAL_KEYS.items():
        if (key_code, False, False, False, False) not in present:
            warnings.append(f"CRITICAL MISSING: {name} ({key_code}) is not bound!")
    for key_code, name in CTRL_SHORTCUTS.items():
        if (key_code, False, True, False, False) not in present:
            warnings.append(f"CRITICAL MISSING: {name} is not bound!")

    return errors, warnings


def main(argv=None):
    argv = list(sys.argv[1:] if argv is None else argv)
    cfg_files = argv or [str(p) for p in
                         sorted(REPO_ROOT.glob("dist/*.cfg"))]
    if not cfg_files:
        print("No .cfg files found. Run src/generate_config.py first, "
              "or pass paths: verify_config.py file.cfg [...]")
        return 1

    all_passed = True
    for cfg in cfg_files:
        errors, warnings = verify_cfg(cfg)
        for warn in warnings:
            print(f"  ! {warn}")
        if errors:
            all_passed = False
            print(f"FAILED: {cfg}")
            for err in errors:
                print(f"  - {err}")
        else:
            print(f"PASSED: {cfg}")
    if all_passed:
        print("\nAll configurations passed verification.")
        return 0
    print("\nVerification failed.")
    return 1


if __name__ == "__main__":
    sys.exit(main())
