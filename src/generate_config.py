"""Generate LibreOffice .cfg accelerator packages from JSON mappings.

Each .cfg is a zip holding Configurations2/accelerator/current.xml plus a
META-INF/manifest.xml (the same shape LibreOffice writes for its own UI
configuration packages). The zip has no mimetype entry: the configuration
loader keys off the manifest, and LibreOffice's own exports have none.

The package is byte-for-byte identical no matter which OS builds it:
LF-only XML, explicit ZIP entry names with forward slashes, and fixed
timestamps/metadata. Run it the same way on Windows, macOS, and Linux:
    python src/generate_config.py
    py -3 src/generate_config.py        # Windows Python launcher
"""
import argparse
import json
import sys
import zipfile
from pathlib import Path
import xml.sax.saxutils
import xml.etree.ElementTree as ET

# --- Key tables -------------------------------------------------------------
# Base-key codes are the css::awt::Key names from vcl keycodes.hxx. Punctuation
# glyphs map to the *unshifted* physical key; the generator adds the shift
# modifier automatically for glyphs that require Shift on a US layout, so
# e.g. "Ctrl+Shift+." and "Ctrl+Shift+>" both yield KEY_POINT + shift.
BASE_KEY_MAP = {
    "SPACE": "KEY_SPACE",
    "ENTER": "KEY_RETURN",
    "RETURN": "KEY_RETURN",
    "ESCAPE": "KEY_ESCAPE",
    "BACKSPACE": "KEY_BACKSPACE",
    "DELETE": "KEY_DELETE",
    "UP": "KEY_UP",
    "DOWN": "KEY_DOWN",
    "LEFT": "KEY_LEFT",
    "RIGHT": "KEY_RIGHT",
    "HOME": "KEY_HOME",
    "END": "KEY_END",
    "PAGEUP": "KEY_PAGEUP",
    "PAGEDOWN": "KEY_PAGEDOWN",
    "TAB": "KEY_TAB",
    "INSERT": "KEY_INSERT",
    # Numpad operators
    "ADD": "KEY_ADD",
    "SUBTRACT": "KEY_SUBTRACT",
    "MULTIPLY": "KEY_MULTIPLY",
    "DIVIDE": "KEY_DIVIDE",
    "DECIMAL": "KEY_DECIMAL",
    # Punctuation names (unshifted physical keys)
    "EQUAL": "KEY_EQUAL",
    "POINT": "KEY_POINT",
    "COMMA": "KEY_COMMA",
    "SEMICOLON": "KEY_SEMICOLON",
    "COLON": "KEY_COLON",
    "BRACKETLEFT": "KEY_BRACKETLEFT",
    "BRACKETRIGHT": "KEY_BRACKETRIGHT",
    "BACKSLASH": "KEY_BACKSLASH",
    "QUOTELEFT": "KEY_QUOTELEFT",
    "QUOTERIGHT": "KEY_QUOTERIGHT",
    "TILDE": "KEY_TILDE",
    "NUMBERSIGN": "KEY_NUMBERSIGN",
    "RIGHTCURLYBRACKET": "KEY_RIGHTCURLYBRACKET",
    "LESS": "KEY_LESS",        # German-layout unshifted < key
    "GREATER": "KEY_GREATER",  # German-layout shifted < key
    "OPEN": "KEY_OPEN",
    "CONTEXTMENU": "KEY_CONTEXTMENU",
    "CAPSLOCK": "KEY_CAPSLOCK",
    "NUMLOCK": "KEY_NUMLOCK",
    "SCROLLLOCK": "KEY_SCROLLLOCK",
}
for _char in "ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789":
    BASE_KEY_MAP[_char] = f"KEY_{_char}"
for _i in range(1, 27):
    BASE_KEY_MAP[f"F{_i}"] = f"KEY_F{_i}"

# Single glyph -> (base key name, needs_shift). US layout:
#   shifted: ! @ # $ % ^ & * ( ) _ + { } | : " < > ? ~
#   unshifted: - = [ ] \ ; ' , . / `
# "<" / ">" are NOT here: on German layouts they are their own physical keys
# (KEY_LESS / KEY_GREATER, both valid codes); on US layouts they are
# Shift+,/Shift+., which the verifier warns about. "LESS"/"GREATER" names
# resolve in BASE_KEY_MAP, and GREATER folds to LESS + shift.
_GLYPHS = {
    "-": ("SUBTRACT", False), "_": ("SUBTRACT", True),        # minus key
    "=": ("EQUAL", False), "+": ("EQUAL", True),              # equals key
    "[": ("BRACKETLEFT", False), "{": ("BRACKETLEFT", True),
    "]": ("BRACKETRIGHT", False), "}": ("BRACKETRIGHT", True),
    "\\": ("BACKSLASH", False), "|": ("BACKSLASH", True),
    ";": ("SEMICOLON", False), ":": ("SEMICOLON", True),
    "'": ("QUOTERIGHT", False), '"': ("QUOTERIGHT", True),
    ",": ("COMMA", False), "<": ("COMMA", True),
    ".": ("POINT", False), ">": ("POINT", True),
    "/": ("DIVIDE", False), "?": ("DIVIDE", True),
    "`": ("QUOTELEFT", False), "~": ("TILDE", True),
    "!": ("1", True), "@": ("2", True), "#": ("3", True), "$": ("4", True),
    "%": ("5", True), "^": ("6", True), "&": ("7", True), "*": ("8", True),
    "(": ("9", True), ")": ("0", True),
}

# Every KEY_* identifier the accelerator loader accepts (keymapping.cxx +
# keycodes.hxx). Used to reject unknown keys instead of emitting dead XML.
VALID_KEY_CODES = {
    "KEY_0", "KEY_1", "KEY_2", "KEY_3", "KEY_4", "KEY_5", "KEY_6", "KEY_7",
    "KEY_8", "KEY_9",
    "KEY_A", "KEY_B", "KEY_C", "KEY_D", "KEY_E", "KEY_F", "KEY_G", "KEY_H",
    "KEY_I", "KEY_J", "KEY_K", "KEY_L", "KEY_M", "KEY_N", "KEY_O", "KEY_P",
    "KEY_Q", "KEY_R", "KEY_S", "KEY_T", "KEY_U", "KEY_V", "KEY_W", "KEY_X",
    "KEY_Y", "KEY_Z",
    "KEY_ADD", "KEY_BACKSPACE", "KEY_BRACKETLEFT", "KEY_BRACKETRIGHT",
    "KEY_CAPSLOCK", "KEY_COLON", "KEY_COMMA", "KEY_CONTEXTMENU", "KEY_COPY",
    "KEY_CUT", "KEY_DECIMAL", "KEY_DELETE", "KEY_DIVIDE", "KEY_DOWN",
    "KEY_END", "KEY_EQUAL", "KEY_ESCAPE", "KEY_FIND", "KEY_FRONT",
    "KEY_GREATER", "KEY_HANGUL_HANJA", "KEY_HELP", "KEY_HOME", "KEY_INSERT",
    "KEY_LEFT", "KEY_LESS", "KEY_MENU", "KEY_MULTIPLY", "KEY_NUMBERSIGN",
    "KEY_NUMLOCK", "KEY_OPEN", "KEY_PAGEDOWN", "KEY_PAGEUP", "KEY_PASTE",
    "KEY_POINT", "KEY_PROPERTIES", "KEY_QUOTELEFT", "KEY_QUOTERIGHT",
    "KEY_REPEAT", "KEY_RETURN", "KEY_RIGHT", "KEY_RIGHTCURLYBRACKET",
    "KEY_SCROLLLOCK", "KEY_SEMICOLON", "KEY_SPACE", "KEY_SUBTRACT", "KEY_TAB",
    "KEY_TILDE", "KEY_UNDO", "KEY_UP",
} | {f"KEY_F{i}" for i in range(1, 27)}

# System shortcuts that must never be rebound.
BLOCKED_SHORTCUTS = {
    "ALT+F4", "CTRL+ALT+DELETE", "CTRL+SHIFT+ESC", "ALT+TAB", "ALT+SPACE",
    "CTRL+ESC",
}

MODIFIER_ALIASES = {
    "CTRL": "mod1", "CONTROL": "mod1",
    "ALT": "mod2",
    "SHIFT": "shift",
    "META": "mod3", "WIN": "mod3", "CMD": "mod3", "COMMAND": "mod3", "SUPER": "mod3",
}

# Which app a mappings/<stem>.json and defaults/<stem>.json belong to.
# Path objects (not "a/b" strings) so separators are correct on Windows too.
APPS = {
    "writer": (Path("mappings") / "writer.json",
               Path("defaults") / "writer.json",
               Path("dist") / "Word_Shortcuts_for_Writer.cfg"),
    "calc": (Path("mappings") / "calc.json",
             Path("defaults") / "calc.json",
             Path("dist") / "Excel_Shortcuts_for_Calc.cfg"),
    "impress": (Path("mappings") / "impress.json",
                Path("defaults") / "impress.json",
                Path("dist") / "PowerPoint_Shortcuts_for_Impress.cfg"),
}

# Repo root = parent of src/ (so scripts work from any cwd, on any OS).
REPO_ROOT = Path(__file__).resolve().parent.parent


def repo_path(*parts):
    return REPO_ROOT.joinpath(*parts)


_KEY_ALIASES = {
    "ESC": "ESCAPE", "ENTER": "RETURN", "RET": "RETURN",
    "DEL": "DELETE", "BKSP": "BACKSPACE", "BS": "BACKSPACE",
    "PGUP": "PAGEUP", "PGDN": "PAGEDOWN",
    "PLUS": "+", "MINUS": "-", "EQUALS": "=",
}


def normalize_key_name(name):
    """Uppercase and resolve common aliases (does not handle glyphs)."""
    key = name.strip().upper().replace(" ", "")
    return _KEY_ALIASES.get(key, key)


def parse_shortcut(shortcut_str):
    """Parse 'Ctrl+Shift+;' into (KEY_CODE, {shift, mod1, mod2, mod3}).

    Handles the awkward cases: 'Ctrl++' (literal + key), shifted glyphs
    ('Ctrl+Shift+.' == 'Ctrl+>'), and the empty token split('+') produces.
    Returns (None, modifiers) for unparsable input; never guesses a code.
    """
    modifiers = {"shift": False, "mod1": False, "mod2": False, "mod3": False}
    text = shortcut_str.strip()
    if not text:
        return None, modifiers

    # Split on '+', but a repeated '+' means the literal + key.
    # "Ctrl++".split("+") -> ["Ctrl", "", ""]: an empty token followed by
    # another empty token is a "+" key. A lone trailing empty ("Ctrl+")
    # is a typo, not a key.
    raw_parts = text.split("+")
    tokens = []
    for i, part in enumerate(raw_parts):
        if part == "" and i + 1 < len(raw_parts) and raw_parts[i + 1] == "":
            tokens.append("+")
            continue
        if part == "" and i == len(raw_parts) - 1 and len(tokens) == 0:
            tokens.append("+")  # the whole shortcut is "+"
            continue
        if part == "":
            continue
        tokens.append(part)

    keys = []
    for token in tokens:
        name = normalize_key_name(token)
        if len(token) == 1 and token.isalpha():
            name = token.upper()  # never alias a one-letter key
        if name in MODIFIER_ALIASES:
            modifiers[MODIFIER_ALIASES[name]] = True
        else:
            keys.append(token)

    if len(keys) != 1:
        # No key ("Ctrl+") or two keys ("Ctrl+A+B"): refuse rather than
        # silently keeping the last one.
        return None, modifiers
    return resolve_key(keys[0], modifiers)


def resolve_key(token, modifiers):
    """Resolve one key token to a KEY_* code, applying the implied shift."""
    token = token.strip()
    if token in _GLYPHS:
        name, needs_shift = _GLYPHS[token]
        if needs_shift:
            modifiers["shift"] = True
        code = BASE_KEY_MAP.get(name, f"KEY_{name}")
        return (code if code in VALID_KEY_CODES else None), modifiers

    name = normalize_key_name(token)
    if name in BASE_KEY_MAP:
        code = BASE_KEY_MAP[name]
        # The shifted variant of the < > key folds onto the base key + shift.
        if name == "GREATER":
            modifiers["shift"] = True
            code = "KEY_LESS"
        return (code if code in VALID_KEY_CODES else None), modifiers

    # Unknown named key: emit KEY_<NAME> only if it is a real code.
    code = f"KEY_{name}"
    return (code if code in VALID_KEY_CODES else None), modifiers


def _escape(value):
    return xml.sax.saxutils.escape(value, {'"': "&quot;"})


def shortcut_signature(shortcut_str):
    """(code, shift, mod1, mod2, mod3) for a shortcut, or None."""
    code, modifiers = parse_shortcut(shortcut_str)
    if not code:
        return None
    return (code, modifiers["shift"], modifiers["mod1"],
            modifiers["mod2"], modifiers["mod3"])


def create_xml(mappings, strict=False):
    # "\n".join below keeps LF endings even on Windows (no text-mode open).
    lines = [
        '<?xml version="1.0" encoding="UTF-8"?>',
        '<!DOCTYPE accel:acceleratorlist PUBLIC "-//OpenOffice.org//DTD OfficeDocument 1.0//EN" "accelerator.dtd">',
        '<accel:acceleratorlist xmlns:accel="http://openoffice.org/2001/accel" xmlns:xlink="http://www.w3.org/1999/xlink">',
    ]
    problems = []

    def _report(message):
        print(message, file=sys.stderr)
        problems.append(message)

    seen = set()
    for mapping in mappings:
        shortcut = mapping["ms_shortcut"]
        command = mapping["uno_command"]
        norm = shortcut.upper().replace(" ", "")
        if norm in BLOCKED_SHORTCUTS:
            _report(f"Skipping blocked system shortcut: {shortcut}")
            continue
        code, modifiers = parse_shortcut(shortcut)
        if not code:
            _report(f"Warning: Could not parse key for {shortcut}")
            continue
        signature = (code, modifiers["shift"], modifiers["mod1"],
                     modifiers["mod2"], modifiers["mod3"])
        if signature in seen:
            _report(f"Skipping duplicate shortcut {shortcut} -> {command}")
            continue
        seen.add(signature)
        attrs = [f'accel:code="{_escape(code)}"',
                 f'xlink:href="{_escape(command)}"']
        for mod in ("shift", "mod1", "mod2", "mod3"):
            if modifiers[mod]:
                attrs.append(f'accel:{mod}="true"')
        lines.append(f' <accel:item {" ".join(attrs)}/>')
    lines.append('</accel:acceleratorlist>')
    if strict and problems:
        raise ValueError(f"{len(problems)} problem(s) in mappings:\n"
                         + "\n".join(problems))
    return "\n".join(lines)


def create_manifest():
    return """<?xml version="1.0" encoding="UTF-8"?>
<manifest:manifest xmlns:manifest="http://openoffice.org/2001/manifest">
 <manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.sun.xml.ui.configuration"/>
 <manifest:file-entry manifest:full-path="Configurations2/" manifest:media-type="application/vnd.sun.xml.ui.configuration"/>
 <manifest:file-entry manifest:full-path="Configurations2/accelerator/current.xml" manifest:media-type=""/>
</manifest:manifest>"""


def load_mappings(path):
    # utf-8-sig tolerates a BOM some Windows editors add; newline=None is
    # fine for reading (universal newlines), writes pin LF explicitly.
    with open(path, encoding="utf-8-sig") as fh:
        data = json.load(fh)
    if not isinstance(data, list):
        raise ValueError(f"{path}: expected a JSON list of mappings")
    for i, row in enumerate(data):
        if not isinstance(row, dict):
            raise ValueError(f"{path} row {i + 1}: expected an object")
        for field in ("command_name", "uno_command", "ms_shortcut"):
            value = row.get(field)
            if not isinstance(value, str) or not value.strip():
                raise ValueError(
                    f"{path} row {i + 1}: missing or empty {field!r}")
    return data


def save_mappings(path, mappings):
    """Write one mapping per line (the repo format) with LF endings."""
    lines = ["["]
    for i, row in enumerate(mappings):
        comma = "," if i < len(mappings) - 1 else ""
        lines.append("    " + json.dumps(row, ensure_ascii=False) + comma)
    lines.append("]")
    Path(path).write_text("\n".join(lines) + "\n", encoding="utf-8",
                          newline="\n")


def merge_mappings(custom, defaults):
    """Defaults first, then customs; a custom replaces a default bound to
    the same *key* (parsed code+modifiers, so 'Ctrl+Shift+.' overrides a
    default written 'Ctrl+>'). Unparsable rows never match anything.
    Order is stable for reproducible output."""
    custom_by_sig = {}
    for m in custom:
        sig = shortcut_signature(m["ms_shortcut"])
        if sig is not None:
            custom_by_sig[sig] = m
    merged = []
    for default in defaults or []:
        sig = shortcut_signature(default["ms_shortcut"])
        if sig is not None and sig in custom_by_sig:
            print(f"Overriding default {default['ms_shortcut']} with custom "
                  f"{custom_by_sig[sig]['ms_shortcut']}", file=sys.stderr)
            continue
        merged.append(default)
    merged.extend(custom)
    return merged


def generate_package(json_path, output_path, defaults_path=None,
                     strict=False):
    json_path = Path(json_path)
    output_path = Path(output_path)
    defaults_path = Path(defaults_path) if defaults_path else None
    print(f"Reading {json_path}...")
    custom = load_mappings(json_path)
    defaults = None
    if defaults_path:
        if defaults_path.exists():
            print(f"Reading defaults from {defaults_path}...")
            defaults = load_mappings(defaults_path)
        else:
            print(f"Warning: defaults file not found: {defaults_path}",
                  file=sys.stderr)
    final = merge_mappings(custom, defaults)
    xml_content = create_xml(final, strict=strict)
    # Fail fast on malformed XML instead of shipping a broken .cfg.
    ET.fromstring(xml_content)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    _write_package_zip(output_path, [
        ("Configurations2/accelerator/current.xml", xml_content),
        ("META-INF/manifest.xml", create_manifest()),
    ])
    print(f"Generated {output_path}")


def _write_package_zip(output_path, entries):
    """Write a deterministic zip: fixed timestamps, store-only entries
    (no compression variance across zlib builds), create_system=0 and
    external_attr=0 so bytes are identical on Windows/macOS/Linux.
    Entry names use "/" per the ZIP spec regardless of host separator."""
    import struct
    import zlib

    dos_time = 0
    dos_date = (1980 - 1980) << 9 | 1 << 5 | 1  # 1980-01-01
    central = []
    with open(output_path, "wb") as fh:
        for name, text in entries:
            data = text.encode("utf-8")
            name_bytes = name.encode("utf-8")
            crc = zlib.crc32(data) & 0xFFFFFFFF
            offset = fh.tell()
            fh.write(struct.pack(
                "<IHHHHHIIIHH",
                0x04034B50, 20, 0x0800, 0, dos_time, dos_date,
                crc, len(data), len(data), len(name_bytes), 0))
            fh.write(name_bytes)
            fh.write(data)
            central.append((name_bytes, crc, len(data), offset))
        cd_start = fh.tell()
        for name_bytes, crc, size, offset in central:
            fh.write(struct.pack(
                "<IHHHHHHIIIHHHHHII",
                0x02014B50, 20, 20, 0x0800, 0, dos_time, dos_date,
                crc, size, size, len(name_bytes), 0, 0, 0, 0, 0, offset))
            fh.write(name_bytes)
        cd_size = fh.tell() - cd_start
        fh.write(struct.pack(
            "<IHHHHIIH",
            0x06054B50, 0, 0, len(central), len(central),
            cd_size, cd_start, 0))


def build_all(strict=False):
    for stem, (mapping_rel, defaults_rel, out_rel) in APPS.items():
        mapping_path = repo_path(mapping_rel)
        if not mapping_path.exists():
            message = f"Warning: missing {mapping_path}, skipping {stem}"
            if strict:
                raise ValueError(message)
            print(message, file=sys.stderr)
            continue
        generate_package(mapping_path, repo_path(out_rel),
                         repo_path(defaults_rel), strict=strict)


def interactive_mode(strict=False):
    print("Interactive Mode")
    print("----------------")
    files = {stem: (repo_path(m), repo_path(d), repo_path(o))
             for stem, (m, d, o) in APPS.items()}

    names = list(files)
    print("Select application:")
    for i, name in enumerate(names, 1):
        print(f"{i}. {name.capitalize()}")

    choice = input("Choice: ").strip()
    if not choice.isdigit() or not (1 <= int(choice) <= len(names)):
        print("Invalid choice.")
        return
    stem = names[int(choice) - 1]
    filepath, def_path, out_path = files[stem]
    app_name = stem.capitalize()

    if not Path(filepath).exists():
        print(f"Mapping file {filepath} not found.")
        return

    mappings = load_mappings(filepath)

    while True:
        print(f"\nCurrent Mappings for {app_name}:")
        for idx, m in enumerate(mappings):
            print(f"{idx + 1}. {m['command_name']} -> {m['ms_shortcut']} "
                  f"({m['uno_command']})")
        print("\nOptions: (E)dit, (A)dd, (S)ave & Exit, (Q)uit")
        opt = input("Option: ").strip().upper()

        if opt == "Q":
            break
        elif opt == "S":
            save_mappings(filepath, mappings)
            print("Saved mappings.")
            gen = input("Generate .cfg file now? (Y/n): ").strip().upper()
            if gen != "N":
                generate_package(filepath, out_path, def_path,
                                 strict=strict)
            break
        elif opt == "E":
            raw = input("Enter number to edit: ").strip()
            if not raw.isdigit():
                print("Invalid number.")
                continue
            idx = int(raw) - 1
            if 0 <= idx < len(mappings):
                item = mappings[idx]
                print(f"Editing {item['command_name']}")
                new_shortcut = input(
                    f"New Shortcut (current: {item['ms_shortcut']}): "
                ).strip()
                if new_shortcut:
                    item["ms_shortcut"] = new_shortcut
            else:
                print("Invalid index.")
        elif opt == "A":
            name = input("Command Name: ").strip()
            uno = input("UNO Command (e.g. .uno:Save): ").strip()
            sc = input("Shortcut (e.g. Ctrl+S): ").strip()
            if name and uno and sc:
                mappings.append({"command_name": name, "uno_command": uno,
                                 "ms_shortcut": sc})
            else:
                print("All fields are required; nothing added.")


def _default_pair_for(map_path):
    """mappings/<stem>.json -> (defaults/<stem>.json, dist/<App>.cfg)."""
    stem = Path(map_path).stem
    if stem in APPS:
        _, defaults_rel, out_rel = APPS[stem]
        return repo_path(defaults_rel), repo_path(out_rel)
    return None, None


if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="Generate LibreOffice shortcut .cfg packages")
    parser.add_argument("--map", help="Path to a JSON mapping file")
    parser.add_argument("--out", help="Output .cfg path")
    parser.add_argument("--defaults",
                        help="Defaults JSON (auto-paired from --map)")
    parser.add_argument("--interactive", action="store_true",
                        help="Run in interactive mode")
    parser.add_argument("--app", choices=sorted(APPS),
                        help="Build just one app (writer/calc/impress)")
    parser.add_argument("--strict", action="store_true",
                        help="Fail instead of skipping unparsable, blocked, "
                             "or duplicate shortcuts")
    args = parser.parse_args()

    try:
        if args.interactive:
            interactive_mode(strict=args.strict)
        elif args.map:
            defaults_path = args.defaults
            out_path = args.out
            if defaults_path is None or out_path is None:
                paired_defaults, paired_out = _default_pair_for(args.map)
                defaults_path = defaults_path or paired_defaults
                out_path = out_path or paired_out
            if not out_path:
                parser.error("--out is required when --map is not one of "
                             "writer.json, calc.json, impress.json")
            generate_package(args.map, out_path, defaults_path,
                             strict=args.strict)
        elif args.app:
            mapping_rel, defaults_rel, out_rel = APPS[args.app]
            generate_package(repo_path(mapping_rel), repo_path(out_rel),
                             repo_path(defaults_rel), strict=args.strict)
        else:
            build_all(strict=args.strict)
    except (OSError, ValueError, KeyError) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        sys.exit(1)
