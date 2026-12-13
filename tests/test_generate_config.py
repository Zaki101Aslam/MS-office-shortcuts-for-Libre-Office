"""Unit tests for the shortcut generator and verifier (stdlib only).

Run:  python3 -m unittest discover -s tests -v
      py -3 -m unittest discover -s tests -v   (Windows)
"""
import tempfile
import sys
import unittest
import zipfile
from pathlib import Path
import xml.etree.ElementTree as ET

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))

import generate_config as gen  # noqa: E402
import verify_config as ver  # noqa: E402


class ParseShortcutTests(unittest.TestCase):
    def assertParse(self, text, code, shift=False, mod1=False, mod2=False,
                    mod3=False):
        got_code, mods = gen.parse_shortcut(text)
        self.assertEqual(got_code, code, text)
        self.assertEqual(mods, {"shift": shift, "mod1": mod1,
                                "mod2": mod2, "mod3": mod3}, text)

    def test_plain_and_modified(self):
        self.assertParse("F5", "KEY_F5")
        self.assertParse("Ctrl+S", "KEY_S", mod1=True)
        self.assertParse("Shift+F5", "KEY_F5", shift=True)
        self.assertParse("Ctrl+Alt+V", "KEY_V", mod1=True, mod2=True)
        self.assertParse("Ctrl+Shift+Left", "KEY_LEFT", shift=True, mod1=True)
        self.assertParse("Enter", "KEY_RETURN")
        self.assertParse("Esc", "KEY_ESCAPE")
        self.assertParse("Ctrl+Home", "KEY_HOME", mod1=True)
        self.assertParse("PageDown", "KEY_PAGEDOWN")

    def test_literal_plus_key(self):
        # Ctrl++ is Ctrl+Shift+= on a US layout.
        self.assertParse("Ctrl++", "KEY_EQUAL", shift=True, mod1=True)
        self.assertParse("Ctrl+Shift++", "KEY_EQUAL", shift=True, mod1=True)

    def test_shifted_glyphs_fold_to_base_key(self):
        self.assertParse("Ctrl+Shift+;", "KEY_SEMICOLON", shift=True, mod1=True)
        self.assertParse("Ctrl+;", "KEY_SEMICOLON", mod1=True)
        self.assertParse("Ctrl+Shift+:", "KEY_SEMICOLON", shift=True, mod1=True)
        self.assertParse("Ctrl+Shift+.", "KEY_POINT", shift=True, mod1=True)
        self.assertParse("Ctrl+Shift+>", "KEY_POINT", shift=True, mod1=True)
        self.assertParse("Ctrl+>", "KEY_POINT", shift=True, mod1=True)
        self.assertParse("Ctrl+Shift+,", "KEY_COMMA", shift=True, mod1=True)
        self.assertParse("Ctrl+Shift+_", "KEY_SUBTRACT", shift=True, mod1=True)
        self.assertParse("Ctrl+=", "KEY_EQUAL", mod1=True)
        self.assertParse("Ctrl+Shift+=", "KEY_EQUAL", shift=True, mod1=True)
        self.assertParse("Ctrl+Shift+6", "KEY_6", shift=True, mod1=True)

    def test_unknown_keys_rejected_not_guessed(self):
        for text in ("Ctrl+FOO", "Ctrl+\\", "Ctrl+|", "", "Ctrl+"):
            code, _ = gen.parse_shortcut(text)
            self.assertIsNone(code, text)

    def test_aliases_and_case(self):
        self.assertParse("ctrl+s", "KEY_S", mod1=True)
        self.assertParse("Control+S", "KEY_S", mod1=True)
        self.assertParse("Shift+Enter", "KEY_RETURN", shift=True)
        self.assertParse("Ctrl+Space", "KEY_SPACE", mod1=True)

    def test_two_keys_rejected(self):
        for text in ("Ctrl+A+B", "A+B"):
            code, _ = gen.parse_shortcut(text)
            self.assertIsNone(code, text)

    def test_strict_xml_raises_on_problems(self):
        bad = [{"command_name": "Bad", "uno_command": ".uno:Save",
                "ms_shortcut": "Ctrl+FOO"}]
        gen.create_xml(bad)  # non-strict tolerates
        with self.assertRaises(ValueError):
            gen.create_xml(bad, strict=True)


class XmlGenerationTests(unittest.TestCase):
    def test_escapes_quotes_and_ampersands(self):
        xml_text = gen.create_xml([
            {"command_name": "X", "ms_shortcut": "Ctrl+X",
             "uno_command": '.uno:StyleApply?Style:string=A"B&C'},
        ])
        root = ET.fromstring(xml_text)
        item = root.findall(".//{http://openoffice.org/2001/accel}item")[0]
        self.assertEqual(
            item.get("{http://www.w3.org/1999/xlink}href"),
            '.uno:StyleApply?Style:string=A"B&C')

    def test_blocked_and_duplicate_shortcuts_skipped(self):
        xml_text = gen.create_xml([
            {"command_name": "Quit", "ms_shortcut": "Alt+F4",
             "uno_command": ".uno:Quit"},
            {"command_name": "One", "ms_shortcut": "Ctrl+Z",
             "uno_command": ".uno:Undo"},
            {"command_name": "Two", "ms_shortcut": "Ctrl+Z",
             "uno_command": ".uno:Redo"},
        ])
        root = ET.fromstring(xml_text)
        items = root.findall(".//{http://openoffice.org/2001/accel}item")
        self.assertEqual(len(items), 1)

    def test_mod3_emitted(self):
        xml_text = gen.create_xml([
            {"command_name": "X", "ms_shortcut": "Meta+Q",
             "uno_command": ".uno:Quit"},
        ])
        self.assertIn('accel:mod3="true"', xml_text)


class PlatformTests(unittest.TestCase):
    """Packages must be identical on Windows, macOS, and Linux."""

    def test_zip_entries_use_forward_slashes_and_lf_only(self):
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "a.cfg"
            gen.generate_package(
                gen.repo_path(gen.APPS["calc"][0]), out,
                gen.repo_path(gen.APPS["calc"][1]))
            with zipfile.ZipFile(out) as zf:
                for info in zf.infolist():
                    self.assertNotIn("\\", info.filename)
                    self.assertEqual(info.create_system, 0)
                    data = zf.read(info.filename)
                    self.assertNotIn(b"\r\n", data)
                    self.assertNotIn(b"\r", data)

    def test_repo_paths_are_native(self):
        for mapping_rel, defaults_rel, out_rel in gen.APPS.values():
            for rel in (mapping_rel, defaults_rel, out_rel):
                self.assertIsInstance(rel, Path)
                self.assertFalse(rel.is_absolute())
        self.assertTrue(gen.repo_path("mappings", "calc.json").exists())


class PackageTests(unittest.TestCase):
    def test_package_contents_and_reproducibility(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp = Path(tmp)
            src = tmp / "m.json"
            import json
            # newline="\n" keeps this fixture identical on Windows too.
            with open(src, "w", encoding="utf-8", newline="\n") as fh:
                json.dump([{"command_name": "Save",
                            "uno_command": ".uno:Save",
                            "ms_shortcut": "Ctrl+S"}], fh)
            out1 = tmp / "a.cfg"
            out2 = tmp / "b.cfg"
            gen.generate_package(src, out1)
            gen.generate_package(src, out2)
            self.assertEqual(out1.read_bytes(), out2.read_bytes())
            with zipfile.ZipFile(out1) as zf:
                self.assertNotIn("mimetype", zf.namelist())
                self.assertIn("META-INF/manifest.xml", zf.namelist())
                self.assertIn("Configurations2/accelerator/current.xml",
                              zf.namelist())

    def test_merge_matches_by_parsed_key_not_string(self):
        # 'Ctrl+Shift+>' and 'Ctrl+>' are the same key; string-keyed merge
        # would keep both and create_xml would silently drop one.
        custom = [{"command_name": "Grow", "uno_command": ".uno:Grow",
                   "ms_shortcut": "Ctrl+Shift+>"}]
        defaults = [{"command_name": "Grow", "uno_command": ".uno:Grow",
                     "ms_shortcut": "Ctrl+>"}]
        merged = gen.merge_mappings(custom, defaults)
        self.assertEqual([m["ms_shortcut"] for m in merged],
                         ["Ctrl+Shift+>"])

    def test_merge_custom_overrides_default(self):
        custom = [{"command_name": "Save As", "uno_command": ".uno:SaveAs",
                   "ms_shortcut": "F12"}]
        defaults = [{"command_name": "Save As", "uno_command": ".uno:SaveAs",
                     "ms_shortcut": "Ctrl+Shift+S"},
                    {"command_name": "Find", "uno_command": ".uno:SearchDialog",
                     "ms_shortcut": "Ctrl+F"}]
        merged = gen.merge_mappings(custom, defaults)
        self.assertEqual([m["ms_shortcut"] for m in merged],
                         ["Ctrl+Shift+S", "Ctrl+F", "F12"])


class ShippedMappingsTests(unittest.TestCase):
    """The JSONs in the repo must parse and be duplicate-free when merged."""

    def test_all_parse_and_unique(self):
        for stem, (mp, dp, _) in gen.APPS.items():
            merged = gen.merge_mappings(gen.load_mappings(gen.repo_path(mp)),
                                        gen.load_mappings(gen.repo_path(dp)))
            sigs = set()
            for row in merged:
                code, mods = gen.parse_shortcut(row["ms_shortcut"])
                self.assertIsNotNone(code, f"{stem}: {row['ms_shortcut']}")
                sig = (code, mods["shift"], mods["mod1"], mods["mod2"],
                       mods["mod3"])
                self.assertNotIn(sig, sigs,
                                 f"{stem}: duplicate {row['ms_shortcut']}")
                sigs.add(sig)
                self.assertTrue(row["uno_command"].startswith(".uno:"),
                                f"{stem}: {row['uno_command']}")


class VerifierTests(unittest.TestCase):
    def _write_cfg(self, tmp, xml_text, manifest=True):
        path = Path(tmp) / "t.cfg"
        with zipfile.ZipFile(path, "w") as zf:
            zf.writestr("Configurations2/accelerator/current.xml", xml_text)
            if manifest:
                zf.writestr("META-INF/manifest.xml", gen.create_manifest())
        return path

    def test_good_package_passes(self):
        with tempfile.TemporaryDirectory() as tmp:
            xml_text = gen.create_xml([
                {"command_name": "Copy", "uno_command": ".uno:Copy",
                 "ms_shortcut": "Ctrl+C"},
            ])
            errors, _ = ver.verify_cfg(self._write_cfg(tmp, xml_text))
            self.assertEqual(errors, [])

    def test_duplicate_and_bad_code_and_bad_command_flagged(self):
        bad = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<accel:acceleratorlist '
            'xmlns:accel="http://openoffice.org/2001/accel" '
            'xmlns:xlink="http://www.w3.org/1999/xlink">'
            ' <accel:item accel:code="KEY_C" xlink:href=".uno:Copy" accel:mod1="true"/>'
            ' <accel:item accel:code="KEY_C" xlink:href=".uno:Cut" accel:mod1="true"/>'
            ' <accel:item accel:code="KEY_BOGUS" xlink:href="SaveAs"/>'
            '</accel:acceleratorlist>'
        )
        with tempfile.TemporaryDirectory() as tmp:
            errors, _ = ver.verify_cfg(self._write_cfg(tmp, bad))
        joined = "\n".join(errors)
        self.assertIn("Duplicate", joined)
        self.assertIn("KEY_BOGUS", joined)
        self.assertIn(".uno:", joined)

    def test_missing_manifest_flagged(self):
        with tempfile.TemporaryDirectory() as tmp:
            xml_text = gen.create_xml([
                {"command_name": "Copy", "uno_command": ".uno:Copy",
                 "ms_shortcut": "Ctrl+C"},
            ])
            errors, _ = ver.verify_cfg(
                self._write_cfg(tmp, xml_text, manifest=False))
        self.assertTrue(any("manifest" in e.lower() for e in errors))


class ReadmeDriftTests(unittest.TestCase):
    """README shortcut tables must match mappings/*.json exactly."""

    def test_readme_tables_match_mappings(self):
        import re
        readme = (gen.REPO_ROOT / "README.md").read_text(encoding="utf-8")
        rows = {
            (a.strip(), b.strip(), c.strip())
            for a, b, c in re.findall(
                r"^\| ([^|]+) \| ([^|]+) \| ([^|]+) \|$", readme, re.M)
        }
        for stem, (mp, _, _) in gen.APPS.items():
            data = gen.load_mappings(gen.repo_path(mp))
            expected = {(r["ms_shortcut"], r["uno_command"][5:],
                         r["command_name"]) for r in data}
            self.assertTrue(
                expected <= rows,
                f"{stem}: README missing rows {sorted(expected - rows)[:5]} ...")


if __name__ == "__main__":
    unittest.main()
