# MS Office Shortcuts for LibreOffice

Keyboard shortcuts from Microsoft Office, mapped onto LibreOffice Writer,
Calc, and Impress — without breaking LibreOffice's built-in shortcuts
(arrows, Tab, Enter, Ctrl+arrows, etc. all keep working).

Each app ships as a ready-to-import `.cfg` in [`dist/`](dist/) (generated
from the JSON in [`mappings/`](mappings/), never hand-edited):

| File | App |
| --- | --- |
| `Word_Shortcuts_for_Writer.cfg` | Writer (Word muscle memory) |
| `Excel_Shortcuts_for_Calc.cfg` | Calc (Excel muscle memory) |
| `PowerPoint_Shortcuts_for_Impress.cfg` | Impress (PowerPoint muscle memory) |

## Install

1. Download the `.cfg` for your app from [`dist/`](dist/).
2. Open LibreOffice (Writer, Calc, or Impress).
3. Go to **Tools → Customize… → Keyboard** tab.
4. Click **Load…** (right side), pick the `.cfg`, click **Open**.
5. Verify the list looks right and click **OK**.

> **Platforms:** the same `.cfg` files work on Windows, macOS, and Linux —
> LibreOffice accelerator configs are cross-platform. Modifiers map as:
> `mod1` = Ctrl on Windows/Linux, ⌘ Command on macOS; `mod2` = Alt on
> Windows/Linux, Option on macOS; `mod3` = Win key on Windows, Ctrl on
> macOS. So the Office `Ctrl+…` habits below land on ⌘S/⌘Z/… on a Mac,
> exactly where Mac Office users expect them. Function keys (F5–F12) may
> need the Fn key on Mac laptop keyboards — that's macOS, not LibreOffice.

## Shortcut syntax

Mappings are JSON rows of `{command_name, uno_command, ms_shortcut}`.
Shortcuts are modifier chains ending in a key, e.g. `Ctrl+Shift+;`,
`Ctrl+Alt+V`, `Shift+F5`, `F12`, `Ctrl++`, `Ctrl+Shift+_`.

- Modifiers: `Ctrl`/`Control` → mod1, `Alt` → mod2, `Shift`, `Meta`/`Cmd` → mod3.
- Shifted punctuation folds to the base key + Shift automatically:
  `Ctrl+Shift+>` ≡ `Ctrl+Shift+.` ≡ `Ctrl+>` (all become `KEY_POINT` + shift).
- Unknown key names are rejected (the generator prints a warning and skips
  the row) instead of being guessed — a guessed `KEY_FOO` would silently
  never fire in LibreOffice.
- System shortcuts (`Alt+F4`, `Alt+Tab`, …) are blocked.

## What's mapped

Defaults (LibreOffice's own bindings) are kept and merged under the custom
mappings; a custom row replaces a default only when both use the same
shortcut. The tables below list the **custom** (Office-style) rows — arrow
keys, Home/End, Ctrl+arrows, etc. come from `defaults/*.json` and are listed
in their files.

### Writer — `mappings/writer.json` (53)

| Shortcut | Command | Action |
| --- | --- | --- |
| Ctrl+N | NewDoc | New Document |
| Ctrl+O | Open | Open |
| Ctrl+S | Save | Save |
| F12 | SaveAs | Save As |
| Ctrl+P | Print | Print |
| Ctrl+W | CloseDoc | Close |
| Ctrl+Q | Quit | Quit |
| Ctrl+Z | Undo | Undo |
| Ctrl+Y | Redo | Redo |
| F4 | Repeat | Repeat Action |
| Ctrl+X | Cut | Cut |
| Ctrl+C | Copy | Copy |
| Ctrl+V | Paste | Paste |
| Ctrl+Alt+V | PasteSpecial | Paste Special |
| Ctrl+A | SelectAll | Select All |
| Ctrl+F | SearchDialog | Find |
| Ctrl+H | SearchDialog | Find & Replace |
| Ctrl+G | GotoPage | Go To Page |
| Ctrl+B | Bold | Bold |
| Ctrl+I | Italic | Italic |
| Ctrl+U | Underline | Underline |
| Ctrl+Shift+D | UnderlineDouble | Double Underline |
| Ctrl+Space | ResetAttributes | Clear Direct Formatting |
| Ctrl+Shift+. | Grow | Grow Font |
| Ctrl+] | Grow | Grow Font (Alt) |
| Ctrl+Shift+, | Shrink | Shrink Font |
| Ctrl+[ | Shrink | Shrink Font (Alt) |
| Ctrl+= | SubScript | Subscript |
| Ctrl+Shift+= | SuperScript | Superscript |
| Shift+F3 | ChangeCaseRotateCase | Change Case Cycle |
| Ctrl+Shift+K | SmallCaps | Small Caps |
| Ctrl+L | LeftPara | Align Left |
| Ctrl+E | CenterPara | Align Center |
| Ctrl+R | RightPara | Align Right |
| Ctrl+J | JustifyPara | Justify |
| Ctrl+M | IncrementIndent | Increase Indent |
| Ctrl+Shift+M | DecrementIndent | Decrease Indent |
| Ctrl+T | HangingIndent | Hanging Indent |
| Ctrl+1 | SpacePara1 | Single Spacing |
| Ctrl+2 | SpacePara2 | Double Spacing |
| Ctrl+5 | SpacePara15 | 1.5 Spacing |
| Ctrl+Shift+N | StyleApply?Style:string=Standard&FamilyName:string=ParagraphStyles | Normal Style |
| Ctrl+Alt+1 | StyleApply?Style:string=Heading%201&FamilyName:string=ParagraphStyles | Heading 1 |
| Ctrl+Alt+2 | StyleApply?Style:string=Heading%202&FamilyName:string=ParagraphStyles | Heading 2 |
| Ctrl+Alt+3 | StyleApply?Style:string=Heading%203&FamilyName:string=ParagraphStyles | Heading 3 |
| Ctrl+Alt+Shift+S | DesignerDialog | Styles Pane |
| Ctrl+Shift+L | DefaultBullet | Toggle Bullets |
| F7 | SpellDialog | Spellcheck |
| Shift+F7 | ThesaurusDialog | Thesaurus |
| Ctrl+Shift+E | TrackChanges | Track Changes |
| Ctrl+Alt+M | InsertAnnotation | Insert Comment |
| Ctrl+Shift+8 | ControlCodes | Show/Hide Marks |
| Ctrl+F6 | WindowList | Window List (Switch Document) |

### Calc — `mappings/calc.json` (44)

| Shortcut | Command | Action |
| --- | --- | --- |
| Ctrl+N | NewDoc | New Document |
| Ctrl+O | Open | Open |
| Ctrl+S | Save | Save |
| F12 | SaveAs | Save As |
| Ctrl+P | Print | Print |
| Ctrl+F2 | PrintPreview | Print Preview |
| Ctrl+W | CloseDoc | Close |
| Ctrl+Q | Quit | Quit |
| Ctrl+Z | Undo | Undo |
| Ctrl+Y | Redo | Redo |
| Ctrl+X | Cut | Cut |
| Ctrl+C | Copy | Copy |
| Ctrl+V | Paste | Paste |
| Ctrl+Alt+V | PasteSpecial | Paste Special |
| Ctrl+A | SelectAll | Select All |
| Ctrl+F | SearchDialog | Find |
| Ctrl+H | SearchDialog | Replace |
| Ctrl+G | GoToCurrentCell | Go To |
| Ctrl+B | Bold | Bold |
| Ctrl+I | Italic | Italic |
| Ctrl+U | Underline | Underline |
| Ctrl+1 | FormatCellDialog | Format Cells |
| Ctrl+Shift+6 | NumberFormatScientific | Scientific Format |
| Ctrl+Shift+2 | NumberFormatTime | Time Format |
| Ctrl+Shift+3 | NumberFormatDate | Date Format |
| Ctrl+Shift+4 | NumberFormatCurrency | Currency Format |
| Ctrl+Shift+5 | NumberFormatPercent | Percent Format |
| Ctrl+Shift+7 | FormatCellBorders | Apply Outline Border |
| Ctrl+Shift+_ | FormatCellDialog | Remove Borders |
| Ctrl+D | FillDown | Fill Down |
| Ctrl+R | FillRight | Fill Right |
| Ctrl+; | InsertCurrentDate | Insert Date |
| Ctrl+Shift+; | InsertCurrentTime | Insert Time |
| Ctrl+Shift+= | InsCellsCtrl | Insert/Cells/Rows |
| Ctrl+- | Delete | Delete/Cells/Rows |
| Shift+F11 | InsertSheet | Insert Sheet |
| Shift+F3 | FunctionDialog | Function Wizard |
| F4 | ToggleRelative | Toggle References |
| F9 | Calculate | Recalculate |
| Ctrl+Shift+L | DataFilterAutoFilter | AutoFilter |
| Ctrl+K | HyperlinkDialog | Hyperlink |
| Shift+F2 | InsertAnnotation | Insert Comment |
| Ctrl+Space | SelectColumn | Select Column |
| Shift+Space | SelectRow | Select Row |

### Impress — `mappings/impress.json` (50)

| Shortcut | Command | Action |
| --- | --- | --- |
| Ctrl+N | NewDoc | New Presentation |
| Ctrl+O | Open | Open |
| Ctrl+S | Save | Save |
| F12 | SaveAs | Save As |
| Ctrl+Shift+S | SaveAs | Save As (Alt) |
| Ctrl+P | Print | Print |
| Ctrl+W | CloseDoc | Close |
| Ctrl+Q | Quit | Quit |
| Ctrl+M | InsertPage | New Slide |
| Ctrl+Shift+D | DuplicatePage | Duplicate Slide |
| Ctrl+D | DuplicatePage | Duplicate Slide (Alt) |
| Ctrl+Z | Undo | Undo |
| Ctrl+Y | Redo | Redo |
| Ctrl+X | Cut | Cut |
| Ctrl+C | Copy | Copy |
| Ctrl+V | Paste | Paste |
| Ctrl+Alt+V | PasteSpecial | Paste Special |
| Ctrl+A | SelectAll | Select All |
| Ctrl+F | SearchDialog | Find |
| Ctrl+H | SearchDialog | Replace |
| Ctrl+B | Bold | Bold |
| Ctrl+I | Italic | Italic |
| Ctrl+U | Underline | Underline |
| Ctrl+= | SubScript | Subscript |
| Ctrl+Shift+= | SuperScript | Superscript |
| Shift+F3 | ChangeCaseRotateCase | Change Case Cycle |
| Ctrl+Shift+> | Grow | Increase Font Size |
| Ctrl+Shift+< | Shrink | Decrease Font Size |
| Ctrl+] | Grow | Increase Font Size (Alt) |
| Ctrl+[ | Shrink | Decrease Font Size (Alt) |
| Ctrl+L | LeftPara | Align Left |
| Ctrl+E | CenterPara | Align Center |
| Ctrl+R | RightPara | Align Right |
| Ctrl+J | JustifyPara | Justify |
| Alt+Shift+Left | OutlineLeft | Promote |
| Alt+Shift+Right | OutlineRight | Demote |
| Alt+Shift+Up | OutlineUp | Move Up |
| Alt+Shift+Down | OutlineDown | Move Down |
| Ctrl+G | Group | Group |
| Ctrl+Shift+G | Ungroup | Ungroup |
| Ctrl+Shift+] | BringToFront | Bring to Front |
| Ctrl+Shift+[ | SendToBack | Send to Back |
| F5 | Presentation | Slide Show |
| Shift+F5 | PresentationCurrentSlide | Slide Show Current |
| Ctrl+F4 | NotesMode | Notes View |
| Ctrl+F5 | DiaMode | Slide Sorter |
| Ctrl+F7 | MasterPage | Master View |
| F7 | SpellDialog | Spellcheck |
| Shift+F7 | ThesaurusDialog | Thesaurus |
| Ctrl+Alt+M | InsertAnnotation | Insert Comment |

## Customize

Works the same on Windows, macOS, and Linux (Python 3.10+; on Windows use
`py -3` if `python` isn't on PATH):

```bash
git clone https://github.com/Zaki101Aslam/MS-office-shortcuts-for-Libre-Office
cd MS-office-shortcuts-for-Libre-Office
python src/generate_config.py
```

Build everything (no arguments), one app, or a single file. Defaults are
auto-paired from `mappings/<app>.json`. `--out` takes a normal OS path:

```bash
python src/generate_config.py                                   # all -> dist/
python src/generate_config.py --app writer                      # just Writer
python src/generate_config.py --map mappings/calc.json --out Calc.cfg
python src/generate_config.py --interactive                     # menu: edit/add/save
```

Rebuilds are byte-for-byte reproducible on every OS (LF-only XML, fixed zip
metadata), and `dist/` is committed so you can download a `.cfg` without
cloning. CI runs tests → generate → verify on Ubuntu, Windows, and macOS and
fails if `dist/` is stale on any of them.

## Verify

```bash
python -m unittest discover -s tests -v   # parser/generator unit tests
python src/generate_config.py --strict    # fail on unparsable/duplicate rows
python src/verify_config.py                # structure, KEY_* codes, commands, duplicates
```

`verify_config.py` checks the zip + manifest, XML validity, that every
`accel:code` is a real LibreOffice `KEY_*` code, that commands start with
`.uno:` **and exist** in the vendored LibreOffice command lists
([`data/commands/`](data/commands/), or the reasoned
`UNVERIFIED_COMMANDS` allowlist), and that no shortcut is bound twice.
Missing critical keys (arrows, Ctrl+C, …) and German-layout
`KEY_LESS`/`KEY_GREATER` bindings are warnings, not failures.

### GUI verification (optional, needs a desktop)

The `verify_*_gui.py` scripts drive a real LibreOffice with keystrokes and
check the saved document. They take over your mouse/keyboard while running,
need a graphical desktop session (not headless/SSH), and find LibreOffice
on PATH or in its standard install location (`C:\Program Files\LibreOffice`,
`/Applications/LibreOffice.app`). On macOS they send ⌘ where Windows/Linux
send Ctrl, matching mod1. Each run uses an **isolated profile** with the
shipped `.cfg` installed, so results reflect these bindings (not your
loaded ones) and your real profile is never touched. On macOS, pyautogui
also needs Accessibility permission for your terminal/editor (System
Settings → Privacy & Security → Accessibility).

```bash
pip install -r requirements.txt   # pyautogui + odfpy
python src/verify_shortcuts_gui.py   # Writer
python src/verify_writer_gui.py
python src/verify_calc_gui.py
python src/verify_impress_gui.py
```

Test documents land in `test-output/`.

## Known limitations

- **Commands not found in any upstream list are allowlisted, not verified.**
  The verifier checks every `.uno:` command against vendored LibreOffice
  core lists ([`data/commands/`](data/commands/)). Thirteen commands appear
  in none of them — mostly Impress/Draw slot commands (`InsertPage`,
  `DuplicatePage`, `NotesMode`, `DiaMode`, `MasterPage`,
  `EndPresentation`), which register in the sd module rather than a
  standalone `Commands.xcu`, plus dispatch-level ones (`ContextMenu`,
  `GoTo*Sel`, `GoToNextCell`, `InsertSheet`). They're enumerated with
  reasons in `UNVERIFIED_COMMANDS` in
  [`src/verify_config.py`](src/verify_config.py). If you confirm one in a
  live LibreOffice, please PR its removal from the allowlist.
  `verify_impress_gui.py` covers New Slide + Duplicate Slide.
- **Layouts:** punctuation assumes a US layout. `Ctrl+Shift+<`/`>` in the
  Impress map resolve to the physical `,`/`.` keys (US < and >), which is
  what the verifier's KEY_LESS/KEY_GREATER warning is about.
- Modifiers are LibreOffice's: `Ctrl+…` (mod1) is ⌘ on macOS; use `Cmd+…`
  rows (mod3 = Ctrl on macOS, Win key on Windows) only if you need bindings
  distinct from the primary key.
- **macOS gotcha:** `Ctrl+Space` (Clear Formatting in Writer, Select Column
  in Calc) collides with macOS's "select input source" unless you disable
  it in System Settings → Keyboard → Shortcuts. Same pattern applies to
  any binding the OS reserves.

## Contributing

See [CONTRIBUTING.md](CONTRIBUTING.md). In short: edit `mappings/*.json`,
run tests + `generate_config.py --strict` + `verify_config.py`, update the
README table, and commit the regenerated `dist/*.cfg` in the same PR.
Changes are recorded in [CHANGELOG.md](CHANGELOG.md); tagging `vX.Y.Z`
publishes a GitHub release with the three `.cfg` files attached.

## License

[GPL-3.0](LICENSE)
