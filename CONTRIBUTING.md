# Contributing

Thanks for improving the mappings. The short version:

1. Edit `mappings/<app>.json` (custom Office-style bindings) or
   `defaults/<app>.json` (LibreOffice defaults to preserve). One mapping
   per line: `{ "command_name": ..., "uno_command": ".uno:...", "ms_shortcut": "Ctrl+..." }`.
2. Rebuild and verify — all of these must pass:

   ```bash
   python -m unittest discover -s tests -v
   python src/generate_config.py --strict
   python src/verify_config.py
   ```

   `--strict` fails on unparsable, blocked, or duplicate shortcuts instead
   of silently skipping them. The verifier also checks that every
   `.uno:` command exists in `data/commands/*.txt`; if your command is
   flagged, either fix the name or add it to `UNVERIFIED_COMMANDS` in
   `src/verify_config.py` **with a reason** (and a note on where you
   verified it — ideally a live LibreOffice run).
3. If you changed `mappings/*.json`, update the matching table in
   `README.md` (a test enforces this).
4. Commit the regenerated `dist/*.cfg` together with your JSON changes.
   CI (`ubuntu/windows/macos`) fails if `dist/` is stale on any OS.

## Shortcut syntax

- Modifiers: `Ctrl`/`Control` → mod1, `Alt` → mod2, `Shift`,
  `Meta`/`Cmd`/`Win` → mod3.
- Shifted punctuation folds to the base key + Shift (`Ctrl+Shift+>` ≡
  `Ctrl+Shift+.`). Punctuation assumes a US layout.
- Unknown key names are rejected, never guessed.

## GUI verification (optional)

`src/verify_*_gui.py` drives a real LibreOffice in an isolated profile
with the shipped `.cfg` installed. Needs a desktop session and
`pip install -r requirements.txt`; on macOS, grant Accessibility
permission to your terminal/editor. See the README for details.

## Releases

Tagging `vX.Y.Z` runs `.github/workflows/release.yml`, which attaches the
three `dist/*.cfg` files to a GitHub release. Update `CHANGELOG.md` first.
