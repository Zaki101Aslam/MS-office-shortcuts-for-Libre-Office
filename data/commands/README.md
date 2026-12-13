# LibreOffice UNO command lists (vendored snapshots)

Generated from LibreOffice core (`master`, fetched 2026-12-13):

- `generic.txt` — officecfg/.../UI/GenericCommands.xcu
- `writer.txt` — officecfg/.../UI/WriterCommands.xcu
- `calc.txt` — officecfg/.../UI/CalcCommands.xcu
- `accelerator-defaults.txt` — officecfg/.../Accelerators.xcu (commands bound by LibreOffice's own default accelerators)

Used by `src/verify_config.py` to catch typos/dead `.uno:` commands. Impress/Draw registers their commands in the sd module (no standalone Commands.xcu in core), so Impress-specific commands are allowlisted explicitly in the verifier with reasons — see `UNVERIFIED_COMMANDS` in `src/verify_config.py`. Refresh by re-downloading the .xcu files and re-extracting `oor:name=".uno:..."` nodes.
