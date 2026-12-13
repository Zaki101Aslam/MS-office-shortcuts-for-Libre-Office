# Changelog

All notable changes to this project are documented here.
Format: [Keep a Changelog](https://keepachangelog.com/en/1.1.0/).

## [Unreleased]

### Fixed
- Generator merge now matches by parsed key (code + modifiers) instead of
  the written string, so differently-written spellings of the same key
  (`Ctrl+Shift+>` vs `Ctrl+>`) no longer silently drop a binding.
- Multi-key typos (`Ctrl+A+B`) are rejected instead of keeping the last key.
- Interactive save preserves the one-mapping-per-line JSON format.
- GUI verification scripts now run against an isolated LibreOffice profile
  with the shipped `.cfg` installed (previously they tested whatever profile
  happened to be active — usually LibreOffice defaults), send ⌘ on macOS,
  and poll for readiness instead of a fixed sleep. The Writer heading test
  now uses the shipped `Ctrl+Alt+1` binding (the old `Ctrl+1` test passed
  on defaults, not on our config).
- Verifier now checks that every `.uno:` command exists in the vendored
  LibreOffice command lists (`data/commands/`), with an explicit,
  reasoned allowlist for the handful of commands no list contains.

## [0.2.0] — Windows/macOS compatibility

### Added
- Cross-platform CI matrix (Ubuntu/Windows/macOS × Python 3.11/3.13),
  `.gitattributes` pinning LF endings, README platform notes.

### Changed
- `.cfg` packages are byte-identical on every OS (deterministic zip,
  `pathlib` paths, LF-only XML).

## [0.1.0] — Initial hardening

### Added
- Audited mappings against LibreOffice core command lists; fixed dead
  UNO commands. Prebuilt `dist/*.cfg` committed. Unit tests + CI.

[Unreleased]: https://github.com/Zaki101Aslam/MS-office-shortcuts-for-Libre-Office/compare/v0.2.0...HEAD
[0.2.0]: https://github.com/Zaki101Aslam/MS-office-shortcuts-for-Libre-Office/compare/v0.1.0...v0.2.0
[0.1.0]: https://github.com/Zaki101Aslam/MS-office-shortcuts-for-Libre-Office/releases/tag/v0.1.0
