# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

## [0.4.0] - 2026-12-07

### Added
- `sheetmosaic` (0.10 or later within 0.x), which renders workbooks as HTML, Markdown and
  terminal text; it was published as `sheetpeek` up to 0.9.0.
- `xlcraft` (0.1 or later within 0.x), which edits existing xlsx files as Excel makes the same
  edits, with formula results recomputed.

### Changed
- `xlformat` 0.15 or later within 0.x is required (was 0.2), and `xlrecalc` 0.16 or later
  within 0.x (was 0.1).
- The `rich` extra installs `sheetmosaic[rich]`.

### Removed
- `sheetpeek`, replaced by `sheetmosaic`.

## [0.3.0] - 2026-11-03

### Added
- `xlrecalc` (0.1 or later within 0.x), which recalculates Excel workbooks in pure Python and
  writes the results back as cached values.

## [0.2.0] - 2026-10-31

### Added
- `sheetpeek` (0.1 or later within 0.x), which renders workbooks as HTML, Markdown and
  terminal text.
- The `rich` extra: `pip install "sheetmill[rich]"` installs `sheetpeek[rich]` for styled
  terminal output.

### Changed
- `xlformat` 0.2 or later within 0.x is required (was 0.1), the version sheetpeek needs.

## [0.1.0] - 2026-10-27

### Added
- The `sheetmill` package, which installs `xlformat` 0.1 or later within 0.x.

[Unreleased]: https://github.com/sheetmill/sheetmill/compare/v0.4.0...HEAD
[0.4.0]: https://github.com/sheetmill/sheetmill/releases/tag/v0.4.0
[0.3.0]: https://github.com/sheetmill/sheetmill/releases/tag/v0.3.0
[0.2.0]: https://github.com/sheetmill/sheetmill/releases/tag/v0.2.0
[0.1.0]: https://github.com/sheetmill/sheetmill/releases/tag/v0.1.0
