# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

## [0.3.0] - 2026-12-31

### Added

- **Multi-sheet merge**: repeatable `--input` to merge multiple `.xlsx` / `.csv` files, repeatable `--sheet` for per-file worksheet selection, and `--all-sheets` to merge every worksheet of each workbook into one dashboard.
- Header union with first-seen column order; missing cells are padded with empty strings. Serial-number and display-field values are normalized across different header aliases (e.g. `SN` vs `SerialNumber`, `状态` vs `Status`), so lookup, outbound and inbound checks work on merged data.
- Source tracking: merged builds append a `Source` column by default (configurable with `--source-column`, disable with `--no-source-column`) and embed per-sheet provenance in metadata, shown in the dashboard subtitle and footer.
- Duplicate serial conflict handling via `--on-conflict {first,last,skip}` (default `first`, preserving existing deduplication behavior).
- Second worksheet (`WarehouseB`) in `examples/sample_inventory.xlsx` to demonstrate multi-sheet merging out of the box.
- 17 new unit and end-to-end tests (56 total).

### Fixed

- Dashboard template no longer assumes the serial-number column is always the first column; missing-result rows and highlighting now use `META.snIndex`.

## [0.2.0] - 2026-12-22

### Added

- `--map FIELD=COLUMN` CLI option (repeatable) to map `status`, `category` and `location` display fields to a source column by name (case-insensitive) or 0-based index, with clear errors for unknown fields, duplicate fields and missing columns.
- Auto-detection of those fields by common English/Chinese header aliases, and mapped header names are reused as result-table labels.
- `examples/sample_inventory.csv` generated alongside the Excel workbooks by `scripts/generate_mock_data.py`, making the CSV Quick Start command runnable out of the box.
- Unit tests covering column mapping, invalid mappings, and the sample CSV build.

## [0.1.0] - 2026-12-14

First public release.

### Added

- `build.py` CLI that compiles a local Excel (`.xlsx`) or CSV (`.csv`, UTF-8 / UTF-8-BOM) sheet into a single, self-contained, fully offline HTML file.
- Local-first data embedding: rows are serialized to JSON, gzip-compressed and base64-encoded, then decompressed in the browser with `DecompressionStream`; a plain base64 copy is embedded as a fallback.
- Serial number deduplication (case-insensitive) with automatic column detection by header (`SerialNumber`, `Serial Number`, `serial_number`, `SN`).
- Responsive dashboard template (`templates/dashboard.html`) with three scenarios: *Lookup*, *Outbound Check* and *Inbound Check*, plus KPI cards, dark mode and a mobile layout.
- CLI options:
  - `--input` / `--output` for source sheet and target HTML.
  - `--sheet` to select a worksheet by name or 0-based index.
  - `--sn-column` to set the serial number column by name or 0-based index.
  - `--pilot` and `--pilot-limit` for preview builds with a configurable row cap (default 100).
  - `--inbound` to embed a second `.xlsx` or `.csv` inbound list for cross-sheet checks.
  - `--version` to print the program version.
- Clear error messages and exit codes (`2` for invalid input, `3` for unreplaced template placeholders); output is written atomically via a temporary file.
- `scripts/generate_mock_data.py` and fictional sample workbooks in `examples/`.
- 32 unit tests in `tests/test_build.py`, runnable with `python -m unittest discover -s tests -v`.
- GitHub Actions CI (`.github/workflows/ci.yml`): syntax check, unit tests and a CLI smoke build on Python 3.10, 3.11 and 3.12.
- GitHub Pages online demo deployed by `.github/workflows/deploy-demo.yml`: https://hrh443-debug.github.io/sheet-to-singlehtml/

[Unreleased]: https://github.com/hrh443-debug/sheet-to-singlehtml/compare/v0.3.0...HEAD
[0.3.0]: https://github.com/hrh443-debug/sheet-to-singlehtml/compare/v0.2.0...v0.3.0
[0.2.0]: https://github.com/hrh443-debug/sheet-to-singlehtml/compare/v0.1.0...v0.2.0
[0.1.0]: https://github.com/hrh443-debug/sheet-to-singlehtml/releases/tag/v0.1.0
