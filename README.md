# sheet-to-singlehtml

[![CI](https://github.com/hrh443-debug/sheet-to-singlehtml/actions/workflows/ci.yml/badge.svg)](https://github.com/hrh443-debug/sheet-to-singlehtml/actions/workflows/ci.yml)
[![Demo Pages](https://github.com/hrh443-debug/sheet-to-singlehtml/actions/workflows/deploy-demo.yml/badge.svg)](https://github.com/hrh443-debug/sheet-to-singlehtml/actions/workflows/deploy-demo.yml)
[![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-blue.svg)](https://www.python.org/downloads/)
[![License: MIT](https://img.shields.io/badge/license-MIT-green.svg)](LICENSE)

**Compile a local Excel (`.xlsx`) or CSV sheet into a zero-dependency, offline-ready, single-file HTML dashboard.**

Open the output with a double-click: no server, no network, no upload.

**Live demo:** https://hrh443-debug.github.io/sheet-to-singlehtml/ (built from fictional sample data)

![Asset Lookup Dashboard](docs/demo-preview.png)

## Use Cases

- **Air-gapped and intranet environments**: the dashboard runs entirely in the browser with no external requests, so it works on isolated networks.
- **Field and warehouse asset checks**: staff can look up serial numbers, clear outbound shipments and reconcile inbound lists on a laptop or phone, even without connectivity.
- **No backend, no cloud upload**: share one HTML file instead of deploying a service or uploading sensitive inventory data to a third-party platform.

## Features

- **Local-first**: rows are serialized to JSON, gzip-compressed and embedded as base64. The browser decompresses them locally with `DecompressionStream`; a plain base64 copy is embedded as a fallback. Serial numbers never leave your device.
- **One file, zero runtime dependencies**: the output is a single self-contained `.html` (no CDN, no external scripts or fonts) that you can email, archive or host as a static page.
- **Excel and CSV input**: `.xlsx` (any worksheet by name or index) and UTF-8 / UTF-8-BOM `.csv`.
- **Multi-sheet merge**: combine multiple files and/or worksheets into one dashboard, with unioned headers, normalized serial-number and display-field aliases, source tracking and configurable duplicate-serial conflict handling.
- **Three scenarios**: *Lookup* (status by serial number), *Outbound Check* (only in-stock assets are cleared), *Inbound Check* (compare a received list against inventory).
- **Smart serial-number handling**: auto-detects the serial number column by header, or set it explicitly; duplicate and empty serials are removed (case-insensitive).
- **Configurable column mapping**: map the `status`, `category` and `location` display fields to any source column by name or index with repeatable `--map FIELD=COLUMN`; unmapped fields are auto-detected by common English/Chinese header aliases.
- **Responsive UI**: 3-segment sliding switcher, 4 compact KPI cards, dark mode, and a mobile layout at <= 960px.
- **Minimal build dependency**: only `openpyxl` is needed to run the builder.

## Quick Start

Requires Python 3.10+.

```bash
# 1. install
git clone https://github.com/hrh443-debug/sheet-to-singlehtml.git
cd sheet-to-singlehtml
pip install -r requirements.txt

# 2. (optional) regenerate the fictional sample workbooks and CSV in examples/
python scripts/generate_mock_data.py

# 3a. build from an Excel workbook
python build.py --input ./examples/sample_inventory.xlsx --output ./dist/index.html

# 3b. build from the sample CSV file, with an explicit serial number column
python build.py --input ./examples/sample_inventory.csv --output ./dist/index.html --sn-column SerialNumber

# 3c. embed an inbound list for the Inbound Check scenario
python build.py --input ./examples/sample_inventory.xlsx \
                --inbound ./examples/sample_inbound.xlsx \
                --output ./dist/index.html

# 3d. map display fields to non-default column names (repeatable)
python build.py --input ./inventory.xlsx --output ./dist/index.html \
                --map status=状态 --map location=库位 --map category=类别

# 3e. merge every worksheet of a workbook into one dashboard
python build.py --input ./examples/sample_inventory.xlsx --all-sheets --output ./dist/merged.html

# 3f. merge multiple files, keep the last record on duplicate serials
python build.py --input ./warehouse_a.xlsx --input ./warehouse_b.csv \
                --on-conflict last --output ./dist/merged.html

# 4. open dist/index.html in any modern browser
```

Preview a large sheet quickly with `--pilot` (first 100 unique rows) or `--pilot --pilot-limit 500`.

## CLI Options

| Option | Required | Default | Description |
| --- | --- | --- | --- |
| `--input PATH` | Yes | - | Path to an input `.xlsx` or `.csv` file. Repeat to merge multiple files. The first row is the header. |
| `--output PATH` | Yes | - | Path of the single-file HTML to write. Parent folders are created if needed. |
| `--sheet NAME_OR_INDEX` | No | first sheet | Worksheet name or 0-based index for `.xlsx` input. Repeatable: one value applies to all inputs, or supply one per `--input`. Ignored for `.csv`. |
| `--all-sheets` | No | off | Merge every worksheet of each `.xlsx` input. Cannot be combined with `--sheet`. |
| `--on-conflict POLICY` | No | `first` | Duplicate serial handling when merging: `first` (keep earliest), `last` (keep latest), `skip` (drop all conflicting rows). |
| `--source-column NAME` | No | `Source` | Name of the source-tracking column added in merged builds. |
| `--no-source-column` | No | off | Omit the source-tracking column in merged builds. |
| `--sn-column NAME_OR_INDEX` | No | auto-detect | Explicit serial number column name (case-insensitive) or 0-based index. Overrides auto-detection. |
| `--map FIELD=COLUMN` | No | auto-detect | Map a display field (`status`, `category` or `location`) to a column name (case-insensitive) or 0-based index. Repeatable; unknown fields, duplicate fields and missing columns are errors. |
| `--pilot` | No | off | Preview mode: embed only the first N unique rows (see `--pilot-limit`). |
| `--pilot-limit N` | No | `100` | Maximum unique rows embedded in `--pilot` mode. Must be >= 1. |
| `--inbound PATH` | No | - | Optional second `.xlsx` or `.csv` (inbound list) embedded for cross-sheet checks. |
| `--version` | No | - | Print the program version and exit. |

Without `--sn-column`, the serial number column is detected by header name (`SerialNumber`, `Serial Number`, `serial_number`, `SN`, case-insensitive); otherwise the first column is used.

Without `--map`, display fields are detected by common header aliases: `status` (`Status`, `State`, `状态`), `category` (`Category`, `类别`, `分类`) and `location` (`Warehouse`, `Location`, `仓库`, `库位`, `位置`). A field with no matching column is simply left empty in the dashboard. Mapped header names are also used as column labels in check results.

Example: `--map status=状态 --map location=2` reads the status from the `状态` column and the location from the third column (0-based index `2`).

### Multi-sheet merge

When more than one sheet is selected (via repeated `--input`, repeated `--sheet` or `--all-sheets`), the builder merges them into a single dashboard:

- **Header union**: columns are combined in first-seen order; rows from sheets missing a column get empty cells.
- **Alias normalization**: serial numbers and display fields are copied into the unified columns even when sheets use different headers (e.g. `SN` and `SerialNumber`, `状态` and `Status`), so lookup, outbound and inbound checks work across all sources.
- **Source tracking**: a `Source` column (`<file> / <sheet>`) is appended by default; customize it with `--source-column NAME` or disable it with `--no-source-column`. Per-sheet row counts are also shown in the dashboard footer.
- **Conflicts**: case-insensitive duplicate serials follow `--on-conflict` (`first` by default, matching single-sheet behavior).
- `--sn-column` and `--map` are applied to every source sheet individually, so each sheet must contain the referenced column.

Exit codes: `0` success, `2` invalid input (missing file, unknown sheet or column, invalid `--pilot-limit`, conflicting merge options), `3` template placeholders left unreplaced.

## Testing & Development

The test suite uses only the standard library `unittest`:

```bash
pip install -r requirements.txt
python -m unittest discover -s tests -v
```

CI (`.github/workflows/ci.yml`) runs a syntax check, the unit tests and a CLI smoke build on Python 3.10, 3.11 and 3.12 for every push and pull request to `main`. The live demo is published to GitHub Pages by `.github/workflows/deploy-demo.yml`.

## Project Layout

```
.
├── .github/
│   └── workflows/
│       ├── ci.yml                 # Tests + CLI smoke build (Python 3.10-3.12)
│       └── deploy-demo.yml        # Builds and deploys the GitHub Pages demo
├── docs/
│   └── demo-preview.png           # Dashboard screenshot used in this README
├── examples/
│   ├── sample_inventory.xlsx      # Fictional inventory workbook (Inventory + WarehouseB sheets)
│   ├── sample_inventory.csv       # Fictional inventory CSV (same 150 rows as Inventory)
│   └── sample_inbound.xlsx        # Fictional inbound list
├── scripts/
│   └── generate_mock_data.py      # Regenerates the sample workbooks
├── templates/
│   └── dashboard.html             # HTML/CSS/JS template with placeholders
├── tests/
│   └── test_build.py              # Unit tests for build.py
├── build.py                       # CLI builder
├── requirements.txt
├── CHANGELOG.md
├── LICENSE
└── README.md
```

## Roadmap

- [x] Multi-sheet merge into one dashboard
- [ ] Optional client-side encryption of the embedded data
- [ ] Barcode / camera scanning on mobile
- [ ] Column filters and saved queries
- [ ] i18n (language packs for UI strings)

See [CHANGELOG.md](CHANGELOG.md) for release history.

## License

Released under the [MIT License](LICENSE). (c) 2026 hrh443-debug
