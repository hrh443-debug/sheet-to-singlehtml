# sheet-to-singlehtml

Turn an Excel sheet into a **single, fully offline HTML file** with a responsive asset lookup dashboard. Open it by double-click - no server, no network, no upload.

**Live demo:** https://hrh443-debug.github.io/sheet-to-singlehtml/ (built from fictional sample data)

## Features

- **Local-first**: rows are serialized to JSON, gzip-compressed and embedded as base64. The browser decompresses them locally with `DecompressionStream`; a plain base64 copy is embedded as a fallback. Serial numbers never leave your device.
- **One file**: the output is a single `.html` you can email, archive, or host as a static page.
- **Three scenarios**: *Lookup* (status by serial number), *Outbound Check* (only in-stock assets are cleared), *Inbound Check* (compare a received list against inventory).
- **Responsive**: 3-segment sliding switcher, 4 compact KPI cards, dark mode, and a mobile layout at <= 960px.
- **Tiny dependency set**: only `openpyxl`.

## Quick Start

```bash
pip install -r requirements.txt

# 1. (optional) regenerate the fictional sample workbooks
python scripts/generate_mock_data.py

# 2. build the dashboard
python build.py --input ./examples/sample_inventory.xlsx --output ./dist/index.html

# 3. open dist/index.html in a browser
```

### Options

| Flag | Description |
| --- | --- |
| `--input` | Input `.xlsx` file (first sheet; first row is the header). |
| `--output` | Path of the single-file HTML to write. |
| `--pilot` | Preview mode: embed only the first 100 unique rows. |
| `--inbound` | Optional second `.xlsx` embedded for the Inbound Check scenario. |

The serial number column is detected by header name (`SerialNumber`, `Serial Number`, `serial_number`, `SN`); otherwise the first column is used.

## Project layout

```
build.py                    CLI builder
templates/dashboard.html    HTML/CSS/JS template with placeholders
scripts/generate_mock_data.py
examples/                   Fictional sample workbooks
.github/workflows/          GitHub Pages deployment
```

## Roadmap

- [ ] Multi-sheet input and configurable column mapping
- [ ] Optional client-side encryption of the embedded data
- [ ] Barcode / camera scanning on mobile
- [ ] Column filters and saved queries
- [ ] i18n (language packs for UI strings)

## License

[MIT](LICENSE) (c) 2026 hrh443-debug
