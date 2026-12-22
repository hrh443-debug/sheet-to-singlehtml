#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Build a single-file, fully offline HTML dashboard from an Excel or CSV sheet.

The spreadsheet rows are serialized to JSON, gzip-compressed and embedded as base64
(a plain base64 copy is embedded as a fallback). The browser decompresses it
locally with DecompressionStream. Nothing is uploaded; no network is needed.

Usage:
    python build.py --input ./examples/sample_inventory.xlsx --output ./dist/index.html
    python build.py --input ./examples/sample_inventory.xlsx --output ./dist/index.html --pilot
    python build.py --input ./examples/sample_inventory.csv --output ./dist/index.html --sn-column SerialNumber
    python build.py --input ./inventory.xlsx --output ./dist/index.html --map status=状态 --map location=库位
"""
from __future__ import annotations

import argparse
import base64
import csv
import datetime as dt
import gzip
import json
import os
import sys
import warnings
from pathlib import Path

import openpyxl

warnings.filterwarnings("ignore")

__version__ = "0.2.0"

HERE = Path(__file__).resolve().parent
TEMPLATE = HERE / "templates" / "dashboard.html"
PILOT_LIMIT = 100
SN_HEADER_ALIASES = ("serialnumber", "serial number", "serial_number", "sn")

# Canonical display fields used by the dashboard template.
FIELD_HEADERS = {
    "status": "Status",
    "category": "Category",
    "location": "Warehouse",
}
FIELD_ALIASES = {
    "status": ("status", "state", "状态"),
    "category": ("category", "类别", "分类"),
    "location": ("warehouse", "location", "仓库", "库位", "位置"),
}


def cell_text(v) -> str:
    if v is None:
        return ""
    if isinstance(v, (dt.datetime, dt.date)):
        return v.isoformat(sep=" ") if isinstance(v, dt.datetime) else v.isoformat()
    return str(v).strip()


def _load_csv_rows(path: Path):
    """Return (header, rows) from a UTF-8/UTF-8-SIG CSV file."""
    with path.open("r", encoding="utf-8-sig", newline="") as fh:
        reader = csv.reader(fh)
        raw_header = next(reader, None)
        if not raw_header:
            raise ValueError("The CSV file is empty: %s" % path)
        header = [cell_text(c) for c in raw_header]
        rows = []
        for r in reader:
            row = [cell_text(c) for c in r][: len(header)]
            row += [""] * (len(header) - len(row))
            if any(row):
                rows.append(row)
    return header, rows


def _select_worksheet(wb, sheet: str | None):
    if sheet is None:
        return wb.worksheets[0]
    if sheet in wb.sheetnames:
        return wb[sheet]
    try:
        idx = int(sheet)
    except ValueError as exc:
        raise ValueError("Sheet %r not found (available: %s)" % (sheet, ", ".join(wb.sheetnames))) from exc
    if idx < 0 or idx >= len(wb.worksheets):
        raise ValueError("Sheet index %d out of range (0..%d)" % (idx, len(wb.worksheets) - 1))
    return wb.worksheets[idx]


def load_rows(path: Path, sheet: str | None = None):
    """Return (header, rows) from an .xlsx or .csv file; rows are lists of strings."""
    if path.suffix.lower() == ".csv":
        return _load_csv_rows(path)
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        ws = _select_worksheet(wb, sheet)
        it = ws.iter_rows(values_only=True)
        header = [cell_text(c) for c in next(it, ())]
        if not header:
            raise ValueError("The selected sheet is empty: %s" % path)
        rows = []
        for r in it:
            row = [cell_text(c) for c in r][: len(header)]
            row += [""] * (len(header) - len(row))
            if any(row):
                rows.append(row)
    finally:
        wb.close()
    return header, rows


def sn_column(header, explicit: str | None = None) -> int:
    if explicit is not None:
        key = explicit.strip().lower()
        for i, h in enumerate(header):
            if h.strip().lower() == key:
                return i
        try:
            idx = int(explicit)
        except ValueError as exc:
            raise ValueError("Serial number column %r not found in header: %s" % (explicit, header)) from exc
        if idx < 0 or idx >= len(header):
            raise ValueError("Serial number column index %d out of range (0..%d)" % (idx, len(header) - 1))
        return idx
    for i, h in enumerate(header):
        if h.strip().lower() in SN_HEADER_ALIASES:
            return i
    return 0


def find_column(header, ref, what="column") -> int:
    """Resolve a column by exact (case-insensitive) header name or 0-based index."""
    key = ref.strip().lower()
    for i, h in enumerate(header):
        if h.strip().lower() == key:
            return i
    try:
        idx = int(ref)
    except ValueError as exc:
        raise ValueError("%s %r not found in header: %s" % (what, ref, header)) from exc
    if idx < 0 or idx >= len(header):
        raise ValueError("%s index %d out of range (0..%d)" % (what, idx, len(header) - 1))
    return idx


def resolve_columns(header, specs=()) -> dict:
    """Map canonical display fields to source column indexes and display labels.

    Unmapped fields are auto-detected by common header aliases and fall back to -1.
    Each spec has the form ``field=name_or_index`` where field is one of
    status, category, location.
    """
    indexes = {}
    for field, aliases in FIELD_ALIASES.items():
        indexes[field] = next(
            (i for i, h in enumerate(header) if h.strip().lower() in aliases), -1
        )
    seen = set()
    for spec in specs:
        if "=" not in spec:
            raise ValueError("Invalid column mapping %r (expected field=name_or_index)" % spec)
        field, ref = (part.strip() for part in spec.split("=", 1))
        if field not in FIELD_HEADERS:
            raise ValueError("Unknown field %r in mapping %r (expected: %s)"
                             % (field, spec, ", ".join(FIELD_HEADERS)))
        if not ref:
            raise ValueError("Empty column reference in mapping %r" % spec)
        if field in seen:
            raise ValueError("Duplicate mapping for field %r" % field)
        seen.add(field)
        indexes[field] = find_column(header, ref, what="Field %r column" % field)
    labels = {
        field: (header[idx] if idx >= 0 else FIELD_HEADERS[field])
        for field, idx in indexes.items()
    }
    return {"indexes": indexes, "labels": labels}


def dedupe(rows, sn_idx):
    seen, out = set(), []
    for r in rows:
        key = r[sn_idx].strip().upper()
        if not key or key in seen:
            continue
        seen.add(key)
        out.append(r)
    return out


def b64_gzip(raw: bytes) -> str:
    return base64.b64encode(gzip.compress(raw, 9)).decode("ascii")


def parse_args(argv=None):
    ap = argparse.ArgumentParser(
        description="Build a single-file offline HTML dashboard from an Excel (.xlsx) or CSV (.csv) sheet."
    )
    ap.add_argument("--version", action="version", version="%(prog)s " + __version__)
    ap.add_argument("--input", required=True, help="Path to the input .xlsx or .csv file")
    ap.add_argument("--output", required=True, help="Path of the single-file HTML to write")
    ap.add_argument("--sheet", default=None,
                    help="Worksheet name or 0-based index for .xlsx input (default: first sheet)")
    ap.add_argument("--sn-column", default=None,
                    help="Explicit serial number column name or 0-based index (overrides auto-detection)")
    ap.add_argument("--map", dest="columns", action="append", default=[], metavar="FIELD=COLUMN",
                    help="Map a display field (%s) to a column name or 0-based index; repeatable"
                         % ", ".join(FIELD_HEADERS))
    ap.add_argument("--pilot", action="store_true",
                    help="Preview mode: embed only the first N unique rows (see --pilot-limit)")
    ap.add_argument("--pilot-limit", type=int, default=PILOT_LIMIT,
                    help="Maximum unique rows embedded in --pilot mode (default: %d)" % PILOT_LIMIT)
    ap.add_argument("--inbound", default=None,
                    help="Optional second .xlsx or .csv (inbound list) embedded for cross-sheet checks")
    return ap.parse_args(argv)


def main(argv=None) -> int:
    args = parse_args(argv)
    if args.pilot_limit < 1:
        print("--pilot-limit must be >= 1, got %d" % args.pilot_limit, file=sys.stderr)
        return 2
    src = Path(args.input)
    out = Path(args.output)
    if not src.is_file():
        print("Input file not found: %s" % src, file=sys.stderr)
        return 2
    if not TEMPLATE.is_file():
        print("Template not found: %s" % TEMPLATE, file=sys.stderr)
        return 2

    try:
        header, rows = load_rows(src, sheet=args.sheet)
        sn_idx = sn_column(header, explicit=args.sn_column)
        columns = resolve_columns(header, specs=args.columns)
    except ValueError as exc:
        print(str(exc), file=sys.stderr)
        return 2

    total = len(rows)
    rows = dedupe(rows, sn_idx)
    unique = len(rows)
    if args.pilot:
        rows = rows[: args.pilot_limit]

    inbound = {"header": [], "rows": []}
    if args.inbound:
        ib_path = Path(args.inbound)
        if not ib_path.is_file():
            print("Inbound file not found: %s" % ib_path, file=sys.stderr)
            return 2
        try:
            ih, irows = load_rows(ib_path)
        except ValueError as exc:
            print(str(exc), file=sys.stderr)
            return 2
        inbound = {"header": ih, "rows": irows}

    meta = {
        "source": src.name,
        "builtAt": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "totalRows": total,
        "uniqueRows": unique,
        "embeddedRows": len(rows),
        "pilot": bool(args.pilot),
        "header": header,
        "snIndex": sn_idx,
        "columns": columns["indexes"],
        "columnLabels": columns["labels"],
    }
    raw = json.dumps({"header": header, "rows": rows}, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    ib_raw = json.dumps(inbound, ensure_ascii=False, separators=(",", ":")).encode("utf-8")

    html = TEMPLATE.read_text(encoding="utf-8")
    replacements = {
        "__META_JSON__": json.dumps(meta, ensure_ascii=False),
        "__DATA_GZ_B64__": b64_gzip(raw),
        "__DATA_PLAIN_B64__": base64.b64encode(raw).decode("ascii"),
        "__INBOUND_GZ_B64__": b64_gzip(ib_raw),
        "__INBOUND_PLAIN_B64__": base64.b64encode(ib_raw).decode("ascii"),
    }
    for key, val in replacements.items():
        html = html.replace(key, val)
    left = [k for k in replacements if k in html]
    if left:
        print("Unreplaced placeholders: %s" % left, file=sys.stderr)
        return 3

    out.parent.mkdir(parents=True, exist_ok=True)
    tmp = out.with_name(out.stem + ".tmp" + out.suffix)
    tmp.write_text(html, encoding="utf-8")
    os.replace(tmp, out)

    print("Built: %s" % out)
    print("  Source rows: %d | unique serials: %d | embedded: %d%s"
          % (total, unique, len(rows), " (pilot)" if args.pilot else ""))
    print("  HTML size: %.1f KB" % (out.stat().st_size / 1024))
    return 0


if __name__ == "__main__":
    sys.exit(main())
