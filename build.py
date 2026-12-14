#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Build a single-file, fully offline HTML dashboard from an Excel sheet.

The Excel rows are serialized to JSON, gzip-compressed and embedded as base64
(a plain base64 copy is embedded as a fallback). The browser decompresses it
locally with DecompressionStream. Nothing is uploaded; no network is needed.

Usage:
    python build.py --input ./examples/sample_inventory.xlsx --output ./dist/index.html
    python build.py --input ./examples/sample_inventory.xlsx --output ./dist/index.html --pilot
"""
from __future__ import annotations

import argparse
import base64
import datetime as dt
import gzip
import json
import os
import sys
import warnings
from pathlib import Path

import openpyxl

warnings.filterwarnings("ignore")

HERE = Path(__file__).resolve().parent
TEMPLATE = HERE / "templates" / "dashboard.html"
PILOT_LIMIT = 100
SN_HEADER_ALIASES = ("serialnumber", "serial number", "serial_number", "sn")


def cell_text(v) -> str:
    if v is None:
        return ""
    if isinstance(v, (dt.datetime, dt.date)):
        return v.isoformat(sep=" ") if isinstance(v, dt.datetime) else v.isoformat()
    return str(v).strip()


def load_rows(path: Path):
    """Return (header, rows) from the first sheet; rows are lists of strings."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb.worksheets[0]
        it = ws.iter_rows(values_only=True)
        header = [cell_text(c) for c in next(it, ())]
        if not header:
            raise ValueError("The first sheet is empty: %s" % path)
        rows = []
        for r in it:
            row = [cell_text(c) for c in r][: len(header)]
            row += [""] * (len(header) - len(row))
            if any(row):
                rows.append(row)
    finally:
        wb.close()
    return header, rows


def sn_column(header) -> int:
    for i, h in enumerate(header):
        if h.strip().lower() in SN_HEADER_ALIASES:
            return i
    return 0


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
    ap = argparse.ArgumentParser(description="Build a single-file offline HTML dashboard from an Excel sheet.")
    ap.add_argument("--input", required=True, help="Path to the input .xlsx file")
    ap.add_argument("--output", required=True, help="Path of the single-file HTML to write")
    ap.add_argument("--pilot", action="store_true",
                    help="Preview mode: embed only the first %d unique rows" % PILOT_LIMIT)
    ap.add_argument("--inbound", default=None,
                    help="Optional second .xlsx (inbound list) embedded for cross-sheet checks")
    return ap.parse_args(argv)


def main(argv=None) -> int:
    args = parse_args(argv)
    src = Path(args.input)
    out = Path(args.output)
    if not src.is_file():
        print("Input file not found: %s" % src, file=sys.stderr)
        return 2
    if not TEMPLATE.is_file():
        print("Template not found: %s" % TEMPLATE, file=sys.stderr)
        return 2

    header, rows = load_rows(src)
    total = len(rows)
    sn_idx = sn_column(header)
    rows = dedupe(rows, sn_idx)
    unique = len(rows)
    if args.pilot:
        rows = rows[:PILOT_LIMIT]

    inbound = {"header": [], "rows": []}
    if args.inbound:
        ib_path = Path(args.inbound)
        if not ib_path.is_file():
            print("Inbound file not found: %s" % ib_path, file=sys.stderr)
            return 2
        ih, irows = load_rows(ib_path)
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
