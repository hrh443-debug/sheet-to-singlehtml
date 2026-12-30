#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Build a single-file, fully offline HTML dashboard from Excel or CSV sheets.

The spreadsheet rows are serialized to JSON, gzip-compressed and embedded as base64
(a plain base64 copy is embedded as a fallback). The browser decompresses it
locally with DecompressionStream. Nothing is uploaded; no network is needed.

Usage:
    python build.py --input ./examples/sample_inventory.xlsx --output ./dist/index.html
    python build.py --input ./examples/sample_inventory.xlsx --output ./dist/index.html --pilot
    python build.py --input ./examples/sample_inventory.csv --output ./dist/index.html --sn-column SerialNumber
    python build.py --input ./inventory.xlsx --output ./dist/index.html --map status=状态 --map location=库位
    python build.py --input ./examples/sample_inventory.xlsx --all-sheets --output ./dist/merged.html
    python build.py --input ./warehouse_a.xlsx --input ./warehouse_b.xlsx --output ./dist/merged.html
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

__version__ = "0.3.0"

HERE = Path(__file__).resolve().parent
TEMPLATE = HERE / "templates" / "dashboard.html"
PILOT_LIMIT = 100
SN_HEADER_ALIASES = ("serialnumber", "serial number", "serial_number", "sn")
DEFAULT_SOURCE_COLUMN = "Source"
CONFLICT_POLICIES = ("first", "last", "skip")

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


def sheet_titles(path: Path, sheet: str | None = None) -> list[str | None]:
    """Resolve selected worksheet titles for a source path (None for CSV)."""
    if path.suffix.lower() == ".csv":
        return [None]
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        if sheet is None:
            return [wb.worksheets[0].title]
        return [_select_worksheet(wb, sheet).title]
    finally:
        wb.close()


def all_sheet_titles(path: Path) -> list[str]:
    """Return all worksheet titles of an .xlsx workbook."""
    if path.suffix.lower() == ".csv":
        return [None]
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        return list(wb.sheetnames)
    finally:
        wb.close()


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


def resolve_conflicts(rows, sn_idx, policy="first"):
    """Deduplicate rows by serial number according to ``policy``.

    ``first`` keeps the earliest occurrence (same as :func:`dedupe`), ``last``
    replaces earlier rows with the latest one, and ``skip`` drops every row
    whose serial number appears more than once. Empty serials are dropped.
    """
    if policy not in CONFLICT_POLICIES:
        raise ValueError("Unknown conflict policy %r (expected: %s)"
                         % (policy, ", ".join(CONFLICT_POLICIES)))
    if policy == "first":
        return dedupe(rows, sn_idx)
    seen, dropped, out = {}, set(), []
    for r in rows:
        key = r[sn_idx].strip().upper()
        if not key or key in dropped:
            continue
        if key in seen:
            pos = seen.pop(key)
            if policy == "last":
                out[pos] = r
                seen[key] = pos
            else:  # skip: remove both the earlier and the current row
                out[pos] = None
                dropped.add(key)
            continue
        seen[key] = len(out)
        out.append(r)
    return [r for r in out if r is not None]


def collect_sources(inputs, sheets=(), all_sheets=False, sn_ref=None, map_specs=()):
    """Load and analyze every (file, sheet) source selected by the CLI.

    ``--sn-column`` and ``--map`` are applied to each source individually so that
    sheets with different column orders or header aliases can be merged.
    """
    if all_sheets and sheets:
        raise ValueError("Cannot combine --all-sheets with --sheet")
    if len(sheets) > 1 and len(sheets) != len(inputs):
        raise ValueError("Number of --sheet options (%d) must be 1 or match the number of --input options (%d)"
                         % (len(sheets), len(inputs)))

    sources = []
    for idx, raw_path in enumerate(inputs):
        path = Path(raw_path)
        if not path.is_file():
            raise ValueError("Input file not found: %s" % path)
        if all_sheets:
            titles = all_sheet_titles(path)
            if not titles:
                raise ValueError("No worksheets found in: %s" % path)
        else:
            sheet_ref = sheets[0] if len(sheets) == 1 else (sheets[idx] if sheets else None)
            titles = sheet_titles(path, sheet_ref)
        for title in titles:
            header, rows = load_rows(path, sheet=title)
            sn_idx = sn_column(header, explicit=sn_ref)
            columns = resolve_columns(header, specs=map_specs)
            label = "%s / %s" % (path.name, title) if title else path.name
            sources.append({
                "name": path.name,
                "sheet": title,
                "label": label,
                "header": header,
                "rows": rows,
                "snIndex": sn_idx,
                "columnMap": columns["indexes"],
                "columnLabels": columns["labels"],
                "rawRows": len(rows),
            })
    if not sources:
        raise ValueError("No input sheets selected")
    return sources


def merge_sources(sources, include_source=True, source_column=DEFAULT_SOURCE_COLUMN,
                  conflict="first", conflict_resolver=None):
    """Merge multiple sources into one unified table.

    Headers are unioned in first-seen order. Missing cells are padded with empty
    strings. Serial-number and display-field values are copied into the unified
    columns even when different sources use different header aliases (e.g. ``SN``
    vs ``SerialNumber``, ``状态`` vs ``Status``).
    """
    if conflict_resolver is None:
        conflict_resolver = resolve_conflicts
    union = []
    for s in sources:
        for h in s["header"]:
            if h not in union:
                union.append(h)
    if include_source:
        if source_column in union:
            raise ValueError("Source column %r already exists in merged header; "
                             "use --source-column NAME or --no-source-column" % source_column)
        union.append(source_column)
    source_idx = union.index(source_column) if include_source else -1

    sn_name = sources[0]["header"][sources[0]["snIndex"]]
    sn_idx = union.index(sn_name)

    field_idx = {}
    field_label = {}
    for field in FIELD_HEADERS:
        found_name = next(
            (s["header"][s["columnMap"][field]]
             for s in sources if s["columnMap"][field] >= 0),
            None,
        )
        field_idx[field] = union.index(found_name) if found_name is not None else -1
        field_label[field] = found_name if found_name is not None else FIELD_HEADERS[field]

    merged_rows = []
    for s in sources:
        pos = {}
        for i, h in enumerate(s["header"]):
            pos.setdefault(h, i)
        s_sn_name = s["header"][s["snIndex"]]
        for r in s["rows"]:
            out = [""] * len(union)
            for new_i, h in enumerate(union[: len(union) - (1 if include_source else 0)]):
                if h in pos:
                    out[new_i] = r[pos[h]]
            if s_sn_name != sn_name:
                out[sn_idx] = r[s["snIndex"]]
            for field, u_idx in field_idx.items():
                s_idx = s["columnMap"][field]
                if u_idx >= 0 and s_idx >= 0 and s["header"][s_idx] != union[u_idx]:
                    val = r[s_idx]
                    if val and not out[u_idx]:
                        out[u_idx] = val
            if include_source:
                out[source_idx] = s["label"]
            merged_rows.append(out)

    total = sum(s["rawRows"] for s in sources)
    rows = conflict_resolver(merged_rows, sn_idx, policy=conflict)
    return {
        "header": union,
        "rows": rows,
        "snIndex": sn_idx,
        "columns": {"indexes": field_idx, "labels": field_label},
        "sourceColumn": source_column if include_source else None,
        "totalRows": total,
        "uniqueRows": len(rows),
        "sources": [
            {"name": s["name"], "sheet": s["sheet"], "label": s["label"],
             "header": s["header"], "rows": s["rawRows"]}
            for s in sources
        ],
    }


def b64_gzip(raw: bytes) -> str:
    return base64.b64encode(gzip.compress(raw, 9)).decode("ascii")


def parse_args(argv=None):
    ap = argparse.ArgumentParser(
        description="Build a single-file offline HTML dashboard from one or more Excel (.xlsx) or CSV (.csv) sheets."
    )
    ap.add_argument("--version", action="version", version="%(prog)s " + __version__)
    ap.add_argument("--input", action="append", required=True, metavar="PATH",
                    help="Path to an input .xlsx or .csv file; repeat to merge multiple files")
    ap.add_argument("--output", required=True, help="Path of the single-file HTML to write")
    ap.add_argument("--sheet", action="append", default=[], metavar="NAME_OR_INDEX",
                    help="Worksheet name or 0-based index for .xlsx input; repeat for per-file selection "
                         "(default: first sheet)")
    ap.add_argument("--all-sheets", action="store_true",
                    help="Merge every worksheet of each .xlsx input (cannot be used with --sheet)")
    ap.add_argument("--sn-column", default=None,
                    help="Explicit serial number column name or 0-based index (overrides auto-detection)")
    ap.add_argument("--map", dest="columns", action="append", default=[], metavar="FIELD=COLUMN",
                    help="Map a display field (%s) to a column name or 0-based index; repeatable"
                         % ", ".join(FIELD_HEADERS))
    ap.add_argument("--on-conflict", choices=CONFLICT_POLICIES, default="first",
                    help="How to handle duplicate serial numbers when merging (default: first)")
    ap.add_argument("--source-column", default=DEFAULT_SOURCE_COLUMN, metavar="NAME",
                    help="Name of the added source-tracking column when merging (default: %s)"
                         % DEFAULT_SOURCE_COLUMN)
    ap.add_argument("--no-source-column", action="store_true",
                    help="Do not add a source-tracking column when merging")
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
    out = Path(args.output)
    if not TEMPLATE.is_file():
        print("Template not found: %s" % TEMPLATE, file=sys.stderr)
        return 2

    try:
        sources = collect_sources(
            args.input, sheets=args.sheet, all_sheets=args.all_sheets,
            sn_ref=args.sn_column, map_specs=args.columns,
        )
    except ValueError as exc:
        print(str(exc), file=sys.stderr)
        return 2

    merged_mode = len(sources) > 1
    if merged_mode:
        try:
            merged = merge_sources(
                sources,
                include_source=not args.no_source_column,
                source_column=args.source_column,
                conflict=args.on_conflict,
            )
        except ValueError as exc:
            print(str(exc), file=sys.stderr)
            return 2
        header, rows = merged["header"], merged["rows"]
        sn_idx, columns = merged["snIndex"], merged["columns"]
        total, unique = merged["totalRows"], merged["uniqueRows"]
    else:
        s = sources[0]
        header, rows = s["header"], dedupe(s["rows"], s["snIndex"])
        sn_idx = s["snIndex"]
        columns = {"indexes": s["columnMap"], "labels": s["columnLabels"]}
        total, unique = s["rawRows"], len(rows)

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

    source_infos = [
        {"name": s["name"], "sheet": s["sheet"], "label": s["label"], "rows": s["rawRows"]}
        for s in sources
    ]
    source_label = ", ".join(s["name"] for s in sources) if len(sources) == 1 else \
        "%d sheets from %d files" % (len(sources), len({s["name"] for s in sources}))
    meta = {
        "source": source_label,
        "sources": source_infos,
        "merged": merged_mode,
        "sourceColumn": merged["sourceColumn"] if merged_mode else None,
        "conflictPolicy": args.on_conflict if merged_mode else "first",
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
    print("  %s: %d rows | unique serials: %d | embedded: %d%s"
          % ("Merged %d sheets" % len(sources) if merged_mode else "Source rows",
             total, unique, len(rows), " (pilot)" if args.pilot else ""))
    print("  HTML size: %.1f KB" % (out.stat().st_size / 1024))
    return 0


if __name__ == "__main__":
    sys.exit(main())
