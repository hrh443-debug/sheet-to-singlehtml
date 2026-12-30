#!/usr/bin/env python3
"""Generate fully fictional sample workbooks and CSV into ./examples (deterministic)."""
from __future__ import annotations

import csv
import datetime as dt
import random
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "examples"

CATEGORIES = {
    "Router": ["RX-100", "RX-200", "RX-310"],
    "Switch": ["SW-24G", "SW-48G", "SW-10X"],
    "Server": ["SV-A1", "SV-B2", "SV-C3"],
    "Sensor": ["SN-T10", "SN-H20"],
    "Module": ["MD-S1", "MD-S2", "MD-X9"],
}
VENDORS = ["Acme Systems", "Globex Devices", "Initech Labs", "Umbrella Tech", "Hooli Hardware"]
WAREHOUSES = ["Warehouse-A", "Warehouse-B", "Warehouse-C", "Warehouse-D"]
STATUSES = ["In Stock", "In Use", "In Repair", "Retired", "In Transit"]
ACTIONS = ["Inbound", "Outbound", "Transfer", "Inspection", "Repair Sent", "Repair Returned", "Retire"]
HEADER = ["SerialNumber", "Category", "Vendor", "Model", "Warehouse", "Status", "LastAction", "UpdatedAt"]


def sn(i: int) -> str:
    return "SN2026AX%06d" % i


def main() -> None:
    rnd = random.Random(2026)
    OUT.mkdir(exist_ok=True)
    base = dt.datetime(2026, 1, 5, 9, 0, 0)

    rows = []
    for i in range(1, 151):
        cat = rnd.choice(list(CATEGORIES))
        rows.append([
            sn(i), cat, rnd.choice(VENDORS), rnd.choice(CATEGORIES[cat]),
            rnd.choice(WAREHOUSES), rnd.choice(STATUSES), rnd.choice(ACTIONS),
            (base + dt.timedelta(days=rnd.randint(0, 330), minutes=rnd.randint(0, 600))).strftime("%Y-%m-%d %H:%M:%S"),
        ])

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Inventory"
    ws.append(HEADER)
    for r in rows:
        ws.append(r)
    for col, width in zip("ABCDEFGH", (18, 12, 18, 10, 14, 12, 16, 20)):
        ws.column_dimensions[col].width = width

    # Second worksheet with different column order and aliases (SN / Status / Warehouse)
    # to demonstrate --all-sheets merging and conflict handling.
    ws_b = wb.create_sheet("WarehouseB")
    ws_b.append(["SN", "Warehouse", "Status", "Category", "Note"])
    rnd_b = random.Random(2027)
    for i in range(1, 4):
        ws_b.append([sn(i), "Warehouse-B", "In Stock", "Router", "Re-verified"])
    for i in range(1, 8):
        ws_b.append(["SN2026BX%06d" % i, "Warehouse-B", rnd_b.choice(STATUSES),
                     rnd_b.choice(list(CATEGORIES)), "New arrival"])
    for col, width in zip("ABCDE", (18, 14, 12, 12, 14)):
        ws_b.column_dimensions[col].width = width
    wb.save(OUT / "sample_inventory.xlsx")

    csv_path = OUT / "sample_inventory.csv"
    with csv_path.open("w", encoding="utf-8", newline="") as fh:
        writer = csv.writer(fh)
        writer.writerow(HEADER)
        writer.writerows(rows)

    # Inbound list: 30 serials that exist in the inventory + 10 unknown serials.
    known = rnd.sample([r[0] for r in rows], 30)
    unknown = [sn(900 + k) for k in range(1, 11)]
    ids = known + unknown
    rnd.shuffle(ids)
    wb2 = openpyxl.Workbook()
    ws2 = wb2.active
    ws2.title = "Inbound"
    ws2.append(["SerialNumber", "Category", "Warehouse", "ReceivedAt"])
    for s in ids:
        cat = rnd.choice(list(CATEGORIES))
        ws2.append([s, cat, rnd.choice(WAREHOUSES),
                    (dt.datetime(2026, 11, 1) + dt.timedelta(days=rnd.randint(0, 30))).strftime("%Y-%m-%d")])
    for col, width in zip("ABCD", (18, 12, 14, 14)):
        ws2.column_dimensions[col].width = width
    wb2.save(OUT / "sample_inbound.xlsx")

    print("Wrote %s (%d + %d rows across 2 sheets)" % (OUT / "sample_inventory.xlsx", len(rows), len(ws_b["A"]) - 1))
    print("Wrote %s (%d rows)" % (csv_path, len(rows)))
    print("Wrote %s (%d rows)" % (OUT / "sample_inbound.xlsx", len(ids)))


if __name__ == "__main__":
    main()
