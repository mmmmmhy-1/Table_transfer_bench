"""Independently recompute the renewable mix from the archived EIA workbook."""
from __future__ import annotations

import hashlib
import json
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent
SOURCE_SHA = "596998227d11af2480e1168b4bbcef356aaf28e466391bfbf904a2a935498297"
SECTORS = (
    "Total (All Sectors)", "Electric Utilities", "Independent Power Producers",
    "Commercial", "Industrial", "Residential",
)
TYPES = (
    "Conventional hydro", "Wind", "All-scale solar",
    "Other renewables", "All renewables", "All generation",
)


def text(value):
    return " ".join(str(value).split()) if value is not None else ""


def source_amounts(path):
    if hashlib.sha256(path.read_bytes()).hexdigest() != SOURCE_SHA:
        raise ValueError("Input differs from the archived EIA workbook")
    book = load_workbook(path, data_only=True)
    try:
        sheet = book["epa_01_01"]
        bounds = list(sheet.merged_cells.ranges)

        def expanded_label(row, column):
            for region in bounds:
                if region.min_row <= row <= region.max_row and region.min_col <= column <= region.max_col:
                    return text(sheet.cell(region.min_row, region.min_col).value)
            return text(sheet.cell(row, column).value)

        anchor = next(cell.row for cell in sheet["A"] if text(cell.value).startswith("Net Generation ("))
        years = {}
        for col in range(1, sheet.max_column + 1):
            name = expanded_label(anchor - 1, col)
            if name in ("Year 2024", "Year 2025"):
                sector = expanded_label(anchor - 2, col) or expanded_label(anchor - 3, col)
                key = sector, int(name[-4:])
                if key in years:
                    raise ValueError(f"Duplicate sector/year column {key}")
                years[key] = col
        if set(years) != {(s, y) for s in SECTORS for y in (2024, 2025)}:
            raise ValueError("Incomplete sector/year hierarchy")
        records = {}
        for line in range(anchor + 1, sheet.max_row + 1):
            fuel = text(sheet.cell(line, 1).value)
            if fuel.startswith("Consumption of Fossil Fuels"):
                break
            if not fuel:
                continue
            key = text(sheet.cell(line, 2).value), fuel.removeprefix("... ")
            if key in records:
                raise ValueError(f"Duplicate generation row {key}")
            records[key] = {k: sheet.cell(line, c).value for k, c in years.items()}
        if len(records) != 19:
            raise ValueError("Incomplete generation section")
        return records
    finally:
        book.close()


def reference_rows(path=None):
    records = source_amounts(Path(path) if path else ROOT / "input.xlsx")
    utility = "Utility Scale Facilities"
    small_solar = ("Small Scale Facilities", "Estimated Small Scale Solar Photovoltaic")
    sources = {
        TYPES[0]: [(utility, "Hydroelectric Conventional")],
        TYPES[1]: [(utility, "Wind")],
        TYPES[2]: [("All Facilities", "Estimated Total Solar")],
        TYPES[3]: [(utility, fuel) for fuel in ("Wood and Wood-Derived Fuels", "Other Biomass", "Geothermal")],
        TYPES[4]: [(utility, "Hydroelectric Conventional"), (utility, "Renewable Sources Excluding Hydroelectric"), small_solar],
        TYPES[5]: [(utility, "All Energy Sources"), small_solar],
    }
    out = []
    for sector in SECTORS:
        gwh = {label: {year: sum(records[k][sector, year] for k in keys) for year in (2024, 2025)}
               for label, keys in sources.items()}
        for label, amounts in gwh.items():
            p0, p1 = (amounts[y] / gwh["All generation"][y] for y in (2024, 2025))
            out.append([sector, label, amounts[2024], p0, amounts[2025], p1,
                        amounts[2025] - amounts[2024], 100 * (p1 - p0)])
    return out


def check_gold():
    from decimal import Decimal
    from scripts.reference_reconciliation import checked_rows, sheets

    # Coordinates in the pinned official table, separate from the scorer's label resolver.
    amount_groups = ((13,), (15,), (26,), (17, 18, 19), (13, 14, 24), (22, 24))
    rows = []
    with sheets(ROOT / "input.xlsx", ROOT / "gold_output.xlsx", "Renewable mix") as (src, gold, cached):
        for sector, newer in zip(SECTORS, (3, 6, 8, 10, 12, 14)):
            bands = [
                tuple(sum(src.cell(row, year_col).value for row in group)
                      for year_col in (newer + 1, newer))
                for group in amount_groups
            ]
            total_old, total_new = bands[-1]
            for index, (name, (old, new)) in enumerate(zip(TYPES, bands)):
                old_share, new_share = Decimal(old) / total_old, Decimal(new) / total_new
                rows.append([sector if index == 0 else None, name, old, old_share, new, new_share,
                             new - old, 100 * (new_share - old_share)])
        assert (gold.max_row, gold.max_column) == (38, 8)
        return checked_rows(gold, cached, 3, rows)

if __name__ == "__main__":
    import sys

    sys.path.insert(0, str(ROOT.parents[2]))
    print("PASS:", check_gold())
