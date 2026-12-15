"""Reconstruct the capital procurement report, optionally checking the official source."""
import argparse
from hashlib import sha256
from pathlib import Path
from openpyxl import load_workbook

BASE = Path(__file__).resolve().parent
INPUT_SHA = "397231ee144cf02b4d0fd050879df9e24815cbc0a595638500d68aeb181c587e"
OFFICIAL_SHA = "ccb4539bb837c2b6a7f9509da49bd409eb9e5a910f3332311b494291fbd33107"
SOURCE_ROWS = {
    "5_6": (25, 28, 29, 30, 32, 33, 34, 35, 37, 38, 39, 40),
    "5_3": (18, 19, 20, 22, 23, 24, 25, 26, 27, 28, 29, 30),
}
HEADERS = [
    ("A1:A5", "Financial year"), ("B1:J1", "Capital procurement (£m)"),
    ("K1:O1", "Capital expenditure (£m)"), ("B2:B5", "Gross"),
    ("C2:I2", "Income from asset sales"), ("J2:J5", "Net"),
    ("C3:F3", "General government"), ("G3:H4", "Public corporations"),
    ("I3:I5", "All sectors"), ("C4:D4", "Central government"),
    ("E4:F4", "Local government"), ("K2:K5", "Grants"), ("L2:M2", "On services"),
    ("N2:N5", "Accounting adjustments"), ("O2:O5", "Total after adjustments"),
    ("L3:L5", "Published"), ("M3:M5", "Rounding difference"),
    ("C5", "Fixed assets"), ("D5", "Intangible assets"),
    ("E5", "Fixed assets"), ("F5", "Intangible assets"),
    ("G5", "Fixed assets"), ("H5", "Intangible assets"),
]


def pinned(path, digest):
    if sha256(Path(path).read_bytes()).hexdigest() != digest:
        raise ValueError(f"Unexpected SHA-256 for {Path(path).name}")


def lines_by_identity(sheet):
    # The merged ranges carry institutional and accounting scope for identically named leaves.
    scope = {}
    for merged in sheet.merged_cells.ranges:
        if merged.min_row < 3:
            continue
        value = sheet.cell(merged.min_row, merged.min_col).value
        for row in range(merged.min_row, merged.max_row + 1):
            for col in range(merged.min_col, merged.max_col + 1):
                scope[row, col] = value
    lines = {}
    for row in range(3, sheet.max_row + 1):
        table, account, group, institution, leaf = [
            scope.get((row, col), sheet.cell(row, col).value) for col in range(1, 6)]
        key = table, account, group, institution, leaf
        if key in lines:
            raise ValueError(f"Duplicate source line {key}")
        lines[key] = [sheet.cell(row, col).value for col in range(6, 11)]
    return lines


def reference(input_path):
    pinned(input_path, INPUT_SHA)
    wb = load_workbook(input_path, data_only=True)
    try:
        sheet = wb["Capital source schedules"]
        years = [sheet.cell(2, col).value for col in range(6, 11)]
        lines = lines_by_identity(sheet)
    finally:
        wb.close()
    sales = "Income from sales of capital assets"
    source_gross = lines["Table 5.6", "Gross capital procurement", "Public sector", "Public sector",
                         "Total public sector gross capital procurement expenditure on services"]
    source_income = lines["Table 5.6", sales, "Public sector", "Public sector",
                          "Total public sector income from sales of capital assets"]
    sector_lines = []
    for institution in ("Central government", "Local government", "Public corporations"):
        group = institution if institution == "Public corporations" else "General government"
        for asset in ("Fixed assets", "Intangible assets"):
            sector_lines.append(lines["Table 5.6", sales, group, institution, asset])

    def capital(label):
        return lines["Table 5.3", "Capital expenditure", "Public sector", "Public sector", label]

    if source_gross != capital("Gross capital procurement") or source_income != capital(sales):
        raise ValueError("The two published schedules disagree on gross procurement or signed income")
    grants = capital("Capital grants")
    services = capital("Total public sector capital expenditure on services")
    adjustments = capital("Accounting adjustments")
    total = capital("Total public sector capital expenditure")
    records = []
    for i, year in enumerate(years):
        net = source_gross[i] + source_income[i]
        records.append([year, source_gross[i], *[series[i] for series in sector_lines],
                        source_income[i], net, grants[i], services[i], services[i]-net-grants[i],
                        adjustments[i], total[i]])
    sums = []
    for column in list(zip(*records))[1:]:
        numeric = [value for value in column if type(value) is int]
        sums.append(sum(numeric) if numeric else "-")
    records.append(["Five-year total", *sums])
    return dict(sheet="Capital procurement", anchor="Financial year", headers=HEADERS,
                header_rows=5, rows=records, abs_tol=0, rel_tol=0)


def verify_official(path):
    pinned(path, OFFICIAL_SHA)
    published = load_workbook(path, data_only=True)
    supplied = load_workbook(BASE / "input.xlsx", data_only=True)
    try:
        sheet = supplied["Capital source schedules"]
        rows = iter(range(3, 27))
        for name, coordinates in SOURCE_ROWS.items():
            source = published[name]
            submitted_years = [sheet.cell(2, col).value for col in range(6, 11)]
            if submitted_years != [source.cell(5, col).value for col in range(3, 8)]:
                raise ValueError(f"Year labels differ from {name}")
            for row in coordinates:
                out = next(rows)
                if [source.cell(row, col).value for col in range(2, 8)] != [
                        sheet.cell(out, col).value for col in range(5, 11)]:
                    raise ValueError(f"Source mismatch at {name}!B{row}:G{row}")
    finally:
        published.close()
        supplied.close()


def check_gold():
    from scripts.reference_reconciliation import checked_rows, sheets

    # Published line positions in the pinned extract, separate from the scorer's path keys.
    with sheets(BASE / "input.xlsx", BASE / "gold_output.xlsx", "Capital procurement") as (src, gold, cached):
        rows = []
        for col in range(6, 11):
            values = [src.cell(row, col).value for row in range(1, 24)]
            at = lambda row: values[row - 1]
            if at(3) != at(19) or at(14) != at(20):
                raise ValueError("Published gross or income differs across the two schedules")
            net = at(3) + at(14)
            rows.append([at(2), at(3), *(at(row) for row in (4, 5, 7, 8, 11, 12)), at(14),
                         net, at(18), at(21), at(21) - (net + at(18)), at(22), at(23)])
        totals = []
        for column in list(zip(*rows))[1:]:
            numeric = [value for value in column if value != "-"]
            totals.append(sum(numeric) if numeric else "-")
        rows.append(["Five-year total", *totals])
        assert (gold.max_row, gold.max_column) == (11, 15)
        return checked_rows(gold, cached, 6, rows)

if __name__ == "__main__":
    import sys

    sys.path.insert(0, str(BASE.parents[2]))
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--official", type=Path)
    args = parser.parse_args()
    if args.official:
        verify_official(args.official)
    print("PASS:", check_gold())
