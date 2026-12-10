"""Reconstruct the two 2025 energy accounts from the pinned input workbook."""
import argparse
from decimal import Decimal
from hashlib import sha256
import json
from pathlib import Path

from openpyxl import load_workbook

BASE = Path(__file__).resolve().parent
INPUT_SHA256 = "b4e4a6e000a76118b4619f441a93686f078ece97af53e4127a0d57b6138892a4"
OFFICIAL_SHA256 = "caa9c43e9fd7a74f96870cbf7a3dadcdd47a331ee9f9f62ba1d61e1dd713317c"

HEADERS = [
    ("A1:A4", "Process"), ("B1:J1", "Transformation"),
    ("K1:M1", "Matched energy industry use (ktoe)"),
    ("B2:E2", "Inputs (ktoe)"), ("F2:H2", "Outputs (ktoe)"),
    ("I2:I4", "Net (ktoe)"), ("J2:J4", "Output / input"),
    ("B3:C3", "Fuels"), ("D3:D4", "Power and heat"),
    ("E3:E4", "Total inputs"), ("B4", "Oil streams"), ("C4", "Other fuels"),
    ("F3:F4", "Fuels"), ("G3:G4", "Power and heat"), ("H3:H4", "Total outputs"),
    ("K2:K4", "Fuels"), ("L2:L4", "Power and heat"), ("M2:M4", "Total own use"),
]


def checked_path(path, digest):
    path = Path(path)
    if sha256(path.read_bytes()).hexdigest() != digest:
        raise ValueError(f"SHA-256 mismatch for {path.name}")
    return path


def merged_labels(sheet):
    labels = {}
    for area in sheet.merged_cells.ranges:
        value = sheet.cell(area.min_row, area.min_col).value
        for position in area.cells:
            labels[position] = value
    return lambda row, col: labels.get((row, col), sheet.cell(row, col).value)


def read_accounts(sheet):
    label = merged_labels(sheet)
    carriers = [col for col in range(1, sheet.max_column + 1)
                if label(2, col) in {"Fuels", "Power and heat"}]
    transformations = {}
    industry_use = {}
    for row in range(5, sheet.max_row + 1):
        account, process, operator = (label(row, col) for col in (1, 2, 3))
        if account not in {"Transformation", "Energy industry use"}:
            continue
        if process == "All processes" or operator == "All operators":
            continue
        if account == "Energy industry use":
            amounts = {"Fuels": Decimal(0), "Power and heat": Decimal(0)}
            for col in carriers:
                amounts[label(2, col)] += Decimal(str(sheet.cell(row, col).value))
            industry_use[process] = amounts
            continue
        # Only this account's 'Other' is described as petrochemical backflows.
        process = "Petrochemical backflows" if process == "Other" else process
        amounts = transformations.setdefault(process, [Decimal(0) for _ in range(5)])
        for col in carriers:
            number = Decimal(str(sheet.cell(row, col).value))
            family = label(2, col)
            subgroup = label(3, col)
            if number < 0:
                bucket = 2 if family == "Power and heat" else int(subgroup == "Other fuels")
                amounts[bucket] -= number
            else:
                amounts[3 if family == "Fuels" else 4] += number
    return transformations, industry_use


def report_row(name, amounts, own_use):
    oil, other, power, fuels_out, power_out = amounts
    inputs, outputs = oil + other + power, fuels_out + power_out
    own = [None, None, None] if own_use is None else [
        own_use["Fuels"], own_use["Power and heat"], sum(own_use.values())]
    metrics = [oil, other, power, inputs, fuels_out, power_out, outputs,
               outputs - inputs, outputs / inputs if inputs else None, *own]
    return [name, *(float(n) if n is not None else None for n in metrics)]


def reference(input_path):
    book = load_workbook(checked_path(input_path, INPUT_SHA256), data_only=True)
    try:
        processes, use = read_accounts(book["2025 balance"])
    finally:
        book.close()
    rows = [report_row(name, amounts, use.get(name)) for name, amounts in processes.items()]
    grand = list(map(sum, zip(*processes.values())))
    matched = {family: sum(use[name][family] for name in processes if name in use)
               for family in ("Fuels", "Power and heat")}
    rows.append(report_row("All listed processes", grand, matched))
    return dict(sheet="Conversion balance", anchor="Process", headers=HEADERS,
                header_rows=4, rows=rows, abs_tol=1e-8, rel_tol=1e-10)


def check_official(path):
    """Compare all 200 released amounts against the pinned DESNZ original, controls included."""
    source = load_workbook(checked_path(path, OFFICIAL_SHA256), data_only=True)
    derived = load_workbook(checked_path(BASE / "input.xlsx", INPUT_SHA256), data_only=True)
    try:
        official, excerpt = source["2025"], derived["2025 balance"]
        original_columns = [4, 5, 2, 3, 6, 7, 8, 9, 10, 11]
        for row in range(14, 34):
            for col, original in enumerate(original_columns, 4):
                cell = official.cell(row, original)
                if cell.value != excerpt.cell(row - 9, col).value:
                    raise ValueError(f"Source discrepancy at 2025!{cell.coordinate}")
    finally:
        source.close()
        derived.close()
    return 200


def check_gold():
    from scripts.reference_reconciliation import checked_rows, sheets

    # Row positions are taken from the pinned extract; rows 5, 6 and 15 are controls.
    processes = ((7, 8), (9,), (10,), (11,), (12,), (13,), (14,))
    matches = (16, None, 18, 20, 21, 22, None)
    def row_out(name, metrics, use):
        total_in, total_out = sum(metrics[:3]), sum(metrics[3:])
        return [name, *metrics[:3], total_in, *metrics[3:], total_out, total_out - total_in,
                total_out / total_in if total_in else None, *use,
                sum(use) if use[0] is not None else None]

    with sheets(BASE / "input.xlsx", BASE / "gold_output.xlsx", "Conversion balance") as (src, gold, cached):
        def numbers(rows, cols):
            return [Decimal(str(src.cell(row, col).value)) for row in rows for col in cols]

        fuel, power = range(4, 10), range(10, 13)
        metrics, own_use, output = [], [], []
        for group, matched in zip(processes, matches):
            label_row = 6 if len(group) == 2 else group[0]
            name = src.cell(label_row, 2).value if label_row != 14 else "Petrochemical backflows"
            values = [-sum(min(0, n) for n in numbers(group, cols))
                      for cols in (range(4, 6), range(6, 10), power)]
            values.extend(sum(max(0, n) for n in numbers(group, cols)) for cols in (fuel, power))
            use = [sum(numbers((matched,), cols)) for cols in (fuel, power)] if matched else [None, None]
            metrics.append(values)
            own_use.append(use)
            output.append(row_out(name, values, use))
        output.append(row_out("All listed processes", list(map(sum, zip(*metrics))),
                              [sum(n for n in field if n is not None) for field in zip(*own_use)]))
        assert (gold.max_row, gold.max_column) == (12, 13)
        return checked_rows(gold, cached, 5, output)

if __name__ == "__main__":
    import sys

    sys.path.insert(0, str(BASE.parents[2]))
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--official", type=Path)
    args = parser.parse_args()
    if args.official:
        check_official(args.official)
    print("PASS:", check_gold())
