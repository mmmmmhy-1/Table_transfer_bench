"""Read-only checks for reference workbooks, separate from submission scoring."""
import argparse
from contextlib import contextmanager
from decimal import Decimal
from math import isclose
from pathlib import Path

from openpyxl import load_workbook


@contextmanager
def sheets(input_path, gold_path, title):
    source = load_workbook(input_path, data_only=True, keep_links=False)
    gold = load_workbook(gold_path, data_only=False, keep_links=False)
    cached = load_workbook(gold_path, data_only=True, keep_links=False)
    try:
        if gold.sheetnames != [title]:
            raise ValueError(f"Expected one Gold worksheet named {title}")
        yield source.active, gold[title], cached[title]
    finally:
        source.close()
        gold.close()
        cached.close()


def header_row(sheet, label):
    matches = [cell.row for cell in sheet["A"] if cell.value == label]
    if len(matches) != 1:
        raise ValueError(f"Expected one Gold header {label!r}, found {len(matches)}")
    return matches[0]


def compare(sheet, cached, row, expected, exact_columns=()):
    blanks = sum(value is None for value in expected)
    for col, want in enumerate(expected, 1):
        cell = sheet.cell(row, col)
        got = cached.cell(row, col).value
        if want is None:
            matches = cell.value is None and got is None
        elif isinstance(want, (int, Decimal)) and type(want) is not bool:
            matches = type(got) in (int, float)
            if matches:
                matches = got == want if col in exact_columns else isclose(got, float(want), rel_tol=1e-11, abs_tol=1e-12)
        else:
            matches = got == want
        if not matches:
            raise ValueError(f"{sheet.title}!{cell.coordinate}: expected {want!r}, got {got!r} (stored {cell.value!r})")
    return len(expected) - blanks, blanks


def checked_rows(sheet, cached, first, expected, exact_columns=()):
    numeric_or_text = blanks = 0
    for row, values in enumerate(expected, first):
        n, b = compare(sheet, cached, row, values, exact_columns)
        numeric_or_text += n
        blanks += b
    return f"{len(expected)} rows, {numeric_or_text} populated cells, {blanks} genuine blanks"


def command(case, verify):
    parser = argparse.ArgumentParser(description=verify.__doc__)
    parser.add_argument("--input", type=Path, default=case / "input.xlsx")
    parser.add_argument("--gold", type=Path, default=case / "gold_output.xlsx")
    args = parser.parse_args()
    print("PASS: " + verify(args.input, args.gold))
