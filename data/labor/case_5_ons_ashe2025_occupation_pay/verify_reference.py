"""Independently check the Gold using SOC ancestry and integer pence."""
import argparse
from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl import load_workbook

HERE = Path(__file__).resolve().parent


def published_facts(official):
    if official is None:
        book = load_workbook(HERE / "input.xlsx", data_only=True)
        table = book["Published earnings"]
        facts = {}
        for major, submajor, minor, code, item, median, p10 in table.iter_rows(
                min_row=2, max_col=7, values_only=True):
            if isinstance(code, str) and code.isdecimal():
                labels = (major, submajor, minor)
                name = item if len(code) == 4 else labels[len(code) - 1][len(code) + 1:]
                facts[code] = (name, median, p10)
        book.close()
        return facts

    book = load_workbook(official, read_only=True, data_only=True)
    facts = {}
    for row in book["Full-Time"].values:
        if len(row) >= 8:
            code = str(row[1]).strip("' ")
            if code.isdecimal() and code.startswith(("5", "9")):
                facts[code] = (str(row[0]).strip(), row[3], row[7])
    book.close()
    return facts


def pence(value):
    return None if type(value) not in (int, float) else round(value * 100)


def main(official=None):
    facts = published_facts(official)
    if official:
        assert facts == published_facts(None), "Cleaned input changed a published record"
    assert len(facts) == 121
    expected = []
    for code, (name, median, p10) in facts.items():
        if len(code) != 4:
            continue
        ancestors = [code[:length] for length in (1, 2, 3)]
        unit = pence(median)
        benchmark_by_code = {key: pence(facts[key][1]) for key in ancestors}
        if unit is None or None in benchmark_by_code.values():
            continue
        if not all(value - unit >= 50 for value in benchmark_by_code.values()):
            continue
        limit = sorted(ancestors, key=lambda key: (benchmark_by_code[key], -len(key)))[0]
        paths = tuple(f"{key} {facts[key][0]}" for key in ancestors)
        expected.append((*paths, code, name, median, limit, facts[limit][1],
                         (unit - benchmark_by_code[limit]) / 100, p10))

    book = load_workbook(HERE / "gold_output.xlsx", data_only=True)
    assert book.sheetnames == ["Occupation alerts"]
    table = book.active
    assert table.max_column == 10
    current = [None, None, None]
    observed = []
    for row in table.iter_rows(min_row=2, values_only=True):
        for index, label in enumerate(row[:3]):
            if label is not None:
                current[index] = label
        observed.append((*current, *row[3:]))
    assert len(expected) == len(observed)
    for gold_row, calculated in zip(observed, expected):
        assert gold_row == calculated, (gold_row, calculated)
    for col in (1, 2, 3):
        for index, row in enumerate(observed, 2):
            matching = [n for n, other in enumerate(observed, 2) if row[:col] == other[:col]]
            covering = [m for m in table.merged_cells.ranges
                        if m.min_row <= index <= m.max_row and m.min_col <= col <= m.max_col]
            if len(matching) > 1:
                assert [(m.min_row, m.max_row, m.min_col, m.max_col) for m in covering] == [
                    (min(matching), max(matching), col, col)]
            else:
                assert not covering
    book.close()
    print(f"Verified {len(facts)} published rows and all {len(expected)} × 10 report values and group spans.")


def verify_formula_regressions():
    from evaluate import evaluate

    examples = (("=ROUND(F2-H2,2)", 1), ("=F2-H2 # manually checked", 0))
    with TemporaryDirectory() as temporary:
        submission = Path(temporary) / "formula.xlsx"
        for formula, expected in examples:
            book = load_workbook(HERE / "gold_output.xlsx")
            book.active["I2"] = formula
            book.save(submission)
            book.close()
            result = evaluate(submission)
            if result["hard_task_success"] != expected:
                raise AssertionError((formula, result))
            print(f"{formula}: {expected}")


def verify_visibility():
    from tempfile import TemporaryDirectory
    from evaluate import evaluate

    with TemporaryDirectory() as temporary:
        path = Path(temporary) / "visibility.xlsx"
        for mode, expected in (("row", 0), ("group", 0), ("margin", 1)):
            book = load_workbook(HERE / "gold_output.xlsx")
            sheet = book.active
            if mode == "row":
                sheet.row_dimensions[2].hidden = True
            elif mode == "group":
                sheet.column_dimensions.group("F", "H", hidden=True)
            else:
                sheet.column_dimensions["Z"].hidden = True
            book.save(path)
            book.close()
            result = evaluate(path)
            if result["hard_task_success"] != expected:
                raise AssertionError((mode, result))


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("official", nargs="?", type=Path)
    parser.add_argument("--check-evaluator", action="store_true")
    args = parser.parse_args()
    main(args.official)
    if args.check_evaluator:
        verify_formula_regressions()
        verify_visibility()
