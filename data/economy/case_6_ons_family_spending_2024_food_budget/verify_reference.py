"""Independently check packaged Gold using exact Decimal cross-products."""
from decimal import Decimal, localcontext
import json
import math
from pathlib import Path
from openpyxl import load_workbook

HERE = Path(__file__).resolve().parent


def read_reference(path):
    source = load_workbook(path, data_only=True)["Household spending"]
    paths = {
        "pension": ("Retired households", "State pension", "Two adults"),
        "other": ("Retired households", "Other retired", "Two adults"),
        "one": ("Retired and non-retired households", "Two adults", "One child"),
        "two": ("Retired and non-retired households", "Two adults", "Two children"),
    }

    def label(row, column):
        direct = source.cell(row, column).value
        if direct is not None:
            return direct
        for region in source.merged_cells.ranges:
            if region.min_row <= row <= region.max_row and region.min_col <= column <= region.max_col:
                return source.cell(region.min_row, region.min_col).value
        return None

    columns = []
    for path_labels in paths.values():
        matches = [col for col in range(5, source.max_column + 1)
                   if tuple(label(row, col) for row in (3, 4, 5)) == path_labels]
        assert len(matches) == 1, path_labels
        columns.append(matches[0])

    def scalar(value):
        return Decimal(str(value)) if type(value) in (int, float) else None

    def amounts(row):
        return [source.cell(row, col).value for col in columns]

    output, top = [], {}
    for group, prefix in (("Food", "1.1"), ("Non-alcoholic drinks", "1.2")):
        totals = [r for r in range(6, source.max_row + 1) if source.cell(r, 3).value == prefix]
        assert len(totals) == 1
        denominator = list(map(scalar, amounts(totals[0])))
        candidates = []
        with localcontext() as context:
            context.prec = 60
            for r in range(totals[0]+1, source.max_row+1):
                code = source.cell(r, 3).value
                if not isinstance(code, str) or not code.startswith(prefix + "."):
                    continue
                values = amounts(r)
                decimals = list(map(scalar, values))
                shares = [v/d if v is not None and d is not None and d>0 else None
                          for v,d in zip(decimals,denominator)]
                magnitudes, differences = [], []
                for j in (0,2):
                    if None in shares[j:j+2]:
                        magnitudes.append(None)
                        differences.append(None)
                        continue
                    # Each comparison uses a fixed, positive denominator product.
                    # Rank directly on cross-products before division.
                    a,b = denominator[j:j+2]
                    n = decimals[j+1]*a - decimals[j]*b
                    magnitudes.append(abs(n))
                    differences.append(n*100/(a*b))
                row = (group,code,source.cell(r,4).value,values[0],shares[0],values[1],shares[1],differences[0],
                       values[2],shares[2],values[3],shares[3],differences[1])
                candidates.append((r,magnitudes,row))
        rankings = []
        for comparison in (0,2):
            slot = comparison//2
            eligible = (item for item in candidates if item[1][slot] is not None)
            ordered = sorted(eligible,key=lambda item:(-item[1][slot],item[0]))
            rankings.append([item[2][1] for item in ordered[:3]])
        top[group] = rankings
        selected = set(rankings[0]) | set(rankings[1])
        output.extend(row for _,_,row in candidates if row[1] in selected)
    return output,top


def main():
    records, top = read_reference(HERE/"input.xlsx")
    gold = load_workbook(HERE/"gold_output.xlsx",data_only=True)
    assert gold.sheetnames == ["Budget comparison"]
    w = gold.active
    assert w.max_row == 4+len(records) and w.max_column == 13
    previous=None
    for n,row in enumerate(records,5):
        for j,target in enumerate(row,1):
            actual=w.cell(n,j).value
            if j==1 and target==previous:
                target=None
            if j>=4 and target is not None and not isinstance(target,str):
                assert type(actual) in (int,float) and math.isclose(actual,float(target),rel_tol=0,abs_tol=1e-10),(n,j)
            else:
                assert actual==target,(n,j,actual,target)
        previous=row[0]
    print(json.dumps({"top3_in_rank_order":top,"selected_records":len(records),"gold_verified":True},indent=2))


def verify_formula_regressions():
    from tempfile import TemporaryDirectory
    from evaluate import evaluate

    examples = (("=(G5-E5)*100", 1),
                ("=('Budget comparison'!$G5-'Budget comparison'!E$5)*100", 1),
                ("=(G5-E5)*100 # manually checked", 0),
                ("=H5", 0), ("=1/0", 0))
    with TemporaryDirectory() as temporary:
        submission = Path(temporary) / "formula.xlsx"
        for formula, expected in examples:
            book = load_workbook(HERE / "gold_output.xlsx")
            book.active["H5"] = formula
            book.save(submission)
            book.close()
            result = evaluate(submission)
            if result["hard_task_success"] != expected:
                raise AssertionError((formula, result))


def verify_visibility():
    from tempfile import TemporaryDirectory
    from evaluate import evaluate

    with TemporaryDirectory() as temporary:
        path = Path(temporary) / "visibility.xlsx"
        for mode, expected in (("row", 0), ("group", 0), ("margin", 1)):
            book = load_workbook(HERE / "gold_output.xlsx")
            sheet = book.active
            if mode == "row":
                sheet.row_dimensions[5].hidden = True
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
    import argparse
    parser = argparse.ArgumentParser()
    parser.add_argument("--check-evaluator", action="store_true")
    args = parser.parse_args()
    main()
    if args.check_evaluator:
        verify_formula_regressions()
        verify_visibility()
