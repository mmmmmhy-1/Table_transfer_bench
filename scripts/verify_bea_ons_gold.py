"""Source-to-Gold reconciliation for the BEA industry and ONS exports cases."""
from collections import defaultdict
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

from openpyxl import load_workbook

from scripts.table_block_eval import equal_value


def numeric(value):
    return type(value) in (int, float)


def ratio(value, base):
    return value / base if numeric(value) and numeric(base) and base > 0 else None


def read_rows(sheet, start, end, width):
    return list(sheet.iter_rows(min_row=start, max_row=end, max_col=width, values_only=True))


def verify_rows(sheet, expected, start):
    for row, values in enumerate(expected, start):
        for col, value in enumerate(values, 1):
            cell = sheet.cell(row, col)
            if not equal_value(cell.value, value):
                raise ValueError(f"{sheet.title}!{cell.coordinate}: expected {value!r}, got {cell.value!r}")


def verify_bea_reconstruction(case, source, gold):
    leaves = defaultdict(dict)
    metrics = {}
    children = defaultdict(dict)
    for sector, group, industry, metric, unit, value in read_rows(source, 2, 496, 6):
        path = tuple(name for name in (sector, group, industry) if name)
        if metric in leaves[path]:
            raise ValueError(f"Duplicate {path}: {metric}")
        expected_unit = "Thousands of employees" if metric == "Employment" else "Millions of dollars"
        if unit != expected_unit:
            raise ValueError(f"Unexpected unit for {metric}: {unit}")
        metrics[metric] = None
        leaves[path][metric] = value
        for depth in range(len(path)):
            children[path[:depth]][path[:depth + 1]] = None
    if len(leaves) != 45 or len(metrics) != 11 or any(facts.keys() != metrics.keys() for facts in leaves.values()):
        raise ValueError("Incomplete leaf observations")
    employment = list(metrics).index("Employment")

    def visit(path):
        descendants = [visit(child) for child in children[path]]
        if path in leaves:
            if descendants:
                raise ValueError(f"Leaf has children: {path}")
            facts = [leaves[path][metric] for metric in metrics]
        else:
            facts = []
            for index, values in enumerate(zip(*(child[0][1:12] for child in descendants), strict=True)):
                if all(numeric(value) for value in values):
                    aggregate = sum(Decimal(str(value)) for value in values)
                    facts.append(float(aggregate.quantize(Decimal("0.1" if index == employment else "1"),
                                                          rounding=ROUND_HALF_UP)))
                else:
                    facts.append("Not reconstructable")
        by_metric = dict(zip(metrics, facts, strict=True))
        sales, income, assets, research, workers, added = (by_metric[key] for key in (
            "Sales", "Net income", "Total assets", "Research and development performed by affiliates",
            "Employment", "Value added"))
        row = (path[-1] if path else "All industries", *facts, ratio(income, sales), ratio(sales, assets),
               ratio(research, sales), ratio(sales, workers), ratio(added, workers))
        return [row, *(row for child in descendants for row in child)]

    report = visit(())
    if len(report) != 58:
        raise ValueError("Expected 58 hierarchy rows")
    verify_rows(gold, report, 5)
    intermediate = load_workbook(case / "diagnostics/intermediate_reconstructed.xlsx", data_only=True)
    try:
        verify_rows(intermediate.active, (row[:12] for row in report), 5)
    finally:
        intermediate.close()
    return "58 industry records, 495 leaf facts, derived ratios and reconstruction checkpoint"


def verify_bea_contribution(source, gold):
    source_metrics = [cell.value for cell in source[4][1:12]]
    source_metrics[7] = "Employment"
    shares = [source_metrics.index(name) for name in (
        "Sales", "Employment", "Research and development performed by affiliates", "Value added")]
    paths = {}
    rows = []
    summary = []
    path = ()
    for cells in source.iter_rows(min_row=6, max_row=79, max_col=12):
        label = cells[0].value
        if label is None:
            continue
        facts = [cell.value for cell in cells[1:]]
        level = 0 if label == "All industries" else int(cells[0].alignment.indent) + 1
        if not 0 <= level <= 3 or level > len(path) + 1:
            raise ValueError(f"Invalid industry hierarchy at {cells[0].coordinate}")
        path = (*path[:level - 1], label) if level > 1 else ((label,) if level else ())
        if path in paths:
            raise ValueError(f"Duplicate hierarchy path: {path}")
        parent = paths[path[:-1]] if level else None
        derived = [ratio(facts[i], parent[i]) if parent is not None else None for i in shares]
        fields = ((label, None, None) if not level else (*path, *((None,) * (3 - level))))
        rows.append((*fields, level, *facts, *derived))
        paths[path] = facts
        if level == 1:
            root = paths[()]
            sales, employment, research, added = shares
            summary.append((label, ratio(facts[sales], root[sales]), ratio(facts[employment], root[employment]),
                            ratio(facts[added], root[added]), ratio(facts[source_metrics.index("Net income")], facts[sales]),
                            ratio(facts[research], facts[sales])))
    if len(rows) != 58 or len(summary) != 8:
        raise ValueError("Unexpected industry or sector count")
    verify_rows(gold, rows, 5)
    verify_rows(gold, summary, 66)
    return "58 published industry records, four parent shares and eight sector summaries"


def verify_ons(case, source, gold):
    countries = defaultdict(dict)
    products = {}
    values = {}
    for region, country, code, product, value in read_rows(source, 2, 451, 5):
        key = (region, country, code)
        if key in values or (code in products and products[code] != product):
            raise ValueError(f"Conflicting observation: {key}")
        products[code] = product
        countries[region][country] = None
        values[key] = value
    for region, country, value in read_rows(source, 455, 463, 3):
        values[region, country, "ALL"] = value
    products["ALL"] = "All Services"
    regions = ("Europe", "Asia", "North America")
    if len(products) != 51 or any(len(countries[region]) != 3 for region in regions):
        raise ValueError("Unexpected product or country count")
    for index, region in enumerate(regions):
        col = 3 + index * 8
        if gold.cell(3, col).value != region:
            raise ValueError(f"Unexpected region order at column {col}")
        for offset, country in enumerate(countries[region]):
            if gold.cell(4, col + 2 * offset).value != country:
                raise ValueError(f"Unexpected country order for {region}")

    final, aligned = [], []
    for code, product in products.items():
        report, pivot = [code, product], [code, product]
        for region in regions:
            amounts = [values[region, country, code] for country in countries[region]]
            disclosed = [amount for amount in amounts if numeric(amount)]
            total = sum(disclosed) if disclosed else None
            pivot.extend(amounts)
            for amount in amounts:
                report.extend((amount, ratio(amount, total)))
            report.extend((total, len(disclosed) / 3))
        final.append(report)
        aligned.append(pivot)
    verify_rows(gold, final, 6)
    intermediate = load_workbook(case / "diagnostics/intermediate_pivoted.xlsx", data_only=True)
    try:
        verify_rows(intermediate.active, aligned, 5)
    finally:
        intermediate.close()
    return "450 product observations, nine published totals, 51 report records and pivot checkpoint"


def verify_reference(case, task):
    case = Path(case)
    source = load_workbook(case / "input.xlsx", data_only=True)
    gold = load_workbook(case / "gold_output.xlsx", data_only=True)
    try:
        if task == "contribution":
            result = verify_bea_contribution(source.active, gold.active)
        elif task == "reconstruction":
            result = verify_bea_reconstruction(case, source.active, gold.active)
        elif task == "exports":
            result = verify_ons(case, source.active, gold.active)
        else:
            raise ValueError(f"Unknown report task: {task}")
        print(f"PASS: {result}")
    finally:
        source.close()
        gold.close()
