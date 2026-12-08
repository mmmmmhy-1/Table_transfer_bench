"""Reconcile every fleet cohort and aggregate against the published wide table."""
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

from scripts.reference_reconciliation import checked_rows, command, header_row, sheets

METRICS = ("Number", "Gross tonnage", "Engine power (kW)")


def amount(value):
    if type(value) is int:
        return value
    if value in ("-", "–", "—"):
        return 0
    raise ValueError(f"Unexpected fleet source value {value!r}")


def percentage(numerator, denominator):
    return (Decimal(100 * numerator) / denominator).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def verify(input_path, gold_path):
    """Recompute cohort totals and 0–100 shares using reported country denominators."""
    with sheets(input_path, gold_path, "Fleet_Age_Profile") as (source, gold, cached):
        rows = list(source.values)
        head = next(i for i, row in enumerate(rows) if row[:2] == ("Country of administration", "Statistic"))
        labels = rows[head][2:]
        total = labels.index("Total")
        cohorts = labels[:total]
        if len(cohorts) != 9 or cohorts[0] != "Unknown":
            raise ValueError("Expected nine source cohorts with an Unknown category")
        groups = {}
        for row in rows[head + 1:]:
            if row[1] == METRICS[0]:
                country = row[0]
                if not country or country in groups:
                    raise ValueError(f"Invalid country group: {country!r}")
                groups[country] = {}
            if row[1] in METRICS:
                if row[1] in groups[country]:
                    raise ValueError(f"Duplicate source statistic for {country}: {row[1]}")
                groups[country][row[1]] = row[2:]
        expected = []
        for country, metrics in groups.items():
            fleet = amount(metrics["Number"][total])
            unknown = amount(metrics["Number"][0])
            ranges = [(label, (i,)) for i, label in enumerate(cohorts)]
            ranges.extend([("Built in 2000 or earlier", range(1, 6)), ("Built in 2001 or later", range(6, 9))])
            for i, (label, columns) in enumerate(ranges):
                counts = [sum(amount(metrics[metric][col]) for col in columns) for metric in METRICS]
                expected.append([country if i == 0 else None, label, *counts,
                                 percentage(counts[0], fleet),
                                 None if i == 0 else percentage(counts[0], fleet - unknown)])
        return checked_rows(gold, cached, header_row(gold, "Country") + 2, expected, (3, 4, 5))


if __name__ == "__main__":
    command(Path(__file__).resolve().parent, verify)
