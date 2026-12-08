"""Decode Table 8 directly and reconcile reference reports with its observations."""
from decimal import Decimal
import re

from scripts.reference_reconciliation import checked_rows, header_row, sheets

SECTORS = ("Residential", "Commercial", "Industrial", "Other", "Transportation")
ALL_SECTORS = (*SECTORS, "Total")


def read_table(sheet, wanted):
    rows = list(sheet.values)
    heading = next(row for row in rows if row[0] == "Sector")
    years = {}
    for col, label in enumerate(heading[1:], 1):
        if match := re.fullmatch(r"Year\s+(\d{4})", str(label)):
            year = int(match[1])
            if year in years:
                raise ValueError(f"Duplicate year heading: {year}")
            years[year] = col
    if sorted(years) != list(range(1990, 2025)):
        raise ValueError("Expected all EIA years 1990–2024")
    data = {}
    for metric in wanted:
        indexes = [i for i, row in enumerate(rows) if row[0] == metric]
        if len(indexes) != 1:
            raise ValueError(f"Expected one source block {metric}")
        start = indexes[0] + 1
        values = {row[0]: row for row in rows[start:start + len(ALL_SECTORS)]}
        if set(values) != set(ALL_SECTORS):
            raise ValueError(f"Unexpected sectors in {metric}")
        data[metric] = {}
        for year, col in years.items():
            result = {}
            for sector, row in values.items():
                value = row[col]
                if value == "NA":
                    result[sector] = None
                elif type(value) in (int, float):
                    result[sector] = Decimal(str(value))
                else:
                    raise ValueError(f"Invalid source value: {metric}, {year}, {sector}: {value!r}")
            data[metric][year] = result
    return sorted(years), data


def divide(a, b):
    return a / b if a is not None and b else None


def change(a, b):
    ratio = divide(a, b)
    return ratio - 1 if ratio is not None else None


def verify_prices(input_path, gold_path):
    """Independently recompute prices, comparable-year changes and national premiums."""
    with sheets(input_path, gold_path, "Price Dynamics") as (source, gold, cached):
        sales_key, revenue_key = "Sales (megawatthours)", "Revenue (thousand dollars)"
        years, data = read_table(source, (sales_key, revenue_key))
        expected = []
        previous = dict.fromkeys(ALL_SECTORS)
        for year in years:
            sales = data[sales_key][year]
            revenue = data[revenue_key][year]
            prices = {s: divide(revenue[s], sales[s]) for s in ALL_SECTORS}
            expected.append([
                year,
                *(prices[s] * 100 if prices[s] is not None else None for s in ALL_SECTORS),
                *(change(prices[s], previous[s]) for s in ALL_SECTORS),
                *(change(prices[s], prices["Total"]) for s in SECTORS),
            ])
            previous = prices
        return checked_rows(gold, cached, header_row(gold, "Year") + 2, expected, (1,))


def verify_consumption(input_path, gold_path):
    """Independently recompute shares, usage, index and growth using sector sums."""
    with sheets(input_path, gold_path, "Consumption Profile") as (source, gold, cached):
        sales_key, customer_key = "Sales (megawatthours)", "Customers"
        years, data = read_table(source, (sales_key, customer_key))
        expected = []
        previous = dict.fromkeys(ALL_SECTORS)
        for year in years:
            sales = data[sales_key][year]
            customers = data[customer_key][year]
            total_sales = sum(sales[s] for s in SECTORS if sales[s] is not None)
            total_customers = sum(customers[s] for s in SECTORS if customers[s] is not None)
            usage = {s: divide(sales[s], customers[s]) for s in SECTORS}
            usage["Total"] = divide(total_sales, total_customers)
            index = [divide(100 * usage[s], usage["Total"]) if usage[s] is not None else None for s in SECTORS]
            expected.append([
                year,
                *(divide(sales[s], total_sales) for s in SECTORS),
                *(divide(customers[s], total_customers) for s in SECTORS),
                *(usage[s] for s in ALL_SECTORS),
                *index,
                *(change(usage[s], previous[s]) for s in ALL_SECTORS),
            ])
            previous = usage
        return checked_rows(gold, cached, header_row(gold, "Year") + 2, expected, (1,))
