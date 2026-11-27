# UK Fishing Fleet 2025 — V2.2 preview

Source: https://www.gov.uk/government/statistics/uk-sea-fisheries-annual-statistics-report-2025

This screenshot-derived case uses OP1, OP2, OP3 and OP7. The original source workbook is not supplied. The task defines the all-dash triplets as zeros, pending source verification. Official published totals are removed from Input and not targets. Output is a single sheet with 63 data rows and 7 columns.

Run `python evaluate.py gold_output.xlsx` and `python evaluate.py diagnostics/intermediate_reshape_detail.xlsx --base`. Run `python -m unittest discover -s tests`. The checker supports numeric results and simple SUM / division formulas, not arbitrary Excel formula equivalence.

Discovery is the main track. Guided appends an input-only locator. Provide only input.xlsx and one instruction to the Agent. Do not expose gold, tests, diagnostics, or metadata. This is a review candidate, not a hidden test.

DAG: parallel, no necessary data dependency; summary ratios are part of OP3. Isolated OP1 checkpoint provided; no Oracle chain experiment. See diagnostics/audit_report.md.
