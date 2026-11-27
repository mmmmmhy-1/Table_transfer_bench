# EIA Electric Power Annual 2025 — Sales, revenue and price

V2.2 candidate; domain `energy`; case number 3. Same source family for future Table 1.1 variants. Source: https://www.eia.gov/electricity/annual/table.php?t=epa_01_01.html. The source workbook was reconstructed from the supplied images. The exact source section is retained for audit only under diagnostics; do not expose to the Agent. Source data with 2025 data-year coverage was released by EIA on October 21, 2026. See the [EIA reuse policy](https://www.eia.gov/about/copyrights_reuse.php).

## Task
Two input sheets contain eight sector-year records each. Revenue is in reverse order. Recompute the removed All Sectors, prices and changes solely from supplied values; published amounts and percentages are not answer keys. Output is five data rows by ten columns, with three-level semantic headers. Raw values preserved. Price is rounded to 2 decimals; change ratio is rounded to 3 decimals (1 decimal percentage display) using unrounded price ratios. No required color.

## Run
`python -m pip install openpyxl`

`python reference_build_gold.py` regenerates the reference.

`python evaluate.py gold_output.xlsx` checks the reference; `python evaluate.py submission.xlsx` checks an agent result. `python tests/test_evaluator.py` runs regressions. The checker safely evaluates literals and a restricted arithmetic formula subset (SUM, ROUND, same-sheet references); arbitrary Excel functions are not supported.

Discovery = instruction.txt; Guided adds only the structure locator. Expose exactly one prompt and input.xlsx; evaluator, source snapshot, and diagnostics are held out.

## Diagnostics
`diagnostics/intermediate_join_sector_year.xlsx` checks OP6; `diagnostics/intermediate_generate_all_sectors.xlsx` checks OP3; an oracle downstream prompt uses the latter workbook to complete the same final report. Run `python evaluate.py <submission> join` or `python evaluate.py <submission> totals` for the corresponding intermediate tasks. The oracle task uses the main evaluator. These are selected diagnostics, not a complete per-node ablation.

Mixed DAG: OP6 -> sector price/changes; OP3 -> total price/changes. OP1 and OP7 are independent targets. The join and aggregation can be computed independently. See metadata composition_review; output placement does not mandate execution sequence.

The task is a public demonstration with reference output. Model trials are pending.
