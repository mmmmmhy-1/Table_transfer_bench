# U.S. renewable generation mix, 2024–2025

Extract the net-generation section from EIA Electric Power Annual Table 1.1 and produce a two-year comparison for the United States and five producer sectors. The report distinguishes reported all-scale solar from PV-only production and combines utility-scale and small-scale generation on a consistent basis. Sector mix shifts measure percentage-point changes in each source's share of the same sector's total generation.

The input is the official 2025 Table 1.1 XLSX, unchanged, including its fuel-consumption and retail-electricity sections. The task uses the 19 generation rows. Totals use EIA's independently rounded figures. For example, the U.S. all-facilities total solar series is 393,343 GWh in 2025. The repository's energy case 3 uses this publication's retail sales, revenue and prices. Both cases belong to the same source family.

Use Python 3.10+ with openpyxl 3.1.x. Run these commands from the case directory.

```sh
python verify_reference.py
python evaluate.py submission.xlsx
```

The verifier checks the publisher-file digest and independently computes the reference rows from the workbook. The evaluator checks keys, layout, cell types and full-precision values with absolute tolerance 1e-7. It evaluates permitted arithmetic formulas directly and checks a numeric cache when present. The runner can call `evaluate(path)` and read `hard_task_success`. Use `input.xlsx` and exactly one instruction for an agent run. The Guided prompt adds input-location hints.

Source: [U.S. EIA, Electric Power Annual 2025, Table 1.1](https://www.eia.gov/electricity/annual/table.php?t=epa_01_01.html). [EIA reuse policy](https://www.eia.gov/about/copyrights_reuse.php).
