# Housing · Housing Reliability

Source is the supplied BLS Consumer Expenditure Surveys workbook cu-all-detail-2025.xlsx, Table 2500, A816:B2353. Annual amounts are USD per consumer unit. Survey tags indicate weekly Diary or quarterly Interview reporting. No tag means no assigned code. Preserve b/ (too small to display), d/ (no data reported) and n.a. (not applicable).

## Benchmark protocol
Give the agent input.xlsx and one instruction file only. Keep the two variants in the same split. The input requires XLSX indentation. CSV conversion would discard it. The intermediate workbook has one record per full path and retains raw labels and measures. It is a diagnostic reference only.

Save submission.xlsx with one sheet named "Housing Reliability". Use the following two-row header groups and fields in order. Merge each multi-column group across its fields.

- Housing: Item
- Expenditure: Mean (USD), Share (%)
- Survey Statistics: SE (USD), RSE (%), Reporting (%), Reliability
- Classification: Ancestor Path

Preserve complete item labels including survey tags. Join the ancestors from Housing to the immediate parent with " > " in Ancestor Path, retaining their survey tags. Leave the root path empty. Keep all three main-table rate fields on the original 0–100 scale with ordinary numeric formatting. Reporting (%) is Percent Reporting.

Classify each item by its published RSE. Use "No data reported" for d/, "Use with caution" for numeric RSE of 25 or more, and "Standard" for lower numeric RSE.

Below the main table on the same worksheet, merge the title "Statistical Reliability Summary" across three columns. Directly beneath it use Reliability, Item Count and Share. List Standard, Use with caution, No data reported and Total in that order. Count all nodes including the root and intermediate groups once each. Divide each count by the total number of items, including missing estimates. Keep full precision and format these summary shares as Excel percentages with two decimal places.

## Checks
Run in this directory using Python 3.10+ with openpyxl 3.1+.

```sh
python verify_reference.py
python test_evaluator.py
python evaluate.py submission.xlsx
```

The evaluator anchors each block by its heading and grades ordered fields, merges, numeric values, scales and status markers. Colours are ignored. Use static values or the formula subset in instruction.txt. The reference verifier checks cached values independently. This review candidate has not undergone an agent trial.
