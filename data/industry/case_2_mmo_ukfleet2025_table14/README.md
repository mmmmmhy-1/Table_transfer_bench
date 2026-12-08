# case_2_mmo_ukfleet2025_table14

## Summary
This V2.2 benchmark case is adapted from the UK Sea Fisheries Statistics 2025 report (Table 1.4). The task converts a complex wide table into a single-sheet analytical output with derived share fields and benchmark-defined aggregate cohorts.

The supplied input reconstructs a screenshot. The official [UK Sea Fisheries Statistics release](https://www.gov.uk/government/statistics/uk-sea-fisheries-annual-statistics-report-2025) lists both Fleet tables. This case shares a source family with Table 1.3 to keep them together when assigning data splits.

## Operations
- OP1:R3 — multi-dimensional reshape (construction cohorts from columns to rows; metrics from rows to columns)
- OP2:D1 — derived percentage fields
- OP3:G3 — generate cohort-group aggregate rows
- OP7:T3 — rebuild hierarchical header / merged structure

## Output schema
Country | Construction cohort | Number | Gross tonnage | Engine power (kW) | All fleet share (%) | Known-year fleet share (%)

## Important rules
- Known-year fleet share excludes the Unknown cohort from the denominator.
- For the Unknown row, Known-year fleet share is blank.
- Aggregate rows are benchmark-defined, not directly present in the source.

The Discovery instruction describes the task. The Guided instruction adds input worksheet, header, and block locations. Both use the same source-derived evaluator.

```bash
python data/industry/case_2_mmo_ukfleet2025_table14/evaluate.py data/industry/case_2_mmo_ukfleet2025_table14/gold_output.xlsx
```

## Independent Gold verification

Run from the repository root:

```bash
python -m scripts.check_gold --case case_2_mmo_ukfleet2025_table14
```

The verifier reads the supplied Input and Gold workbooks and recomputes the report values independently of the submission evaluator.
