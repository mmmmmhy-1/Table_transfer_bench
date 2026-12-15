# USDA ERS nominal expenditures — hierarchical annual analysis

Source: researcher-supplied nominal_expenditures.xlsx, USDA ERS Food Expenditure Series, revision June 2026. All 1997–2025 annual observations and original revision/source notes are retained. The four published Total columns were removed in data preparation; their differences from sums of rounded detail values are not errors in the benchmark. All Gold totals are computed solely from retained detail. Amounts remain millions of nominal US dollars.

Input has a flat semantic column header (S0; title and notes are decorative merged cells). Gold has three semantic header levels (S1/S3): Food/Alcohol > At Home/Away from Home > detailed expenditure fields, Total, Share (%). Year spans three header rows. Each share uses the sum of the two totals in its own category, not a food-plus-alcohol denominator.

OP2 derives totals and OP2 derives shares, with a genuine data dependency from totals to shares. OP7 is independent of the numerical calculation. The checkpoint in diagnostics/ contains the original flat detail plus computed totals; no shares. It is independently verified. A dedicated composition/oracle diagnostic experiment is planned, not ready. Discovery and Guided share an identical task and scoring; Guided prepends source-region hints. Only expose input.xlsx and the selected prompt to agents.

Run:
```sh
python verify_reference.py
python evaluate.py gold_output.xlsx
python test_evaluator.py
```
The evaluator uses a relative semantic header anchor, validates the required hierarchy, source facts, recomputed totals/shares, percentage formatting and notes; accepts numeric values or supported safe arithmetic formulas. Formula support is not a full Excel engine.
