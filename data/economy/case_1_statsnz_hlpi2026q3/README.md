# Stats NZ HLPI 2026 Q3 — Table 1.03

V2.2 review candidate: OP1-R3, OP2-D1, OP5-N1, OP7-T3. One output sheet, 13 quarterly records and 19 fields. Retains all source rates and series identifiers.

## Run
Install `openpyxl`; run `python evaluate.py submission.xlsx` from the case directory. The main agent receives only `input.xlsx` and one prompt track, never this file, Gold or diagnostics. Rebuild via `python reference_build_gold.py`; run `python tests/test_evaluator.py`. The checker independently derives expected values from source series IDs. It accepts numeric results or supported simple subtraction/ROUND formulas; arbitrary equivalent formula support is not implemented.

## Composition
Four parallel semantic nodes; no necessary dependency edges. The verified OP5 standalone checkpoint can be checked with `python diagnostics/evaluate_normalize_quarters.py diagnostics/intermediate_normalize_quarters.xlsx`. This does not constitute a dependency-chain oracle experiment.

## Provenance
Supplied workbook is unchanged. Stats NZ release: https://www.stats.govt.nz/information-releases/household-living-costs-price-indexes-september-2026-quarter/
The six series shown in the official annual-change table agree across all 13 quarters (78 comparisons); other values were checked against the uploaded file. The original producer of the date import artifact is not established.  No agent experiments have been run.

This work is based on/includes Stats NZ’s data which are licensed by Stats NZ for reuse under the Creative Commons Attribution 4.0 International licence. [Stats NZ reuse policy](https://www.stats.govt.nz/about-us/copyright/). The example includes derived reports.
