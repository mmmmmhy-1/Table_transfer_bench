# EIA USA 2024 — Case 1: Retail Price Dynamics (V2.2)

**Case ID:** `TTB_V2_2_EIA_USA2024_PRICE_DYNAMICS_OP2_OP7_001`

**Source:** U.S. Energy Information Administration, *United States Electricity Profile 2024*, Table 8, *Sales to ultimate customers, revenue, and average price by sector, 1990 through 2024*.

**Official data:** https://www.eia.gov/electricity/State/unitedstates/state_tables.php

**Source family:** `EIA_SEP_USA_2024_Table8` — all future same-table cases/diagnostics must share this value.

## Independent semantic operations (2026-11-19 boundary review)

- **OP2 (D1), annual retail price:** `100 × Revenue (thousand USD) / Sales (MWh)` for each available sector/year, including the nationwide Total; keep full numerical precision.
- **OP2 (D1), year-over-year change:** `Price(year, sector) / Price(previous year, same sector) − 1`, only for comparable observations.
- **OP2 (D1), premium vs US:** `Price(year, sector) / Price(year, Total) − 1`; do not average sector prices for Total.
- **OP7 (T3), semantic hierarchy:** construct a real two-row header with merged metric parents **Price / YoY / Premium** and their appropriate sector children, plus a two-row Year header.

**True dependency DAG:** `OP2(price) → OP2(YoY)` and `OP2(price) → OP2(premium)`; **OP7 is parallel**. This is a **mixed** dependency structure, *not* a fabricated four-operation chain. OP1 is **not** tagged merely for extracting/transposing source coordinates because no independently required output preserves a reshaped set of Sales/Revenue facts. Source `NA` handling is mandatory, but **not OP5** here: it does not produce an independent normalized attribute. OP6 is not independently required. Input structure is **S2+S4**: metric-section/sector row grouping in irregular stacked blocks. The four existing Input merges are only title/note decoration, so they are **not S3**. The output has real **S1+S3** metric/sector header hierarchy. See `metadata.json` `taxonomy_review`, `semantic_contracts`, and `composition_review` for boundaries, dependencies and invariants.

## Input, output and evaluation

`input.xlsx` retains authentic **1990–2024** Sales / Revenue / Customers values from EIA Table 8, with 525 numeric and 105 `NA` observations. The already-published Average Price block and source Percent Share columns were removed to prevent answer leakage. The source year columns remain in their original descending order. Nothing in source values is randomly altered.

`gold_output.xlsx` is a **single-sheet** report, `Price Dynamics`: one row per year, ascending, and exactly the three named metric groups in the prescribed sector order. It contains 175 valid prices, 169 YoY values, 140 relative premiums and 111 genuinely blank unavailable cells; price display is `0.00`, percentages are Excel fractional numbers displayed as `0.00%`. Other applies through 2002; Transportation begins in 2003. The **2003 Transportation YoY** is blank. Price values were separately checked against published two-decimal EIA values.

**Discovery**: supply only `input.xlsx` and `instruction.txt` to the agent. **Guided diagnosis**: substitute `instruction_guided.txt` (do not supply both prompts). Both tracks share the same final-output contract and evaluator. Keep `gold_output.xlsx`, `build_gold.py`, `evaluate.py` and Metadata away from the agent during assessment.

```bash
python build_gold.py                # regenerate reference Gold from distributed Input
python evaluate.py gold_output.xlsx # reference self-test
python evaluate.py submission.xlsx  # evaluate an agent result
```

The independent evaluator derives expected results from **Input**, not Gold; checks years, fields, source attribution, real semantic merges, formats, formulas, numerical precision and missingness. Same-sheet arithmetic formulas and equivalent numeric values are accepted; cosmetic titles are not scored. Automated Gold PASS, separate error-injection FAIL and semantic-equivalence PASS are required for release review.

## Composition diagnosis & status

The **annual price** matrix is an independently verifiable semantic checkpoint. A future diagnostic may provide an oracle-correct price state to test YoY and premium computations separately. The diagnostic is marked **planned**. `gold_canonical.json` records the evaluated values and merge ranges of the final reference workbook.

This is a **review case**, not a held-out benchmark test or a completed agent experiment. Formal independent human review and agent trials are pending. EIA releases its published statistical data for reuse under its [reuse policy](https://www.eia.gov/about/copyrights_reuse.php).

## Independent Gold verification

Run from the repository root:

```bash
python -m scripts.check_gold --case case_1_eia_usa2024_retail_price_dynamics
```

The verifier reads the supplied Input and Gold workbooks and recomputes the report values independently of the submission evaluator.
