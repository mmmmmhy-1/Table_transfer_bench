# EIA USA 2024 · Table 8 · Case 2: Consumption Profile (revision 2.6)

**Case ID:** `TTB_V2_2_EIA_USA2024_CONSUMPTION_PROFILE_OP2_OP7_002`

**Task revision:** 2.6 (benchmark framework remains 2.2; calculation and output contract unchanged from 2.3)

**Source:** U.S. Energy Information Administration (EIA), *United States Electricity Profile 2024*, [Table 8 (1990–2024)](https://www.eia.gov/electricity/State/unitedstates/state_tables.php). The source statistics are public domain under the [EIA reuse policy](https://www.eia.gov/about/copyrights_reuse.php).

## Input → output

The input `8. Sales` worksheet contains the 1990–2024 Sales (MWh), Revenue (thousand USD) and Customers (accounts) sector blocks with descending year columns and authentic `NA` markers. Its numeric observations and neutral source note are unchanged from revision 2.3. The `source_family_id: EIA_SEP_USA_2024_Table8` remains available for dataset-level family-grouped split isolation.

Crucially, **calculate Total Sales and Customers by summing the five applicable sector observations, not by using the published Total row**. For 1992, reconstructed Sales exceeds published Total by 22 MWh; this is an input reporting discrepancy, not an error in the revised Gold. NA sectors are excluded from sums; they never become zero-valued sector observations. Other ends in 2002 and Transportation begins in 2003.

The Gold output is **one `Consumption Profile` sheet, 35 annual Year rows ascending (1990–2024), 28 columns A:AB, 6 required semantic header merges**. The five metric groups are Sales Share (%), Customer Share (%), Usage per Customer (MWh/customer), Usage Index (US=100), **YoY Usage Growth (%)**. The last group includes 6 sectors including Total. Derived totals in Usage/Index/YoY always use recomputed national Sales/Customers. All stored values are full precision; displayed decimals are 0.00% / 0.00000% / #,##0.00 / #,##0.0 / 0.00%.

## Operations and dependencies

- **OP2 / D1 ×5:** sales share, customer share, usage per customer, usage index, and **year-on-year growth of usage per customer**.
- **OP7 / T3 ×1:** five parent groups with sector children and physically merged Excel headings, plus vertically merged Year.
- **DAG:** `derive_usage_per_customer → derive_usage_index` and `derive_usage_per_customer → derive_yoy_usage_growth`.
- The year-on-year growth requires aligned *current and preceding year* usage ratios; 1990 and the first Transportation observation in 2003 have no valid prior-year baseline and stay blank. 2003 Transportation must not borrow 2002 Other.
- Source parsing/NA constraints do not independently earn OP1/OP5/OP6 tags under taxonomy revision `2026-11-19-semantic-boundaries`.

## Prompt and evaluation

Give an agent `input.xlsx` and **only one** of `instruction.txt` (Discovery) or `instruction_guided.txt` (Guided). Never disclose Gold/evaluator to the tested agent. `evaluate.py` uses task input only, independently recomputes all expected totals and metrics, validates 764 numeric values and 181 genuine blanks, checks the 35 years, merges, formats, derived national totals, source attribution, and scans full used range for stray data. Numeric comparisons have a strict relative tolerance (1e-9; shares have zero absolute tolerance). Safe same-sheet `IF/IFERROR/ROUND/SUM` and arithmetic formulas are supported; formulas with incorrect rounding fail normal value tests. Formula cache may be absent, but must agree when supplied.

```bash
# Python 3.11+; no third-party dependencies or pip install needed.
python build_gold.py              # regenerate gold_output.xlsx FROM input.xlsx
python evaluate.py gold_output.xlsx
python evaluate.py path/to/submission.xlsx
python test_evaluator.py          # direct OOXML mutations; positive/negative tests
```

`build_gold.py`, `evaluate.py` and `test_evaluator.py` are all Python-standard-library-only. `build_gold.py` does not use the checked-in Gold as a template; it parses `input.xlsx` and independently writes a fully styled one-sheet OOXML workbook including cached formulas. `requirements.txt` intentionally has no installable requirements, so a fresh Python 3.11+ environment can run all the commands above. The output contract (values, formulas, formats, and structure) is unchanged from 2.3 and 2.4. The evaluator intentionally evolved: 2.4 broadened acceptance of valid notes and formats; 2.5 prevents false EIA source attribution, implements actual Excel section order (positive; negative; zero; text), and pins ZIP creator metadata for cross-platform SHA-256 reproducibility. The regression suite covers positive/negative attribution examples, valid three-numeric/four-section formats, numeric decorative titles, and spurious `Year` notes. A standalone `EIA` string or a denial such as `Data not provided by EIA` does not meet the explicit source-note requirement. Revision 2.6 evaluates the positive source clause independently: a following explanation such as `NA means not applicable, not provided by EIA` does not cancel a preceding `Source: EIA Table 8`. A note that solely denies EIA provenance is still rejected. Valid examples include `Source: EIA Table 8` or a labeled note `U.S. Energy Information Administration (EIA), Table 8`. The checker permits arbitrary pre-header decorative numbers within A:AB; it rejects numeric extra-year rows after the table and extra table columns. This intentional decoration allowance is not a general check for hidden pre-header data.

## Release quality and remaining constraints

- Gold independently recalculated from `input.xlsx`; positive and adversarial evaluator regression tests run with Python stdlib only.
- Human assessment of case taxonomy and real agent trial are **not yet completed**; do not label as benchmark-saturated or agent-validated.
- Audit history: revision 2.3 changed the national aggregation contract and added the fifth metric, so it is not score-compatible with 2.2. Revision 2.4 repaired evaluator false rejections and clean-room reproducibility. Revision 2.5 strengthens attribution semantics, corrects Excel numeric-section interpretation and makes ZIP creator bytes platform-invariant; revision 2.6 avoids false rejection when valid source attributions are followed by unrelated disclaimers; revisions 2.3–2.6 retain the same output contract.
- Source-family split isolation must be enforced by dataset-level split scripts, not just declared in metadata.

## Independent Gold verification

Run from the repository root:

```bash
python -m scripts.check_gold --case case_2_eia_usa2024_consumption_profile
```

The verifier reads the supplied Input and Gold workbooks and recomputes the report values independently of the submission evaluator.
