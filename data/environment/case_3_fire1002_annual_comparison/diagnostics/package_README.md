# Annual Comparative Analysis

Source: FIRE1002.xlsx, Data worksheet, England, financial years 2010/11–2025/26. Source workbook identifies publication date 19 August 2026 and Crown copyright 2026. Source landing page: https://www.gov.uk/government/collections/fire-statistics. No external worksheets or fabricated observations used. Gold workbooks are static expected values; formulas are not required for evaluation.

Input: 48 records × 7 fields, unchanged values and original ordering. Gold: 16 annual records × 11 columns plus 4 period records × 5 columns. Both blocks on Data; primary A1:K17, blank row 18, title A19, summary A20:E24. Intermediate: annual aligned counts and normalized total response times, 16 records × 7 fields.

Operations: OP5 Field Normalization; OP1 Reshape (one annual row from three categories); OP2 Derive Column (share, gap, two YoY rates); OP3 Derived Record Generation (four pooled period records, placement=separate_block, evaluation=block_relative).

DAG: OP1 and OP5 are independent/commuting transformations; both supply aligned and normalized figures to OP2 and OP3 (true data dependencies in the chosen representation). OP2 and OP3 are parallel branches: summary uses underlying aligned counts and times rather than averaging derived annual rates or gaps. Placement of summary below annual output is a layout constraint only. Intermediate is a meaningful checkpoint for alignment and normalization; it supports isolating these errors from downstream annual calculation and period aggregation.

Evaluation: annual block keyed by Financial Year and period block keyed by Period. Exact counts, labels and keys; blank first YoY values; numeric percentages as fractions (two-decimal percent display), durations in seconds (three-decimal display), full precision retained. Compare numeric values at displayed precision or with consistent tolerance. Period block relative to its title/header, not a second sheet. Do not classify as OP6; no relational join of independent data tables. No extra operations credited merely for formatting.
