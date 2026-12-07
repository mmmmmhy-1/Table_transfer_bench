# Weighted Reconstruction

Source: FIRE1002.xlsx, Data worksheet, England, financial years 2010/11–2025/26. Source workbook identifies publication date 19 August 2026 and Crown copyright 2026. Source landing page: https://www.gov.uk/government/collections/fire-statistics. No external worksheets or fabricated observations used. Gold workbooks are static expected values; formulas are not required for evaluation.

Input: 32 records × 7 fields (all 16 aggregate records removed; original child records unchanged). Gold: 15 rows × 18 columns (excluding header), single Data sheet. Five vertically merged metric groups. Intermediate: 48 records × 7 fields, reconstructed all-dwellings and normalized seconds, retaining full precision.

Operations: OP3 Derived Record Generation (16 weighted totals); OP5 Field Normalization (Excel day fraction to seconds); OP1 Reshape (wide year-by-metric matrix); OP7 Header/Structural Transformation (five merged hierarchical labels).

DAG: OP3 -> OP1 (true data dependency); OP5 -> OP1 (normalized values required by output; can be fused with reshaping); OP1 -> OP7 (structural/order constraint). OP3 and OP5 commute if no early rounding; no mandatory edge between them. The reconstructed normalized intermediate is a meaningful diagnostic checkpoint; it isolates numeric reconstruction/normalization from structural reshaping.

Evaluation: exact labels, count values, year order and merge spans; compare duration values rounded to 3 decimal places. Use intermediate for diagnostic analysis, not as agent input. Source totals independently validate reconstructed counts and average times (max weighted residual < 0.000001 s). Do not assume total time equals sum of components.
