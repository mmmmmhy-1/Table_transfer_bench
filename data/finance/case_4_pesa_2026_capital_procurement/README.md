# UK public sector capital procurement reconciliation

Translate two HM Treasury schedules into one annual report. The five-tier header distinguishes institutions that report identically named assets. Published income links procurement to expenditure on services. A signed reconciliation difference preserves the effect of rounding.

## Source and adaptation

HM Treasury, *Public Expenditure Statistical Analyses 2026*, Chapter 5, Tables 5.6 and 5.3, published 16 July 2026. Estimates are current-price £ million. [Publication](https://www.gov.uk/government/statistics/public-expenditure-statistical-analyses-2026) · [Chapter 5 workbook](https://assets.publishing.service.gov.uk/media/6a5772f59e63154454413701/PESA_2026_CP_Chapter_5_tables.xlsx) · [Explanatory report](https://assets.publishing.service.gov.uk/media/6a608addf869f6a53d0c89ef/PESA_2026_Accessible.pdf) · [Open Government Licence v3.0](https://www.nationalarchives.gov.uk/doc/open-government-licence/version/3/)

The input places 24 selected source lines on one worksheet. Merged cells make their original institutional and accounting parents explicit. Line names, the five financial years and all 120 numeric or marker observations come from the published workbook. C:G in each source sheet map to F:J in the input. Rows 3–14 come from 5_6 rows 25, 28–30, 32–35 and 37–40. Rows 15–26 come from 5_3 rows 18–20 and 22–30. The report's Annex A.31 defines a dash as no data and zero as an observation rounded to zero. Annex A.32 notes that rounded components may not sum to published totals.

## Use and verification

Give the solver only `input.xlsx` and one instruction. The Guided version prefixes the Discovery task with input locations. Reviewers may use Python 3.10+ and openpyxl 3.1.5.

```sh
python -m pip install openpyxl==3.1.5
python evaluate.py submission.xlsx
python verify_reference.py
python verify_reference.py --official PESA_2026_CP_Chapter_5_tables.xlsx
```

The evaluator rebuilds the expected amounts from the pinned input, checks exact integer values and the hierarchy, and allows the whole table to move. The default verifier checks Gold. The optional official-file check also checks the published file's SHA-256 and every selected source observation, line label and year. For example, 2023–24 shows 123,292 on services against 97,677 net procurement and 25,616 in grants, leaving −1. In 2025–26, central-government intangible assets contribute a positive 133 to signed income. The five-year aggregate sums published annual amounts.
