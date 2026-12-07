# Local audit

- Input SHA-256: c352201c2558fa10533188d9b5fd9bcda777276d9bd02f17a08bf52771313842 (byte-identical to uploaded workbook).
- 61 unique series IDs, 793 original numeric indexes, 13 chronological quarters. All index values matched cell by cell to source.
- 48 immediate parent links, 13 no-parent roots. Parent relationships checked against indentation and series-ID prefixes. Duplicate item names preserved.
- Gold has one sheet, 61 data rows, 21 columns, 18 actual merged ranges.
- 170 formula caches independently matched the computed results, including 122 QoQ/YoY and 48 gaps. Recalculation and rendered preview checked.
- Four reference evaluations passed (main and three diagnostics); 14 mutation/equivalence regression tests passed.
- Guided prompt differs only by appended source locator.
- Official Stats NZ release reports Maori Q3 quarterly 0.3% and annual 2.9%, matching rounded recalculation of the overall index. All 793 source indexes are checked against the supplied extract, not independently against a full official download.
- Date convention explicitly specified; root-parent rule is task-defined. No actual agent runs, full repository-wide schema/catalog validation, or license verification.
- Checker accepts constants and simple safe same-sheet arithmetic; unsupported Excel functions or unusual equivalent number formats are a current limitation.
