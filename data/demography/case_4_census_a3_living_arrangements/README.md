# Census A3 · Living arrangements of parents with children under 18

Review candidate for Table Transformation Benchmark V2.2.  No agent trial has been run.

## Source and scope

U.S. Census Bureau, CPS ASEC 2023, [Table A3](https://www.census.gov/data/tables/2023/demo/families/cps-2023.html). Use the first block of taba3.xls, not the mother and father blocks. The characteristic labels come from A and counts from C:F in rows 17–23, 34–37, 42–45 and 47–49. Counts measure parents in thousands. The source rounds individual estimates, so the four perspectives yield 62,512, 62,513, 62,515 and 62,516 thousand. Each describes the same population. Never sum them or substitute the published total.

## Reference

OP3-G1 adds four inline subtotals to the 18 observations. The checkpoint in diagnostics preserves this count-only state. OP2-D1 combines both cohabiting subgroups, derives the overall count from the four original components and divides each count by the overall row population. OP7-T1 converts section headers to merged category labels. OP7-T3 reconstructs the column hierarchy. Colour is not scored.

## Evaluation

Provide only input.xlsx and one English instruction to the agent. Run from the case directory with Python 3.10+ and openpyxl 3.1+.

```sh
python verify_reference.py
python test_evaluator.py
python evaluate.py submission.xlsx
```

The evaluator locates Category, checks labels, order, semantic merges, values and percentage formats relative to that anchor. Numeric constants, same-sheet arithmetic and SUM are supported. External references and other Excel functions are outside the task contract. The verifier recomputes counts and exact fractions independently from input.xlsx and checks the diagnostic workbook, Gold caches, canonical data and prompt pairing.
