# Case A · Marital Status Summary

U.S. Census Bureau, Current Population Survey, 2023 Annual Social and Economic Supplement. Table A1, taba1-all.xls. Original detail ranges C21:H27 and C32:H38 contain 84 counts in thousands. The published totals and percentages use separately rounded data. Use the retained counts throughout. The full sample sums to 271,268 thousand compared with the published 271,267 thousand.

Group rows by age. After the seven original age groups, add "15-64 years", "65+ years" and "Total 15+" in that order. Each age group must contain "Male", "Female" and "Both sexes" in that order, with the age label vertically merged across the three rows. Sum corresponding counts across sexes for Both sexes. For each broad age group, sum only the mutually exclusive original age bands in its range. Count each observation once in Total 15+.

Use a two-row header. Merge "Age Group" and "Sex" vertically across the two rows, followed by "Total" over "Number". Then merge each marital status heading horizontally over "Number" and "Percent", in that order. Compute each row total from the six status counts. Divide each status count by that row total, including for summary rows. Do not average percentages.

## Review
Give the agent only input.xlsx and one instruction file. Run with Python 3.10+ and openpyxl 3.1+.

```sh
python verify_reference.py
python test_evaluator.py
python evaluate.py submission.xlsx
```

The evaluator uses the Age Group anchor, the requested order, merged ranges, numeric values and percentage formats. Title lines and colours are optional. Local arithmetic and SUM are supported. Other Excel functions are outside the formula contract. Keep all three variants together for splitting. A and C intentionally share a target. These review examples have no agent scores.
