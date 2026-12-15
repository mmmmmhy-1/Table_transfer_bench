# Case B · Gender Comparison

U.S. Census Bureau, Current Population Survey, 2023 Annual Social and Economic Supplement. Table A1, taba1-all.xls. Original detail ranges C21:H27 and C32:H38 contain 84 counts in thousands. The published totals and percentages use separately rounded data. Use the retained counts throughout. The full sample sums to 271,268 thousand compared with the published 271,267 thousand.

Compare the two sexes within each age group. Provide six rows per age group, one per marital status. Merge each age label vertically across its six rows. Use a two-row header. From left to right, use "Age Group", "Marital Status", "Male", "Female" and "Gender Gap (pp)". Merge each sex heading across "Number" and "Percent", in that order. Merge the other three headings vertically across both header rows.

For each sex, divide the count by the sum of all six counts for that same sex and age. Compute Gender Gap (pp) as 100 times the female proportion minus 100 times the male proportion. Show the signed difference in percentage points as a number with one decimal place and no percent symbol. Do not add summary rows.

## Review
Give the agent only input.xlsx and one instruction file. Run with Python 3.10+ and openpyxl 3.1+.

```sh
python verify_reference.py
python test_evaluator.py
python evaluate.py submission.xlsx
```

The evaluator uses the Age Group anchor, the requested order, merged ranges, numeric values and percentage formats. Title lines and colours are optional. Local arithmetic and SUM are supported. Other Excel functions are outside the formula contract. Keep all three variants together for splitting. A and C intentionally share a target. These review examples have no agent scores.
