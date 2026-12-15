# Case B · Income and Spending

BLS Consumer Expenditure Surveys, Table 1203, 2025. Top-level expenditure means from B:K in rows 56, 187, 193, 344, 395, 456, 482, 518, 524, 530, 536, 542, 548 and 554. Remove published totals and shares. Add characteristics from rows 4, 13, 16 and 19 and signed income means in rows 576 through 606 at five-row intervals. Permute groups independently.

Source flags use this workbook's legend. Numeric b/ warnings refer to RSE of 25% or more. The text c/ means too small to display. No d/ cells occur in the selected ranges. Derived values carry no official RSE. Component sums may differ from independently rounded published totals. Balance in Case B is a pretax difference, not measured savings.

Give the agent input.xlsx with just one English instruction file. Keep this source family in a single split. The intermediate workbook in diagnostics is for reviewers. The grader checks ordered labels, values, b/ markers, percentage scale and required merges relative to each header. Colour is ignored. Python 3.10+ and openpyxl 3.1+ are required.

```sh
python verify_reference.py
python test_evaluator.py
python evaluate.py submission.xlsx
```

Review candidate, no model runs.
