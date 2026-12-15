# IRS Form 8824 — Annual Comparison (2011–2013)

Source: IRS Statistics of Income, [Business tax statistics](https://www.irs.gov/statistics/soi-tax-stats-business-tax-statistics), Form 8824 Data for Like-Kind Property Exchanges, 1995–2013; researcher-supplied 95ot8824all.xls. The three selected blocks are the source's first three years (2013–2011). The two most recent blocks carry an inconsistent filing-count row label referring to 2011. Preparation replaces the label with the neutral “Forms 8824 filed” and uses the enclosing year as the record context without altering the reported numbers. The year assignment remains a documented assumption for review.

## Task
Three independently stored annual tables become one cross-year comparison with real Taxpayer Type > Tax Year > Measure merges. All 14 numbered items are retained. The nine taxpayer/year filing counts appear in a dedicated merged statistical row between the year and measure headers, never under Frequency or Amount. Input retains the corresponding count row above its measure headers. Amounts stay in thousands of US dollars, and original fractional frequencies are preserved. Amount growth is calculated for 2012 and 2013; no filing-count amounts or growth are fabricated.

## OP and composition
OP6 J5 consolidates three logical annual tables, retaining each year/item record exactly once. OP1 reshapes year into the report's column dimension; OP2 derives amount YoY after matching cross-year facts. OP7 specifies semantic header hierarchy with actual merges. OP1 and OP2 do not require each other's results; OP7 is a presentation requirement without a data-dependency edge. OP6 integration is semantic, not a prescribed execution order; alternate key-based implementations are valid. No OP3 or OP5.

Discovery and Guided share the same task and evaluation; Guided only prepends source-region hints. Only expose input and the selected instruction to the agent. The consolidated checkpoint in diagnostics/ separates 42 numbered year-item records and nine filing counts into two logical tables and is independently reconciled to input; standalone/oracle experiments remain planned, not ready.

## Validation
Requires Python with openpyxl.
```sh
python evaluate.py gold_output.xlsx
python verify_reference.py
python test_evaluator.py
```
The evaluator locates the header block relative to its anchor, checks the semantic merge hierarchy, all source facts (including the filing-count row location, exact values and year-group merges) and derived values, numeric percent format, and rejects extra report data. Numeric values and supported safe same-sheet arithmetic formulas are accepted. Complex formula functions beyond the supported subset may need separate equivalent-formula handling.
