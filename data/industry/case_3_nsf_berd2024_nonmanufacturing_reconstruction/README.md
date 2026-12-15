# BERD 2024: reconstruct an official R&D funding report

This is a reverse-designed table-transformation case. The target is the genuine, continuous **Nonmanufacturing industries** section of NCSES BERD 2024 Table 42. Its unequal-depth column header and industry tree come from the official publication. The input is a benchmark-designed account extract, not an official NCSES input template.

## Task and structural difficulty

The agent combines a compact monetary matrix with an independently ordered industry directory, an account register, and a sparse quality register. It converts thousands of dollars back to the publication's millions, attaches qualifiers by the complete industry/account key, and reconstructs one report. The delivered Gold has 28 data rows, 18 physical columns, and three header rows. Eight of those physical columns are narrow publication qualifier slots, not extra estimates.

The column tree is genuinely unequal-depth: the company-funded branch has three leaves, while the others-funded branch has two direct leaves and a third branch subdivided by government funding. The row tree has four semantic levels, for example Nonmanufacturing → Professional/scientific/technical services → R&D services → Biotechnology. The task does not manufacture complexity by repeating years or panels.

The 224 published estimates comprise 180 numbers, 39 `D` markers and five `*` markers; 26 numbers are genuine zeros. There are 15 `i` and two `r` quality flags, and 207 genuinely empty quality cells. Published totals remain independent observations: the official footnote says rounded details need not add to totals.

## Source and adaptation

- [Official BERD 2024 publication](https://ncses.nsf.gov/surveys/business-enterprise-research-development/2024).
- [Official Table 42 XLSX](https://ncses.nsf.gov/pubs/nsf27300/assets/data-tables/tables/nsf27300-tab042.xlsx) and [PDF](https://ncses.nsf.gov/pubs/nsf27300/assets/data-tables/tables/nsf27300-tab042.pdf).
- Source worksheet: `Table 42`; native header `A4:R6`; continuous target body `A52:R79`. The PDF independently supplies the marker definitions and rounding note.
- Original XLSX SHA-256: `b1acb7f6c6c4a461af5ccd1d243d37d9f6402cf5185c532bea1389f152ed1477`.
- Numeric input amounts equal official million-dollar values multiplied by 1,000. This reversible unit change does not imply greater measurement precision. No official amount is recomputed from another amount.
- The original labels, values, flags and hierarchy are retained. NAICS identifiers are represented as text. Blank source flag slots become genuine empty cells. Colors and source pagination are removed; original row indentation becomes explicit two-space indentation.
- NSF's [web policies](https://www.nsf.gov/policies/digital) describe the public-domain status of most government-produced text. This case uses NCSES/Census statistical facts and attributes their source; it includes no NSF logo or third-party imagery.

## Run and verify

Python 3.10+ and `openpyxl>=3.1,<4` are required. No other case files, network access, or repository checkout are required at runtime.

```bash
python -m pip install "openpyxl>=3.1,<4"
python verify_reference.py
python evaluate.py gold_output.xlsx
python evaluate.py /path/to/submission.xlsx
```

`evaluate(path)` returns a dictionary containing `hard_task_success`, `errors`, and `checks`; its CLI exits 0 for a pass and 1 for a rejection. It derives the expected report from the pinned input, not from Gold. The separate verifier embeds facts independently extracted from the official source and checks both input and Gold without importing the evaluator. It also verifies file hashes and the Guided/Discovery relationship. Its optional `--source` argument checks a locally downloaded official XLSX against the source SHA-256 and extracted facts.

Numeric cells or ordinary same-sheet arithmetic formulas are accepted. The evaluator independently calculates the supported arithmetic, parentheses, references, `SUM`, `MIN`, `MAX`, `ABS`, `ROUND`, `COUNT`, and `AVERAGE`, checks a present cached result, and rejects external references, cycles, unsupported expressions, text numbers, and Boolean/date substitutes. Numeric display must use General or ordinary integer formatting: percentage, scale-changing, date, scientific, conditional or value-hiding formats are rejected. Color sections and ordinary accounting padding remain cosmetic. It accepts report translation, ordinary styling changes, leading-space or Excel-indent row trees, and empty formatting far outside the report. Semantic merges, qualifiers, missingness and record coverage are checked.

## Instructions and release state

Use only `input.xlsx` plus `instruction.txt` for the primary Discovery task. `instruction_guided.txt` is a separate diagnostic track: input-location hints are prepended to the exact Discovery text, with no additional output constraints. Do not show both tracks together or expose reviewer files to a tested agent.

The package contains exactly eight files. `metadata.json` records source evidence, operation contracts and integration details. The intended operations are OP5-N3 unit normalization, OP6-J1 industry association, OP6-J4 qualifier association, and OP7-T3 hierarchy reconstruction. No OP1 pivot or new arithmetic-derived attribute is claimed. L4 is a composition/structure label, not an empirical accuracy measurement. This release is a review candidate; no independent human approval or isolated real-agent success is claimed.
