# RoGS 2026 Table 9A.1 — OP1 + OP2 + OP7 (V2.2 preview)

Input: rogs-2026-partd-section9-emergency-services-data-tables_0.xlsx. [Productivity Commission data tables](https://www.pc.gov.au/ongoing/report-on-government-services/emergency-management/emergency-services/)

**Research case design.** One independent transformation case; not 10 near-duplicate yearly cases. English Discovery and Guided business instructions are provided separately. Do not expose Gold, diagnostic files or reference code to an evaluated agent.

- **Domain:** finance.
- **Source:** Australian Productivity Commission, Report on Government Services 2026, Table 9A.1.
- **OP1-R3:** 10 repeated year sections and nine jurisdiction columns to one 90-record annual panel; 18 original source measures per record.
- **OP2-D4:** within-jurisdiction year-on-year growth of published Total revenue ($m).
- **OP7-T3:** rebuild grouped merged business headers, preserving distinct levels of grants, levies, other sources and percent shares.
- **Exact facts preserved:** 1570 numbers and 50 literal `..` markers (Not applicable). The six published revenue share measures remain *percentage points*, not Excel fractions. The `Aust` source series is retained as published.
- **Dependence review:** `parallel`; no necessary semantic dependency edges among these three OP objectives. An implementation may compute growth after reshaping, but that does not entail a business-data dependency.
- **Intermediate:** `diagnostics/intermediate_reshape_panel.xlsx` is a verified **OP1-only flat panel**. It is a diagnostic checkpoint, not a required Agent intermediate file. No full ablation suite is claimed.
- **Source caveats:** all years adjusted to 2024-25 dollars, notes warning about major bushfire events and jurisdiction comparability; original caveats are in Source Notes.
- **Licence:** this attached workbook's reuse rights are not independently verified, so the example is a candidate preview rather than an assertion of unrestricted redistribution.

## Evaluate

```bash
python evaluate.py gold_output.xlsx
python evaluate.py submission.xlsx
python tests/test_evaluator.py
```

The independent evaluator derives expected data from **input.xlsx**, not by blindly comparing bytes to the Gold. It checks original value preservation, correct chronological jurisdiction pairing, derived YoY, two-tier header semantics/merges, and coverage of the source notes. Its constraints match the Discovery business prompt.
