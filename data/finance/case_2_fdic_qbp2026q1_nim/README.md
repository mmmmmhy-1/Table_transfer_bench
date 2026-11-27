# FDIC Q1 2026 — Annual NIM comparison panel (V2.2)

Source: FDIC Quarterly Banking Profile, Q1 2026: https://www.fdic.gov/quarterly-banking-profile/quarterly-banking-profile-q1-2026 . The supplied quarterly chart-data workbook is preserved byte-for-byte as input.xlsx. The official landing page identifies the Q1 2026 data release; this case uses the uploaded snapshot, not newer quarterly values. Redistribution license has not been separately verified.

## Main task
OP1-R3 + OP2-D4/D1 + OP7-T3. One output sheet, Annual NIM, 126 business records, 11 fields, two header rows, six asset-group merges. Industry is a published series. Quarterly NIM and mean are stored in percentage points, displayed with a literal %; YoY differences are in basis points. The mean is a simple mean of four quarters, not the official annual weighted NIM. No imputation. Source group order is preserved; years ascend. No OP3: no new logical summary records.

Discovery is instruction.txt; Guided appends only the source locator. Give the agent only input.xlsx and one selected instruction. Do not expose evaluation, Gold, metadata, diagnostics, or reference code. The case is a public-demo candidate, not held-out test data.

## Composition review
Four independent semantic goals, no necessary dependency edges, dependency_type=parallel. Physical implementation order does not impose a semantic DAG. The verified base panel can be used for a standalone OP1 diagnostic. No dependency-chain Oracle experiment is claimed; core coverage remains useful.

## Run
Install openpyxl. From the case folder:

    python reference_build_gold.py
    python evaluate.py gold_output.xlsx
    python evaluate.py diagnostics/intermediate_reshape_panel.xlsx reshape
    python tests/test_evaluator.py

For an agent submission, run `python evaluate.py /path/to/submission.xlsx`. The checker compares canonical business values and explicitly required structure, not color. It safely evaluates a restricted same-sheet arithmetic subset: numeric literals, cell references, + - * /, SUM, AVERAGE, ROUND. Other valid formula representations should be submitted as correct numeric values or checked with a separately validated sandboxed evaluator. No untrusted macros or code are executed. Formula result caches are not trusted by this checker.

The proposed finance case number 2 follows the earlier local RoGS candidate; confirm numbering against all local candidates before publishing. No GitHub changes made. Local checks only; no full repository validation or agent trial yet.
