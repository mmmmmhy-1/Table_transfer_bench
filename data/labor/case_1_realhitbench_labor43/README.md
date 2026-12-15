# RealHiTBench labor43 — public review example

**Case ID:** `TTB_V2_1_RHB_labor43_OP1_OP2_001`

Source: [RealHiTBench](https://github.com/cspzyy/RealHiTBench), original table `labor43` (`labor-table43.html`). The input XLSX reconstructs the provided HTML with its original six fields and eight Company merge regions; the worker names are demonstration placeholders. The source dataset is documented as CC BY-NC 4.0; maintain upstream attribution and noncommercial conditions.

**Task:** OP1 (R3 grouped multi-field unpivot) + OP2 (derive company employee count and individual skill count) + OP7 (T1 semantic group merge reconstruction). Input structure tags: S2, S3. Output: 52 data rows, six columns, 42 employees, 11 companies, 48 Skill occurrences and 48 Area occurrences. Company / Company Employee Count merge by company; Name / Employee Skill Count merge by employee. Singleton Skill or Area values merge over multirow employee blocks. Skill and Area are independent lists: visual alignment does not imply a one-to-one skill/area pairing.

Only provide `input.xlsx` and `instruction.txt` to agents. Hold back `gold_output.xlsx`, `gold_canonical.json`, and `evaluate.py` for scoring. The gold is openly published and **not** a held-out test example.

## Files

`input.xlsx`: source-derived XLSX; `instruction.txt`: agent instruction; `metadata.json`: source provenance and operation DAG; `gold_output.xlsx`: reference workbook with numeric count formulas and caches; `gold_canonical.json`: expected values and merge ranges; `evaluate.py`: strict deterministic evaluator.

## Check

```bash
python data/labor/case_1_realhitbench_labor43/evaluate.py data/labor/case_1_realhitbench_labor43/gold_output.xlsx
python scripts/validate_annotations.py
```

Excel semantics: F7:F8 is vertically merged for demo name 6's Manchester, whose Skill values occupy two separate rows. OP7 covers the required transformation from source Company groups to output company/employee/list group representations. The 2026-11-19 source-grounded review retains only OP1 -> OP7: company and skill counts are computed directly from original employee entries, and their values do not determine group membership or merge span. The two OP2 nodes are independent branches. Input and final Gold are unchanged; the evaluator now ignores styling-only empty extents.

The evaluator checks exact values, row order, grouping and merges, with limited support for valid uncached COUNT formulas.

## Agentic instruction tracks (V2.2)

- **Main / Discovery:** pass only `input.xlsx` and `instruction.txt` to the agent. Prompts state business requirements and output invariants without revealing unnecessary coordinates, original-data totals or sample answers.
- **Guided diagnostic:** use `instruction_guided.txt` *instead of*, never together with, the Discovery prompt; report results separately. Do not add guided examples to the main leaderboard.
- **Gold / Evaluator:** reference layout is illustrative where the main prompt does not prescribe a location; this case's evaluator checks specified business semantics, values and required merges, including supported uncached numeric formulas.

See [agentic prompt authoring](../../../docs/benchmark_standard_v2.2_zh.md#prompts). These public examples must not be counted in a held-out test set.


## Local standards review — 2026-11-19

Both counts are computed directly from original employee entries, independently of expansion. OP7 encodes the employee/company blocks of the expanded report; count values do not determine membership or merge span. Only reshape -> group reconstruction is retained, not a required execution order.

Metadata records each node's four-part semantic contract, evidence-backed DAG rationales, node count and longest dependency path. `diagnostics/semantic_checkpoints.json` preserves source-grounded semantic states and checks against final Gold; these are researcher assets, not extra catalog examples or mandatory Agent steps. Input and final Gold are unchanged.

Guided has exactly the Discovery business contract with only source locations prepended.

Past model scores cannot be reused as results for revised prompts/checkers. No new model/API experiment has been run; human research review is pending.
