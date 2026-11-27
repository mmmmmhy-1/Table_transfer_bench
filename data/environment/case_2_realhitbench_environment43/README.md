# RealHiTBench environment43 — OP1 + OP7 + OP3

**Case ID:** `TTB_V2_2_RHB_environment43_OP1_OP7_OP3_001`

**Source:** RealHiTBench (original table `environment-table43.html`, table identifier `environment43`), [official repository](https://github.com/cspzyy/RealHiTBench), [dataset](https://huggingface.co/datasets/spzy/RealHiTBench). Source table is categorized as *environment* in RealHiTBench; this project's domain is **environment**, following the original RealHiTBench source category and the benchmark's chosen domain classification. The experiment concerns animal genotype and treatment. Source dataset license: **CC BY-NC 4.0**; attribution retained.

**Task:** Convert 67 animal-level records into a wide, two-level treatment header format, retaining every ID and measurement. For each of the three observed genotype/group combinations, compute three new statistic rows (Mean, sample SD, SEM), separately for Vehicle and Fluoxetine.

- `input.xlsx`: 67 original animal records, with precomputed `average`, `stdv`, `sterror` rows and blank separators removed.
- `instruction.txt`: the English main/Discovery task instruction.
- `instruction_guided.txt`: the same task with input worksheet, header, data range, and column locations supplied.
- `gold_output.xlsx`: the target, with treatment parent headers, 35 aligned individual-data rows and 9 generated summary rows (18 calculated cells).
- `metadata.json`: source information, operations, structure and evaluation rules.
- `evaluate.py`: deterministic structural, content and statistics check for the proposed output workbook.
- `build_gold.py`: reproducible source-to-case generator, which reads the committed `input.xlsx` and regenerates the reference output including cached formula values.

**Grouping:** `WT / Control`, `WT / Stress`, and `FGF2KO / Stress`. Do **not** introduce `FGF2KO / Control`: the source has no such observations. In each treatment, animals are distinct and unpaired; side-by-side display is not a matched measurement.

**Statistical conventions:** Sample standard deviation uses `n-1`; `SEM = STDEV.S / SQRT(N)`. Original published summaries were used to audit the constructed reference and are **not** part of the input. Empty cells in the shorter treatment list must not be treated as zero.

Check the provided Gold:

```bash
python data/environment/case_2_realhitbench_environment43/evaluate.py data/environment/case_2_realhitbench_environment43/gold_output.xlsx
```

For the main benchmark, give an agent **only `input.xlsx` and `instruction.txt`**; withhold Gold and evaluation scripts. This is an openly released *public demo* and **not** a held-out test instance.


## Local standards review — 2026-11-19

Mean, sample SD and SEM are calculated directly from long source cohorts; pivot -> statistics was implementation order. Reconstructed row-section groups include the new statistic record identities, giving generate_statistics -> construct_hierarchy. Header reconstruction itself is parallel.

Metadata records each node's four-part semantic contract, evidence-backed DAG rationales, node count and longest dependency path. `diagnostics/semantic_checkpoints.json` preserves source-grounded semantic states and checks against final Gold; these are researcher assets, not extra catalog examples or mandatory Agent steps. Input and final Gold are unchanged.

The Guided variant supplies locations for the single flat input table. It serves as a flat-input control for measuring the effect of navigation hints. Both tracks use the same input workbook, reference workbook, and evaluator.

Past model scores cannot be reused as results for revised prompts/checkers. No new model/API experiment has been run; human research review is pending.
