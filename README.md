# Table Transfer Bench

> **Table Transformation Benchmark V2.2 — agent-oriented research preview**

This repository develops a benchmark for **instruction-driven XLSX transformations by tool-using LLM agents**. Agents inspect a workbook and a natural-language instruction, and deliver a completed workbook for deterministic evaluation.

**Status:** research preview with 36 public examples across 23 source families. Three examples in [Education](data/education/README.md) use independently generated AP-style and GCSE-style values. All 36 examples provide both Discovery and Guided prompts.

## Benchmark construction and annotation standards

The project follows the established **V2.2 Agent-Oriented specification**:

- [Complete V2.2 Construction Standard (中文)](docs/benchmark_standard_v2.2_zh.md)
- [V2.2 Semantic Operation Definitions & Boundary Decision Rules (中文)](docs/operation_semantics_v2.2_zh.md)
- [V2.2 Output Table Blocks & Semantic Evaluation (中文)](docs/output_table_blocks_v2.2_zh.md)

- [V2.2 Composition Diagnostics / Intermediate Gold Case Construction (中文)](docs/composition_diagnostics_v2.2_zh.md)
- [Agentic Discovery/Guided 指令编写与审核规范](docs/instruction_authoring_v2.2_zh.md)
- [Machine-readable Metadata JSON Schema](schemas/case_metadata.schema.json)
- [Documentation index](docs/README.md)

All new cases should carry source attribution and licensing, independently assigned OP1–OP7 and S0–S4 labels, a reproducible Gold and evaluator, and a leak-safe `source_family_id`. Case folders live directly under `data/<domain>/case_<N>_<source-slug>/`.

Run the same case acceptance checks as GitHub Actions:

```bash
python -m pip install -r requirements.txt
python scripts/check_cases.py
```

See the [new-case acceptance checklist](docs/case_acceptance_zh.md) for the required files, evaluator contract, and Gold verification. The default command requires Docker.

**Dataset targets in the standard are research goals, not released counts.** The public cases are reproducibility examples, not a hidden test set.

## Atomic operations

| ID | Operation | Description |
|---|---|---|
| OP1 | Reshape | Wide-to-long and multi-dimensional transformation |
| OP2 | Derive Column | Calculated or rule-based columns |
| OP3 | Derived Record Generation | Rule-defined new logical records, including inline summaries and separate derived tables |
| OP4 | Field Decomposition | Extract components of compound fields |
| OP5 | Field Normalization | Normalize types, formats, units, and categories |
| OP6 | Table Integration & Decomposition | Key-based joins, row-wise consolidation, and rule-based row/column table splitting |
| OP7 | Structural Transformation | Semantics-preserving merge/group hierarchy and multi-level header transformation |

**Semantic interpretation (2026-11-19):** OP1 preserves existing facts while changing dimension/grain; OP2 derives attributes at existing record grain; OP3 generates new derived logical records (inline or in separate tables); OP4 decomposes compound fields; OP5 normalizes representations of the same attribute; OP6 changes relations among logical tables; OP7 transforms semantic hierarchy. Operation IDs and existing case artifacts are unchanged. See the [five boundary decisions](docs/operation_semantics_v2.2_zh.md) for counterexamples and evaluator invariants.

**OP3 clarification (2026-12-02):** OP3 retains its ID and G1–G4 subtype IDs. G1 covers grouped aggregation, G2 global aggregation, G3 other rule-based record generation, and G4 dimension completion. A separate summary table is OP3, not automatically OP6. Output placement is an auxiliary annotation; the new block-relative evaluation contract is a construction requirement, not a claim that all existing evaluators have been migrated.

We annotate table structure separately (**S0** flat, **S1** multi-level column headers, **S2** hierarchical row headers, **S3** merged cells, **S4** irregular layouts). Scale is measured continuously, not assigned fixed Small/Medium bins. Compositions and their dependencies are explicitly recorded.

OP7 is distinct from input structure tags (S0–S4). Only an explicitly requested semantic merge/header/hierarchy transformation earns OP7; retaining pre-existing structure does not. The previous V2.1 construction documents remain in `docs/` as historical references.

The [OP6 contract addendum (中文)](docs/op6_table_integration_v2.2_zh.md) retains J1–J4 and adds J5 append rows, J6 partition rows, and J7 split columns. Cell merge/unmerge remains OP7. New OP6 nodes require a machine-checkable `table_contract`; [annotation examples](examples/op6_contracts.json) are not additional released cases.

## Isolated agent pilot

A lightweight Docker runner exposes `view_xlsx`, `bash`, and `submit`, records tool trajectories, and evaluates outputs outside the agent container. It is an independent scaffold inspired by SpreadsheetBench 2. See the [setup and experiment protocol (中文)](docs/agent_baseline_zh.md).

## Dataset organization

The dataset is organized by **subject domain** and a **unique numbered case folder**. Dataset names such as RealHiTBench are **provenance**, not directory categories; the source, original table ID, operation labels, and source-family grouping live in `metadata.json` and the central [catalog](data/catalog.json).

```text
data/
  catalog.json
  environment/
    case_1_realhitbench_environment21/
      input.xlsx
      instruction.txt
      metadata.json
      gold_output.xlsx
      gold_canonical.json
      evaluate.py
      README.md
    case_2_<other-source>/ ...
  finance/
    case_.../
  industry/
    case_.../
```

Case names use a stable case number plus a short source suffix for human readability. The suffix is only a filename hint: **domain** and **operations** are independent metadata fields, and cases from one original table share a `source_family_id` so they cannot cross evaluation splits. See [dataset conventions](data/README.md).

## Public case

[Environment / case_1_realhitbench_environment21 — OP2 + OP3](data/environment/case_1_realhitbench_environment21/README.md)

Input: animal scientific procedures by anaesthesia type, Great Britain 2011. The task restores the **Total column** and **three comparison rows**, while retaining the original two-level anaesthesia header, animal categories (including Mammal/Primate), and two annual total rows.

```bash
python -m pip install -r requirements.txt
python data/environment/case_1_realhitbench_environment21/evaluate.py data/environment/case_1_realhitbench_environment21/gold_output.xlsx
python data/environment/case_1_realhitbench_environment21/evaluate.py /path/to/submission.xlsx
```

Only expose `input.xlsx` and `instruction.txt` to an agent. Gold and reference code must be held back at execution time. The public example is intended for reproducibility, **never for an unseen-test score**.

[Labor / case_1_realhitbench_labor43 — OP1 + OP2 + OP7](data/labor/case_1_realhitbench_labor43/README.md): Skill/Area expansion, derived counts, and reconstructed group/employee merge relations.

## Planned releases

The completed project aims to add independent real-data source families, atomic and compositional tasks, workbook structure diagnostics, a generalized evaluator, and source-family-separated train/dev/test splits, plus comparable agent baselines. Those materials are **not yet released**.

## Source attribution and licensing

The public demonstration is derived from [RealHiTBench](https://github.com/cspzyy/RealHiTBench), instance **environment21**, source table *Table 5 Scientific procedures by species of animal and level of anaesthesia*. RealHiTBench's official README identifies its **data license as [CC BY-NC 4.0](https://creativecommons.org/licenses/by-nc/4.0/)**; derivative data therefore carry non-commercial-use conditions. See the example's `metadata.json` for source provenance and modifications. Reference: Wu et al., [RealHiTBench, arXiv:2506.13405](https://arxiv.org/abs/2506.13405).

A license for this repository's *original code* has not yet been selected; do not assume that source dataset licensing grants blanket commercial-use permission.

## Science58 public example

[Science / case_1_realhitbench_science58 — OP4 + OP7 + OP3](data/science/case_1_realhitbench_science58/README.md) demonstrates TNF/siRNA field decomposition, semantic header flattening, and inserted paired Ct-difference rows. It is a public, gold-disclosed example only; do not use it as held-out test data.

## JTS0402-2014 transport example

[Transport / DfT JTS0402 2014 — OP7 + OP2](data/transport/case_1_dft_jts0402_2014/README.md) reconstructs multi-level primary-school accessibility headers and derives signed public-transport/walking-minus-car journey-time gaps. It is a public Gold-disclosed example (not held-out test data).

## Environment43 animal-treatment public example

[Environment / RealHiTBench environment43 — OP1 + OP7 + OP3](data/environment/case_2_realhitbench_environment43/README.md) pivots animal-level treatment records into grouped two-level headers and regenerates Mean, sample SD and SEM from individual observations. It is an openly disclosed reference example, not a held-out test.
