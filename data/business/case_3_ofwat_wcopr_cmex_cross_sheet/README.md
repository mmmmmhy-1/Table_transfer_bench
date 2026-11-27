# case_3_ofwat_wcopr_cmex_cross_sheet

**V2.2 public demonstration / user review, not hidden evaluation.**

## Task

Input: `input.xlsx` with three sheets (Current Scores, 2024-25 Ranking, Target Policy).
Output: `submission.xlsx` with one sheet (`Performance`) and a four-row semantic header, 17 company records, new 2025-26 ranks and movement, one sector median row, explicit Target Status (OP2-D2), and two new Met/Below attainment aggregate rows (OP3-G3).

- Operations: OP6, OP2, OP3, OP7
- Semantic dependencies: [["match_prior_ranks", "derive_rank_change"], ["derive_current_rank", "derive_rank_change"]]
- Input structure: S0; Gold output structure: S1 + S3.
- This is a deliberately split cross-sheet join diagnostic; do not claim the input layout is Ofwat's original XLSX.
- Real public report reference: https://www.ofwat.gov.uk/publication/water-company-operational-performance-report-2025-26/
- Source/license caveats: see `source/PROVENANCE.md`.

## Files

- `input.xlsx`: only file shared with Agent together with `instruction.txt`.
- `instruction.txt`: English Discovery task; business goals but no implementation coordinates.
- `instruction_guided.txt`: English Guided version, separate diagnostic and not combined with Discovery.
- `metadata.json`: provenance, schema-oriented labels, DAG, rules, same-family split.
- `gold_output.xlsx`: reference Excel output with safe numeric formula caches.
- `gold_canonical.json`: independent semantic expected facts for audit.
- `reference_build.py`: reproducible reference implementation from `input.xlsx`.
- `evaluate.py`: standalone input-grounded output checker (strict ranking, records, semantic structure, explicit target-status data and category summary).
- `source/`: user-supplied image and source/licensing notes; not Agent-visible.

## Check

`python evaluate.py gold_output.xlsx`

`python reference_build.py` rebuilds the Gold and must then pass the same check. For fairness, the execution container should mount only `input.xlsx` and the selected business instruction, never `gold_output.xlsx`, reference code, evaluator or guided prompt.

**Caution:** the user-provided screenshot and separate Ofwat C-MeX summary have small value differences; official full-report table needs final source-version reconciliation before a public benchmark freeze.

## V2.2 Composition Review / Diagnostics (verified)

- **Dependency type:** `mixed` (genuine dependency and parallel branches; execution need not run concurrently).
- **Necessary semantic edges:** `match_prior_ranks → derive_rank_change`, `derive_current_rank → derive_rank_change`.
- **Semantically parallel nodes:** `match_prior_ranks`, `derive_current_rank`, `generate_sector_median`, `build_semantic_performance_header`.
- **Ordering-only requirements:** preserve company display order; put median after companies and create the output header. These are output constraints, **not** DAG edges.
- **Verifiable checkpoints:** see `diagnostics/intermediate_contracts.json`; all referenced intermediate XLSX files are generated and validated.
- **Diagnostics:** ready for current-rank, join, and oracle-assisted rank-change subproblems. This does not claim a fully dependent four-OP chain or automatic tool-level concurrency.
- **Main track:** `input.xlsx` + updated `instruction.txt` → `submission.xlsx`. The Input and case ID remain unchanged, while Gold, canonical reference, evaluator, prompts and metadata are revised. Diagnostics remain separate and their previously verified rank/join subtask contracts are unchanged.
- **Source-family split:** both Ofwat cases must remain in the same evaluation split; both are public demonstration candidates, not held-out Test.

### Diagnostic checks

```bash
cd data/business/case_3_ofwat_wcopr_cmex_cross_sheet
python diagnostics/evaluate_diagnostics.py rank diagnostics/intermediate_derive_current_rank.xlsx
python diagnostics/evaluate_diagnostics.py join diagnostics/intermediate_match_prior_ranks.xlsx
python diagnostics/evaluate_diagnostics.py oracle_input diagnostics/oracle_rank_change_input.xlsx
python diagnostics/evaluate_diagnostics.py oracle diagnostics/oracle_rank_change_gold.xlsx
```

## Target-status revision (no color benchmark operation)

- Previous color-based target achievement has been replaced with an explicit company-level `Target Status` field: Met when Actual >= Target, otherwise Below (OP2 D2).
- A separate two-record `Target attainment summary` contains counts and shares by status, creating independent new statistic records (OP3 G3).
- Target achievement is **not** evaluated using conditional formatting, cell fills or legend colors.
- Source Input, Case ID, original ranking and median rules, and selected ranking/join diagnostic files remain unchanged.
- `python evaluate.py gold_output.xlsx` must pass, and `validation_report.json` lists 13 negative and one style-equivalent positive checks.
