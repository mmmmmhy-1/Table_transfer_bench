# U.S. Bureau of Labor Statistics (BLS) — Annual Average Table 2 (2023–2025)

**Case ID:** `TTB_V2_2_BLS_SAE_T2_2025_INDUSTRY_SHARE_002`

**Source:** [BLS Table 2](https://www.bls.gov/sae/tables/annual-average/) — *Employees on nonfarm payrolls by States, selected metropolitan areas, and metropolitan divisions*.

**Source family:** `BLS_SAE_Table2_Annual_Average_2025` (shared with the other BLS Table 2 case; never split across train/dev/test).

## Task

Produce one compact **Industry Share** report (`submission.xlsx`, exactly one visible sheet). Input preserves all three source geography levels and 11 industry figures across six report sections; the year columns were permuted section-by-section in a provenance-controlled transformation. The official Total was removed from Input. The output contains leaf metropolitan divisions, grouped three chronological years, true merged geography ranges and a meaningful two-level sector header.

**Industry Share: report the available published sectors as fractional, one-decimal percentage shares of their own recalculated sector sum; the output does not claim coverage of all employment for PARTIAL records.**

## V2.2 local semantic review

Coverage is a newly derived attribute (OP2-D3), not normalization of an existing field (OP5). The six sector blocks are separate logical tables: OP6-J5 records a normalized Append contract, while joins followed by reshaping are equally valid Agent implementations. Input hierarchy discovery is auxiliary and not a separate OP7 node; OP7 covers the requested output paths/merges. Coverage classification is parallel to the numeric sum/share calculation, so no four-stage chain is claimed.

Operations: OP1 + OP6 J5 + OP2 + OP7. Full contracts and evidence are in Metadata and diagnostics/semantic_checkpoints.json.

## Files and tracks

- `input.xlsx` — identical scrambled-year input for both source-family cases; original Total absent.
- `instruction.txt` — **Discovery** main benchmark task.
- `instruction_guided.txt` — **Guided** diagnostic: identical business requirements, plus input-location hints only. Never supply both prompts in the same run.
- `gold_output.xlsx`, `build_gold.py`, `evaluate.py`, `metadata.json` — reference workbook, reproducible builder, independent evaluator, annotations.

Give an agent only `input.xlsx` + one instruction file. Hold Gold/code/metadata back from the agent. To rebuild and validate in this directory:

```bash
python build_gold.py
python evaluate.py gold_output.xlsx
```

Numeric policy: published employment figures have units of thousands and use one decimal display. Mining missing with `(2)` is included in Construction (`COMBINED`), whereas `(5)` means genuinely unavailable (`PARTIAL`); neither dash is numeric zero. Reported BLS official Total may differ from independently rounded sectors. The published-sector sum is the explicit denominator for all share calculations, including PARTIAL. In the Share case, a 100% Share sum is a breakdown **of available published industries only**.

This is a review/demo case with publicly disclosed Gold, not a held-out test; independent human review and fixed-scaffold agent testing remain pending.


## Local integration — 2026-11-19

Coverage is a newly derived attribute (OP2-D3), not normalization of an existing field (OP5). The six sector blocks are separate logical tables: OP6-J5 records a normalized Append contract, while joins followed by reshaping are equally valid Agent implementations. Input hierarchy discovery is auxiliary and not a separate OP7 node; OP7 covers the requested output paths/merges. Coverage classification is parallel to the numeric sum/share calculation, so no four-stage chain is claimed.

Input and supplied Gold are byte-identical to the submitted package. Canonical snapshots and source-grounded checks are researcher assets, not extra independent cases. See metadata.json for input/Gold hashes. Source: U.S. Bureau of Labor Statistics, Table 2, 2023–2025 annual averages. BLS statistical material is public domain under its [reuse policy](https://www.bls.gov/opub/copyright-information.htm).

The local build_gold.py uses the repository's declared openpyxl runtime; the package's unavailable Python artifact_tool dependency is no longer required. The supplied Gold itself is unchanged. An independent XML source parser is retained as source_reference.py, separate from the portable builder's openpyxl parser.
