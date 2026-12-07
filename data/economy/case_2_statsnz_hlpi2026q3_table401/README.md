# Stats NZ HLPI — Table 4.01 (V2.2)

Source: https://www.stats.govt.nz/information-releases/household-living-costs-price-indexes-september-2026-quarter/. Source extract is unmodified, including the two empty sheets. The underlying cause of the unusual Excel date encoding is unverified; the deterministic conversion is explicitly specified in both prompts. The official release's Maori headline rates agree with the overall series after rounding to one decimal; the 793 source indexes are verified against the supplied extract, not the full official download.

Operations: OP2 (D1/D4), OP5 (N1), OP7 (T1/T3). No OP1, since the data remain wide. Mixed semantic dependencies: recover_hierarchy -> derive_parent_gap and derive_growth -> derive_parent_gap. The edges describe information requirements, not mandatory program steps. No edge is imposed merely because the header is written after the analysis.

Gold: one sheet, 61 records, 21 columns, two header rows. 793 unchanged indexes, 122 growth rates and 48 parent gaps; 13 blank parent/gap records (12 category roots plus All groups). The source's hierarchy uses leading spaces and series IDs; duplicate names are intentionally retained. Percentages are ratios, pp values are numeric differences times 100. No extra sheet.

Main: `python evaluate.py gold_output.xlsx`. Use `instruction.txt` for Discovery, `instruction_guided.txt` for Guided; only the latter supplies source locations. The checker accepts numeric values or simple safe arithmetic cell-reference formulas. Other semantically equivalent complex Excel functions are not yet supported; this is a local candidate limitation. `python reference_build_gold.py` reconstructs Gold/canonical/diagnostic data from input.xlsx. Requires openpyxl.

Diagnostics: `python evaluate.py --mode hierarchy diagnostics/intermediate_hierarchy.xlsx`, `--mode growth diagnostics/intermediate_growth.xlsx`, or `--mode oracle_gap diagnostics/oracle_gap_gold.xlsx`. Use the matching instruction and input described in diagnostics/intermediate_contracts.json. Only Oracle gap receives the correct hierarchy and growth rates; keep all diagnostic files and Gold outside the main agent context.

Regression: `python tests/test_evaluator.py`. No actual agent experiment performed. Candidate directory number follows the previous local Stats NZ Table 1.03 case; confirm catalog collision before publication.

This work is based on/includes Stats NZ’s data which are licensed by Stats NZ for reuse under the Creative Commons Attribution 4.0 International licence. [Stats NZ reuse policy](https://www.stats.govt.nz/about-us/copyright/). The example includes derived reports.
