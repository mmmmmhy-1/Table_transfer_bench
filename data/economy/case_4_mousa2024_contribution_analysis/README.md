# B — Sector Contribution Analysis
Source: mousa-all-selected-indy.xls, 2024. Input preserves all 58 published records, original indentation, values, units and notes. Gold main block 58 × 19; same-sheet summary 8 × 6 (title A64:F64; headers A65:F65; data A66:F73). OP7 explicit hierarchy and multilevel headers; OP2 four direct-parent contribution columns; OP3 eight sector analytical summary records (placement=separate_block, evaluation=block_relative). No OP5/OP6. Published parent values are denominators, not recomputed sums. OP2 and OP3 depend on hierarchy identification; summary shares can use corresponding published values independently of main derived columns, so no false strict dependency. No intermediate required: main and summary blocks are independently verifiable. Static gold. Compare full paths, raw values, shares, merged spans and block-relative summary. Root shares blank; (*) remains nonnumeric.


## Local acceptance

From the project root, run `python -m scripts.check_gold --case case_4_mousa2024_contribution_analysis --require-independent`. The scorer checks named report blocks, original data, derived values and semantic merges. The independent verifier recomputes the data from input. This case is registered for local review.
