# student_performance_skill_analysis

Rahman, Arifa Tur; Lamia, Suhala; Shishir, Arafat Hossain; Barsa, Maria Misty (2024), Students_Academic_ Performance_Evaluation_Dataset, Mendeley Data, V1, doi:10.17632/dc3797vf3t.1
https://data.mendeley.com/datasets/dc3797vf3t/1

OPs: OP1, OP3, OP4, OP5, OP7. Input is a task-specific projection of the user-supplied workbook, with stable generated IDs; all 1194 rows retained. See metadata for source columns and semantics. Source page identifies 1195 worksheet rows including the header; uploaded copy not byte-verified. The benchmark uses generated record identifiers and task-specific columns.

`python evaluate.py gold_output.xlsx`
`python reference_build_gold.py B input.xlsx regenerated.xlsx`

For diagnostic contracts see diagnostics/intermediate_contracts.json. Do not expose Gold, metadata, evaluator, or diagnostic files to the main agent. Numeric values and supported local formulas are accepted. Required section structure and merge ranges checked; colors ignored.

Public reproducibility example. Source data are licensed under [CC BY 4.0](https://creativecommons.org/licenses/by/4.0/).
