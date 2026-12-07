# Gradebook — V2.2 review case

Source: Corrine Chen (2025), *Anonymized Dataset for Class Time and Academic Performance Study*, Version 2, https://doi.org/10.5281/zenodo.17849927. CC BY 4.0. The uploaded workbook MD5 matches the published file. Input is unchanged. No identification or interpretation of coded demographics is attempted. The publisher describes the source workbook as de-identified.

## Main task
OP2 + OP3 + OP7; one worksheet containing 192 student records and three summary rows. Main agent receives only `input.xlsx` and either instruction file, not gold, metadata, source trace or diagnostics. Evaluate using `python evaluate.py submission.xlsx`. Rebuild with `python reference_build_gold.py` (openpyxl and xlsxwriter). Run `python tests/test_evaluator.py`.

## Diagnostic subset
- component: input.xlsx + diagnostics/instruction_component.txt; evaluate using `--mode component`.
- classification: diagnostics/classification_input.xlsx (correct upstream component scores) + diagnostics/instruction_classification.txt; evaluate with `--mode classification`.
- oracle_summary: diagnostics/oracle_input.xlsx (correct statuses and bands) + diagnostics/instruction_oracle_summary.txt; evaluate with `--mode oracle_summary`.

The evaluator compares the exact requested output schema, source values, hierarchy, and calculations. It supports numeric/text results and a restricted set of local Excel formulas; unsupported formula functions are not generally evaluated. Colors are not checked. No agent experiments have been run.

Public reproducibility example. Source data are licensed under [CC BY 4.0](https://creativecommons.org/licenses/by/4.0/).
