# Education examples

| Case | Task | Operations |
|---|---|---|
| [Exclusive GCSE-style grades](case_1_synthetic_gcse_grade_pivot/README.md) | Pivot years side by side, derive exclusive grades, and rebuild the semantic hierarchy | OP1, OP2, OP7 |
| [GCSE-style cumulative grades by sex](case_2_synthetic_gcse_sex_split/README.md) | Pivot years and route records to sex-specific worksheets with grouped headers | OP1, OP6 J6, OP7 |
| [AP-style grade-group score panels](case_3_synthetic_ap_grade_groups/README.md) | Assemble seven panels and reconcile separately rounded reported shares with exact counts | OP6 J5, OP1, OP5, OP2 |

The workbooks contain independent synthetic counts. The AP-style total combines the six groups, and its reported distributions represent percentages in numeric, text, and Excel-percent encodings. The rounded shares and the count-based rate can differ. The two GCSE-style tasks use the same generated input. Their cumulative shares are derived from integer grade counts, with consistent age, sex, and all-subjects totals.

Use the checked-in workbooks to run the cases. To regenerate the inputs, run `node scripts/build_synthetic_education.mjs` with `@oai/artifact-tool` available to Node. If using the bundled workspace tool, set `TTB_ARTIFACT_MODULES` to its `node_modules` path. Run each education case's `build_gold.py` to rebuild its Gold, then run `python scripts/build_review_assets.py` to refresh canonical and checkpoint files.

## Published education source datasets

| Case | Source table | Operations |
|---|---|---|
| [case_4_zenodo_gradebook](case_4_zenodo_gradebook/README.md) | Gradebook, Version 2, 192 de-identified student records | OP2, OP3, OP7 |
| [case_5_student_performance_learning_analysis](case_5_student_performance_learning_analysis/README.md) | Uploaded 1194 data rows; 31 source columns; header excluded | OP2, OP3, OP5, OP7 |
| [case_6_student_performance_skill_analysis](case_6_student_performance_skill_analysis/README.md) | Uploaded 1194 data rows; 31 source columns; header excluded | OP1, OP3, OP4, OP5, OP7 |
| [case_7_student_performance_gender_partition](case_7_student_performance_gender_partition/README.md) | Uploaded 1194 data rows; 31 source columns; header excluded | OP3, OP5, OP6, OP7 |
