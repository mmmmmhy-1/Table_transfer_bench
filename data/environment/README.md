# Environment — table transformation cases

Each case is filed directly under the **environment** domain, irrespective of the data source. Source datasets such as RealHiTBench appear only as case-name hints and in metadata, **not** as subcategories.

| Case folder | Source dataset / original table | Operations | Release role |
|---|---|---|---|
| [case_1_realhitbench_environment21](case_1_realhitbench_environment21/README.md) | [RealHiTBench](https://github.com/cspzyy/RealHiTBench), environment21 | OP2 + OP3 | Public demonstration |
| [case_2_realhitbench_environment43](case_2_realhitbench_environment43/README.md) | [RealHiTBench](https://github.com/cspzyy/RealHiTBench), environment43 | OP1 + OP7 + OP3 | Public demonstration |
| [case_3_fire1002_annual_comparison](case_3_fire1002_annual_comparison/README.md) | MHCLG Fire statistics · FIRE1002, dwelling fires in England | OP1 + OP2 + OP3 + OP5 | Public demonstration |
| [case_4_fire1002_weighted_reconstruction](case_4_fire1002_weighted_reconstruction/README.md) | MHCLG Fire statistics · FIRE1002, dwelling fires in England | OP1 + OP3 + OP5 + OP7 | Public demonstration |
| [case_5_fire1108_population_hierarchy](case_5_fire1108_population_hierarchy/README.md) | MHCLG Fire statistics · FIRE1108, Data - population worksheet | OP1 + OP2 + OP3 + OP7 | Public demonstration |
| [case_6_fire1108_regional_control_reconstruction](case_6_fire1108_regional_control_reconstruction/README.md) | MHCLG Fire statistics · FIRE1108, Data - population worksheet | OP1 + OP2 + OP3 + OP7 | Public demonstration |

Future environmental cases from other datasets should be added as `case_7_<source>`, `case_8_<source>` and so on. A second transformation derived from environment21 should share the same `source_family_id` as case_1, even though it gets its own case number.

Consult [catalog.json](../catalog.json) to filter by source, operations, structure tags or split without creating parallel directory trees.
