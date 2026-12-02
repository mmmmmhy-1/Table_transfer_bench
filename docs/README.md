# Benchmark documentation

**Current specification: Table Transformation Benchmark V2.2 (Agent-Oriented).** These documents describe the proposed and adopted **construction and annotation requirements**, not a claim that the target dataset has already been collected.

- [V2.2 Benchmark Construction Standard — 中文](benchmark_standard_v2.2_zh.md): aims, seven operations, independent structural/scale dimensions, composition, quality, evaluation, split, baselines.
- [V2.2 Semantic Operation Definitions / Boundary Decision Rules — 中文](operation_semantics_v2.2_zh.md): record-grain criterion, OP3 derived records and subtype boundaries, OP6 subgroup metrics, OP7 semantic threshold, and DAG review.
- [V2.2 Output Table Blocks and Semantic Evaluation — 中文](output_table_blocks_v2.2_zh.md): separate derived tables, placement annotation, block-relative/fixed-template output contracts, and evaluator acceptance tests.

- [V2.2 新案例组合诊断与中间 Gold 增补](composition_diagnostics_v2.2_zh.md): 依赖类型、语义 DAG、中间验证、诊断适用性、双轨提示词及 Core/Diagnostic 的边界。
- [Agentic task instruction authoring / Discovery–Guided policy — 中文](instruction_authoring_v2.2_zh.md): leakage checks, necessary business constraints, prompt/Gold/Evaluator alignment, and public-case examples.
- [Metadata JSON Schema](../schemas/case_metadata.schema.json): machine-readable validation contract for each case.
- [OP6 table integration and decomposition — 中文](op6_table_integration_v2.2_zh.md): joins, row consolidation, row/column splitting, coverage and reconstruction checks; keeps OP7 cell/hierarchy transformations separate.
- [Docker agent baseline — 中文](agent_baseline_zh.md): reproducible tool environment, pilot records and evaluator revision policies.
- [Dataset case naming and organization](../data/README.md): `data/<domain>/case_<N>_<source-slug>/`.

**Note for international collaborators:** labels and file paths use English identifiers, while the normative research-workflow text is currently maintained in Chinese. An English translation may be added later; do not silently diverge from the V2.2 scope.

To validate existing case metadata:

```bash
python -m pip install -r requirements.txt
python scripts/validate_annotations.py
```

This command checks JSON Schema compatibility, catalog-to-case links and source-family split consistency. It does **not** replace the case's XLSX output evaluator or human quality review.

历史标准留存：[`V2.1 构建规范`](benchmark_standard_v2.1_zh.md)、[`V2.1 标注指南`](annotation_guidelines_v2.1_zh.md) 与 [`V2.1 指令规范`](instruction_authoring_v2.1_zh.md)。V2.2 的 OP7 是语义结构转换，不把纯样式操作或只读结构识别计入原子任务。
