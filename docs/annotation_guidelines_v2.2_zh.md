# Table Transformation Benchmark V2.2 — 数据构建与标注指南（中文）

> 本文是可实际执行的标注 SOP，配合 [V2.2 构建标准](benchmark_standard_v2.2_zh.md)、[操作语义边界](operation_semantics_v2.2_zh.md)、[JSON Schema](../schemas/case_metadata.schema.json) 和 [数据目录规则](../data/README.md)。新增样本应按下述顺序实施，不能仅依赖旧任务标签或表格文件名自动分类。

## 一、样本构建 SOP

| 步骤 | 标注者需要做什么 | 交付物/验收 |
|---|---|---|
| 1. 记录来源 | 记录原始数据集、具体表 ID、URL、许可与原文件；确定 `source_family_id` | 来源可回溯，同源家族不跨拆分 |
| 2. 理解表结构 | 识别数据区/标题/注释/表头/合并范围/隐藏层级，清点全部数据事实 | 可解释的 S0–S4 与结构坐标 |
| 3. 选择转换目标 | 只选有唯一可判定结果、可编程验证的操作 | OP1–OP7（单个或组合） |
| 4. 受控增删改 | 从真实表生成输入；不要无依据编造业务数值 | `input.xlsx` 和改造记录 |
| 5. 写 Agent 指令 | 明确操作、规则、留存、精度、最终文件 | `instruction.txt` |
| 6. 构建 Gold | 参考执行生成结果，保存规范化形式 | `gold_output.xlsx`、`gold_canonical.json` |
| 7. 标注 Metadata | 领域、来源、操作、结构、规模、DAG、规则等 | `metadata.json` 通过 Schema |
| 8. 独立校验 | 金标准正确性、完整性、错误注入测试 | `evaluate.py` 及审核记录 |
| 9. 人工复核 | 非原构建者审核输入-指令-Gold-标签 | 通过 / 返工 / 拒收 |
| 10. 收录与发布 | 同步更新 `data/catalog.json`；分配 Split | 不混入公开示例和隐藏测试集 |

## 二、存放目录和命名

**以领域作为唯一上级分类**。示例：

```text
data/environment/case_1_realhitbench_environment21/
data/environment/case_2_public_report/
data/finance/case_1_statistics/
```

- 案例号在领域内按新增顺序唯一，公开后不重排。
- `realhitbench` 等后缀是来源名称提示，**不是新的一级/二级分类**。
- 来自同一来源表 `environment21` 的不同任务可以是不同 Case，但必须使用相同 `source_family_id`。
- 单个 Case 既可以是 OP2，也可以是 OP2+OP3；**无需**为不同 OP 复制文件夹。

## 三、标签判定细则

**OP7 补充规则：**只有输出明确要求重建、拆分、显式化或扁平化结构语义时标注 OP7；仅有输入合并单元格（S3）或仅保留合并状态不计。T1 合并/拆分及分组显式化、T2 层级表头扁平化、T3 层级结构重建。OP1 负责行列记录/维度重塑，OP7 负责独立指定的结构表示变换。两者组合需要在操作 DAG 中注明真实依赖。结构标签始终仅标输入属性。


### 3.0 语义操作五组边界判定（新增，2026-11-19）

**先识别最小可核验的输出语义目标，再标 OP，不按“某段程序用了多少次 merge/pivot/sort”标 OP。** 完整正反例见 [操作语义规则](operation_semantics_v2.2_zh.md)。

| 易混淆的标签 | 选择前必须回答的问题 | 判定规则 |
|---|---|---|
| OP1 / OP3 | 是重新表示已有事实，还是新增独立逻辑记录？ | 宽转长行数变多仍是 OP1；新增汇总/对照/按规则补空记录为 OP3 |
| OP2 / OP3 | 结果附着于原有记录键，还是按业务规则生成新的派生记录？ | 既有 grain 派生属性为 OP2；新派生记录（含独立统计表）为 OP3 | 
| OP3 / OP6 | 是生成派生统计/规则记录，还是匹配、追加、分配已有事实？ | 独立统计副表为 OP3；按性别分区为 OP6-J6；表数变化或 Join 生成组合键不自动计 OP3 |
| OP4 / OP5 / OP2-D3 | 是拆出语义组成、规范化同一属性，还是推导全新属性？ | 分别标 OP4、OP5、OP2；新增物理列不自动是 OP2 |
| OP1 / OP6 | 只变维度组织，还是跨逻辑表进行关系/分配变化？ | 分别标 OP1、OP6；同一工作表的独立统计区块也算逻辑表 |
| OP7 / 纯样式 | 是否要求独立改变、显式化或重建语义层级/分组路径？ | 是才标 OP7；标题合并、字体/颜色、仅保留源合并不算 |

对于 OP6，J1–J4 / J5 / J6 / J7 必须分开统计；一个任务存在多种语义等价执行路径时，子型标签表达参考契约，不强制 Agent 采用相同代码路线。对于 OP7，T1 是已知分组的表示转换，T2 是层级路径扁平化，T3 是基于维度重建层级；同一结构目标不重复标记。

每个操作节点的审核说明至少回答 **Precondition / Semantic Effect / Invariant / Postcondition** 四项。可先写入审核记录或 Metadata 现有 `rules`/`composition_notes` 等描述字段，不要自行向既有机器 Schema 添加未知必填字段；若需要自动强制验收，应另行升级 Schema。

**兼容性**：本次是既有 V2.2 的文字定义澄清，不修改旧 Case ID、任何 Excel 或既有标签；审查发现的旧 DAG 疑点先记录证据，再另行修订。

### 3.1 操作选择的首要问题

问：“最终期望 Agent 改变的**数据语义与输出形态**是什么？”

| 示例 | 正确标签 | 常见误标 |
|---|---|---|
| 新建每行的 Total 指标列 | OP2 | OP3（虽然包含求和，但没有新增逻辑行） |
| 为若干组新增小计行 | OP3-G1 | OP2（计算不等于一定生成列） |
| 按学习模式与学习时间组生成独立统计副表 | OP3-G1 | OP6（新表不等于拆表）；OP2（统计计算属于记录生成） |
| 整体生成 Overall 统计记录 | OP3-G2 | OP2（不是既有记录新属性） |
| 麻醉方式列转为“类型 + 数值”两列并扩展记录 | OP1 | OP3（宽转长扩张行数，仍是重塑） |
| “华东-产品A-2025Q1”拆成地区/产品/年份/季度 | OP4 | OP5（不是仅仅规范已有值） |
| 将日期统一为 YYYY-MM-DD 或万元转元 | OP5 | OP4（目标是标准化值而非解析多个字段） |
| 按产品 ID 整合销售与成本工作表 | OP6 | OP1（不是简单维度移动） |
| 不同地区相同字段明细纵向汇总 | OP6 J5 | OP3（没有新统计记录） |
| 按地区/年份将一表拆为多个表 | OP6 J6 | OP4（不是拆单元格内部字段） |
| 保留记录 ID，拆为字段组并可重新关联 | OP6 J7 | OP7（不是单元格/层级关系重建） |

OP6 节点须包含 `table_contract`，共同策略和各子型必填字段见 [OP6 增补](op6_table_integration_v2.2_zh.md)。
J4 优先标记多键，连接基数另记；J5–J7 不以是否调用 Excel 的 merge/unmerge API 判定。
Metadata 结构校验不代表已经验证输入事实或产出正确；整表拆分与 OP7 的语义单元格拆分需分别标注。
| 展开合并的公司分组并按员工重建合并关系 | OP7（T1） | OP5（不是字段值规范化） |
| 多级表头路径展开为单层完整列名，事实不变 | OP7（T2） | OP1（没有维度/记录重塑） |

对于复杂行表头的 **层级显式化**：如果任务明确要求独立改变或重建行层级关系、合并范围，标 OP7（T1/T3）并按输入情况标 S2/S3；若同时改变记录维度，再标 OP1。

### 3.1.1 OP3 派生记录与输出区块（2026-12-02）

OP3 正式名称为 Derived Record Generation（派生记录生成）。子型 G1 分组聚合、G2 整体汇总、G3 其他规则派生记录、G4 维度补全均保留 ID。新案例审核必须记录每个 OP3 输出目标的 `record_placement`（`inline_rows` / `separate_block` / `separate_sheet`）、记录粒度、键、生成规则与统计范围。独立统计副表还需定义区块 Schema 和业务键、输出位置契约；同一节点内存在多个放置方式时按输出目标记录。参见 [输出 Table Block 规范](output_table_blocks_v2.2_zh.md)。这些字段使用现有扩展空间，不新增机器必填项；旧案例不自动重标。

### 3.2 结构标签

- S0：平表且没有 S1–S4 的复杂结构。
- S1：具有列方向的父子表头层级（标注 `column_header_depth` 和合并范围）。
- S2：具有行方向的层级/分组（标注 `row_header_depth`、关键分组语义）。
- S3：语义有效的合并单元格（标注工作表和范围，如 `A4:A5`）。
- S4：实际存在布局不规则/多数据块等情况（附具体证据），而非“看上去有颜色/标题”就标。

同一案例可以有 S1+S2+S3。**为保持可审计性**，除了标签还应记录相关结构证据；例如 `Mammal` 是分组标题、`Primate` 是其子组，二者不进入数字总计的明细行。

### 3.3 组合操作标注

`operations` 列出真实必需的语义转换；对于两个以上操作，补全：

```json
{
  "operations": ["OP2", "OP3"],
  "operation_nodes": [
    {"id": "derive_total", "operation": "OP2"},
    {"id": "generate_statistics", "operation": "OP3"}
  ],
  "dependency_edges": [["derive_total", "generate_statistics"]]
}
```

- `operation_nodes` 是各个节点，ID 在当前 Case 内唯一。
- `dependency_edges` 使用节点 ID，不使用数组下标。
- 若一个步骤的产物会被另一步使用，则连接依赖边；需避免自环/循环依赖。
- 不因 Python 读取/写入/排序等辅助行为而标注多一个原子操作。
- 对同一业务目标若存在等价执行路线，DAG 不应绑定参考脚本顺序；只有前序节点产生后序语义目标必需的新信息时才连接。
- 特别复核 Labor43 的 OP1→计数 OP2：如果计数可直接由原始员工记录确定，该边可能只是参考执行顺序，需单独审计；本次不修改案例 Metadata。
- 如果一个操作组合不能证明真实数据依赖，应退回审核，不强行归为组合测试。

### 3.4 新案例组合诊断的三项审核（必做）

以下是**新案例人工验收要求**，与原有 OP1–OP7 和 `operation_nodes` / `dependency_edges` 并存；详细规范与 JSON 示例参见 [V2.2 组合诊断增补](composition_diagnostics_v2.2_zh.md)。

1. **依赖类型**：记录 `data_dependency`、`ordering_only`、`parallel`、`mixed`（单 OP 用 `single`）。只将**真实业务语义上的数据依赖**写入 `dependency_edges`；每条边说明其上下游节点 ID、前序新增的事实/字段/结构，以及下游为何依赖它。排序展示要求或参考脚本顺序不得伪装成 DAG。
2. **中间状态可验证性**：审查是否能定义工具无关、业务上有意义的中间语义状态和独立检查规则。可行时记录节点、必要不变量、待核验内容；对诊断案例，在构建最终 Gold 时尽量保存 `diagnostics/intermediate_<node_id>.xlsx`。不强制每一步或每条核心任务保存 Excel，中间文件不得交给主轨 Agent。
3. **组合诊断适用性**：判断能否保持业务目标不变，构造“原始输入→单操作”“正确中间状态→后续操作”“原始输入→完整组合”对照。若无法合理拆分或无法验证中间语义，应如实记录原因，仍可保留为 Core Benchmark。

**双轨 Prompt 审核**：新案例必须有英文 Discovery `instruction.txt`。复杂结构具输入定位诊断价值时同步写英文 `instruction_guided.txt`，只增加输入表头/合并范围/数据区域信息，不能增加 Gold 数值、参考代码、输出要求或执行步骤。两版相同输入/业务契约/最终评测器，分别计分；无 Guided 的案例备注原因。参见 [双轨指令规范](instruction_authoring_v2.2_zh.md)。

**Core ≠ Diagnostic**：无法平坦化复杂表格，或不能保存中间 XLSX，不是拒收理由；只要最终输出具有确定的业务语义、Gold 和验证器可靠，就有真实端到端评测价值。不能用非受控的不同真实表成绩宣称某个结构因素造成性能下降。

## 四、Metadata 的必填、推荐与约束

**必填字段**（Schema 强制）：`case_id`、`benchmark_version`、`domain`、`source_family_id`、`source`、`operations`、`structure_tags`、`split`、`case_relative_path`。

`source` 内最低要求：`source_dataset`、`source_instance`、`source_filename`、`source_url`、`license`、`modifications`。如许可未知需标 `not_verified`，**不得默认开放再分发**。

**推荐字段**：`case_number`、`case_slug`、`source_id`、`primary_operation`、`operation_nodes`、`dependency_edges`、`input_table_stats`、`gold_table_stats`、`difficulty`、`rules`、`release_role`、`dataset_status`、`evaluation`。

#### 标注示例：环境类第一条案例

```json
{
  "benchmark_version": "2.1",
  "case_id": "TTB_V2_1_RHB_environment21_OP2_OP3_001",
  "domain": "environment",
  "case_number": 1,
  "case_slug": "case_1_realhitbench_environment21",
  "case_relative_path": "data/environment/case_1_realhitbench_environment21",
  "source_family_id": "RealHiTBench_environment21",
  "source": {
    "source_dataset": "RealHiTBench",
    "source_instance": "environment21",
    "source_filename": "environment-table21.html",
    "source_url": "https://github.com/cspzyy/RealHiTBench",
    "license": "CC BY-NC 4.0",
    "modifications": ["Removed Total column", "Removed three statistical rows"]
  },
  "operations": ["OP2", "OP3"],
  "structure_tags": ["S1", "S2", "S3"],
  "split": "example",
  "release_role": "public_demo"
}
```

这是**最小字段示例**，不是覆盖实际 `metadata.json` 的替代文件；实际文件已有更详细信息。结构标签示例仅展示可确认的三种结构，S4 若标注应另附不规则布局的理由。

## 五、规模信息记录

**不允许恢复 Small/Medium 硬分层**。记录连续规模字段：

`num_sheets`、`total_data_rows`、`max_data_columns`、`non_empty_cells`、`used_range_cells`、`merged_region_count`、`input_file_bytes`、`expected_output_rows`、`output_expansion_ratio`（适用时）。

可同时记录每个工作表的规模明细。若原有元数据只存 `used_rows` / `used_columns`，应注意那是包含标题/表头的 used range，而不直接等于业务数据行数；旧样本迁移时明确区分。

## 六、指令文本验收标准

**新增统一细则：**所有任务按[Agentic Discovery/Guided 指令编写规范](instruction_authoring_v2.2_zh.md)审核。`instruction.txt` 为主轨道，不泄露无必要的绝对坐标、正确记录数、示例派生数值或实现步骤；Guided 轨道使用单独的 `instruction_guided.txt`，两轨不混分。审查需同时核对 Gold/Evaluator 是否把未约定的布局硬编码为扣分项。


标注者检查：

- 是否可以在不求助隐藏 Gold 的情况下完成？
- 是否正确表达保留/新增/删除哪些行列？
- 是否说明如何处理 `-`、空值、0、除零、重复键和缺失记录？
- 如果有多级表头，是否明确“是否要求保留布局”，而非无意改变任务目标？
- 数值精度是计算精度还是 Excel 显示格式？是否区分？
- 对于 Guided，是否与 Discovery 共享相同事实与目标，只增加结构定位信息？
- 是否遗漏输出文件名、目标工作表或必须的顺序要求？

任何不能唯一决定正确结果的指令先修改后验收。

## 七、Gold / Evaluator 复核

- 生成 Gold 的程序应可重运行；如果按规定展示数值或公式，重新打开的内容必须正确。
- 校验器不能只把单元格二进制/样式与 Gold 逐字节比较；对未要求顺序的结果应进行语义规范化比较。
- 对必须保留的分组、合并结构、列/行顺序和数值不能过宽容。
- 核心 Hard Task Success 的判定条件需要在任务写作之前固定。
- 多区块任务须通过区块定位、业务键/多重集合、语义表头、统计范围及全局覆盖检查。默认 `block_relative` 接受允许范围内的副表位置偏移；`fixed_template` 仅核验已声明的固定位置。同步测试缺失/重复区块、错分组/错统计及等价位置移动。
- 人工错误注入建议至少 5 类：错数、删行、重复行、错列/错维度、破坏表头或层级。OP6 另查错键/连接基数、按位置拼错字段、静默去重、拆表丢失/重复/错分区和按列拆分不可重组；字体/字号/颜色和未要求的装饰合并变化应作为可通过的等价正例。
- 对组合任务尽可能核查中间步骤的可观察输出，记录首个失败节点与最终错误，避免无证据地推断“模型没理解”。

## 八、审核拒收与修订规则

**拒收/返工**：
1. 无来源或许可无法满足当前发布方式；
2. 模糊指令导致多个合理 Gold；
3. 计算缺少必要原始数据；
4. Gold 无法复现或验证器接受明显错误；
5. 结构标签与真实表结构不符；
6. 无意义的模板重复或跨 Split 同源泄漏；
7. 组合操作仅为互不相关的指令拼贴。

**分阶段发布标记**：`draft` / `reviewed` / `validated` / `frozen`（可在 `dataset_status` 使用）；只有通过独立校验及人工复核的样本才能进入正式冻结集。记录复核人及裁决备注时，注意不要公开个人隐私。

### 当前样本的说明

`data/environment/case_1_realhitbench_environment21/` 来自 **RealHiTBench environment21**，目标是新增 `Total` 列（OP2）和三条统计行（OP3）；保留 2011 Total、2010 Totals、Mammal/Primate 分组和正确的多级表头。来源许可标注为 **CC BY-NC 4.0**。此样本 **Gold 已公开**，只作为演示/开发用例，不能计入未来隐藏 Test 评测。

---

本文和 [V2.2 总规范](benchmark_standard_v2.2_zh.md) 一起构成新增样本的标准工作依据。若两份文件不一致，以 V2.2 总规范为原则，并在提交中明确标注需要澄清的边界案例。

## 九、V2.2 迁移判定记录

- Labor43（`data/labor/case_1_realhitbench_labor43`）：OP1 负责 Skill/Area 列表向下展开；OP2 负责两个计数字段；OP7/T1 负责按输出公司、员工区块和单值列表重建合并区域。2026-11-19 的独立源数据审核确认两个计数均可从原始员工记录计算，不决定合并范围，因此 DAG 仅保留 OP1→OP7；证据与人工待复核状态见案例的 `composition_review` 和 `diagnostics/semantic_checkpoints.json`。
- Environment21、Business13：目前仍保留其 OP 标签；输入包含复杂结构或者 Gold 必须保留原来的合并结构，**并不自动**构成 OP7。以后只有确认为独立结构转换目标才重新标注。
- 已公开案例 ID 视为不可变的身份主键，故可能保留 `V2_1` 前缀；以 `benchmark_version`、`operations` 与操作 DAG 判定现行标注版本。
