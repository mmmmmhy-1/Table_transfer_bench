# Table Transformation Benchmark V2.2 ｜复杂表格任务构建、标注与验收规范

**适用范围**　新增案例、旧案例复审、自动验收和实验设计。本文是 V2.2 的统一中文规范。已有案例 ID 保持稳定。修订日期为 2026 年 12 月 15 日。

给定 `input.xlsx` 和一份英文业务指令，Agent 自主检查表格、调用工具并提交 `submission.xlsx`。研究者依据指令核验最终工作簿。只要满足全部业务要求，Agent 可以自行选择实现路径。

**首次构建**　先读[准入条件](#scope)，按[文件清单](#files)准备案例，再用[验收流程](#acceptance)交付。**审核已有案例**　从[操作边界](#operations)、[依赖与诊断](#composition)和[评分规则](#scoring)逐项比对。

| 构建阶段 | 需要回答的问题 |
|---|---|
| [1　任务准入与来源](#scope) | 复杂性体现在哪里？答案能否由输入确定？ |
| [2　目录和文件](#files) | 文件放在哪里？哪些交给 Agent？ |
| [3　结构、规模与难度](#structure) | 输入和输出分别具有什么结构？ |
| [4　原子操作与边界](#operations) | 哪些变化值得单独标注？ |
| [5　OP6 表格整合与拆分](#relations) | 如何验证匹配、覆盖和重组？ |
| [6　依赖、检查点与 Oracle](#composition) | 哪些中间结果能解释错误传播？ |
| [7　双轨英文指令](#prompts) | 哪些业务条件必须说明？哪些提示仅属于 Guided？ |
| [8　输出区块与布局](#blocks) | 该按业务键、层级还是固定位置匹配？ |
| [9　元数据与目录登记](#metadata) | 两份 JSON 如何对应？ |
| [10　Gold、评分器与回归](#scoring) | 如何复算答案、接受等价输出、拒绝错误？ |
| [11　验收与发布](#acceptance) | 如何执行自动检查和人工审核？ |
| [12　实验与复现](#experiments) | 如何划分数据、运行 Agent 和解释结果？ |

<a id="scope"></a>

## 1　任务准入与来源

**核心案例的输入或指令明确要求的输出，至少一端必须包含影响任务的语义结构。** 先指出一处具体结构，再说明理解错误会导致哪条记录、哪项计算或哪个业务关系出错。

| 输入 → 输出 | 结论与理由 |
|---|---|
| 多层列头 → 平表 | 可收录。需要沿父子路径区分同名指标。 |
| 平表 → 分组报表 | 可收录。要求根据年份、指标等维度重建可核验的层级。 |
| 同页多个独立区块 → 关联表 | 可收录。区块具有独立记录集合，需要按业务键对齐。 |
| 单一平表 → 单一平表，仅作单位换算 | 可作单操作对照或诊断。增加行数、颜色或合并标题仍缺少核心结构要求。 |

每条核心任务还应符合以下条件。

1. 业务目标自然，结果能从输入和明确规则唯一确定。不同等价布局可以同时正确。若日期解释、汇率、分母、缺失状态或分组规则会改变答案，须先消歧。
2. 输出可由程序验证。开放式问答、OCR、依赖外部搜索的填空、无确定规则的预测和自由美化不进入核心任务。
3. 记录源表、版本、原始文件名、发布方链接、许可和改造过程。优先选择可追溯的真实工作簿或报表。真实改造、原始发布和合成数据分别注明。来源不明时返工，许可待核实时可标 `not_verified` 并留作内部审阅。
4. 可以从原表移除已有 Total 列或汇总行，让 Agent 恢复。须保留足以计算的明细，核查隐藏表、批注、公式缓存及外部链接是否泄露答案。若公开总计和已舍入明细之和不同，明确采用哪一种口径。
5. 原表的不同任务、结构变体、英文改写和诊断版本沿用同一个 `source_family_id`。按来源家族检查重复和划分，公开过 Gold 的案例排除在隐藏测试之外。

<a id="files"></a>

## 2　目录和文件

按**主题领域 → 案例编号**组织。先检查[总目录](../data/catalog.json)和待合入分支的编号，再建 `data/<domain>/case_<N>_<source_slug>/`。领域内编号唯一，公开后不重排。目录名等于 `case_slug`，稳定的 `case_id` 在全库唯一。分支冲突时协调未发布编号，保持目录、元数据、索引和脚本引用一致。

| 级别 | 文件 | 用途 |
|---|---|---|
| 必需 | `input.xlsx`、`instruction.txt` | Discovery 主轨的工作簿和任务指令。 |
| 必需 | `gold_output.xlsx`、`evaluate.py` | 最终参考工作簿和评分入口。 |
| 必需 | `metadata.json` | 来源、许可、改造记录、操作与依赖、输出约束和 Gold 验证入口。 |
| 必需 | `README.md` | 简述任务、评分命令、Gold 核验或重建命令。 |
| 按需 | `instruction_guided.txt` | 只补充输入定位提示，保持与 Discovery 相同的业务约束。 |
| 按需 | `verify_reference.py` 或 `build_gold.py` | 可运行的 Gold 验证或重建是必需能力。使用共享实现时，在元数据声明入口即可。 |
| 按需 | `gold_canonical.json` | 评分器需要的机器可读参考，例如语义区块、业务键和记录。 |
| 按需 | `diagnostics/` | 中间 Gold、Oracle 输入、独立诊断指令和对应评测。 |
| 另存 | 原始 ZIP、模型输出、长日志 | 原包放来源归档，模型输出和日志放实验目录。 |

主轨 Agent 只接收 `input.xlsx` 和当次指令。参考答案、验证代码和诊断资产供研究者验收使用。

**给协作者交付单条新案例时**，按上述目录保留文件，附上可加入 `data/catalog.json` 的条目。若依赖仓库中新写的共享代码，同时提交相应模块和依赖变更。打包前从干净副本复跑验收，移除机器绝对路径和临时文件。案例 README 应让另一位研究者能从仓库根目录定位输入、了解特殊口径、运行评分和独立复算。

<a id="structure"></a>

## 3　结构、规模与难度

### 3.1　输入结构

| 标签 | 定义 | 主要检查点 |
|---|---|---|
| S0 Flat | 规则单层表头 | 无其他结构异常时使用 |
| S1 Multi-level Column Header | 二级/三级列表头 | 父子列语义与合并范围 |
| S2 Hierarchical Row Header | 多级/分组行表头 | 行类目的父子包含关系 |
| S3 Merged Cells | 有语义作用的合并单元格 | 记录合并区域及所属字段 |
| S4 Irregular Layout | 不规则布局或多个数据块 | 非表头说明行、交错数据块、特殊布局 |

`structure_tags` 只描述输入。S0 必须单独使用。S1 至 S4 可并存。标题独占一行或装饰性合并不足以标 S3、S4。输出可用 `output_structure_tags` 单独记录。若输入为 S0，应在审核记录中说明输出为何满足核心准入条件。

### 3.2　规模与难度

规模采用连续统计量，不设固定行列数上限，也不强制划分 Small / Medium。多表任务分表统计，实验报告给出规模分布和分位数。

`num_sheets`、`total_data_rows`、`max_data_columns`、`non_empty_cells`、`used_range_cells`、`merged_region_count`、`input_file_bytes`、`expected_output_rows`、`output_expansion_ratio`（适用时）。

可同时记录每个工作表的规模明细。若原有元数据只存 `used_rows` / `used_columns`，应注意那是包含标题/表头的 used range，而不直接等于业务数据行数。旧样本迁移时明确区分。

| 等级 | 设计准则 |
|---|---|
| L1 | 单原子 + 平表 + 明确规则（输入和输出均为单一规则平表时，仅用于对照或诊断） |
| L2 | 单原子 + 复杂结构或复杂规则 |
| L3 | 两个存在真实依赖的原子操作 |
| L4 | 三个及以上真实原子操作，或多操作与复杂结构共同出现 |

L1–L4 是构建阶段的启发式标签。用试点结果检查分级是否合理，并按操作、结构、规模和依赖深度分别报告成功率。

<a id="operations"></a>

## 4　原子操作与边界

一个原子操作对应用户要求的、可独立验证的业务变化。先写出输入和输出中“一条记录由什么确定”，再比较键、属性、记录集合、表之间的关系和层级。一个事实由实体、维度、指标、时期、数值、单位、缺失状态与必要上下文共同确定。保留重复次数，避免相同事实被静默去重。

| ID | 英文名 | 中文名 | 明确的输出变化 | 子类型建议 |
|---|---|---|---|---|
| **OP1** | Reshape | 表格维度重塑 | 仅重组已有语义事实的维度、行列及记录粒度。行数增多本身不算 OP3 | R1 宽转长、R2 长转宽、R3 多维重塑、R4 复杂维度重组 |
| **OP2** | Derive Column | 派生列生成 | 在既有逻辑记录粒度上生成**新的语义属性**。语义上是派生属性，不取决于是否物理新增列 | D1 算术、D2 条件、D3 映射、D4 跨行计算 |
| **OP3** | Derived Record Generation | 派生记录生成 | 按可验证业务规则生成**新派生逻辑记录**（表内新增记录或独立派生表）。宽长转换、关系关联/分区的行扩张不算 | G1 分组聚合、G2 整体汇总、G3 规则派生记录、G4 时期/维度补全 |
| **OP4** | Field Decomposition | 复合字段解析 | 将一个复合字段的多个独立语义组成提取为字段。单一字段改写格式不算 | F1 分隔符、F2 模式、F3 语义解析、F4 字段不完整 |
| **OP5** | Field Normalization | 字段值规范化 | 对**同一既有语义属性**进行类型、编码、单位或值表示统一，保持其业务含义 | N1 日期、N2 数值、N3 单位、N4 类别 |
| **OP6** | Table Integration & Decomposition | 表格整合与拆分 | 改变**多个逻辑表**之间的关系、合并或分配。同一 Sheet 的独立数据块也可视为逻辑表 | J1–J4 关联、J5 纵向合并、J6 按行分区、J7 按列拆表 |
| **OP7** | Structural Transformation | 结构关系转换 | **语义层级/分组路径**的显式化、扁平化或重建。纯装饰性合并与仅保留原结构不算 | T1 分组表示转换、T2 层级表头扁平化、T3 层级结构重建 |

### 4.1　从输出判断操作

| 任务要求 | 标注 | 审核依据 |
|---|---|---|
| 将 2024、2025 两列转成 Year 和 Value | OP1-R1 | 每条地区、年度、指标事实都已存在。反向透视用 R2。 |
| 调换两列顺序、调整行高 | 按输出约束处理 | 没有独立语义变化。若把多层表头展开成完整字段路径，则有 OP7-T2。 |
| 对每个国家增加同比 | OP2 | 新属性附着在已有国家记录上。同一行进行算术用 D1，需跨记录匹配上期值时用 D4。 |
| 每个部门新增工资均值行，或生成独立部门统计表 | OP3-G1 | 每个部门形成一个统计记录。均值公式本身不再重复计 OP2。 |
| 增加全体汇总、配对实验差值、补齐规定月份 | 分别为 OP3-G2、G3、G4 | 明确整体范围、配对键及缺失月份填值规则。禁止推测缺失事实。 |
| 将 `CHN\|18/03/2025\|1250万元` 拆成国家、日期、金额 | OP4 | 同一字段中原本含有多个独立成分。指定分隔、转义、缺项和异常格式规则。 |
| 将拆出的日期统一成 ISO 日期，将万元转为元 | OP5-N1、N3 | 同一属性改变表示。由国家另推地区属于 OP2-D3。 |
| 将已有文本 `15%` 规范为数值 0.15 并显示为百分比 | OP5-N2 | 对已有比例统一类型和表示。新算出的份额仅要求显示两位百分比时，显示规则随计算结果核验。 |
| 按性别把学生原记录分到不同子表 | OP6-J6 | 验证每条记录的去向。另按学习模式生成统计子表时，把统计目标标成 OP3-G1。 |
| 将公司名从合并组展开到成员行，或反向合并组名 | OP7-T1 | 分组成员关系已知，转换其表达。根据显式年份和指标构建新层级用 T3。 |

排序、常规筛选、字段投影、读写文件和定位表头通常是辅助动作。指令要求的排序与保留条件仍须核验。仅在整合或拆表之外另有独立的层级变换目标时，才同时标 OP6 和 OP7。

同一任务可以有多个独立目标。例如，先从标签提取地区与年份，再与分类表按复合键匹配，最后按新类别汇总，对应 OP4、OP6-J4、OP3-G1。仅在下游确实需要上游结果时记录依赖。使用某个库函数、新增 Sheet、增加物理行数或单纯保留已有合并都不足以独立计一个操作。

### 4.2　派生记录放在哪里

新案例对每个 OP3 目标说明 `record_placement`。表内新增统计行用 `inline_rows`，同页独立统计表用 `separate_block`，独立工作表用 `separate_sheet`。多个区块可在 `rules` 中记录各自的放置方式与 `block_id`。新增行只做关联配对、维度展开或原记录分配时，分别按 OP6、OP1 或 OP6 判断。

<a id="relations"></a>

## 5　OP6 表格整合与拆分

逻辑表有独立的字段定义和记录集合。同一工作表上的多个区块也可以构成多张逻辑表。先确认业务上有哪些表，再选子型。多个表整合后还要长宽重塑时，可同时标 OP6 和 OP1。

| 子型 | 目标 | 必须明确与核验 |
|---|---|---|
| J1 单键一对一关联 | 两表按一个键关联 | 左右键唯一性、连接类型、未匹配与空键 |
| J2 单键一对多/多对一 | 明细与主表/子表关联 | 基数、重复来源记录的保留次数 |
| J3 单键多对多 | 同键出现多个记录 | 每个键的预期配对次数，禁止意外笛卡尔扩张 |
| J4 多键关联 | 按地区×年份等复合键匹配 | 完整复合键。另填 cardinality |
| J5 纵向合并 Append Rows | 多个表对齐字段后追加记录 | 列映射、Schema 策略、缺列、重复、顺序 |
| J6 按行拆表 Partition Rows | 按字段/规则分配至多个输出表 | 路由、完整覆盖、重叠及未归属记录 |
| J7 按列拆表 Split Columns | 共享身份键，按字段组拆表 | 键保留、非键字段不丢失不重复、重组规则 |

多键关联优先选 J4，另记基数。单键关联按基数选择 J1、J2 或 J3。
论文应分别报告 Join（J1–J4）、Append（J5）、Partition（J6）、Split Columns（J7）的覆盖和成功率，可另报 OP6 总体成功率。

### 5.1　关系契约与 Metadata

所有 OP6 节点必须有 `subtype` 和 `table_contract`，Schema 强制检查其与 `kind` 一致。
`operation_nodes` 不暴露给执行 Agent。Agent 只接收任务输入和当前指令。

所有关系契约都需要以下字段。

- `kind`　`join`、`append_rows`、`partition_rows`、`split_columns`。
- `input_tables`、`output_tables`　本 Case 内唯一逻辑表标识。来源路径、sheet/数据块定位另在 Metadata 解释。
- `duplicate_policy`、`null_policy`、`order_policy`　明确重复、空值及顺序的业务语义。顺序不限定时写明按多重集合等价。

再按关系类型补充字段。

- **Join**　`keys`（逐对 left/right 字段）、`join_type`、`cardinality`、`unmatched_policy`。
- **J5**　`column_alignment`、`schema_policy`、`missing_column_policy`。显式映射时另给 `column_mapping`。
  支持严格同 Schema、字段并集、字段交集、显式映射。字段交集会丢弃列，必须在指令中明确授权丢弃哪些信息。
  同名不同单位不能直接合并。若需要转换字段值，另标 OP5 并明确规则。
- **J6**　`partition_keys`、`routing_policy`、`row_coverage`、`unassigned_policy`。
  默认采用 `exactly_once`，**对指令要求纳入分区的适用记录**每条恰好有一个去向。若有明确授权排除的汇总行或其他不适用记录，必须在 `unassigned_policy` 和 Prompt 中说明并审计，不能静默丢弃。确需重叠时使用 `specified_overlap` 并写 `overlap_policy`。
  输出 sheet 的命名、顺序、空分区处理与非法名称转换必须可确定。
- **J7**　`key_columns`、`source_columns`、`column_groups`、`reconstruction_policy`。
  `column_groups` 按输出表名列出非键字段，所有源字段恰由公共键和这些字段组覆盖。
  共同键必须能识别记录。非唯一业务键需要已有记录 ID，或另行声明并标注生成 ID 的规则，不能静默去重。

Schema 校验字段完整性和子型边界。`validate_annotations.py` 另查 J7 的字段遗漏、重复、输出表未映射及重复 Join 键字段。
这些是标注前置检查，不能替代工作簿级验证器。字段实际存在、键唯一性和结果事实仍需对输入/Gold 独立核验。

### 5.2　关系验证与错误注入

| 类型 | 正确性不变量 | 必须拒绝的反例 |
|---|---|---|
| Join | 键配对正确。每键输出基数符合约定。保留源记录出现次数 | 漏一维键、错 Join 类型、空键误匹配、重复键意外扩张 |
| J5 | 每个保留字段映射正确。输出记录数/多重集合符合追加策略 | 按列位置拼接错字段、静默去重、缺列填零、未经授权截取交集 |
| J6 | 记录按规则归属。exactly_once 时各输出合计还原**被要求分区的适用记录**多重集合。按规则审核授权排除项 | 丢适用行、重复分配、错分区、把不适用/空键记录未经授权静默丢弃 |
| J7 | 所有字段和身份键保留。按约定键重组后还原输入事实 | 丢列、非键列重复、缺公共键、非唯一键重组产生多对多扩张 |

验收必须同时包含正例与负例。记录以带重复次数的多重集合比较，不能用 set 隐藏重复。
正例包括指令允许的列位置变化、语义等价的布局和纯字体或颜色变化。
负例应一次改变一个因素，使失败可解释。不能把多种错误同时注入后声称每一种都已验证。

拆分与重新合并的 round-trip 是额外一致性证据。还需校验分区/字段归属正确，
因为“分错但能重新拼回”仍可能违反任务。关联任务以独立键配对/基数核验为主，不能只比较一个总和。

可直接核对[四类 OP6 节点的 JSON 示例](../examples/op6_contracts.json)。提高难度时可设置同名不同 ID、合法重复、复合键缺维度、字段换序或缺列。应提前写清处理规则，确保正确答案可判定。

<a id="composition"></a>

## 6　依赖、检查点与 Oracle

### 6.1　标注必要依赖

`operations` 列出涉及的 OP 类别，`operation_nodes` 描述每个独立目标。同类操作可以重复，每个节点用唯一 `id`。为每个节点写出 `operation`、适用的 `subtype`、`target` 和 `semantic_contract`。

| 字段 | 需要说明 | 例子 |
|---|---|---|
| `precondition` | 已知信息 | 每条记录含有复合标签和稳定 ID |
| `semantic_effect` | 业务变化 | 将标签拆为国家和日期 |
| `invariant` | 必须保留什么 | ID、记录数和原始缺失状态 |
| `postcondition` | 如何判定完成 | 每个 ID 的两个成分与原标签一致 |

写边前做一次反向检查。若不获取 A 产生的新信息，B 仍能从原始输入正确求出，则不能只因参考脚本先做 A 就连边。可融合为一次计算的两个目标仍可能有语义依赖。分别统计节点总数、不同 OP 类别数和最长依赖路径，明确路径以边数还是节点数计。

`dependency_edges` 使用 `[上游ID, 下游ID]` 对，全部引用已有节点且无环。每条边在 `composition_review.dependency_rationales` 中以 `from`、`to`、`reason` 给出对应的业务依据。单操作用 `single`，只有真实依赖用 `data_dependency`，仅呈现顺序用 `ordering_only`，彼此独立用 `parallel`，兼有依赖和独立分支用 `mixed`。单操作、仅顺序和并行任务的边列表为空。将排序和位置要求另记为 `ordering_constraints`。

### 6.2　检查点与诊断设计

每条目录内案例都要有 `composition_review.checkpoint_review.checkpoints` 数组。适用时写明 `after_node` 或 `after_nodes`、`semantic_result`、`verification_contract`。只引用实际存在且独立核验过的 `reference_xlsx` 或 `reference_json`。若没有可独立验证的中间结果，填写空数组并说明原因。中间文件可用 `diagnostics/intermediate_<node_id>.xlsx` 命名。

| 实验 | Agent 看到什么 | 评分对象 |
|---|---|---|
| Discovery | 原始输入和业务指令 | 最终工作簿 |
| Guided | 原始输入、业务指令及输入定位提示 | 与 Discovery 完全相同的结果 |
| 单操作 | 原始输入和一项可独立完成的子任务 | 该节点的结果和不变量 |
| Oracle | 已验证的正确中间表与剩余任务指令 | 后续操作的正确性，并核查已提供事实的保留 |

例如 Science58 可先单测处理条件和靶点的拆解，再给出已拆好字段的表，检测配对差值计算是否恢复。若 Guided 提升，说明定位信息可能有帮助。若提供正确中间表后仍失败，继续检查后续计算、分组和写表轨迹。仅凭最终分数无法定位首个错误。

在 `diagnostic_review` 记录适用性、理由与状态。待构建用 `planned`。子任务输入、指令、Gold、评分和任务清单都已核验后才能标 `ready`，同时填写可访问的 `manifest`。诊断文件不增加核心任务计数。预先固定配对样本、模型、工具和预算，避免只挑失败运行做 Oracle 后与全体均值比较。

<a id="prompts"></a>

## 7　双轨英文指令

### 7.1　Discovery 主轨

每条新案例提供英文 `instruction.txt`。建议按以下顺序写，确保只读输入和指令就能决定正确结果。

1. **目标与范围**　说明要交付什么报表、使用哪些数据、纳入和排除哪些记录。
2. **字段和保留规则**　明确目标字段、分组、业务键、排序、重复项、原始精度、注释和来源事实的去留。
3. **计算口径**　规定分母、方向、单位、缺失、零值、除零与舍入。明确 `-`、`N/A`、`Suppressed` 等标记的含义，区分原样保留和计算时的解释。
4. **输出约束**　写明必要的工作表、区块、父子表头、语义合并及位置关系。若只要求脚注在数据下方，评分器应接受不同的合法起始行。
5. **交付文件**　明确保存为 `submission.xlsx`。工具名称、目录、预算与提交动作由运行环境统一提供。

省去不必要的源表坐标、正确结果行数、派生值、参考代码、操作标签和 DAG。固定模板所必需的目标坐标、实际业务范围及无法从输入推断的规则须明确给出。审核时将每项硬约束同时对应到 Gold 和评分器，消除隐含条件。

### 7.2　Guided 诊断轨

输入定位有诊断价值时提供英文 `instruction_guided.txt`。文件结构为**输入定位提示、空行、完整 Discovery 原文**，保留原文末尾换行。可给出输入表名称、表头跨度、合并区域和数据块边界。禁止增加输出要求、答案、运算顺序或参考实现。两轨每次只给一份指令，使用同一输入、Gold 和评分器，分开报告。

在 `prompt_tracks` 记录 `discovery` 和已提供的 `guided` 文件名。无合适定位提示时省略 Guided 文件和对应键，在 `guided_diagnostic.reason` 写明原因。仅更换措辞且信息量不变的版本属于语言改写实验。

**示例**　假设输入按地区分组，列头按年份分层。下列英文示例的第一段是 Guided 专用提示，其余部分可单独作为 Discovery。假定每个地区在每个年度只有一项销售额。

> On the source worksheet, years occupy the first header level and measures occupy the second. Merged labels in the first column identify regions.
>
> Create one worksheet named Regional Sales. Keep one row per region in source order. Use the columns Region, Sales 2024, Sales 2025 and Growth. Preserve the two published sales values and their original units. Keep missing sales blank.
>
> Calculate Growth as (Sales 2025 − Sales 2024) / Sales 2024. Leave Growth blank if either value is missing or the earlier value is zero. Retain full precision and display Growth as a numeric percentage with two decimal places. Save the workbook as submission.xlsx.

### 7.3　已有案例的审核示例

| Case | Discovery 保留的业务要求 | Discovery 不再暴露 | 验收重点 |
|---|---|---|---|
| environment21 | Total 列、三条计算行、Mammal/Primate、五类麻醉、原始表头层级 | 精确表头坐标和全部结果规模 | 原值保留、计算、分组、百分比 |
| labor43 | Skill/Area 独立长表化、公司/员工分组合并、两个计数列 | 42/11/48/52 等源数据统计答案、逐格操作方案 | 多值展开、无虚构配对、计数和合并 |
| business13 | 长表恢复二级宽表、2015 对 2014 同比、Notes/Key 保留 | 行数答案、精确 Notes/Key 的绝对坐标、示例增长率 | 字段映射、同比精度、两级表头、文字保留。允许 Notes/Key 的等价位置 |

<a id="blocks"></a>

## 8　输出区块与布局

| layout_policy | 适用条件 | 评测口径 |
|---|---|---|
| block_relative | 普通转换、统计副表、多业务区块。新案例默认 | 按区块标题和字段签名定位，依据业务键、语义表头路径和记录集合匹配。允许未受约束的绝对坐标和间距变化 |
| fixed_template | 业务确实要求填写固定模板、指定坐标或与外部模板接口兼容 | Prompt 明确给出必要位置或模板依据。Evaluator 检查已声明的坐标，不得隐含额外限制 |

固定模板是输出契约，不是额外 OP。旧案例沿用已发布的 Prompt/Evaluator 直到有记录地迁移，不能在同一实验中静默改变合法输出集合。

### 8.1　每个区块的输出契约

每个区块的输出要求在两轨中保持一致，需明确目标 Sheet（如有强制命名）、必需区块标题、字段及顺序（如要求）、层级表头路径/合并要求、记录粒度、业务键或允许重复的匹配规则、计算/分组范围、缺失值、单位、精度、相对顺序以及额外区块是否允许。对区块上下排列的任务，可要求至少一个空白行分隔。不应默认指定恰好几个空白行。相对位置仍须在 Prompt 中明确。Guided 仅额外提供输入结构定位，不能增加输出约束。

以下示例中，预期数量与参考值仅供研究者核验。

```json
{
  "rules": {
    "output_contract": {
      "layout_policy": "block_relative",
      "allow_extra_blocks": false,
      "sheets": [
        {
          "name": "Learning Analysis",
          "blocks": [
            {
              "block_id": "student_profile",
              "title": "Student Learning Profile",
              "header_depth": 2,
              "key_columns": ["Record ID"],
              "row_order": "any"
            },
            {
              "block_id": "performance_summary",
              "title": "Learning Mode Performance Summary",
              "header_depth": 2,
              "key_columns": ["Learning Mode", "Study Time Band"],
              "expected_rows": 6,
              "placement": {
                "below": "student_profile",
                "min_blank_rows": 1
              },
              "row_order": "any"
            }
          ]
        }
      ]
    }
  },
  "operation_nodes": [
    {
      "id": "generate_mode_summary",
      "operation": "OP3",
      "subtype": "G1",
      "record_placement": "separate_block",
      "output_block_ids": ["performance_summary"]
    }
  ]
}
```

将片段合入完整的 `metadata.json` 时，还需完整字段路径（可在 canonical Gold 中记录）、记录范围、聚合规则、数值容差、合并策略和适用的记录保留条件。`record_placement`、`output_block_ids` 与 `rules.output_contract` 使用现行 Schema 已允许的扩展字段。Schema 兼容不等于已经实现区块语义核验，人工 SOP 和案例 Evaluator 仍需检查。

相对布局可用下面的英文指令说明。

> Create a single worksheet named "Learning Analysis". Place the "Student Learning Profile" section first, followed by the "Learning Mode Performance Summary" section below it. Separate the sections with at least one blank row. Each section must contain its specified title, hierarchical headers and records. Do not overlap sections or add unrelated data blocks. The exact starting row of the summary is not prescribed.

具体字段、分组统计公式、精度、保留规则仍必须由实际任务提供。示例文字不替代完整任务。

### 8.2　区块的定位与验证

1. 在 Gold 中记录区块 ID、标题、Sheet、完整字段路径、grain、业务键/多重集合、预期记录和数值、相对层级、必要位置约束。参考绝对坐标仅作为调试信息，除 fixed_template 或明示位置外不得当成硬约束。
2. 在提交文件中使用明确标题、字段签名及上下文定位必需区块。缺失、重复、歧义、交叠的区块必须报告，不能任意挑选最接近 Gold 的候选。允许的标题等价方式须事先固定。
3. 各区块独立解析列路径、行分组和必要合并关系。只在本区块的有效语义合并内展开组名，不能跨区块传播。
4. 按业务键匹配记录。键非唯一时依指令核验多重集合和重复次数。检查 Schema、完整性、记录身份、数值/单位/类型/精度、保留约束和统计范围。OP3 检查新记录契约而不以物理新增行数判断。OP6 分区还检查源记录恰好一次覆盖（或明确授权的重叠/排除）。
5. 检查声明的 Sheet、相对位置、记录/字段顺序、必要空白分隔和非授权内容。不得用忽略整个区块或忽略额外数据来换取布局容忍。OP7 仍验证父子路径、实际要求的语义合并及分组成员，不以装饰性颜色代替结构。
6. 公式与数值等价、缓存、精度按指令规范安全验证。主指标仍为 Hard Task Success，全部必需区块及全局约束通过才为 1。另记录区块级错误与 OP 相关错误，不能将子表成功替代整任务成功。

<a id="metadata"></a>

## 9　元数据与目录登记

### 9.1　按字段对齐

[案例 Schema](../schemas/case_metadata.schema.json)规定单条元数据的类型和条件约束，[目录 Schema](../schemas/catalog.schema.json)规定索引。跨文件校验、运行时检查和人工复核也属于收录流程。直接照抄旧元数据可能遗漏新增要求。

| 位置 | 应填写的内容 |
|---|---|
| `metadata.json` 顶层 Schema 必填 | `case_id`、`benchmark_version`、`domain`、`source_family_id`、`source`、`operations`、`structure_tags`、`split`、`case_relative_path`、`gold_verification` |
| `source` 内必填 | `source_dataset`、`source_instance`、`source_filename`、`source_url`、`license`、`modifications`。可补原始文件哈希、来源类型、许可链接与争议说明。 |
| 目录条目和元数据同名同值 | `case_id`、`case_number`、`case_slug`、`domain`、`source_family_id`、`operations`、`structure_tags`、`split`、`release_role`。数组保持同序。 |
| 目录条目的其余三个字段 | `path` 对应 `case_relative_path`，`source_dataset` 对应 `source.source_dataset`，`source_table_id` 对应 `source.source_instance`。使用仓库相对路径和正斜杠。 |
| 新案例审核记录 | `operation_nodes`、`dependency_edges`、`composition_review`、`prompt_tracks`、`rules` 和 `evaluation`。OP6 每个节点填写表关系契约。记录主要操作、输入输出统计、难度和审核状态。 |

总目录顶层使用 `format_version` 为 `"1.0"`、`benchmark` 为 `"Table Transformation Benchmark"`、`benchmark_version` 为 `"2.2"` 及 `cases` 数组。只向数组加入完整条目。顶层及条目均拒绝未定义字段，补充信息写入案例元数据。

### 9.2　可核对的组合示例

以下片段说明拆解与日期规范化之间的依赖，供合入完整元数据时参考。原始标签同时含国家和日期，要求保留两个独立字段并统一日期表示。解析和规范化各有可核验目标。

```json
{
  "operations": ["OP4", "OP5"],
  "operation_nodes": [
    {
      "id": "extract",
      "operation": "OP4",
      "subtype": "F1",
      "target": "Extract country and date tokens",
      "semantic_contract": {
        "precondition": "One delimited label per record ID",
        "semantic_effect": "Separate country and date components",
        "invariant": "Preserve record IDs and token associations",
        "postcondition": "Both components are identifiable for each record"
      }
    },
    {
      "id": "normalize_date",
      "operation": "OP5",
      "subtype": "N1",
      "target": "Normalize dates to ISO text",
      "semantic_contract": {
        "precondition": "Date tokens use DD/MM/YYYY",
        "semantic_effect": "Represent the same dates as YYYY-MM-DD",
        "invariant": "Preserve date identity and missing values",
        "postcondition": "Each nonblank date has a valid ISO representation"
      }
    }
  ],
  "dependency_edges": [["extract", "normalize_date"]],
  "composition_review": {
    "dependency_type": "data_dependency",
    "dependency_rationales": [
      {
        "from": "extract",
        "to": "normalize_date",
        "reason": "The date token must be identified before its representation can be normalized."
      }
    ],
    "checkpoint_review": {
      "status": "planned",
      "checkpoints": [
        {
          "after_node": "extract",
          "semantic_result": "Record ID, country and original date token",
          "verification_contract": "Compare all components against their source labels by record ID."
        }
      ]
    },
    "diagnostic_review": {
      "suitable": true,
      "status": "planned",
      "rationale": "Supplying parsed fields isolates date normalization."
    }
  }
}
```

可对照仓库中的 [Science58 元数据](../data/science/case_1_realhitbench_science58/metadata.json)查看完整字段。该例的来源、业务规则与检查点仅适用于自身。

<a id="scoring"></a>

## 10　Gold、评分器与回归

### 10.1　从输入建立证据

从输入和业务规则生成 `gold_output.xlsx`，重新打开并按键检查数据、统计范围、精度、表头和结构。用独立逻辑复算关键事实，或从输入在临时副本重建参考文件。避免读取待验证的结果作为期望值。保留原始单位和缺失状态，精确运算优先采用 Decimal，按指定节点舍入。

在 `metadata.json` 填写 `gold_verification`。下例适用于案例目录内确有同名验证脚本的情况。脚本检查失败须返回非零退出码。

```json
{
  "gold_verification": {
    "method": "case_verifier",
    "script": "verify_reference.py",
    "scope": "Recompute each record from the input and check all derived values by business key."
  }
}
```

| `method` | 含义 |
|---|---|
| `case_verifier` | 提供案例内的 `script`、可选 `args` 和 `scope`。从源表独立复算并核对 Gold，失败时退出非零。 |
| `reference_rebuild` | 提供案例内的 `builder` 和可选 `args`。在临时副本从输入生成新的 `gold_output.xlsx`，再用原案例评分器检验。 |
| `source_checkpoints`、`source_reconciliation` | 复用项目已有的独立检查。前者显式指定 `adapter`。 |
| `source_evaluator`、`snapshot_only` | 记录证据缺口。案例目录中的条目使用这两种声明时，验收会失败。 |

`case_verifier` 和 `reference_rebuild` 使用案例目录内的相对脚本路径。重建流程从临时副本移除原 Gold 和 canonical，再生成 `gold_output.xlsx` 并用原评分器检查。独立核对与参考重建分别统计。`integration.archive` 仅记录原包出处。仅有快照或同一评分器自查的案例不能通过现行一键验收。

### 10.2　评分入口

`evaluate.py` 必须提供 `evaluate(path)`。传入候选 XLSX 路径，返回字典，`hard_task_success` 使用整数 0 或 1。错误应包含工作表、区块、业务键或单元格位置及失败原因，方便研究者核查。

```python
# 返回值示例
{"hard_task_success": 1, "errors": []}
{"hard_task_success": 0, "errors": ["Regional Sales, West, Growth: incorrect denominator"]}
```

**Hard Task Success** 要求文件有效且所有必需区块、数据与全局约束同时通过。缺少整块输出时，即使已写出的单元格完全正确也记 0。细分指标用于定位问题。

- **值与类型**　事先定义绝对和相对容差、缺失标记、文本和数字的等价关系。数值 0.15 配 `0.00%` 显示为 15.00%，文本 `"15.00%"` 不具备相同数值类型。百分点和比例需按源单位解释。
- **公式**　指令未限定实现时接受正确数值和支持的等价公式。无缓存时安全求值，有缓存时防止旧缓存掩盖错误公式。注明支持范围，隔离重算，禁止执行不可信宏、外链或任意代码。
- **布局与样式**　保留业务分组、明确要求的合并跨度及显示精度。字体、字号、颜色、边框、单格合并和仅由样式形成的空白范围默认忽略。若缩进表达成员层级，应核验其业务含义。
- **数据覆盖**　没有顺序要求时按业务键或带重复次数的多重集合比较。有明确排序、插入位置、字段顺序和授权删除要求时逐项验证。

### 10.3　错误注入和等价正例

先让原 Gold 通过，再对副本一次只改变一个因素。建议覆盖错数、删行、重复行、错列或错维度、破坏分组等至少五类适用错误。每次修订指令或评分器均复查等价解和反例。

| 操作 | 核心不变量 | 至少一个典型错误注入 |
|---|---|---|
| OP1 | 事实多重集合、维度→值映射与单位 | 错误地交换年份/指标值 |
| OP2 | 既有记录键、源值与派生公式语义 | 将归一比例误当作百分点 |
| OP3 | 新记录 grain、Schema、身份、分组范围、数量、生成数值及声明的输出区块契约 | 漏掉统计副表、分组错配、统计值错误 |
| OP4 | 复合字段组件、关联和覆盖 | 拆字段时把两个组件错配 |
| OP5 | 同一属性的目标类型/单位/编码、缺失 | 把 `N/A` 或缺失改成零 |
| OP6 | 键/基数/路由/覆盖/可重建性 | Join 错键或 Partition 漏行 |
| OP7 | 语义路径、分组成员与必需合并关系 | 跨父组错误合并 |

| 测试 | block_relative 预期 |
|---|---|
| 参考 Gold | PASS |
| 在允许范围内整体移动统计副表或增加空白分隔行，并同步调整语义合并及公式引用 | PASS |
| 改变未要求的颜色、字体、边框 | PASS |
| 允许任意顺序时交换明细记录，保持对应关系 | PASS |
| 缺失、重复、交叠或错放必需区块 | FAIL |
| 错误分组键、缺行、多行、错误统计、重复项被删除 | FAIL |
| 破坏必需表头路径/语义合并，或者遗漏必需源事实 | FAIL |
| 未授权增加 Sheet、区块或数据 | FAIL |

fixed_template 中对明确禁止的位置偏移应 FAIL。未规定的样式变化仍应 PASS。

<a id="acceptance"></a>

## 11　验收与发布

### 11.1　从仓库根目录执行

使用 Python 3.11 或以上版本和可运行 Linux 容器的 Docker 环境。安装依赖后，完整验收与 GitHub Agent Baseline 共用 [check_cases.py](../scripts/check_cases.py)。

```bash
python -m pip install -r requirements.txt
python scripts/check_cases.py
```

| 用途 | 命令 |
|---|---|
| 仅核对目录、Schema、DAG 与来源家族 | `python scripts/validate_annotations.py` |
| 单案例 Gold 核验，可替换为自己的 case ID 或目录名 | `python -m scripts.check_gold --case case_1_realhitbench_science58 --require-independent` |
| 全量验收并导出逐案证据 | `python scripts/check_cases.py --gold-report gold_evidence.json` |
| 无 Docker 时先检查数据与回归 | `python scripts/check_cases.py --without-docker` |

一键命令依次执行目录与标注检查、所有案例的 Gold 评分及来源核验、Docker 镜像构建、运行器与案例回归、公开示例专项检查。任一阶段失败则非零退出。无 Docker 模式跳过镜像构建和容器集成测试。GitHub 公开示例工作流还会先重新生成 Environment21 和 Business13，再运行无 Docker 模式。本地一键命令直接读取当前文件。

### 11.2　交付前逐项签核

- [ ] 来源、许可、改造和版本可追溯。按工作簿内容、来源家族、业务目标和模板检查近重复。
- [ ] 输入或输出的复杂结构与任务直接相关。原始工作簿、隐藏内容、公式和注释均完成泄漏检查。
- [ ] 英文指令足以确定答案，所有硬约束都能找到对应的评分检查。Guided 仅增加输入定位，或有明确缺省理由。
- [ ] 目录与元数据一致。逐节点审过操作边界、依赖理由、中间状态和诊断适用性。
- [ ] Gold、等价正例和各项反例均符合预期。检查了正确结果的来源证据，保留一键验收结果。
- [ ] 由另一位审核者核对关键事实、统计口径、结构和评分公平性，记录通过、返工或拒收及理由。

可用 `draft`、`reviewed`、`validated`、`frozen` 跟踪进度。自动验收只覆盖已实现的检查。正式冻结前须完成独立核验和人工复核。遇到来源不清、规则多解、必要数据缺失、错误输出被放行、结构标注不符、同源泄漏或无意义重复时先返工，无法修复则拒收。许可不符合预期发布方式的材料保留在受限范围。

公开示例用 `split=example`，按用途记录 `release_role=public_demo` 或 `review`。提交前核对变更清单，保留当前规范、可执行代码、Schema 和经审核的案例。原始压缩包、内部来源台账、草稿、历史分册及未脱敏实验记录另存本地。变更输入、指令、Gold、评分规则或来源时记录版本和理由。

<a id="experiments"></a>

## 12　实验与复现

### 12.1　研究设计

围绕七类操作、复杂结构、组合泛化、失败传播与规模鲁棒性建立对照。建设目标约 1,200 条，其中单原子 720、双原子 360、三原子 120。建议真实来源或真实表改造占比至少 80%，覆盖至少五个领域。可先按每类约 20 条试点，根据来源和质量调整。以上数字用于规划，实际数量从当前目录统计。

建议按来源家族将正式数据划分为 Train / Dev / Test 约 60% / 15% / 25%。在冻结前检查模板近重复、同源变体和已公开答案。未见组合实验另行保留训练和开发中未出现的依赖模式。比较任务时控制来源、事实量、指令信息、结构和工具预算，分别报告单操作、组合、结构、规模、提示轨道和 OP6 四个子组。

### 12.2　运行 Agent

运行器提供 `view_xlsx`、`bash`、`submit`。宿主机保存凭据与评测材料，容器只读取本次输入，使用独立工作区。每次运行使用无网络、非 root、资源受限的容器。`submit` 检查 XLSX 可读性，最终评分在容器停止后由宿主机执行。只有验收数据时运行第 11 节即可。

下列 PowerShell 示例会实际调用模型。先在运行配置中选择有访问权限的模型和服务，使用新的输出目录。

```powershell
docker build -t ttb-agent:0.1 -f benchmark/Dockerfile benchmark
$credential = Read-Host 'API key' -AsSecureString
$env:PARATERA_API_KEY = [System.Net.NetworkCredential]::new('', $credential).Password
try {
    python -m benchmark.runner --models Qwen3.6-27B --cases TTB_V2_1_RHB_environment21_OP2_OP3_001 --tracks discovery --repeats 1 --workers 1 --output-dir runs/smoke
} finally {
    Remove-Item Env:PARATERA_API_KEY
}
```

模型、轨道、温度、调用上限、工具超时、Token 预算及重试设置见[运行配置](../benchmark/config.json)。支持 `--key-stdin`。运行器的 `--cases` 接受领域或完整案例 ID。省略时按整个目录规划任务。实验次数等于模型数、每条案例可用轨道数之和及独立重复数三者相乘。区分使用量停止阈值和单次调用上限，保留超时、重试、推理设置与缺失 usage 的记录。

### 12.3　统计、归因与复评

每次独立重复均进入统计。按模型和轨道报告平均成功率、计划次数、完成次数和基础设施失败次数。未提交的运行主分为 0，故障单列并保留在预定运行分母中。比较不同 Agent 时统一工具权限、模型版本、预算和提交协议。另列 Schema、行数、事实多重集合、数值、约束和原值保留表现，以及 Token、工具调用、时间、成本和失败率。

错误可多选。E1 结构识别、E2 指令理解、E3 字段结构、E4 数据映射、E5 计算、E6 数据保留、E7 组合、E8 工具执行、E9 输出约束。结合实际读表、代码、提交物和检查点识别首个可观察错误，区分随后传播的错误。对无法从证据确认的原因保留不确定性。

保存 `manifest.json`、`summary.json`、`summary.csv`、每次运行的 `trajectory.jsonl`、`messages.json`、`workspace/submission.xlsx` 和 `result.json`。相同指纹可跳过完成的运行。输入、指令、配置或镜像变化后换新目录重跑。仅评分器修复且任务与提交哈希一致时，对完整原矩阵统一复评，另存成绩及修订原因。

```bash
python -m benchmark.rescore runs/pilot --reason "Document the scoring correction here"
python -m benchmark.report runs/pilot
python -m benchmark.report runs/pilot --corrected
```

将 `runs/pilot` 换成已有实验目录。保存原成绩、修订成绩和 `rescore_manifest.json`。对外报告说明使用的标准版本、样本范围、许可、局限及影响可比性的修订。
