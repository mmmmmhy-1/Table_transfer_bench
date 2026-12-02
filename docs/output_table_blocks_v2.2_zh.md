# V2.2 输出逻辑表区块（Table Block）与等价评测规范

> 2026-12-02 增补。适用于单表、多区块、多 Sheet 的 XLSX 转换任务。保持 V2.2、OP1–OP7 和所有既有 Case ID 不变。本规范定义新案例的构造/验收要求；不表示通用区块评测器已经实现，也不自动迁移旧案例。

## 1. 逻辑记录与物理位置分离

一个 Table Block 是有明确 Schema、记录粒度（grain）、记录身份及业务边界的逻辑表。一个 Sheet 可以包含多个逻辑表。OP3 Derived Record Generation 可将派生记录加入原逻辑表，也可以生成独立统计区块或独立统计 Sheet；位置不改变 OP 类别。纯复制、分区、字段拆分、关系关联、宽长重塑均不因产生新 Sheet 或物理行而计 OP3。

OP3 节点建议记录 `record_placement`（新案例人工审核必须明确；旧案例可缺省）：
- `inline_rows`：原逻辑表中新增 Total、Subtotal、Mean、对照或补全记录。
- `separate_block`：同一 Sheet 中具有独立字段结构的派生统计表。
- `separate_sheet`：独立 Sheet 中的派生统计表。

若一个节点涉及多个不同放置方式，按各输出目标分别记录放置方式，可在 `rules` 中列明 block_id 到 placement 的映射；不为物理位置重复计 OP，也不因位置人为连 DAG 边。

## 2. 布局策略

| layout_policy | 适用条件 | 评测口径 |
|---|---|---|
| block_relative | 普通转换、统计副表、多业务区块；新案例默认 | 按区块标题和字段签名定位，依据业务键、语义表头路径和记录集合匹配；允许未受约束的绝对坐标和间距变化 |
| fixed_template | 业务确实要求填写固定模板、指定坐标或与外部模板接口兼容 | Prompt 明确给出必要位置或模板依据；Evaluator 检查已声明的坐标，不得隐含额外限制 |

固定模板是输出契约，不是额外 OP。旧案例沿用已发布的 Prompt/Evaluator 直到有记录地迁移，不能在同一实验中静默改变合法输出集合。

## 3. 每个区块的输出契约

在 Discovery 与 Guided 中同时明确：目标 Sheet（如有强制命名）、必需区块标题、字段及顺序（如要求）、层级表头路径/合并要求、记录粒度、业务键或允许重复的匹配规则、计算/分组范围、缺失值、单位、精度、相对顺序以及额外区块是否允许。对区块上下排列的任务，可要求至少一个空白行分隔；不应默认指定恰好几个空白行。相对位置仍须在 Prompt 中明确。Guided 仅额外提供输入结构定位，不能增加输出约束。

示例（仅用于说明契约，非已发布案例的实验结果；预期数量及参考值不向 Agent 暴露）：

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

该片段不是完整 metadata.json；实际案例还需完整字段路径（可在 canonical Gold 中记录）、记录范围、聚合规则、数值容差、合并策略和适用的记录保留条件。`record_placement`、`output_block_ids` 与 `rules.output_contract` 使用现行 Schema 已允许的扩展字段；本次不新增机器必填项。Schema 兼容不等于已经实现区块语义核验，人工 SOP 和案例 Evaluator 仍需检查。

英文指令示例：

> Create a single worksheet named "Learning Analysis". Place the "Student Learning Profile" section first, followed by the "Learning Mode Performance Summary" section below it. Separate the sections with at least one blank row. Each section must contain its specified title, hierarchical headers and records. Do not overlap sections or add unrelated data blocks. The exact starting row of the summary is not prescribed.

具体字段、分组统计公式、精度、保留规则仍必须由实际任务提供；示例文字不替代完整任务。

## 4. Canonical Gold 与 Evaluator 的实现及验收要求

1. 在 Gold 中记录区块 ID、标题、Sheet、完整字段路径、grain、业务键/多重集合、预期记录和数值、相对层级、必要位置约束；参考绝对坐标仅作为调试信息，除 fixed_template 或明示位置外不得当成硬约束。
2. 在提交文件中使用明确标题、字段签名及上下文定位必需区块；缺失、重复、歧义、交叠的区块必须报告，不能任意挑选最接近 Gold 的候选。允许的标题等价方式须事先固定。
3. 各区块独立解析列路径、行分组和必要合并关系；只在本区块的有效语义合并内展开组名，不能跨区块传播。
4. 按业务键匹配记录；键非唯一时依指令核验多重集合和重复次数。检查 Schema、完整性、记录身份、数值/单位/类型/精度、保留约束和统计范围。OP3 检查新记录契约而不以物理新增行数判断；OP6 分区还检查源记录恰好一次覆盖（或明确授权的重叠/排除）。
5. 检查声明的 Sheet、相对位置、记录/字段顺序、必要空白分隔和非授权内容；不得用忽略整个区块或忽略额外数据来换取布局容忍。OP7 仍验证父子路径、实际要求的语义合并及分组成员，不以装饰性颜色代替结构。
6. 公式与数值等价、缓存、精度按指令规范安全验证。主指标仍为 Hard Task Success：全部必需区块及全局约束通过才为 1。另记录区块级错误与 OP 相关错误，不能将子表成功替代整任务成功。

## 5. 最低回归测试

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

fixed_template 中对明确禁止的位置偏移应 FAIL；未规定的样式变化仍应 PASS。

## 6. 迁移与研究边界

- 不改变已有 Case ID、Input、Gold、Prompt、Metadata、Evaluator 或历史实验结果。本次为标准修订。
- 新案例及主动迁移的旧案例应同步更新两版 Prompt、Metadata、canonical Gold、Evaluator 和测试，并记录契约版本；完成真实正/反例验证前不标记为 validated/frozen。
- 现有 OP3 旧标签和 G1–G4 子型需要按新定义逐案复核，不能无证据自动重标；同一来源家族和原有数据划分规则保持不变。
- 本规范不要求模型提供中间文件或采用参考代码。副表是独立业务输出时才计入主轨；仅供 Oracle/单操作诊断的中间表仍留在 diagnostics/。
