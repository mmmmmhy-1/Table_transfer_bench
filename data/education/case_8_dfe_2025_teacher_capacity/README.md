# England qualified-teacher capacity and classroom support

## 任务

把英格兰 2025/26 学校工作人员统计重构为一张 20 行、16 列的师资容量报告。输入是单张连续表，包含官方发布的 20 个学校群体和 14 个 Headcount/FTE 指标。输出保留群体顺序，用四层列头呈现合资格教师容量、兼职结构、无 QTS 教师占比及助教支持强度。输入和输出均只有一个工作表。

真实四层路径例如 `Teachers → All qualifications → Part-time → FTE`（输入）与 `Teachers → Qualified → Part-time → FTE`（输出）。单位、标题、年份均不计入该深度。行路径由 `Phase → Governance → School group` 组成；不同父级下的 `All schools`、`Free school` 等不可混为一行。

## 复杂性和计算口径

合资格教师由相同群体、相同工作模式、相同指标的总教师数减去 Without QTS 得到。兼职人数份额与兼职 FTE 份额是两个不同结果；助教支持强度的分母是合资格教师 FTE。助教 headcount 沿用 DfE 合同计数定义，不能解释为去重人数。

总量与分项均保留官方发布值，不把互相重叠的学校群体相加，也不强制用分别舍入的工作模式分项重算发布总量。实际反例：英格兰总计的助教 FTE / 100 合资格教师 FTE 为 65.3464926796，用所有教师 FTE 当分母会变成 63.2933869963；Primary free school 的合资格总 FTE 为 3889.76，用 full-time 与 part-time 两项相加则得到 3889.75。

本例只标注真实的 OP2-D1（派生指标）与 OP7-T3（重建新的列层级）。两者语义上并行，没有为凑数增加 OP 或依赖边。L4 是多操作结合复杂结构的设计标签；未声称已由 Agent 实验验证难度。

## 来源与改造

来源：Department for Education, **Size of the school workforce**，2025 报告年度。官方数据页面：
https://explore-education-statistics.service.gov.uk/data-catalogue/data-set/47006239-5f46-4c97-8ae0-38fd288d1c1e

下载链接：在上述地址末尾加 `/csv`。完整文件有 43,595 条记录；本例选取 `time_period=202526`、`geographic_level=National` 的全部 20 条。14 个指标的 280 个原始值未改写。将官方学校类型拆为三级行标签，并将实际字段维度重建为层级列头，属于受控版式改造，未虚构年份、人群或数值。

数据集发布于 2026-06-04、更新于 2026-07-09，检索于 2026-12-14。精确下载 SHA-256、选择条件、官方 URL、许可依据和改造记录见 metadata.json。数据页面的 JSON-LD 与页脚均声明 Open Government Licence v3.0。

Contains Department for Education public sector information licensed under the Open Government Licence v3.0: https://www.nationalarchives.gov.uk/doc/open-government-licence/version/3/

## 使用与验证

要求 Python 3.10+、openpyxl 3.1+。用仓库环境即可运行，无需案例内再附依赖清单。给 Agent 的材料仅为 `input.xlsx` 和所选的一份指令。`instruction_guided.txt` 仅在开头增加输入定位提示，后面逐字保留完整 Discovery；不要同时把评审文件或 Gold 发给 Agent。

```bash
python evaluate.py submission.xlsx
python verify_reference.py --check-evaluator
python verify_reference.py --official-csv /path/to/official_workforce.csv --check-evaluator
```

评分器按业务路径重新读取哈希固定的 input，独立计算预期值，不读取 Gold 作为答案。接受整体平移、数值常量及受限的有效同表公式；严格检查合并层级、记录覆盖和数值类型。字体、颜色、边框不评分。数值绝对误差上限 1e-8；百分比在文件中存为份额，格式只影响显示。

`verify_reference.py` 内嵌精确来源摘录、CSV 记录索引与原学校类型名称；使用 ZIP/XML 读表、整数百分之一与 Fraction 独立重算，不复用评分器的解析/运算。它覆盖全部 280 个来源观察和 260 个结果数值，核对两张表的路径、合并和哈希。可选参数能把摘录逐项对照精确的官方原始 CSV。回归包含错分母、错总量、错父级、文本数字、缺失/额外内容、非法公式、正确公式、缓存冲突、整体平移和输入篡改。

## 交付范围

案例目录恰有 8 个文件：input.xlsx、gold_output.xlsx、instruction.txt、instruction_guided.txt、evaluate.py、metadata.json、README.md、verify_reference.py。预览图、原始大 CSV 和制作临时文件由交付包外另行提供，不构成 Agent 输入。Gold 校验通过不等于真实 Agent 试跑；独立维护者评审和真实试跑仍待完成。

## Repository acceptance

Validated in a temporary copy of `mmmmmhy-1/Table_transfer_bench` `candidates` at `8af15fd76e86ea02b7226f3c60e1a57cde238a37`, with these three new candidates registered (44 cases total). `python scripts/check_cases.py --without-docker` passed: 44/44 Gold evidence checks, 44 unit tests passed and one Docker integration test skipped, plus the repository example checks. No remote files were changed. Human review and an isolated agent trial are still pending.
