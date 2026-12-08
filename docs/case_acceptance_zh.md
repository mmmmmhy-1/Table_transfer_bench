# 新案例验收清单

在项目根目录安装依赖后运行：

```bash
python -m pip install -r requirements.txt
python scripts/check_cases.py
```

GitHub 的 Agent Baseline 工作流调用同一命令。默认构建 Docker 测试镜像，并运行目录和标注校验、案例及评测器回归、公开样例专项测试。命令在首个失败阶段退出并返回非零。Docker 不可用时可运行 `python scripts/check_cases.py --without-docker`，该模式跳过 Docker 集成测试。公开样例工作流先在 CI 工作区重新生成 Environment21 和 Business13，再调用同一入口的无 Docker 模式。本地命令直接检查当前案例文件。

## 提交前逐项检查

1. **登记案例。** 在 `data/<domain>/case_<N>_<slug>/` 放入 `input.xlsx`、`gold_output.xlsx`、`instruction.txt`、`metadata.json`、`evaluate.py`，并在 `data/catalog.json` 增加对应条目。案例 ID、路径、来源家族、操作与结构标签、划分须与元数据一致。输入或指定输出至少一端须具备任务相关的语义结构复杂性。
2. **编写指令。** Discovery 写清业务目标、规则、需保留的结构及交付文件 `submission.xlsx`。Guided 可用时，先写只定位输入区域的提示，再逐字拼接完整的 Discovery 正文（含原有结尾换行），并在 `metadata.prompt_tracks.guided` 指向 `instruction_guided.txt`。若无适合的定位提示，可省略该文件及 `prompt_tracks.guided`，并在 `guided_diagnostic.reason` 写明原因。
3. **实现评分器。** `evaluate.py` 须暴露 `evaluate(path)`，接受待评分工作簿的路径，并返回字典，例如 `{"hard_task_success": 1, "errors": []}`。失败时返回整数 `0` 和可读错误。可用自己的实现或复用共享评测器。正确 Gold 和指令允许的等价输出应通过，错误值、漏项及必要结构损坏应被拒绝。
4. **登记组合审查。** `composition_review` 必须存在。按实际依赖填写 `dependency_type` 和 `dependency_rationales`。引用的节点和文件必须有效。`checkpoint_review.checkpoints` 必须为数组，可核验的节点列出检查点，没有适用项时用 `[]` 并说明原因。若诊断状态标为 `ready`，须指向实际存在的任务清单。详见[组合诊断规范](composition_diagnostics_v2.2_zh.md)。
5. **提交来源到答案的证据。** 每条案例在 `metadata.json` 声明 `gold_verification`。一键验收先用评分器核对 Gold，再按声明运行复算或验证。所有案例都需提供独立检查或参考重建。 `integration.archive` 用于记录来源归档。
6. **验收目录字段。** [目录 Schema](../schemas/catalog.schema.json) 检查必填字段、拼写、类型及枚举。跨文件校验继续检查文件路径、Metadata 一致性和来源家族划分。

## Gold 验证入口

| `method` | 含义 |
|---|---|
| `case_verifier` | 提供案例内的 `script`、可选 `args` 和 `scope`。从源表独立复算并核对 Gold，失败时退出非零。 |
| `reference_rebuild` | 提供案例内的 `builder` 和可选 `args`。在临时副本从输入生成新的 `gold_output.xlsx`，再用原案例评分器检验。 |
| `source_checkpoints`、`source_reconciliation` | 复用项目已有的独立检查。前者显式指定 `adapter`。 |
| `source_evaluator`、`snapshot_only` | 记录证据缺口。案例目录中的条目使用这两种声明时，验收会失败。 |

用 `python -m scripts.check_gold --case <case_id或slug> --require-independent` 严格核对单条案例。用 `python scripts/check_cases.py --gold-report gold_evidence.json` 导出逐案验证结果。

## 案例留存文件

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

仅检查标注时仍可运行 `python scripts/validate_annotations.py`。提交前以一键命令为准。来源授权、指令歧义和标注的业务合理性仍需人工复核。
