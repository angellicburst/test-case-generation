---
name: test-case-generation
description: >
  当用户基于需求文档、设计文档、接口说明、原型图或明确的需求描述生成 Markdown、Excel (.xlsx) 或 XMind (.xmind) 格式的测试用例，或对既有本技能测试用例执行需求变更维护、待确认项回复落位、改稿后多格式同步与规范校验时使用本技能；即使用户只说“写用例”但已提供足以拆分测试点的需求材料，也应使用。
  技能生成并维护可执行、可验证、可追溯的本地用例文件。
  不用于仅做需求评审、测试分析、测试计划、缺陷分析，或未提供需求材料与目标用例文件的泛泛测试用例咨询。
---

# 测试用例生成

## 运行环境

- Python 3.10+；Markdown 与 XMind 仅需标准库，Excel 另需 `openpyxl`（`pip install -r "{技能根目录}/requirements.txt"`）。
- 按本机命令使用 `python` 或 `python3`。脚本以 UTF-8 读写并输出，`stdout`/`stderr` 统一 UTF-8。
- Markdown 用例文件必须为 UTF-8。

## 执行流程

### 1. 确认输入与元数据

- 材料整文件不可读或部分可读时，指出文件、受影响章节与原因，询问补充或确认忽略；不得静默跳过。
- 办公文档须查完整性：读取 `.docx` 时检查压缩包条目，除正文与表格（`word/document.xml`）外，同步提取并审阅批注（`word/comments.xml`、`word/commentsExtended.xml`）、脚注/尾注（`word/footnotes.xml`、`word/endnotes.xml`）及嵌入图片（`word/media/*`）；读取 `.xlsx` 需求材料时一并检查单元格批注；仅存在于图片/批注/附件且当前环境无法读取的内容，须报出文件名与受影响部分，不得静默跳过。
- 解析输入材料产生的临时提取文件与临时 IR 一致，一律写入系统临时目录（`%TEMP%`/`/tmp`），严禁写入工作区或交付目录。
- 识别需求名称、上线日期、范围与输出格式；调用方已给出的元数据直接采用、不重复询问，委派执行时回传最终值；需求与设计文档同时提供时按[测试规则](references/test-rules.md#多源材料与真实性)的“多源材料基准”处理。
- **元数据决策顺序**：先确认缺失的上线日期与输出目录，再按目标路径查同名文件；其他日期文件不作候选、不在定日期前问覆盖；无 `TCD` 约定且用户未指定目录时，合并提问必须确认目录（当前目录可作默认）；`TCD` 存在性用 `Path("TCD").is_dir()` 或 `test -d TCD` 判定，不用 `ls` 管线。
- 未指定格式默认 Markdown。上线日期为 `YYYY-MM-DD` 或 `未指定日期`，不得从文件名、当前日期、目录或分支名推断（按日期分批的输入目录可作候选）；`20261128`、`2026/11/28` 等规范化为 `YYYY-MM-DD` 并说明，不追问；无日期概念时由用户指定文件名或替代标识。
- 新建不读已有用例；同名文件存在须先确认覆盖（自动模式或 Git 跟踪也不得绕过），维护模式才读目标文件与变更；存在性用 `Path.exists()` 或 `test -e`，异常按无法确认处理并询问。
- 仅核心规则/范围缺失冲突时暂停澄清；局部细节记入 `待确认`；缺失项合并提问，细则见[测试规则](references/test-rules.md#元数据交互)。

### 2. 分配需求任务

一个独立需求对应一份文档。路径优先级：用户指定目录/文件名 → 项目 `TCD/{上线日期}/{格式}/` 约定 → 询问用户（`{格式}` 取 `Markdown`/`Excel`/`Xmind`，目录名统一为 `Xmind`；正文术语仍写 XMind）。默认文件名 `测试用例-{上线日期}-{需求名称}.{md|xlsx|xmind}`，用户指定完整文件名时原样使用。

### 3. 需求分析与测试设计

按[测试规则](references/test-rules.md)的“功能点拆分与用例组织”“测试设计能力”“用例设计原则”拆分功能点与测试要点：

- 用例单一逻辑，含前置、步骤与可判定预期。
- 纯发布配置与运维 DDL 不单列运维用例，归并到读写该表的业务功能点。
- 待确认项按风险排序，单模块常规需求收敛在 3~5 项内。
- 多格式输出时，把业务设计、追溯与字段统一写入单一临时 IR；不手写同构副本，不手工做有损互转。

### 4. 编写临时合并 IR

- 按[追溯规范](references/traceability-matrix.md)建条目；**单一临时 JSON**、脚本与材料临时提取文件放系统临时目录（`%TEMP%`/`/tmp`，勿放交付目录或工作区），结构见 `assets/example-cases-baseline.json`。`source` 四类取值为实际材料文件名、`需求原文`、`用户补充确认`、`外部规范:{规范名及版本}`；内联需求 `location` 写 `需求原文-{章节/段落/原句}`；引用外部技术规范时 `source` 必须用半角冒号并写明规范名称与版本（如 `外部规范:RFC 7231`），不得用全角冒号或省略名称/版本。
- 用例 ID 为 `TC-{需求简写}-{3 位流水号}` 的永久主键（跳号、新增与 `--renumber` 规则见[测试规则](references/test-rules.md#用例-id-稳定策略)）；需求简写取需求名称核心词 2~8 位大写字母/数字，单需求统一前缀、不绑定模块名。
- 规模策略：单模块、≤30 条或维护更新串行；多模块 >30 条且可并行时按模块并行设计，主代理合并去重后渲染。
- `cases` 每条包含 `id`、`module`、`type`、`group`（可空）、`polarity`（正向/反向）、`title`、`design_method`、`priority`、`pre_operations`、`test_data`、`steps`、`expected_results`、`post_operations`、`traceability_refs`；`title` 保持纯净，不写模块前缀且不得以任意 `[...]` 开头（含 `[{模块}]`；Excel 渲染器按 `module` 自动拼接为 `[{模块}] {用例标题}`）；`design_method` 生成 Excel 或 XMind 时必填，仅 Markdown 可选；`meta.case_count` 不得手填。数组项填纯文本，不写 `- `/`1. ` 前缀；无测试数据或后置操作时写 `[]`，不写 `["无"]`。
- 起草态 IR：`schema_version` 固定 `"2.0"`；`meta` 含 `requirement_name`、`release_date`、`coverage`/`notes`、`sheet_name`（默认 `"测试用例"`），`title` 可省由脚本拼接；`traceability` 的 `已覆盖`/`待覆盖` 条目不手填 `case_ids`（由 `traceability_refs` 派生）。
- 字段取值、枚举与渲染按目标格式的规范和模板确定，见[格式索引](#格式索引)。

### 5. 一键渲染与校验

渲染前按[交付前检查](#交付前检查)除末条外自检 IR，再做最小能力预检：

- 能力异常分级（脚本在 `{技能根目录}/scripts/`）：① 缺 `openpyxl` → 不可生成/校验 Excel，给出“安装依赖 / 仅出 Markdown 与 XMind”；② 校验脚本缺失 → 报路径与影响，确认后标注“未校验”继续（不得伪称通过）；③ 无法执行命令 → 跳过预检，MD 标注“未校验”；Excel 与 XMind 说明不具备二进制归档生成条件。
- 执行 `render_cases.py`：统一渲染、校验与原子写入；输出文件已存在时一律须经用户确认后加 `--force`，不设同轮重渲染或来源豁免。失败修正 IR 重跑；Excel 或 XMind 占用时脚本已回滚并保留 IR，关闭占用程序后重跑，严禁拆写格式或留候选文件。渲染按 `模块 → 子模块（可空，无子模块置末）→ 组内按测试类型固定序` 自动重排用例树（见[Markdown 规范](references/markdown-format.md#人工改稿与维护)）。

`render_cases.py` 已内置多格式与跨格式全量校验，渲染成功后不再单跑校验脚本；立即用 `case_baseline.py inspect [--merged]` 抽查（按本轮产物同传 `--markdown`、`--excel` 和/或 `--xmind`）；当产物中不存在未解决的 `待确认` 条目、汇报中无待裁决后续变更且抽查无误后，才执行 `case_baseline.py cleanup --baseline "<ir.json>"` 清理 IR，仍有待确认或待裁决项时保留临时 IR 至确认收敛。**严禁用 `grep`/`sed`/`awk`/`paste` 或自写 `python -c`/heredoc 提取结构化字段、拼装 ID↔标题映射或替代 `inspect` 核验产物**：查全量用例/追溯目录与 ID 映射一律用 `inspect [--merged] --list`，核验用例与追溯明细一律用 `inspect [--merged] --ids ... --trace-ids ...`（`--ids` 覆盖全部修改/新增用例，`--trace-ids` 覆盖涉及条目；确认维护按旧口径关键词回扫定位 ID 的合法通道见[测试规则](references/test-rules.md#确认维护)）。`inspect` 输出必须完整读取，**严禁叠加 `head`/`tail`/`sed`/`more` 等管道截断**；用例或追溯条目较多时，先用 `inspect [--merged] --list` 核对全量目录，再按 `--ids`/`--trace-ids` 分批（每批约 10 条）完整查看明细。`check` 默认验证终态 IR 或终态基线一致性，起草中无派生 `case_ids` 的 IR 仅可用 `--draft`，不作渲染前置。`inspect --search "<关键词>"` 按用例字段定位命中 ID 与命中字段，是旧口径全局回扫的首选；`--placeholders` 列出占位 ID 及含 `[待确认]`/待补充/TODO/TBD 的字段；`inspect` 另输出仅在有告警时出现的结构/均衡提示（同名分组、占位词、步骤数 >7、P0/P4 失衡）。校验通过不代表业务正确，发现问题按第 6 步改 IR 重渲染。

### 6. 汇报与维护

- 汇报每个工作表/画布/文件的名称、数量与路径，逐项展示 `待确认` 的来源/定位、未明确项、假设与确认问题，无待确认项时明确说明；数据取自 `inspect [--merged]` 输出（含工作表/画布列表与 `补充说明`，全量用例/追溯目录用 `--list`），禁止凭记忆估算或省略。汇报中向用户抛出的任何影响测试范围或用例断言的待裁决判断或衍生假设，必须先写入产物 `待确认项`，关联用例的确定性预期不得依赖该未确认假设；严禁产物 `待确认` 归零而汇报另提待裁决问题（见[追溯规范](references/traceability-matrix.md#待确认项的记录与收敛)）。
- 交付目录只保留最终 `.md`/`.xlsx`/`.xmind`，不保留临时 IR 或 JSON 矩阵。
- 确认变更：IR 仍在则直接改，改后重走第 5 步；若新增占位 ID 且需保留临时 IR，先执行 `case_baseline.py assign-ids --baseline "<ir.json>" [--id-prefix ...]` 固化 ID，经用户确认覆盖后再执行 `render_cases.py --force`；仅当本轮即收敛并清理 IR 时，可经用户确认覆盖后直接执行 `render_cases.py --assign-ids --force`。随后用 `inspect --merged --ids <修改/新增 ID> --trace-ids <涉及追溯 ID>` 抽查，确认无误、待确认归零且汇报无待裁决后续变更后再 `cleanup`。有待确认/待复核分歧而留 IR 时，不得清零交付物中的 `待确认`。无 IR 时用 `case_baseline.py export` 导出到临时目录再改再渲染；微调 Markdown 用 `sync_artifacts.py`（见[测试规则](references/test-rules.md#确认维护)）。同步时若 Markdown 主源的元数据（需求名称、上线日期）与既有 Excel/XMind 不一致，脚本默认拒绝；确认以 Markdown 为准后显式追加 `--update-meta`，脚本会逐项打印 `旧值 -> 新值`；覆盖范围/补充说明由辅源回填，表名按「显式 --sheet-name > 主源非默认 > 辅源非默认 > 默认“测试用例”」解析，均不受 `--update-meta` 影响。首轮已对外汇报后默认保持既有 ID 稳定（新增取现有最大值 +1、删除保留跳号），未经用户明确要求不得擅自重排（见[测试规则](references/test-rules.md#用例-id-稳定策略)）；重排 ID 与用例树规则见[Markdown 规范](references/markdown-format.md#人工改稿与维护)。

## 常用命令

```bash
python "{技能根目录}/scripts/render_cases.py" --baseline "<ir.json>" [--markdown "<输出.md>"] [--excel "<输出.xlsx>"] [--xmind "<输出.xmind>"] [--assign-ids] [--id-prefix ...] [--force]
python "{技能根目录}/scripts/case_baseline.py" export [--markdown "<文件.md>"] [--excel "<文件.xlsx>"] [--xmind "<文件.xmind>"] [--sheet-name "测试用例"] --output "<ir.json>" [--force]
python "{技能根目录}/scripts/case_baseline.py" check --baseline "<ir.json>" [--draft] [--assign-ids] [--id-prefix ...] [--require-excel-fields]
python "{技能根目录}/scripts/case_baseline.py" inspect [--markdown "<文件.md>"] [--excel "<文件.xlsx>"] [--xmind "<文件.xmind>"] [--baseline "<ir.json>"] [--sheet-name "测试用例"] [--merged] [--list] [--ids ID1,ID2] [--trace-ids T1,T2] [--search "关键词"] [--placeholders]
python "{技能根目录}/scripts/case_baseline.py" cleanup --baseline "<ir.json>"
python "{技能根目录}/scripts/case_baseline.py" assign-ids --baseline "<ir.json>" [--id-prefix ...]
python "{技能根目录}/scripts/case_baseline.py" renumber --baseline "<ir.json>" [--id-prefix ...]
python "{技能根目录}/scripts/sync_artifacts.py" --from-markdown "<文件.md>" [--excel "<文件.xlsx>"] [--xmind "<文件.xmind>"] [--sheet-name "测试用例"] [--assign-ids] [--id-prefix ...] [--renumber] [--default-design-method "等价类划分"] [--update-meta]
python "{技能根目录}/scripts/validate_markdown_lists.py" "<文件.md>" [--baseline "<ir.json>"] [--fix]
python "{技能根目录}/scripts/validate_excel_cases.py" "<文件.xlsx>" [--sheet-name "测试用例"] [--baseline "<ir.json>"]
python "{技能根目录}/scripts/validate_xmind_cases.py" "<文件.xmind>" [--sheet-name "测试用例"] [--baseline "<ir.json>"]
python "{技能根目录}/scripts/validate_traceability_bundle.py" [--markdown "<文件.md>"] [--excel "<文件.xlsx>"] [--xmind "<文件.xmind>"] [--baseline "<ir.json>"] [--sheet-name "测试用例"] [--coverage-only]
```

`render_cases.py`、`export`、`inspect` 与跨格式校验至少指定一种格式输入；主路径 `render_cases.py` → `inspect [--merged]` → `cleanup`；`check` 的 `--assign-ids` 须配 `--draft`，其 `--id-prefix` 也仅可与 `--draft --assign-ids` 一起使用；`--coverage-only` 须同传至少两种格式。`render_cases.py --assign-ids` 仅在本次渲染中分配 ID、不回写临时 IR；需固化回保留中的 IR 时，渲染前先执行 `case_baseline.py assign-ids --baseline "<ir.json>"`。`export` 导出的 `meta.title` 与 `case_ids` 均为派生字段，保留即可：`render_cases.py` 会自动重算 `case_ids`（勿在调默认 `check` 前删 `case_ids`）；修改 `release_date` 或 `requirement_name` 时须同步更新或删除 `meta.title`。`sync_artifacts.py --update-meta` 仅在确认以 Markdown 主源覆盖既有 Excel/XMind 的元数据时使用，未传时元数据不一致即拒绝并提示该参数。`validate_excel_cases.py --baseline "<ir.json>"` 在结构校验之外按基线比对用例集合、逐条内容（含 `design_method`）、用例顺序及 `coverage`/`notes`；`inspect --search` 与 `--placeholders` 的语义见第 5 步。

## 格式索引

| 格式 | 规范 | 模板 | 校验脚本 |
| :--- | :--- | :--- | :--- |
| Markdown | [Markdown 规范](references/markdown-format.md) | [Markdown 模板](assets/md-test-case-template.md) | `validate_markdown_lists.py` |
| XMind | [XMind 规范](references/xmind-format.md) | [XMind 模板](assets/xmind-test-case-template.xmind) | `validate_xmind_cases.py` |
| Excel | [Excel 规范](references/excel-format.md) | [Excel 模板](assets/excel-test-case-template.xlsx) | `validate_excel_cases.py` |

## 交付前检查

- [ ] 每条用例单一逻辑；前置、步骤完整；预期可判定；双向追溯：预期可回溯到 `已覆盖` 条目，其涉及的表/字段/动作/分支均有断言（不可观测或无使用方者已拆 `待确认`；原始材料条目部分条件被纠偏覆写、上游同构触发源代表验证等合法例外按[追溯规范](references/traceability-matrix.md#状态与关联)处置）；路由前提置空未套分支规则；材料外枚举、配置、表名、字段值用 `<...>` 占位，不臆造行为。
- [ ] 用户并列子条件均已落到用例；边界上点与上下邻近离点已覆盖（如“6 个月”对“6 个月零 1 天”）；离散枚举未误套边界值；复合判定已覆盖零命中与对称对照；无内容的可选数组写 `[]`，不填 `"无"`。
- [ ] 占位符具备独立隔离语义，不含真实身份、手机号、账号或凭证。
- [ ] 需恢复或清理时写入后置操作，不重复塞进测试步骤；撤销/回滚本身是业务功能时除外。
- [ ] 正常、异常、边界与关联回归均有材料依据；无重复或等价用例；各判定分支独立成例，不得藏入回归；`回归测试` 仅放受影响的既有行为。
- [ ] 待确认项按风险排序展示；未确认假设不写成确定预期；确认口径优先，前置/步骤/预期不含被排除的依赖；汇报中提出的待裁决判断或衍生假设已同步写入 `待确认项`，不出现产物 `待确认` 归零而汇报另提待裁决问题。
- [ ] 所有原始材料（PRD、设计文档等）已覆盖条目未改写（情形 2 删除作废条目、情形 3 转 `待确认` 例外）、确认日期为实际对话日、待复核分歧不清空 `待确认`（细则见[追溯规范](references/traceability-matrix.md#待确认项的记录与收敛)）。
- [ ] 确认修改后标题、前置、步骤观测、预期、后置与追溯引用闭环（见[测试规则](references/test-rules.md#确认维护)）。
- [ ] 确认跨模块口径或推翻既有假设后，已按旧关键词全量回扫受影响用例并闭环（见[测试规则](references/test-rules.md#确认维护)）。
- [ ] 模块按独立进程/接口/页面/定时任务拆分，不以测试类型作模块或子模块（见[测试规则](references/test-rules.md#功能点拆分与用例组织)）。
- [ ] 已通过 `render_cases.py` 全量校验（多格式渲染内置跨格式校验；分步渲染须补跑 `validate_traceability_bundle.py --coverage-only`）与 `inspect [--merged]` 抽查本轮全部修改范围；无待确认、汇报无待裁决后续变更时已 `cleanup` 清理临时 IR；经确认标注“未校验”的除外。
