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
- 按本机命令使用 `python` 或 `python3`；脚本以 UTF-8 读写并输出。
- Markdown 用例文件必须为 UTF-8。

## 执行流程

### 1. 确认输入与元数据

- 材料不可读/部分可读时，指出文件、受影响章节与原因，询问补充或确认忽略，不得静默跳过。
- 办公文档完整性审计：存在 `.docx`/`.xlsx` 原文件路径时，即使对话附件已视觉呈现，仍须先运行 `python "{技能根目录}/scripts/audit_office_inputs.py" <文件...>`（纯只读零写盘、仅需标准库）审阅批注、脚注、尾注与媒体清单；需要正文/表格全文时用 `--body --offset/--limit` 分页读取。委派执行时传原文件路径或审计结果，勿凭视觉手抄替代。
- 对报告的批注、脚注、尾注须逐条审阅；出现“已省略”或单条以 `…` 截断时，必须用 `--full` 或调大 `--max-items`/`--max-chars` 复看。
- 报告的嵌入媒体须视觉或人工核查；OLE/内嵌附件及损坏/加密文件须报出文件名与受影响部分，并向用户核实或索取原件，不得静默跳过。
- 临时提取文件与 IR 一律写入系统临时目录（`%TEMP%`/`/tmp`），严禁写入工作区或交付目录。
- 识别需求名称、上线日期、范围与输出格式；调用方已给出的元数据直接采用、不重复询问，委派执行时回传最终值；需求与设计文档同时提供时按[测试规则](references/test-rules.md#多源材料与真实性)的“多源材料基准”处理。
- **元数据决策顺序**：先确认缺失的上线日期与输出目录，再按目标路径查同名文件；其他日期文件不作候选、不在定日期前问覆盖；无 `TCD` 约定且用户未指定目录时，合并提问必须确认目录（当前目录可作默认）；`TCD` 存在性用 `Path("TCD").is_dir()`/`test -d TCD` 判定，不用 `ls` 管线。
- 未指定格式默认 Markdown。文档标题或文件名中的日期前缀仅作候选，未获确认时按 `未指定日期` 起草或合并询问，不得把候选值作为已确认元数据传给子代理。上线日期为 `YYYY-MM-DD` 或 `未指定日期`，不得从当前日期、目录或分支名推断（按日期分批的目录可作候选）；`20261128`、`2026/11/28` 等规范化为 `YYYY-MM-DD` 并说明，不追问；无日期概念时由用户指定文件名或替代标识。
- 新建不读已有用例；同名文件存在须先确认覆盖（自动模式或 Git 跟踪也不得绕过），维护模式才读目标文件与变更；存在性用 `Path.exists()` 或 `test -e`，异常按无法确认处理并询问。
- 仅核心规则/范围缺失冲突时暂停澄清；局部细节记入 `待确认`；缺失项合并提问，细则见[测试规则](references/test-rules.md#元数据交互)。

### 2. 分配需求任务

一个独立需求对应一份文档。路径优先级：用户显式指定目录/文件名 → 项目 `TCD/{上线日期}/{格式}/` 约定 → 询问用户。按约定自动选目录时，`{格式}` 默认 `Markdown`/`Excel`/`XMind`；若项目 `TCD/` 既有目录已统一使用特定名称或大小写（如 `Xmind`），仅在自动选目录时沿用该目录名（不改变格式枚举、扩展名与默认文件名）；既有目录大小写不统一时，按默认 `XMind` 选目录并在汇报中说明。默认文件名 `测试用例-{上线日期}-{需求名称}.{md|xlsx|xmind}`，用户指定完整文件名时原样使用。

### 3. 需求分析与测试设计

按[测试规则](references/test-rules.md)的“功能点拆分与用例组织”“测试设计能力”“用例设计原则”拆分功能点与测试要点：

- 用例单一逻辑，含前置、步骤与可判定预期。
- 纯发布配置与运维 DDL 不单列运维用例，归并到读写该表的业务功能点。
- 待确认项按风险排序，单模块常规需求收敛在 3~5 项内。
- 多格式输出时，把业务设计、追溯与字段统一写入单一临时 IR；不手写同构副本，不手工做有损互转。

### 4. 编写临时合并 IR

- 按[追溯规范](references/traceability-matrix.md)建条目；**单一临时 JSON**、脚本与材料临时提取文件放系统临时目录（同第 1 步），结构见 `assets/example-cases-baseline.json`。`source` 四类取值为实际材料文件名、`需求原文`、`用户补充确认`、`外部规范:{规范名及版本}`；内联需求 `location` 写 `需求原文-{章节/段落/原句}`；引用外部技术规范时 `source` 必须用半角冒号并写明规范名称与版本（如 `外部规范:RFC 7231`），不得用全角冒号或省略名称/版本。
- 用例 ID 为 `TC-{需求简写}-{3 位流水号}` 的永久主键（跳号、新增与 `--renumber` 规则见[测试规则](references/test-rules.md#用例-id-稳定策略)）；需求简写取需求名称核心词 2~8 位大写字母/数字，单需求统一前缀、不绑模块名。
- **规模策略与分档编排**（默认单上下文编写，不拆并行子代理写用例）：
  - **常规档**（单模块、≤30 条或维护更新）：单轮串行写完 IR，交付前轻量抽核原文关键规则与边界即可。
  - **复杂档**（长文档、多源材料、多模块或预计 >30 条）：先产出精简测试点骨架（模块/子模块/测试点/正反向）与 `traceability`（含原文定位与待确认），对照原始材料（含 `audit_office_inputs.py` 批注/脚注/媒体清单）核对覆盖与多源冲突，补齐后再在同上下文按模块或功能点分批展开完整 IR。
- **融合去重与原文终审（渲染前，单轮闭环）**：完整 IR 汇总后先做全局去重、等价归并及跨模块口径对齐；复杂档在渲染前再对照原始材料做 **1 轮定向终审**（条件允许时委派独立只读视角，避免同上下文确认偏差），专查漏条款/漏分支、脑补未定义预期、条件/边界写反及应拆 `待确认` 却写死，并严守三项控成本原则：
  - **索引先行**：先用 `case_baseline.py inspect --baseline "<ir.json>" --list` 与 `--trace-ids`（分批）核对覆盖、关联与规则定位，仅对存疑或高风险用例按 `--ids` 抽查正文，禁止默认灌入全量用例正文。
  - **分片分级**：多份原文档按单文档或业务模块分片（可并发分片审阅，禁止合锅全量重读）；主需求（PRD）规则/表格/边界及批注脚注必审，设计/接口文档差量核对字段、枚举与范围外扩，原型图不重复全量喂图（仅存疑页抽核）。
  - **单轮收敛**：发现问题定点修补 IR 后直接进入第 5 步，不循环重审。
- `cases` 每条必填 `id`、`module`、`type`、`group`（可空）、`polarity`（正向/反向）、`title`、`design_method`、`priority`、`pre_operations`、`test_data`、`steps`、`expected_results`、`post_operations`、`traceability_refs`；各字段枚举与格式契约见[格式索引](#格式索引)。
- `title` 保持纯净：不写模块前缀或用例 ID，不得以任意 `[...]` 开头（含 `[{模块}]`）、以 `正向-`/`反向-` 开头或以 `-P0..P4` 结尾。
- `design_method` 三格式均必填；`meta.case_count` 不得手填。
- 数组项填纯文本，不写 `- `/`1. ` 前缀；无测试数据或后置操作时写 `[]`，不写 `["无"]`。
- 起草态 IR：`schema_version` 固定 `"2.0"`；`meta` 含 `requirement_name`、`release_date`、`coverage`/`notes`、`sheet_name`（默认 `"测试用例"`），`title` 可省由脚本拼接；`traceability` 的 `已覆盖`/`待覆盖` 条目不手填 `case_ids`（由 `traceability_refs` 派生）。

### 5. 一键渲染与校验

渲染前按[交付前检查](#交付前检查)除末条外自检 IR，再做最小能力预检：

- 能力异常分级：① 缺 `openpyxl` → 不可生成/校验 Excel，建议安装依赖或仅出 Markdown/XMind；② 校验脚本缺失 → 报路径与影响，确认后标注“未校验”继续（不得伪称通过）；③ 无法执行命令 → 跳过预检，MD 标注“未校验”；Excel/XMind 说明不具备二进制归档条件。
- 执行 `render_cases.py`：统一渲染、校验与原子写入；输出文件已存在时一律须经用户确认后加 `--force`，不设同轮重渲染或来源豁免。
- 不存在的输出父目录会自动创建；写完 IR 后直接渲染即可（无需先跑 `check --draft`，也无需预先翻查 `scripts/` 源码）。
- 失败时修正 IR 重跑；Excel 或 XMind 被占用时脚本已回滚并保留 IR，关闭占用程序后重跑，严禁拆写格式或留候选文件。
- 渲染按 `模块 → 子模块（可空，无子模块置末）→ 组内按用例类型固定序` 自动重排用例树（见[Markdown 规范](references/markdown-format.md#人工改稿与维护)）。

`render_cases.py` 已内置全量校验，渲染成功后不再单跑校验脚本，抽查与清理如下：

- **抽查与检索**：用 `case_baseline.py inspect [--merged]` 抽查，同传本轮 `--markdown`/`--excel`/`--xmind`。
- 全量用例/追溯目录与 ID 映射用 `inspect [--merged] --list`（5 列：`ID | 模块/子模块 | 用例类型 | 优先级 | 用例标题`），可同传 `--placeholders` 一次排查占位。
- 用例与追溯明细用 `inspect [--merged] --ids ... --trace-ids ...`：`--ids` 覆盖全部修改/新增用例，`--trace-ids` 覆盖涉及条目；确认维护回扫定位 ID 的通道见[测试规则](references/test-rules.md#确认维护)。
- `inspect --search "<关键词>"` 按用例字段定位命中 ID 与命中字段，是全局回扫的首选；`--placeholders` 列出占位 ID 及含 `[待确认]`/待补充/TODO/TBD 的字段。
- `inspect` 另在有告警时输出结构/均衡提示（占位词 TODO/TBD、步骤数 >7、P0/P4 失衡、`group == module`）。
- **工具与输出禁令**：**严禁用 `grep`/`sed`/`awk`/`paste` 或自写 `python -c`/heredoc 提取结构化字段、拼装 ID↔标题映射或替代 `inspect` 核验产物**。
- `inspect` 输出必须完整读取，**严禁叠加 `head`/`tail`/`sed`/`more` 等管道截断**；条目较多时先 `--list` 再按 `--ids`/`--trace-ids` 分批（每批约 10 条）完整查看。
- `check` 默认验证终态 IR/基线一致性；起草中无派生 `case_ids` 的 IR 仅可用 `--draft`。
- **清理与闭环**：产物无未解决 `待确认`、汇报无待裁决后续变更且抽查无误后，才执行 `case_baseline.py cleanup --baseline "<ir.json>"`；仍有待确认或待裁决项时保留临时 IR 至确认收敛。校验通过不代表业务正确，发现问题按第 6 步改 IR 重渲染。

### 6. 汇报与维护

- 汇报每个工作表/画布/文件的名称、数量与路径；逐项展示 `待确认` 的来源/定位、未明确项、假设与确认问题，无待确认项时明确说明。
- 模块名、统计与补充说明直接取自 `inspect [--merged]` 输出（含工作表/画布列表），不得私自加后缀、改写、估算或省略。
- 汇报中向用户抛出的任何影响测试范围或用例断言的待裁决判断或衍生假设，必须先写入产物 `待确认项`，关联用例的确定性预期不得依赖该未确认假设；严禁产物 `待确认` 归零而汇报另提待裁决问题（见[追溯规范](references/traceability-matrix.md#待确认项的记录与收敛)）。
- 交付目录只保留最终 `.md`/`.xlsx`/`.xmind`，不留临时 IR/JSON 矩阵。
- **确认变更**：
  - 推翻假设或涉及跨模块口径时，先用 `inspect [--merged] --search "<旧口径关键词>"` 回扫全部受影响用例，再改 IR；IR 仍在则直接改，改后重走第 5 步。
  - 仅在存在缺失/占位 ID 且本轮需分配时才传 `--assign-ids`：保留临时 IR 时先执行 `case_baseline.py assign-ids --baseline "<ir.json>" [--id-prefix ...]` 固化 ID，经用户确认覆盖后再执行 `render_cases.py --force`；仅当本轮即收敛并清理 IR 时，可经用户确认覆盖后直接执行 `render_cases.py --assign-ids --force`。
  - 随后用 `inspect --merged --ids <修改/新增 ID> --trace-ids <涉及追溯 ID>` 抽查，确认无误、待确认归零且汇报无待裁决后续变更后再 `cleanup`；有待确认/待复核分歧而留 IR 时，不得清零交付物中的 `待确认`。
  - 无 IR 时用 `case_baseline.py export` 导出到临时目录再改再渲染；微调 Markdown / Excel / XMind 任一格式可用 `sync_artifacts.py --from-markdown / --from-excel / --from-xmind` 原地规范化或同步其余格式（见[测试规则](references/test-rules.md#确认维护)）。同步时若主源元数据（需求名称、上线日期、覆盖范围、补充说明）与既有目标产物不一致，脚本默认拒绝；确认以主源为准后显式追加 `--update-meta`，脚本逐项打印 `旧值 -> 新值`（表名解析规则见[Excel 规范](references/excel-format.md#工作表与参数约定)）。
  - 首轮已对外汇报后默认保持既有 ID 稳定（新增取现有最大值 +1、删除保留跳号），未经用户明确要求不得擅自重排（见[测试规则](references/test-rules.md#用例-id-稳定策略)）；重排 ID 与用例树规则见[Markdown 规范](references/markdown-format.md#人工改稿与维护)。

## 常用命令

```bash
# 主路径：渲染校验 → 只读抽查 → 收敛清理
python "{技能根目录}/scripts/render_cases.py" --baseline "<ir.json>" [--markdown "<输出.md>"] [--excel "<输出.xlsx>"] [--xmind "<输出.xmind>"] [--assign-ids] [--id-prefix ...] [--force] [--reset-xmind-state]
python "{技能根目录}/scripts/case_baseline.py" inspect [--markdown "<文件.md>"] [--excel "<文件.xlsx>"] [--xmind "<文件.xmind>"] [--baseline "<ir.json>"] [--sheet-name "测试用例"] [--merged] [--list] [--ids ID1,ID2] [--trace-ids T1,T2] [--search "关键词"] [--placeholders]
python "{技能根目录}/scripts/case_baseline.py" cleanup --baseline "<ir.json>"

# 输入审计与同步（--max-output-bytes 与 --body/--json 互斥，--offset/--limit 仅随 --body）
python "{技能根目录}/scripts/audit_office_inputs.py" <文件...>
python "{技能根目录}/scripts/audit_office_inputs.py" <文件.docx> --body --offset 0 --limit 6000
python "{技能根目录}/scripts/case_baseline.py" export [--markdown "<文件.md>"] [--excel "<文件.xlsx>"] [--xmind "<文件.xmind>"] [--sheet-name "测试用例"] --output "<ir.json>" [--force]
python "{技能根目录}/scripts/case_baseline.py" check --baseline "<ir.json>" [--draft] [--assign-ids] [--id-prefix ...]
python "{技能根目录}/scripts/case_baseline.py" assign-ids|renumber --baseline "<ir.json>" [--id-prefix ...]
python "{技能根目录}/scripts/sync_artifacts.py" --from-markdown "<文件.md>"|--from-excel "<文件.xlsx>"|--from-xmind "<文件.xmind>" [--markdown "<文件.md>"] [--excel "<文件.xlsx>"] [--xmind "<文件.xmind>"] [--sheet-name "测试用例"] [--assign-ids] [--id-prefix ...] [--renumber] [--update-meta]
```

- 分步渲染或单格式维护后，按[格式索引](#格式索引)运行对应纯只读 `validate_*.py` 或 `validate_traceability_bundle.py [--coverage-only]`（参数详情见各脚本 `--help`）。
- `render_cases.py --assign-ids` 仅在本次渲染分配 ID、不回写临时 IR；需固化回保留中的 IR 时先执行 `case_baseline.py assign-ids`。
- `render_cases.py --xmind ... --force` 覆盖既有 `.xmind` 时默认保留复选框勾选进度与折叠状态；需清空进度并恢复默认折叠时追加 `--reset-xmind-state`。
- `export` 导出的 `meta.title` 与 `case_ids` 均为派生字段，保留即可（勿在调默认 `check` 前删 `case_ids`）；修改 `release_date` 或 `requirement_name` 时须同步更新或删除 `meta.title`。
- `sync_artifacts.py --update-meta` 仅在确认以主源覆盖既有目标元数据后显式传入。

## 格式索引

| 格式 | 规范 | 模板 | 校验脚本 |
| :--- | :--- | :--- | :--- |
| Markdown | [Markdown 规范](references/markdown-format.md) | [Markdown 模板](assets/md-test-case-template.md) | `validate_markdown_lists.py` |
| XMind | [XMind 规范](references/xmind-format.md) | [XMind 模板](assets/xmind-test-case-template.xmind) | `validate_xmind_cases.py` |
| Excel | [Excel 规范](references/excel-format.md) | [Excel 模板](assets/excel-test-case-template.xlsx) | `validate_excel_cases.py` |

## 交付前检查

- [ ] 原始材料核心规则、表格、边界与批注无遗漏抽取（复杂档已完成渲染前定向终审）；双向追溯闭环：预期可回溯到 `已覆盖` 条目，其涉及的表/字段/动作/分支均有断言（不可观测或无使用方者已拆 `待确认`；部分覆写或上游同构代表验证等合法例外按[追溯规范](references/traceability-matrix.md#状态与关联)处置，部分覆写须在新增 `用户补充确认` 条目的 `location` 与 `meta.notes` 写明被覆写原条目 ID 与失效条件）。
- [ ] 每条用例单一逻辑；前置、步骤完整；预期可判定；路由前提置空未套分支规则；材料外枚举、配置、表名、字段值用 `<...>` 占位，不臆造行为。
- [ ] 用户并列子条件均已落到用例；边界上点与上下邻近离点已覆盖（如“6 个月”对“6 个月零 1 天”）；离散枚举未误套边界值；复合判定已覆盖零命中与对称对照；无内容的可选数组写 `[]`，不填 `"无"`。
- [ ] 占位符具备独立隔离语义，不含真实身份、手机号、账号或凭证。
- [ ] 需恢复或清理时写入后置操作，不重复塞进测试步骤；撤销/回滚本身是业务功能时除外。
- [ ] 正常、异常、边界与关联回归均有材料依据；无重复或等价用例；各判定分支独立成例，不得藏入回归；`回归测试` 仅放受影响的既有行为。
- [ ] 待确认项按风险排序展示；未确认假设不写成确定预期；确认口径优先，前置/步骤/预期不含被排除的依赖；汇报中提出的待裁决判断或衍生假设已同步写入 `待确认项`，不出现产物 `待确认` 归零而汇报另提待裁决问题。
- [ ] 所有原始材料（PRD、设计文档等）已覆盖条目未改写（情形 2 删除作废条目、情形 3 转 `待确认` 例外）、确认日期为实际对话日、待复核分歧不清空 `待确认`（细则见[追溯规范](references/traceability-matrix.md#待确认项的记录与收敛)）。
- [ ] 确认修改后标题、前置、步骤观测、预期、后置与追溯引用闭环（见[测试规则](references/test-rules.md#确认维护)）。
- [ ] 确认跨模块口径或推翻既有假设后，已按旧关键词全量回扫受影响用例并闭环（见[测试规则](references/test-rules.md#确认维护)）。
- [ ] 模块按独立进程/接口/页面/定时任务拆分，不以用例类型作模块或子模块（见[测试规则](references/test-rules.md#功能点拆分与用例组织)）。
- [ ] 已通过 `render_cases.py` 全量校验（多格式渲染内置跨格式校验；分步渲染须补跑 `validate_traceability_bundle.py --coverage-only`）与 `inspect [--merged]` 抽查本轮全部修改范围；无待确认、汇报无待裁决后续变更时已 `cleanup` 清理临时 IR；经确认标注“未校验”的除外。
