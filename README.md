# test-case-generation

一套用于生成 Markdown / Excel / XMind 测试用例的可复用工作流与规范，适用于 AI 助手、Agent 或人工执行。

本 README 面向使用者和维护者，只做导航与上手说明；执行流程以 [SKILL.md](SKILL.md) 为准，设计规则以 [references/test-rules.md](references/test-rules.md) 为准，格式以 `references/` 下对应文档为准。

## 适用场景

- 已提供需求材料，需要拆分功能点并生成可执行、可验证、可追溯的测试用例。
- 需要输出 Markdown、Excel（`.xlsx`）或 XMind（`.xmind`）格式的用例文件。
- 同一次需求需要同时输出多种格式（统一写入单一临时 IR，由脚本确定性渲染）。
- 维护本技能已生成的用例：处理需求变更、落位待确认项回复、同步多格式改稿并执行规范校验；具体流程见 [SKILL.md](SKILL.md)。

不适用于仅做需求评审、测试分析、测试计划或缺陷分析，以及未提供需求材料与目标用例文件的泛泛测试用例咨询。

## 输入与输出

**输入**：需求文档、设计文档、接口说明、原型图或明确的需求描述；可选指定上线日期、输出格式和输出目录。

**输出**：

| 格式 | 默认文件名 | 说明 |
| :--- | :--- | :--- |
| Markdown | `测试用例-{上线日期}-{需求名称}.md` | 任务清单树，含 5 个内容字段与文档内需求追溯 |
| XMind | `测试用例-{上线日期}-{需求名称}.xmind` | 现代 XMind 多画布逻辑图：测试用例、需求追溯及条件待确认项 |
| Excel | `测试用例-{上线日期}-{需求名称}.xlsx` | 11 列用例表 + `生成说明` + `需求追溯`，有待确认项时增加 `待确认项` 工作表 |

用户未指定格式时默认 Markdown。输出路径优先级：用户指定目录或完整文件名 → 项目已有 `TCD/{上线日期}/{格式}/` 约定 → 询问用户。`{格式}` 取 `Markdown`、`Excel` 或 `Xmind`（目录名统一为 `Xmind`，正文术语仍写 XMind）。`{上线日期}` 为 `YYYY-MM-DD`；用户确认不使用具体日期时写 `未指定日期`。

**交付目录只保留最终的 `.md` / `.xlsx` / `.xmind`**：追溯与待确认数据已内嵌在各格式中，不再生成矩阵 JSON 或临时 IR；产物无未解决的 `待确认` 且汇报中无待裁决后续变更时，用 `case_baseline.py cleanup --baseline "<ir.json>"` 在 `inspect` 抽查闭环后清理；仍有待确认或待裁决项时保留 IR 至确认完成。

## 目录结构

```text
test-case-generation/
├── SKILL.md                       # 执行流程与交付前检查
├── README.md                      # 本文件
├── requirements.txt               # Python 依赖
├── references/
│   ├── test-rules.md              # 测试设计、优先级、ID、待确认等业务规则
│   ├── traceability-matrix.md     # 需求追溯与待确认规范
│   ├── markdown-format.md         # Markdown 结构、字段与校验
│   ├── xmind-format.md
│   └── excel-format.md            # Excel 11 列与 3/4 工作表布局
├── assets/
│   ├── md-test-case-template.md
│   ├── excel-test-case-template.xlsx
│   ├── xmind-test-case-template.xmind
│   └── example-cases-baseline.json  # 合并 IR 结构示例
├── scripts/
│   ├── case_baseline.py           # IR 校验、导出、抽查、补号、重排
│   ├── render_cases.py            # 从临时 IR 一键渲染 Markdown / Excel / XMind
│   ├── render_markdown_cases.py   # Markdown 渲染器
│   ├── create_excel_cases.py      # Excel 工作簿构建器
│   ├── sync_artifacts.py          # 人工改 Markdown 后同步多格式产物
│   ├── traceability_matrix.py     # 追溯条目校验与关联汇总
│   ├── validation_utils.py        # 生成器与校验器共享工具
│   ├── validate_markdown_lists.py
│   ├── validate_excel_cases.py
│   ├── render_xmind_cases.py
│   ├── validate_xmind_cases.py
│   └── validate_traceability_bundle.py
├── tests/
│   └── test_scripts.py            # 脚本自动回归测试
└── evals/
    └── evals.json                 # 代理行为评测用例
```

## 使用方式

把需求材料、上线日期和输出格式交给执行者（AI 助手、Agent 或人工），例如：

> 根据 `需求文档.md` 生成 Excel 测试用例，上线日期 2026-11-19。

执行者按 [SKILL.md](SKILL.md) 执行：确认输入与元数据 → 分配需求 → 分析与设计 → 编写临时合并 IR → 一键渲染与校验 → 汇报与维护。

委派执行时，委派方应把已确认的上线日期、输出目录和格式传入技能参数；执行方直接采用并在最终汇报中回传这些值，避免重复询问和状态不一致。

### 直接使用脚本

以下命令中的 `{本目录}` 指本 README 所在目录，不要按当前项目工作目录拼接；均为单行命令。

从临时 IR 生成一种或多种格式（推荐入口）：

```bash
python "{本目录}/scripts/render_cases.py" --baseline "<ir.json>" --markdown "<输出.md>" --excel "<输出.xlsx>" [--xmind "<输出.xmind>"] [--assign-ids [--id-prefix ...]]
python "{本目录}/scripts/render_cases.py" --baseline "<ir.json>" --markdown "<输出.md>" --force [--assign-ids [--id-prefix ...]]
python "{本目录}/scripts/render_cases.py" --baseline "<ir.json>" --xmind "<输出.xmind>" [--force]
```

渲染成功后先用 `inspect` 抽查，当产物无未解决的 `待确认`、汇报中无待裁决后续变更且抽查无误后，再清理临时 IR（仍有待确认或待裁决项时保留至确认收敛）：

```bash
python "{本目录}/scripts/case_baseline.py" inspect --markdown "<输出.md>" --excel "<输出.xlsx>" --merged
python "{本目录}/scripts/case_baseline.py" cleanup --baseline "<ir.json>"
```

日常出稿推荐用上面的 `cleanup` 子命令；`render_cases.py` 不负责删除临时 IR，先 `inspect` 再清理，避免误删仍需修改的 IR。

从现有产物导出 IR 以便维护：

```bash
python "{本目录}/scripts/case_baseline.py" export --markdown "<文件.md>" --excel "<文件.xlsx>" [--sheet-name "测试用例"] --output "<ir.json>" --force
python "{本目录}/scripts/case_baseline.py" export --xmind "<文件.xmind>" --output "<ir.json>" --force
python "{本目录}/scripts/case_baseline.py" check --baseline "<ir.json>" [--require-excel-fields]
python "{本目录}/scripts/case_baseline.py" check --baseline "<ir.json>" --draft [--assign-ids] [--id-prefix ...] [--require-excel-fields]
```

`export` 导出的 `meta.title` 与 `case_ids` 均为派生字段，保留即可：`render_cases.py` 会自动重算 `case_ids`（勿在调默认 `check` 前删 `case_ids`）；修改 `release_date` 或 `requirement_name` 时须同步更新或删除 `meta.title`。

默认 `check` 要求已结算终态（含脚本派生的 `case_ids` 与无残留 `待覆盖`），用于核验终态与导出一致性。起草态 IR 可用 `check --draft` 只读预检结算（可省略 `case_ids`、`待覆盖` 自动转正）；`--assign-ids` 仅可与 `--draft` 连用，只打印模拟补号结果，不写回 IR；`--id-prefix` 仅可与 `--draft --assign-ids` 一起使用。`--draft` 仅证明 IR 可渲染，不替代默认 `check` 的终态校验。

抽查现有产物的用例分布、单条用例与追溯条目详情（只读，不改文件）：

```bash
python "{本目录}/scripts/case_baseline.py" inspect --markdown "<文件.md>"
python "{本目录}/scripts/case_baseline.py" inspect --excel "<文件.xlsx>" [--sheet-name "测试用例"] --ids TC-XXX-001,TC-XXX-002
python "{本目录}/scripts/case_baseline.py" inspect --markdown "<文件.md>" --trace-ids TRACE-XXX-001,TRACE-XXX-002
python "{本目录}/scripts/case_baseline.py" inspect --markdown "<文件.md>" --excel "<文件.xlsx>" [--sheet-name "测试用例"] --merged --ids TC-XXX-001 --trace-ids TRACE-XXX-001
python "{本目录}/scripts/case_baseline.py" inspect --markdown "<文件.md>" --excel "<文件.xlsx>" --xmind "<文件.xmind>" [--sheet-name "测试用例"] --merged --list
python "{本目录}/scripts/case_baseline.py" inspect --markdown "<文件.md>" --excel "<文件.xlsx>" --merged --search "旧口径关键词"
python "{本目录}/scripts/case_baseline.py" inspect --markdown "<文件.md>" --excel "<文件.xlsx>" --merged --placeholders
```

`--ids` 明细含模块、分组、极性及前置操作、测试数据、测试步骤、预期结果与后置操作；Excel 单源遇到缺少分组或极性时会附提示。`--trace-ids` 明细含状态、来源、定位，已覆盖条目附规则与关联用例，待确认条目附未明确项、当前测试假设与确认问题。`--list` 在摘要后、明细前追加 `=== 用例目录 ===`（`ID | 模块 | 类型 | 优先级 | 标题`）与 `=== 追溯目录 ===`（`追溯 ID | 状态 | 关联用例`），一次核对全量 ID↔标题映射；Baseline IR 单源按渲染树序输出，追溯条目缺 `case_ids` 时按用例引用反推。`--search` 在所选源（含 `--merged` 合并结果）中按用例字段搜索并打印命中 ID 与命中字段，是旧口径全局回扫的首选；`--placeholders` 列出占位 ID 及含 `[待确认]`/待补充/TODO/TBD 的字段。摘要含 `补充说明`（Excel `生成说明` 的补充说明，用于核验删减留痕），待确认条目以单行四元组展示 `来源｜定位 / 未明确 / 假设 / 问题`；有结构或均衡告警（同名分组、占位词、步骤数 >7、P0/P4 失衡）时另行输出 `提示：`。

Markdown 不含覆盖范围、补充说明与设计方法字段：`--markdown` 单源摘要的这两行显示“以 Excel 生成说明为准”，用例明细的设计方法显示“Markdown 不含设计方法（以 Excel 为准）”。Excel 通过 C 列 `[{模块}] {用例标题}` 承载模块，`inspect --excel [--list]` 直接按模块统计并展示模块列。

`--merged` 把多源合并成一份摘要（`Markdown > Excel > XMind > Baseline IR` 顺延取首个有效值，Markdown 不承载的覆盖范围/补充说明自动落到 Excel 或 IR），`--ids`/`--trace-ids` 明细也只输出一份；各源的需求名称、上线日期、用例总数、用例 ID、已覆盖数或待确认数不一致时输出 `警告：跨源摘要不一致（...）`。多格式交付推荐用它一次看全，避免只跑单源漏检 Excel。

人工改完 Markdown 后补号、同步 Excel 和/或 XMind（生成 Excel 或 XMind 时，缺失设计方法的用例必须提供，如新增用例或首次由 Markdown 生成 Excel/XMind）：

```bash
python "{本目录}/scripts/sync_artifacts.py" --from-markdown "<文件.md>" --excel "<文件.xlsx>" [--sheet-name "测试用例"] --assign-ids [--id-prefix ...] --default-design-method "等价类划分"
python "{本目录}/scripts/sync_artifacts.py" --from-markdown "<文件.md>" --excel "<文件.xlsx>" [--update-meta]
python "{本目录}/scripts/sync_artifacts.py" --from-markdown "<文件.md>" --renumber [--id-prefix ...]
```

同步时若 Markdown 主源的元数据（需求名称、上线日期）与既有 Excel/XMind 不一致，脚本默认拒绝；确认以 Markdown 为准后显式追加 `--update-meta`，脚本会逐项打印 `旧值 -> 新值`；覆盖范围/补充说明由辅源回填，表名按「显式 --sheet-name > 主源非默认 > 辅源非默认 > 默认“测试用例”」解析，均不受 `--update-meta` 影响。

从临时 IR 补号或重排（写回该 IR）：

```bash
python "{本目录}/scripts/case_baseline.py" assign-ids --baseline "<ir.json>" [--id-prefix "TC-XXX"]
python "{本目录}/scripts/case_baseline.py" renumber --baseline "<ir.json>" [--id-prefix "TC-XXX"]
```

`render_cases.py --assign-ids` 仅在本次渲染中分配 ID、不回写临时 IR；需固化回保留中的 IR 时，渲染前先执行 `case_baseline.py assign-ids --baseline "<ir.json>"`。用例树与 ID 的重排规则见 [Markdown 规范](references/markdown-format.md#人工改稿与维护)。

单独校验：

```bash
python "{本目录}/scripts/validate_markdown_lists.py" "<文件.md>" [--baseline "<ir.json>"] [--fix]
python "{本目录}/scripts/validate_excel_cases.py" "<文件.xlsx>" [--sheet-name "测试用例"] [--baseline "<ir.json>"]
python "{本目录}/scripts/validate_xmind_cases.py" "<文件.xmind>" [--sheet-name "测试用例"] [--baseline "<ir.json>"]
python "{本目录}/scripts/validate_traceability_bundle.py" --markdown "<文件.md>" --excel "<文件.xlsx>" [--xmind "<文件.xmind>"] [--baseline "<ir.json>"] [--sheet-name "测试用例"] [--coverage-only]
```

Markdown 与 `--baseline` 比对校验用例集合、逐条内容与追溯一致性；Excel 与 `--baseline` 在结构校验之外比对用例集合、逐条内容（含 `design_method`）、用例顺序及 `coverage`/`notes`；用例行序由 `render_cases.py` / `sync_artifacts.py` 统一生成，无需人工对齐；Excel 与 Markdown 的行序由 `validate_traceability_bundle.py` 交叉校验一致；涉及 XMind 时同样检查三格式顺序与树结构。

`render_cases.py` 与 `sync_artifacts.py` 都会先渲染到临时文件、全量校验，再备份并原子替换；任一写入失败会回滚并提示文件占用。渲染成功后会以 `提示：` 前缀向 `stderr` 输出非阻断结构警告（如 `post_operations`/`test_data` 仅填 `无`/`暂无`/`N/A` 占位词、模块与分组同名），这些不阻断出稿，按提示留空数组 `[]` 或删除冗余分组即可。`render_cases.py` 检测到输出文件已存在时默认拒绝覆盖，一律须经用户确认后追加 `--force`，不设同轮重渲染或来源豁免；`sync_artifacts.py` 属维护模式，用户提出更新即授权覆盖指定文件。

**Excel 或 XMind 被占用时**：脚本会提示“文件被占用”并回滚，临时 IR 保留在原处。关闭 Excel/WPS/XMind 后原样重跑同一条命令即可，不要改成只写 Markdown 或另存候选文件——那会让目标格式不同步。只读文件与目录权限不足会分别提示“文件不可写”与“输出目录不可写”。

## 运行环境

- Python 3.10+，按本机命令使用 `python` 或 `python3`。
- Markdown 仅需标准库；XMind 仅需标准库；生成或校验 Excel 需要 `openpyxl`：

  ```bash
  pip install -r "{本目录}/requirements.txt"
  ```

- Markdown 文件必须为 UTF-8；脚本以 UTF-8 读写并输出中文，`stdout` / `stderr` 统一 UTF-8。

## 关键规则速览

- 通用设计规则（功能点拆分、测试类型、优先级、边界、断言、数据隔离、ID 稳定、待确认收敛等）见 [测试规则](references/test-rules.md)。
- Markdown：`- [ ]` 任务树；用例行写 `[{测试类型}] {正向|反向}-{标题}-{P0..P4}`，标题不得以任意 `[...]` 开头，层级为模块 → 可选子模块（具名在前）→ 用例（无分组用例置末）；下一行是 `> [TC-ID] 追溯: TRACE-ID`；5 个内容字段按 前置操作 → 测试数据 → 测试步骤 → 预期结果 → 后置操作 排列；文末 `## 需求追溯` / `### 需求追溯表`，有待确认项时增加 `### 待确认项`；`design_method` 仅 Markdown 可选。详见 [Markdown 规范](references/markdown-format.md)。
- XMind：现代 `.xmind` 多画布逻辑图；主画布树为模块 → 可选子模块（具名在前）→ 用例（无分组用例置末），用例节点固定 4 个标签 `[测试类型, 优先级, 设计方法, 追溯: ...]`，`design_method` 必填；包含需求追溯和条件待确认项画布。详见 [XMind 规范](references/xmind-format.md)。
- Excel：11 列固定表头（追溯 ID、用例 ID、用例标题、用例类型、设计方法、优先级、前置操作、测试数据、测试步骤、预期结果、后置操作），C 列用 `[{模块}] {用例标题}` 格式承载模块，`design_method` 必填；`测试用例` / `生成说明` / `需求追溯` 三个工作表，有待确认项时增加 `待确认项`；`用例数量` 为纯文本非负整数字符串；仅纯文本，不含公式。详见 [Excel 规范](references/excel-format.md)。
- 用例 ID 为 `TC-{需求简写}-{3 位流水号}`，是永久主键：删除可跳号，新增取最大值 +1；首轮对外汇报后默认保持稳定，未经用户明确指令定稿/重排不得擅自重排（详见[测试规则](references/test-rules.md#用例-id-稳定策略)）。
- 追溯条目用 `待覆盖`、`已覆盖`、`待确认` 管理，内嵌在产物中并与用例双向关联；交付前不得残留 `待覆盖`。`source` 四类取值为实际材料文件名、`需求原文`、`用户补充确认`、`外部规范:{规范名及版本}`；内联需求 `location` 写 `需求原文-{章节/段落/原句}`，外部技术规范必须用半角冒号并写明名称与版本。详见 [需求追溯与待确认规范](references/traceability-matrix.md)。

## 常见问题

**提示缺少 openpyxl**

执行 `pip install -r "{本目录}/requirements.txt"`；若环境不允许安装，可只输出 Markdown 与 XMind。Excel 必须安装 `openpyxl` 才能生成与校验；XMind 不依赖该包。

**找不到校验脚本**

确认使用的是 `{本目录}/scripts/...`，而不是当前项目目录下的 `scripts/...`。本目录是 `SKILL.md` 所在目录。

**Markdown 校验失败**

优先检查：一级标题与 `> 用例数量: 用例 N 条` 是否存在且数量一致；用例项是否使用 `- [ ]`；前置 `[{测试类型}]` 标签是否有效；层级是否为模块 →（可选子模块）→ 用例，且未以测试类型作模块或子模块；5 个字段顺序与必填项是否完整；引用行是否为 `> [TC-ID] 追溯: ...` 且顺序与追溯表一致。多项字段编号可用 `--fix` 处理。

**Excel 校验失败**

优先检查：工作表是否齐全、主表是否恰好 `A1:K1` 合并、主表 `A1` 标题是否为 `测试用例 - {日期} - [{需求名称}]` 且日期与需求名称和 `生成说明` 一致、C 列是否符合 `[{模块}] {用例标题}` 格式、表头是否为 11 列固定顺序、是否冻结 `A3`、筛选范围是否正确、是否存在公式、`生成说明` 的 `用例数量` 是否为纯文本（单元格 `data_type='s'`）且与实际行数一致、G–K 列表单元格是否符合编号规则（单项不带数字编号前缀，多项从 `1. ` 连续递增且每项正文非空）、追溯表是否至少 1 行数据。

**XMind 校验失败**

使用 `validate_xmind_cases.py` 查看具体错误；检查归档是否包含规范要求的三项 JSON、画布名称与类别、主题层级、标签及追溯。XMind 客户端另存的文件可能包含缩略图等额外条目：可用 `case_baseline.py export --xmind` 导出后，经 `render_cases.py` 重渲染以恢复严格校验格式。

**写入时提示文件被占用**

Excel/WPS/XMind 打开着目标文件时，Windows 会阻止替换。关闭程序后原样重跑同一条命令；脚本已回滚且保留了临时 IR，不需要重新生成。用 `case_baseline.py inspect` 可先确认当前产物内容是否已是期望版本。

**终端输出中文乱码**

脚本输出均为 UTF-8；通过管道或日志系统接收时，请将接收端编码设为 UTF-8，这不影响文件内容和校验结果。

## 维护约定

- `SKILL.md` 负责流程，`references/` 负责规则与格式，`scripts/` 负责执行；同一规则只保留一个正文出处，其他位置用链接指向。
- 修改脚本或格式后，至少验证一份 Markdown 用例、Excel 模板与脚本生成的 Excel 样例；代理行为评测按 `evals/evals.json` 逐条执行并人工复核业务语义。

### 自动回归测试

```bash
python -m unittest discover -s "{本目录}/tests" -v
```
