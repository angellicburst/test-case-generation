# test-case-generation

一套用于生成 Markdown / Excel / XMind 测试用例的可复用工作流与规范，适用于 AI 助手、Agent 或人工执行。

本 README 面向使用者与维护者，只做导航与上手说明；执行流程以 [SKILL.md](SKILL.md) 为准，业务设计规则以 [references/test-rules.md](references/test-rules.md) 为准，各格式细则与命令参数以 `references/` 对应规范及脚本 `--help` 为准。

## 适用场景

- 已提供需求文档、设计文档、接口说明、原型图或明确的需求描述，需要拆分功能点并生成可执行、可验证、可追溯的测试用例。
- 需要输出 Markdown、Excel（`.xlsx`）或 XMind（`.xmind`）格式的用例文件，或基于单一临时 IR 同步生成多格式产物。
- 维护既有本技能用例：需求变更更新、待确认项回复落位、人工改稿后多格式同步与规范校验。

不适用于仅做需求评审、测试分析、测试计划或缺陷分析，以及未提供需求材料与目标用例文件的泛泛咨询。

## 整体架构

![test-case-generation 整体架构](assets/workflow-architecture.svg)

- **单一真相源与一键交付**：需求分析后统一写入系统临时目录中的单一合并 IR，经 `render_cases.py` 确定性渲染并内置跨源校验，交付目录仅保留最终多格式产物。
- **双轨维护与分层治理**：对话变更走 `export → 修订临时 IR → render_cases.py` 闭环，人工改稿走 `sync_artifacts.py` 原地规范化与双向同步闭环；底层按 `SKILL.md`（路由红线）、`references/`（按需规范）、`scripts/` + `tests/`（确定性脚本与回归单测）三层解耦。

<details>
<summary>展开文本版架构图（Mermaid）</summary>

```mermaid
flowchart TD
    SRC["1. 需求输入与设计 (audit_office_inputs.py)"] --> IR["2. 单一临时合并 IR (系统临时目录)"]
    IR --> REN["3. 确定性渲染与校验 (render_cases.py)"]
    REN --> OUT["4. 多格式一致交付 (Markdown / Excel / XMind)"]

    OUT -->|"需求变更 / 对话确认维护"| EXP["对话维护: case_baseline.py export"]
    EXP --> IR

    OUT -->|"人工直接编辑任一格式"| SYNC["人工改稿: sync_artifacts.py"]
    SYNC -->|"规范化并跨格式回写"| OUT

    OUT -->|"交付前抽查与收口"| INS["case_baseline.py inspect / cleanup"]
```

</details>

## 输入与输出

| 格式 | 默认文件名 | 说明 |
| :--- | :--- | :--- |
| Markdown | `测试用例-{上线日期}-{需求名称}.md` | 卡片式文档：概览统计、条件待确认项、用例目录、模块/子模块卡片与文末需求追溯 |
| XMind | `测试用例-{上线日期}-{需求名称}.xmind` | 现代 `.xmind` 多画布逻辑图：带原生待办复选框与用例明细默认折叠的测试用例、需求追溯及条件待确认项 |
| Excel | `测试用例-{上线日期}-{需求名称}.xlsx` | 14 列固定表头主表 + `生成说明` + `需求追溯` + 条件 `待确认项` |

- 未指定格式时默认输出 Markdown；输出路径按「用户指定目录/文件名 → 项目 `TCD/{上线日期}/{格式}/`（`Markdown` / `Excel` / `XMind`）→ 询问用户」确定。按项目约定自动选目录时，若既有 `TCD/` 目录已统一使用特定名称或大小写（如 `Xmind`），会沿用该目录名（不改变格式枚举、扩展名与默认文件名）；大小写不统一时按默认 `XMind` 并在汇报中说明。
- 交付目录只保留最终 `.md` / `.xlsx` / `.xmind`，不留临时 IR 或独立矩阵 JSON；抽查确认无待确认及待裁决变更后，通过 `case_baseline.py cleanup` 清理临时 IR。

## 目录结构

```text
test-case-generation/
├── SKILL.md                           # 执行流程、红线约束与交付前检查
├── README.md                          # 本文件（导航与快速上手）
├── requirements.txt                   # Python 依赖（Excel 需 openpyxl）
├── references/
│   ├── test-rules.md                  # 测试设计、优先级、ID 策略与待确认规则
│   ├── traceability-matrix.md         # 需求追溯与待确认项收敛规范
│   ├── markdown-format.md             # 卡片式 Markdown 结构与维护规范
│   ├── xmind-format.md                # XMind 画布、节点、标签、复选框与折叠规范
│   └── excel-format.md                # Excel 14 列、工作表与参数约定
├── assets/
│   ├── md-test-case-template.md       # Markdown 用例模板
│   ├── excel-test-case-template.xlsx  # Excel 用例模板
│   ├── xmind-test-case-template.xmind # XMind 用例模板
│   ├── example-cases-baseline.json    # 合并 IR 结构示例
│   └── workflow-architecture.svg      # 整体架构图（README 展示）
├── scripts/
│   ├── audit_office_inputs.py         # 只读审计 .docx/.xlsx 批注、脚注、媒体与正文
│   ├── case_baseline.py               # IR 校验、导出、抽查、补号、重排与清理
│   ├── render_cases.py                # 从临时 IR 一键渲染多格式并全量校验
│   ├── render_markdown_cases.py       # Markdown 渲染器
│   ├── render_excel_cases.py          # Excel 工作簿渲染器
│   ├── render_xmind_cases.py          # XMind 归档渲染器
│   ├── sync_artifacts.py              # 人工改稿后原地规范化及同步多格式产物
│   ├── traceability_matrix.py         # 追溯条目校验与关联汇总
│   ├── validation_utils.py            # 生成器与校验器共享工具
│   ├── validate_markdown_lists.py     # Markdown 只读格式与追溯校验
│   ├── validate_excel_cases.py        # Excel 工作簿安全、结构与追溯校验
│   ├── validate_xmind_cases.py        # XMind 归档安全、结构与追溯校验
│   └── validate_traceability_bundle.py # 多格式跨源一致性与追溯闭环校验
└── tests/
    └── test_scripts.py                # 脚本自动回归测试
```

## 运行环境

- Python 3.10+（脚本统一以 UTF-8 读写与输出）；Markdown、XMind 与办公文档审计脚本仅需标准库。
- 生成或校验 Excel 另需安装 `openpyxl`：`pip install -r "{本目录}/requirements.txt"`。

## 使用方式

直接把需求材料、上线日期和目标格式交给执行者即可，例如：

> 根据 `需求文档.md` 生成 Excel 测试用例，上线日期 2026-11-19。

如需直接调用脚本（`{本目录}` 为 `SKILL.md` 所在目录，完整参数与规则见 [SKILL.md](SKILL.md#常用命令) 及各脚本 `--help`）：

```bash
# 1. 只读审计 Word/Excel 输入材料（完整参数见 --help）
python "{本目录}/scripts/audit_office_inputs.py" <文件...>

# 2. 从临时 IR 一键渲染并校验（支持同传多种格式）
python "{本目录}/scripts/render_cases.py" --baseline "<ir.json>" --markdown "<输出.md>" [--excel "<输出.xlsx>"] [--xmind "<输出.xmind>"] [--assign-ids] [--force]

# 3. 抽查产物摘要、用例明细与全局检索，确认无误后清理临时 IR
python "{本目录}/scripts/case_baseline.py" inspect --markdown "<输出.md>" [--excel "<输出.xlsx>"] [--xmind "<输出.xmind>"] --merged --list
python "{本目录}/scripts/case_baseline.py" cleanup --baseline "<ir.json>"

# 4. 维护场景：从既有产物导出 IR，或任意格式改稿后原地规范化与同步其他格式
python "{本目录}/scripts/case_baseline.py" export [--markdown "<文件.md>"] [--excel "<文件.xlsx>"] [--xmind "<文件.xmind>"] --output "<ir.json>" --force
python "{本目录}/scripts/sync_artifacts.py" --from-markdown "<文件.md>"|--from-excel "<文件.xlsx>"|--from-xmind "<文件.xmind>" [--markdown "<文件.md>"] [--excel "<文件.xlsx>"] [--xmind "<文件.xmind>"] [--assign-ids] [--update-meta]

# 5. 单独格式（纯只读）与跨源一致性校验
python "{本目录}/scripts/validate_markdown_lists.py" "<文件.md>" [--baseline "<ir.json>"]
python "{本目录}/scripts/validate_excel_cases.py" "<文件.xlsx>" [--baseline "<ir.json>"]
python "{本目录}/scripts/validate_xmind_cases.py" "<文件.xmind>" [--baseline "<ir.json>"]
python "{本目录}/scripts/validate_traceability_bundle.py" --markdown "<文件.md>" --excel "<文件.xlsx>" [--xmind "<文件.xmind>"] [--baseline "<ir.json>"]
```

## 常见问题

- **缺少 `openpyxl`**：执行 `pip install -r "{本目录}/requirements.txt"`；若受限无法安装，可只输出 Markdown 与 XMind。
- **找不到脚本路径**：请基于 `{本目录}`（`SKILL.md` 所在目录）调用 `scripts/...`，勿按业务项目工作目录拼接。
- **目标文件被占用**：Excel/WPS/XMind 打开目标文件时写入会回滚并保留临时 IR；关闭占用程序后原样重跑命令即可。
- **格式或一致性校验失败**：对照脚本报错提示修正后重跑；列表编号、统计概览、目录或客户端另存缩略图均可用 `sync_artifacts.py --from-markdown / --from-excel / --from-xmind` 自动规范化，详见对应格式规范。

## 维护约定

- `SKILL.md` 负责执行流程，`references/` 负责业务规则与格式契约，`scripts/` 负责确定性执行与报错提示；同一规则只保留单一出处，不写重复副本。
- 修改脚本或规范后，运行全量确定性回归测试与模板校验，并在真实需求中人工抽查业务质量：

```bash
python -m unittest discover -s "{本目录}/tests" -v
```
