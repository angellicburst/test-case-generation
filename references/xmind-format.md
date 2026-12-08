# XMind 用例格式规范

## 概述与定位

XMind 输出目标为 XMind 2020/ZEN+ 的现代 `.xmind` 格式，渲染与校验仅使用 Python 标准库（不依赖 `openpyxl`），由 `render_cases.py --xmind` 从单一临时 IR 确定性生成；模板参考 `assets/xmind-test-case-template.xmind`。

## 画布与字段映射

- **画布集合**：主画布（名称取自 `meta.sheet_name`，默认 `测试用例`，结构为向右逻辑图 `org.xmind.ui.logic.right`，根主题与备注承载标题、数量、覆盖范围与补充说明）；`需求追溯` 画布（承载全部 `已覆盖` 条目，至少 1 条）；`待确认项` 画布（仅存在待确认条目时生成，禁止空壳）。
- **主画布树**：`模块 → 可选子模块 → 用例`（具名子模块先排，无分组用例置模块末尾，禁止空模块/空子模块与测试类型作模块/子模块）。
- **用例节点**：标题为 `[TC-ID] 正向/反向-标题`（IR `title` 保持纯净，不以任意 `[...]` 开头）；固定 4 个标签 `[测试类型, 优先级, 设计方法, 追溯: ID,...]`，**`design_method` 为必填**。
- **字段节点**：按 `前置操作`、`测试数据`、`测试步骤`、`预期结果`、`后置操作` 排列；必填字段非空，可选空字段省略（IR 写 `[]`），多项从 `1. ` 连续递增、单项不加编号。

## 维护与客户端另存

- 不支持 `--from-xmind` 自由改稿。维护可通过 `case_baseline.py export --xmind` 导出 IR 后重渲染，或经 `sync_artifacts.py --from-markdown ... --xmind` 从 Markdown 同步（缺 `design_method` 需 `--default-design-method`）。
- 经 XMind 客户端编辑另存后，归档可能产生缩略图等额外条目；`export`/`inspect` 仍可安全读取，但需先经 `case_baseline.py export --xmind` + `render_cases.py --xmind` 重渲染，方可再次通过 `validate_xmind_cases.py` 严格三文件校验。
