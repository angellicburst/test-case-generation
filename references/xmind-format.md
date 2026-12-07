# XMind 用例格式规范

## 概述与定位

XMind 输出适用于人工脑图评审，目标客户端为 XMind 2020/ZEN+ 的现代 `content.json` 格式。XMind 渲染使用 Python 标准库，不需要第三方依赖；`render_cases.py` 从 Schema 2.0 单一 IR 确定性生成归档。

## 归档与确定性

归档恰含 `content.json`、`metadata.json`、`manifest.json` 三项，顺序固定。使用 `ZIP_STORED`、固定 `ZipInfo` 时间戳/权限和 UTF-8 JSON；主题 ID 由 `json.dumps(["test-case-generation", "xmind", "v1", *parts], ensure_ascii=False, separators=(",", ":"))` 的 SHA-256 前 26 位生成。解析兼容 `ZIP_STORED` 与 `ZIP_DEFLATED`。`metadata.json` 仅含 `creator` 与 `activeSheetId`。如需兼容旧格式，可在后续扩展中增加 `content.xml` 双写。

## 画布

- 主画布采用 `org.xmind.ui.logic.right`，标题、用例数量及根备注承载需求名称、日期、覆盖范围和补充说明。
- `需求追溯` 画布承载所有已覆盖条目；`待确认项` 仅在存在待确认条目时生成。
- 所有画布的 `class` 为 `sheet`，所有主题节点（包括根主题）`class` 为 `topic`。

## 节点与字段映射

主画布树为 `模块 → 可选子模块 → 用例`；具名子模块先排，无分组用例直挂模块末尾。用例标题为 `[TC-ID] 正向/反向-标题`；IR `title` 保持纯净，不得以任意 `[...]` 开头（含 `[{模块}]`），标题中的 `[TC-ID]` 由渲染器拼接、不来自 `title`。标签固定为 4 项 `[测试类型, 优先级, 设计方法, 追溯: ID,...]`，`design_method` 必填。用例下字段按 `前置操作`、`测试数据`、`测试步骤`、`预期结果`、`后置操作` 排列。必填字段至少一项；可选空字段省略；多项从 `1. ` 起连续编号，单项不加编号。

追溯画布每条包含 `来源`、`定位`、`规则`、`关联用例` 四个子叶字段；待确认画布每条包含 `来源`、`定位`、`未明确项`、`当前测试假设`、`确认问题` 五个子叶字段。

## 校验与安全

XMind 校验器检查 ZIP 安全限制、三项白名单、JSON 类型、画布集合、主题类别和唯一 ID、层级深度、字段结构与顺序、标签、枚举及双向追溯。安全读取限制 64 个归档条目、单条解压 16 MiB、总解压 32 MiB；仅对非 `ZIP_STORED` 条目在实际解压超过 2 MiB 且压缩比超过 200 时拒绝。总校验支持 Markdown、Excel 与 XMind 的两两比较；Excel 与 XMind 必须包含 `design_method`，仅 Markdown 可选。

### 校验项编号索引（A–D 组）

以下编号与实施计划第五节「校验规则清单」一一对应，便于定位失败项与补充测试。

**A 组：包结构与安全**
- `A1` 目标文件存在且为常规文件
- `A2` 有效 ZIP 容器
- `A3` 禁止加密条目
- `A4` 禁止路径穿越与非常规路径
- `A5` 禁止重复条目名
- `A6` ZIP 炸弹与规模上限（条目数 / 解压体积 / 压缩比）
- `A7` 必需 3 文件齐全且无多余文件
- `A8` UTF-8、JSON 与逐层类型守卫（不抛 `AttributeError`/`TypeError`）
- `A9` `manifest.json` 与 `metadata.json` 一致性

**B 组：画布与层级结构**
- `B1` 主画布名合法且存在
- `B2` 画布集合精确受控（禁止缺 `需求追溯` 或多余画布）
- `B3` 画布与主题 `class`、ID 唯一与深度上限（`XMIND_MAX_TOPIC_DEPTH = 6`）
- `B4` 逻辑图结构类型为 `org.xmind.ui.logic.right`
- `B5` 主画布根标题与数量标签
- `B6` 2/3 目录层树结构与非空容器（禁止空模块、空子模块、嵌套分组）
- `B7` Level 2 用例节点识别与防误判
- `B8` 追溯与待确认画布结构

**C 组：字段、标签与枚举**
- `C1` 用例节点标题格式
- `C2` 用例节点 `labels` 契约（固定 4 项：类型/优先级/设计方法/追溯）
- `C3` 内容字段顺序与必填性
- `C4` 字段列表项编号规范
- `C5` 枚举与禁止项（模块/分组/类型/极性/日期/待确认标记/用例 ID）

**D 组：追溯与跨格式一致性**
- `D1` 追溯条目子叶节点契约（已覆盖 4 项 / 待确认 5 项）
- `D2` 双向追溯闭环（引用、顺序、关联用例一致）
- `D3` 单源对比基线（含交错状态规范化）
- `D4` 多格式跨源一致

经过 XMind 客户端另存后，归档可能出现缩略图或资源文件，安全读取与 `export`/`inspect` 仍接受这些额外条目；严格校验仍要求三文件白名单。经 XMind 客户端另存后需经 `case_baseline.py export` + `render_cases.py` 重渲染，方可再次通过严格校验。

## 维护

不支持 `--from-xmind` 自由改稿。可使用 `case_baseline.py export --xmind` 导出 IR，或通过 `sync_artifacts.py --from-markdown ... --xmind` 从 Markdown 同步。
