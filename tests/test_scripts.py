from __future__ import annotations

from contextlib import redirect_stderr, redirect_stdout
from copy import deepcopy
import hashlib
import io
import json
import os
import random
import re
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest import mock

from openpyxl import Workbook, load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))

import case_baseline  # noqa: E402
import validate_xmind_cases  # noqa: E402
from case_baseline import (  # noqa: E402
    PENDING_HEADERS,
    assign_missing_ids,
    canonical_tree_order,
    inspect_artifacts,
    merge_artifacts_to_ir,
    normalize_baseline,
    parse_excel_to_ir,
    parse_markdown_to_ir,
    prepare_render_ir,
    renumber_cases,
    validate_baseline,
)
import audit_office_inputs  # noqa: E402
from render_excel_cases import build_workbook_from_ir, save_workbook_atomic  # noqa: E402
from render_cases import build_render_ir, main as render_cases_main  # noqa: E402
from render_markdown_cases import main as render_markdown_main  # noqa: E402
import render_xmind_cases  # noqa: E402
from render_xmind_cases import build_xmind_bytes, build_xmind_files  # noqa: E402
from render_markdown_cases import render_markdown  # noqa: E402
from sync_artifacts import main as sync_artifacts_main  # noqa: E402
import sync_artifacts  # noqa: E402
from sync_artifacts import prepare_sync_ir  # noqa: E402
import render_excel_cases  # noqa: E402
import render_markdown_cases  # noqa: E402
from traceability_matrix import (  # noqa: E402
    describe_traceability_mismatch,
    format_trace_id_list,
    parse_trace_id_list,
    sync_traceability_from_cases,
    validate_traceability_entries,
)
from validate_excel_cases import main as validate_excel_main  # noqa: E402
from validate_excel_cases import validate_excel_file  # noqa: E402
from validate_markdown_lists import validate  # noqa: E402
from validate_markdown_lists import main as validate_markdown_main  # noqa: E402
import validate_markdown_lists  # noqa: E402
import validation_utils  # noqa: E402
import validate_traceability_bundle  # noqa: E402
from validate_traceability_bundle import main as validate_bundle_main  # noqa: E402
from validate_traceability_bundle import validate_bundle  # noqa: E402
from validation_utils import (  # noqa: E402
    ALLOWED_CASE_TYPES,
    FileLockedError,
    _check_targets_writable,
    commit_files_atomic,
    escape_md_table_cell,
    estimate_row_height,
    format_excel_multiline,
    is_valid_date_or_placeholder,
    normalize_list_items,
    replace_file_atomic,
    sibling_temp_path,
    split_md_table_row,
    write_text_atomic,
)


SAMPLE_CARD_MARKDOWN = """# 测试用例 - 2026-11-24 - [注册]

> 共 1 条用例（1 个模块） ｜ P0 1 ｜ 正向 1

## 用例目录

| 用例 ID | 模块 | 用例标题 | 优先级 | 用例类型 | 用例性质 |
| :--- | :--- | :--- | :--- | :--- | :--- |
| TC-ZC-001 | 注册模块 | 提交合法注册 | P0 | 功能测试 | 正向 |

## 注册模块

### TC-ZC-001 提交合法注册

> P0 · 功能测试 · 正向 · 等价类划分 · 追溯: TRACE-REG-001

**前置操作**

- 用户未注册。

**测试步骤**

- 提交注册。

**预期结果**

- 注册成功。

## 需求追溯

| 追溯 ID | 来源 | 定位 | 规则 | 关联用例 |
| :--- | :--- | :--- | :--- | :--- |
| TRACE-REG-001 | 注册需求.md | 1.1 手机号 | 手机号必须为11位数字 | TC-ZC-001 |
"""


def subprocess_env():
    return {**os.environ, "PYTHONIOENCODING": "utf-8"}


def subprocess_env_without_encoding_override():
    environment = os.environ.copy()
    environment.pop("PYTHONIOENCODING", None)
    return environment


def valid_ir():
    return {
        "schema_version": "2.0",
        "meta": {
            "title": "测试用例 - 2026-11-24 - [注册]",
            "requirement_name": "注册",
            "release_date": "2026-11-24",
            "coverage": "覆盖注册主流程",
            "notes": "基于需求文档生成",
            "sheet_name": "测试用例",
        },
        "traceability": [
            {
                "id": "TRACE-REG-001",
                "source": "注册需求.md",
                "location": "1.1 手机号",
                "rule": "手机号必须为11位数字",
                "status": "已覆盖",
                "case_ids": ["TC-ZC-001"],
            }
        ],
        "cases": [
            {
                "id": "TC-ZC-001",
                "module": "注册模块",
                "type": "功能测试",
                "group": "",
                "polarity": "正向",
                "title": "合法手机号注册成功",
                "design_method": "等价类划分",
                "priority": "P0",
                "pre_operations": ["用户未注册。"],
                "test_data": ["手机号: <测试手机号>"],
                "steps": ["提交合法手机号。"],
                "expected_results": ["注册成功。"],
                "post_operations": ["删除本次注册的账号。"],
                "traceability_refs": ["TRACE-REG-001"],
            }
        ],
    }


def valid_ir_two_cases() -> dict:
    ir = valid_ir()
    second = deepcopy(ir["cases"][0])
    second.update(
        {
            "id": "TC-ZC-002",
            "title": "错误手机号注册失败",
            "polarity": "反向",
            "priority": "P1",
        }
    )
    ir["cases"].append(second)
    ir["traceability"][0]["case_ids"] = ["TC-ZC-001", "TC-ZC-002"]
    return ir


def pending_ir() -> dict:
    ir = valid_ir()
    ir["traceability"].append(
        {
            "id": "TRACE-REG-Q01",
            "source": "注册需求.md",
            "location": "1.2 超时",
            "status": "待确认",
            "issue": "超时行为未定义",
            "assumption": "暂按失败处理",
            "question": "超时是否重试？",
        }
    )
    return ir


def interleaved_ir() -> dict:
    """Cases deliberately ordered 甲/乙/甲 so canonical order has to regroup them."""
    ir = valid_ir()
    base = ir["cases"][0]
    cases = []
    for index, (module, group, title) in enumerate(
        (
            ("模块甲", "分组一", "模块甲场景一"),
            ("模块乙", "分组一", "模块乙场景一"),
            ("模块甲", "分组二", "模块甲场景二"),
        ),
        start=1,
    ):
        case = deepcopy(base)
        case.update(
            {"id": f"TC-ZC-{index:03d}", "module": module, "group": group, "title": title}
        )
        cases.append(case)
    ir["cases"] = cases
    ir["traceability"] = [
        {
            "id": "TRACE-REG-001",
            "source": "注册需求.md",
            "location": "1.1 手机号",
            "rule": "手机号必须为11位数字",
            "status": "待覆盖",
            "case_ids": [],
        }
    ]
    return ir


class MarkdownFormatTests(unittest.TestCase):
    """Self-contained card-style Markdown validation with no external matrix file."""

    def _assert_error(self, text: str, expected: str, baseline=None) -> None:
        errors = validate(text, baseline)
        self.assertTrue(any(expected in error for error in errors), errors)

    def test_valid_document(self):
        self.assertEqual(validate(SAMPLE_CARD_MARKDOWN), [])

    def test_render_omits_optional_fields_and_pending_section(self):
        ir = valid_ir()
        ir["cases"][0]["test_data"] = []
        ir["cases"][0]["post_operations"] = []
        text = render_markdown(normalize_baseline(ir))
        self.assertNotIn("**测试数据**", text)
        self.assertNotIn("**后置操作**", text)
        self.assertNotIn("## 待确认项", text)
        self.assertLess(text.index("**前置操作**"), text.index("**测试步骤**"))
        self.assertLess(text.index("**测试步骤**"), text.index("**预期结果**"))
        self.assertEqual(validate(text), [])

    def test_parser_rejects_continuation_before_first_item(self):
        text = SAMPLE_CARD_MARKDOWN.replace("- 用户未注册。", "  用户未注册。")
        self._assert_error(text, "首个列表项之前出现续行")

    def test_bundled_template_is_valid(self):
        text = (ROOT / "assets" / "md-test-case-template.md").read_text(encoding="utf-8")
        self.assertEqual(validate(text), [])

    def test_case_title_must_not_carry_ids(self):
        self._assert_error(
            SAMPLE_CARD_MARKDOWN.replace(
                "### TC-ZC-001 提交合法注册",
                "### TC-ZC-001 TC-ZC-099 提交合法注册",
            ),
            "不得包含用例 ID",
        )

    def test_alternate_markers_are_rejected_and_synced_for_multiple_items(self):
        single_markers = ("* ", "+ ")
        for marker in single_markers:
            with self.subTest(kind="single", marker=marker):
                text = SAMPLE_CARD_MARKDOWN.replace("- 提交注册。", f"{marker}提交注册。")
                errors = validate(text)
                self.assertTrue(
                    any(
                        "仅有一项时必须使用无序列表" in error and "sync_artifacts.py" in error
                        for error in errors
                    ),
                    errors,
                )

        multi_markers = (("* ", "* "), ("+ ", "+ "), ("- ", "+ "))
        for first, second in multi_markers:
            with self.subTest(kind="multiple", first=first, second=second):
                text = SAMPLE_CARD_MARKDOWN.replace(
                    "- 提交注册。",
                    f"{first}提交注册。\n{second}点击保存。",
                )
                errors = validate(text)
                self.assertTrue(
                    any(
                        "必须全部使用有序列表" in error and "sync_artifacts.py" in error
                        for error in errors
                    ),
                    errors,
                )
                with tempfile.TemporaryDirectory() as directory:
                    path = Path(directory) / "cases.md"
                    path.write_text(text, encoding="utf-8")
                    self.assertEqual(sync_artifacts_main(["--from-markdown", str(path)]), 0)
                    fixed = path.read_text(encoding="utf-8")
                self.assertIn("\n1. 提交注册。\n", fixed)
                self.assertIn("\n2. 点击保存。\n", fixed)
                self.assertEqual(validate(fixed), [])

    def test_plus_marker_normalization_preserves_nested_continuation_text(self):
        self.assertEqual(normalize_list_items(["+ 丁", "+1+1"]), ["丁", "+1+1"])
        text = SAMPLE_CARD_MARKDOWN.replace(
            "- 提交注册。", "- 提交注册。\n  +1+1"
        )
        parsed, errors, _ = case_baseline.parse_markdown_text(text)
        self.assertEqual(errors, [])
        self.assertEqual(parsed["cases"][0]["steps"], ["提交注册。；+1+1"])

    def test_h4_case_requires_submodule_and_h5_rejected(self):
        h4_without_group = SAMPLE_CARD_MARKDOWN.replace(
            "### TC-ZC-001 提交合法注册",
            "#### TC-ZC-001 提交合法注册",
        )
        self._assert_error(h4_without_group, "缺少三级子模块标题")

        h5_heading = SAMPLE_CARD_MARKDOWN.replace(
            "### TC-ZC-001 提交合法注册",
            "##### TC-ZC-001 提交合法注册",
        )
        self._assert_error(h5_heading, "不得使用五级及更深标题")

    def test_duplicate_title_heading_rejected(self):
        self._assert_error(
            SAMPLE_CARD_MARKDOWN.replace(
                "# 测试用例 - 2026-11-24 - [注册]\n",
                "# 测试用例 - 2026-11-24 - [注册]\n\n"
                "# 测试用例 - 2026-11-24 - [注册]\n",
            ),
            "前言区不得重复出现一级标题",
        )
        self._assert_error(
            SAMPLE_CARD_MARKDOWN.replace(
                "### TC-ZC-001 提交合法注册",
                "# 非法一级标题\n\n### TC-ZC-001 提交合法注册",
            ),
            "模块正文中不得出现一级标题",
        )

    def test_pending_marker_rejected(self):
        self._assert_error(
            SAMPLE_CARD_MARKDOWN.replace("- 用户未注册。", "- 用户未注册。[待确认]"),
            "不得保留 [待确认] 标记",
        )

    def test_trace_section_must_be_unique(self):
        self._assert_error(SAMPLE_CARD_MARKDOWN.split("## 需求追溯")[0], "缺少唯一")
        self._assert_error(SAMPLE_CARD_MARKDOWN + "\n## 需求追溯\n", "多个 ## 需求追溯")

    def test_declared_stats_must_match(self):
        self._assert_error(
            SAMPLE_CARD_MARKDOWN.replace("共 1 条用例", "共 2 条用例"),
            "用例统计概览与实际不符",
        )

    def test_field_order_and_unknown_fields(self):
        swapped = SAMPLE_CARD_MARKDOWN.replace(
            "**测试步骤**\n\n- 提交注册。\n\n"
            "**预期结果**\n\n- 注册成功。",
            "**预期结果**\n\n- 注册成功。\n\n"
            "**测试步骤**\n\n- 提交注册。",
        )
        self._assert_error(swapped, "顺序错误")
        self._assert_error(
            SAMPLE_CARD_MARKDOWN.replace("**测试步骤**", "**备注**"), "不支持字段“备注”"
        )
        errors = validate(SAMPLE_CARD_MARKDOWN.replace("**测试步骤**", "**自定义字段**"))
        self.assertTrue(
            any("未知字段“自定义字段”" in error and "仅支持：" in error for error in errors),
            errors,
        )

    def test_required_fields_must_exist(self):
        text = SAMPLE_CARD_MARKDOWN.replace("**测试步骤**\n\n- 提交注册。\n\n", "")
        self._assert_error(text, "缺少必填字段“测试步骤”")
        missing_pre = SAMPLE_CARD_MARKDOWN.replace(
            "**前置操作**\n\n- 用户未注册。\n\n", ""
        )
        self._assert_error(missing_pre, "缺少必填字段“前置操作”")
        dup_expected = SAMPLE_CARD_MARKDOWN.replace(
            "- 注册成功。",
            "- 注册成功。\n\n**预期结果**\n\n- 跳转首页。",
        )
        self._assert_error(dup_expected, "字段“预期结果”重复出现")

    def test_validate_markdown_rejects_empty_case_document(self):
        doc_with_table = (
            "# 测试用例 - 2026-11-24 - [注册]\n\n"
            "> 共 0 条用例（0 个模块）\n\n"
            "## 用例目录\n\n"
            "| 用例 ID | 模块 | 用例标题 | 优先级 | 用例类型 | 用例性质 |\n"
            "| :--- | :--- | :--- | :--- | :--- | :--- |\n\n"
            "## 需求追溯\n\n"
            "| 追溯 ID | 来源 | 定位 | 规则 | 关联用例 |\n"
            "| :--- | :--- | :--- | :--- | :--- |\n"
            "| TRACE-REG-001 | 注册需求.md | 2.1 | 规则 | TC-ZC-001 |\n"
        )
        doc_empty_table = (
            "# 测试用例 - 2026-11-24 - [注册]\n\n"
            "> 共 0 条用例（0 个模块）\n\n"
            "## 用例目录\n\n"
            "| 用例 ID | 模块 | 用例标题 | 优先级 | 用例类型 | 用例性质 |\n"
            "| :--- | :--- | :--- | :--- | :--- | :--- |\n\n"
            "## 需求追溯\n\n"
            "| 追溯 ID | 来源 | 定位 | 规则 | 关联用例 |\n"
            "| :--- | :--- | :--- | :--- | :--- |\n"
        )
        for label, doc in (("non_empty_table", doc_with_table), ("empty_table", doc_empty_table)):
            with self.subTest(case=label):
                errors, _warnings = validate_markdown_lists.validate_with_warnings(doc)
                self.assertTrue(
                    any("文档未包含任何有效用例" in error for error in errors),
                    errors,
                )
                with tempfile.TemporaryDirectory() as directory:
                    path = Path(directory) / "empty.md"
                    path.write_text(doc, encoding="utf-8")
                    stderr = io.StringIO()
                    with redirect_stderr(stderr), redirect_stdout(io.StringIO()):
                        code = validate_markdown_main([str(path)])
                    self.assertEqual(code, 1)
                    self.assertIn("文档未包含任何有效用例", stderr.getvalue())

    def test_attr_line_is_required_and_validated(self):
        self._assert_error(
            SAMPLE_CARD_MARKDOWN.replace(
                "> P0 · 功能测试 · 正向 · 等价类划分 · 追溯: TRACE-REG-001\n\n", ""
            ),
            "首个非空行必须是属性行",
        )
        bad_token = SAMPLE_CARD_MARKDOWN.replace("正向 ·", "正向 · 未知标记 ·")
        errors = validate(bad_token)
        self.assertTrue(
            any("无法识别的标记" in error and "合法格式：" in error for error in errors),
            errors,
        )

    def test_list_markers_must_match_item_count(self):
        single_errors = validate(SAMPLE_CARD_MARKDOWN.replace("- 提交注册。", "1. 提交注册。"))
        self.assertTrue(
            any(
                "仅有一项时必须使用无序列表" in error and "sync_artifacts.py" in error
                for error in single_errors
            ),
            single_errors,
        )
        multi_errors = validate(
            SAMPLE_CARD_MARKDOWN.replace("- 提交注册。", "- 提交注册。\n- 点击保存。")
        )
        self.assertTrue(
            any(
                "必须全部使用有序列表" in error and "sync_artifacts.py" in error
                for error in multi_errors
            ),
            multi_errors,
        )

    def test_trace_table_must_close_both_directions(self):
        self._assert_error(
            SAMPLE_CARD_MARKDOWN.replace("| TC-ZC-001 |\n", "| TC-ZC-002 |\n"),
            "关联用例与正文引用不一致",
        )
        self._assert_error(
            SAMPLE_CARD_MARKDOWN.replace("追溯: TRACE-REG-001", "追溯: TRACE-NOPE"),
            "引用了不存在的追溯 ID",
        )

    def test_trace_table_header_must_match(self):
        self._assert_error(
            SAMPLE_CARD_MARKDOWN.replace("| 关联用例 |", "| 关联用例 ID |"),
            "表头必须为",
        )

    def test_pending_section_rules(self):
        pending_section = (
            "## 待确认项\n\n"
            "| 追溯 ID | 来源 | 定位 | 未明确项 | 当前测试假设 | 确认问题 |\n"
            "| :--- | :--- | :--- | :--- | :--- | :--- |\n"
            "| TRACE-REG-Q01 | 注册需求.md | 1.2 超时 | 超时行为未定义 | 暂按失败处理 | 超时是否重试？ |\n\n"
        )
        with_pending = SAMPLE_CARD_MARKDOWN.replace(
            "｜ 正向 1", "｜ 正向 1 ｜ 待确认 1 项"
        ).replace("## 用例目录\n\n", pending_section + "## 用例目录\n\n")
        self.assertEqual(validate(with_pending), [])
        self._assert_error(
            with_pending.replace("| :--- | :--- | :--- | :--- | :--- | :--- |\n", ""),
            "缺少标准分隔行",
        )
        self._assert_error(
            with_pending.replace(
                "| TRACE-REG-Q01 | 注册需求.md | 1.2 超时 | 超时行为未定义 | 暂按失败处理 | 超时是否重试？ |\n",
                "",
            ),
            "表格不得为空",
        )
        self._assert_error(
            with_pending.replace("TRACE-REG-Q01", "TRACE-REG-001"),
            "追溯 ID 重复",
        )
        self._assert_error(
            with_pending.replace("追溯: TRACE-REG-001", "追溯: TRACE-REG-Q01"),
            "不得引用待确认条目",
        )
        self._assert_error(
            with_pending + "\n### 未知小节\n\n| a | b |\n| :--- | :--- |\n",
            "不得包含子标题",
        )

    def test_field_item_indentation_rejects_misaligned_list_items(self):
        card_base = render_markdown(normalize_baseline(valid_ir()))
        bad_card = card_base.replace("- 提交合法手机号。", " - 缩进不足。", 1)
        _ir, errors, _warnings = case_baseline.parse_markdown_text(bad_card)
        self.assertTrue(any("缩进不足" in error for error in errors), errors)

        card_nested = card_base.replace(
            "- 提交合法手机号。",
            "- 提交合法手机号。\n  - 嵌套续行子项。\n  续行补充说明。",
            1,
        )
        parsed, errors, warnings = case_baseline.parse_markdown_text(card_nested)
        self.assertEqual(errors, [])
        self.assertEqual(parsed["cases"][0]["steps"][0], "提交合法手机号。；嵌套续行子项。；续行补充说明。")
        self.assertTrue(any("缩进续行已合并" in warning for warning in warnings), warnings)

        missing_field_title = card_base.replace(
            "> P0 · 功能测试 · 正向 · 等价类划分 · 追溯: TRACE-REG-001\n\n**前置操作**",
            "> P0 · 功能测试 · 正向 · 等价类划分 · 追溯: TRACE-REG-001\n\n- 无字段标题的内容。\n\n**前置操作**",
            1,
        )
        _ir, errors, _warnings = case_baseline.parse_markdown_text(missing_field_title)
        self.assertTrue(
            any("字段列表之前出现无效内容" in error for error in errors), errors
        )
        self.assertFalse(any('字段“None”' in error for error in errors), errors)

    def test_title_and_preamble_positions_are_enforced_with_one_based_lines(self):
        title = "# 测试用例 - 2026-11-24 - [注册]"
        title_after_preamble = SAMPLE_CARD_MARKDOWN.replace(title + "\n\n", "", 1)
        title_after_preamble = title_after_preamble.replace(
            "## 用例目录", f"{title}\n\n## 用例目录", 1
        )
        _ir, errors, _ = case_baseline.parse_markdown_text(title_after_preamble)
        title_line = title_after_preamble.splitlines().index(title) + 1
        self.assertTrue(
            any(f"第 {title_line} 行：一级标题必须位于文档首行" in error for error in errors),
            errors,
        )

        blank_heading = SAMPLE_CARD_MARKDOWN.replace(title, "#   ", 1)
        _ir, errors, _ = case_baseline.parse_markdown_text(blank_heading)
        self.assertTrue(any("一级标题必须为" in error for error in errors), errors)
        self.assertFalse(any("一级标题必须位于文档首行" in error for error in errors), errors)
        self.assertFalse(any("前言区不得重复出现一级标题" in error for error in errors), errors)

        bad_preamble = SAMPLE_CARD_MARKDOWN.replace(
            "> 共 1 条用例（1 个模块） ｜ P0 1 ｜ 正向 1",
            "> 共 1 条用例（1 个模块） ｜ P0 1 ｜ 正向 1\n\n任意前言散文",
            1,
        )
        _ir, errors, _ = case_baseline.parse_markdown_text(bad_preamble)
        self.assertTrue(
            any("前言区出现无法识别的内容" in error and "**覆盖范围**" in error for error in errors),
            errors,
        )

    def test_repeated_empty_tree_nodes_are_reported_by_instance_line(self):
        empty_mod_doc = SAMPLE_CARD_MARKDOWN.replace(
            "## 需求追溯", "## 空模块\n\n## 需求追溯", 1
        )
        _ir, errors, _ = case_baseline.parse_markdown_text(empty_mod_doc)
        mod_lines = [
            int(re.search(r"第 (\d+) 行", error).group(1))
            for error in errors
            if "功能模块“空模块”下没有任何用例" in error
        ]
        self.assertEqual(len(mod_lines), 1)
        self.assertGreater(mod_lines[0], 1)

        ir = valid_ir()
        ir["cases"][0]["group"] = "示例分组"
        grouped = render_markdown(normalize_baseline(ir))
        grouped = grouped.replace(
            "### 示例分组", "### 示例分组\n\n### 示例分组", 1
        )
        _ir, errors, _ = case_baseline.parse_markdown_text(grouped)
        self.assertTrue(
            any("子模块“示例分组”下没有任何用例" in error for error in errors), errors
        )
        populated_then_empty = render_markdown(normalize_baseline(ir)).replace(
            "## 需求追溯", "### 示例分组\n\n## 需求追溯", 1
        )
        _ir, errors, _ = case_baseline.parse_markdown_text(populated_then_empty)
        self.assertTrue(
            any("子模块“示例分组”下没有任何用例" in error for error in errors), errors
        )

    def test_baseline_comparison_settles_draft_but_rejects_explicit_bad_links(self):
        ir = valid_ir()
        ir["traceability"].append(
            {
                "id": "TRACE-REG-002",
                "source": "注册需求.md",
                "location": "1.2 密码",
                "rule": "密码不能为空",
                "status": "待覆盖",
            }
        )
        ir["cases"][0]["traceability_refs"].append("TRACE-REG-002")

        _prepared, errors = case_baseline.prepare_baseline_for_comparison(ir)
        self.assertEqual(errors, [])

        ir = deepcopy(ir)
        ir["traceability"][0]["case_ids"] = ["TC-WRONG-999"]
        _prepared, errors = case_baseline.prepare_baseline_for_comparison(ir)
        self.assertTrue(
            any("关联用例与正文引用不一致" in error for error in errors),
            errors,
        )

    def test_baseline_comparison_normalizes_final_case_order(self):
        ir = interleaved_ir()
        ordered_cases = canonical_tree_order(ir["cases"])
        ir["traceability"][0]["status"] = "已覆盖"
        ir["traceability"][0]["case_ids"] = [case["id"] for case in ordered_cases]
        prepared, errors = case_baseline.prepare_baseline_for_comparison(ir)
        self.assertEqual(errors, [])
        self.assertEqual(
            [case["id"] for case in prepared["cases"]],
            [case["id"] for case in ordered_cases],
        )

    def test_baseline_cli_comparison_accepts_rendered_final_and_draft_ir(self):
        for shape in ("final", "draft-list"):
            with self.subTest(shape=shape), tempfile.TemporaryDirectory() as directory:
                directory_path = Path(directory)
                ir = interleaved_ir()
                if shape != "final":
                    ir["traceability"][0].pop("case_ids")
                if shape == "final":
                    ir["traceability"][0].update(
                        {
                            "status": "已覆盖",
                            "case_ids": [case["id"] for case in canonical_tree_order(ir["cases"])],
                        }
                    )
                baseline = directory_path / "baseline.json"
                markdown = directory_path / "cases.md"
                excel = directory_path / "cases.xlsx"
                baseline.write_text(json.dumps(ir, ensure_ascii=False), encoding="utf-8")
                self.assertEqual(
                    render_cases_main(
                        ["--baseline", str(baseline), "--markdown", str(markdown), "--excel", str(excel)]
                    ),
                    0,
                )

                with redirect_stderr(io.StringIO()), redirect_stdout(io.StringIO()):
                    markdown_code = validate_markdown_main(
                        [str(markdown), "--baseline", str(baseline)]
                    )
                    bundle_code = validate_bundle_main(
                        ["--markdown", str(markdown), "--baseline", str(baseline)]
                    )
                self.assertEqual(markdown_code, 0)
                self.assertEqual(bundle_code, 0)

    def test_baseline_cli_comparison_rejects_tampering_case_count_and_null(self):
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            markdown = directory_path / "cases.md"
            markdown.write_text(SAMPLE_CARD_MARKDOWN, encoding="utf-8")
            ir = valid_ir()
            ir["traceability"].append(
                {
                    "id": "TRACE-REG-002",
                    "source": "注册需求.md",
                    "location": "1.2 密码",
                    "rule": "密码不能为空",
                    "status": "待覆盖",
                }
            )
            ir["cases"][0]["traceability_refs"].append("TRACE-REG-002")
            ir["traceability"][0]["case_ids"] = ["TC-WRONG-999"]
            baseline = directory_path / "baseline.json"
            baseline.write_text(json.dumps(ir, ensure_ascii=False), encoding="utf-8")
            with redirect_stderr(io.StringIO()) as markdown_stderr:
                markdown_code = validate_markdown_main(
                    [str(markdown), "--baseline", str(baseline)]
                )
            with redirect_stderr(io.StringIO()) as bundle_stderr:
                bundle_code = validate_bundle_main(
                    ["--markdown", str(markdown), "--baseline", str(baseline)]
                )
            self.assertEqual(markdown_code, 1)
            self.assertEqual(bundle_code, 1)
            self.assertIn("关联用例与正文引用不一致", markdown_stderr.getvalue())
            self.assertIn("关联用例与正文引用不一致", bundle_stderr.getvalue())

        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            markdown = directory_path / "cases.md"
            markdown.write_text(SAMPLE_CARD_MARKDOWN, encoding="utf-8")
            for payload, expected in (({**valid_ir(), "meta": {**valid_ir()["meta"], "case_count": 1}}, "meta.case_count"), (None, "IR 根节点必须是对象")):
                with self.subTest(expected=expected):
                    baseline = directory_path / "baseline.json"
                    baseline.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
                    with redirect_stderr(io.StringIO()) as markdown_stderr:
                        markdown_code = validate_markdown_main(
                            [str(markdown), "--baseline", str(baseline)]
                        )
                    with redirect_stderr(io.StringIO()) as bundle_stderr:
                        bundle_code = validate_bundle_main(
                            ["--markdown", str(markdown), "--baseline", str(baseline)]
                        )
                    self.assertEqual(markdown_code, 1)
                    self.assertEqual(bundle_code, 1)
                    self.assertIn(expected, markdown_stderr.getvalue())
                    self.assertIn(expected, bundle_stderr.getvalue())

    def test_traceability_tables_reject_extra_columns_without_empty_cascade(self):
        covered = SAMPLE_CARD_MARKDOWN.replace(
            "| TRACE-REG-001 | 注册需求.md | 1.1 手机号 | 手机号必须为11位数字 | TC-ZC-001 |",
            "| TRACE-REG-001 | 注册需求.md | 1.1 手机号 | 手机号必须为11位数字 | TC-ZC-001 | extra |",
        )
        _, errors, _ = case_baseline.parse_markdown_text(covered)
        self.assertTrue(any("列数过多" in error for error in errors), errors)
        self.assertFalse(any("表格不得为空" in error for error in errors), errors)
        self.assertTrue(any("列数过多" in error for error in validate(covered)), validate(covered))

        pending = render_markdown(normalize_baseline(pending_ir())).replace(
            "| TRACE-REG-Q01 | 注册需求.md | 1.2 超时 | 超时行为未定义 | 暂按失败处理 | 超时是否重试？ |",
            "| TRACE-REG-Q01 | 注册需求.md | 1.2 超时 | 超时行为未定义 | 暂按失败处理 | 超时是否重试？ | extra |",
        )
        _, errors, _ = case_baseline.parse_markdown_text(pending)
        self.assertTrue(any("列数过多" in error for error in errors), errors)
        self.assertFalse(any("表格不得为空" in error for error in errors), errors)

        with tempfile.TemporaryDirectory() as directory:
            markdown_path = Path(directory) / "cases.md"
            output = Path(directory) / "exported.json"
            markdown_path.write_text(covered, encoding="utf-8")
            with redirect_stderr(io.StringIO()):
                export_code = case_baseline.main(
                    ["export", "--markdown", str(markdown_path), "--output", str(output)]
                )
                sync_code = sync_artifacts_main(["--from-markdown", str(markdown_path)])
            self.assertEqual(export_code, 1)
            self.assertEqual(sync_code, 1)
            self.assertFalse(output.exists())

    def test_export_rejects_inconsistent_dual_sources_without_output(self):
        mutations = (
            ("requirement_name", lambda workbook: workbook["生成说明"].__setitem__("B2", "其他需求")),
            ("case", lambda workbook: workbook["测试用例"].__setitem__("C3", "[注册模块] 其他标题")),
            ("traceability", lambda workbook: workbook["需求追溯"].__setitem__("D3", "另一条规则")),
        )
        for label, mutate in mutations:
            with self.subTest(label=label), tempfile.TemporaryDirectory() as directory:
                directory_path = Path(directory)
                baseline = directory_path / "ir.json"
                markdown = directory_path / "cases.md"
                excel = directory_path / "cases.xlsx"
                baseline.write_text(
                    json.dumps(valid_ir(), ensure_ascii=False), encoding="utf-8"
                )
                self.assertEqual(
                    render_cases_main(
                        [
                            "--baseline",
                            str(baseline),
                            "--markdown",
                            str(markdown),
                            "--excel",
                            str(excel),
                        ]
                    ),
                    0,
                )
                workbook = load_workbook(excel)
                try:
                    mutate(workbook)
                    workbook.save(excel)
                finally:
                    workbook.close()
                output = directory_path / "must-not-exist.json"
                with redirect_stderr(io.StringIO()):
                    code = case_baseline.main(
                        [
                            "export",
                            "--markdown",
                            str(markdown),
                            "--excel",
                            str(excel),
                            "--output",
                            str(output),
                        ]
                    )
                self.assertEqual(code, 1)
                self.assertFalse(output.exists())

    def test_duplicate_excel_trace_ids_block_export_and_sync_without_writes(self):
        for duplicate_rule in (None, "冲突的追溯规则"):
            with self.subTest(
                duplicate_rule=duplicate_rule
            ), tempfile.TemporaryDirectory() as directory:
                directory_path = Path(directory)
                baseline = directory_path / "ir.json"
                markdown = directory_path / "cases.md"
                excel = directory_path / "cases.xlsx"
                baseline.write_text(
                    json.dumps(valid_ir(), ensure_ascii=False), encoding="utf-8"
                )
                self.assertEqual(
                    render_cases_main(
                        [
                            "--baseline",
                            str(baseline),
                            "--markdown",
                            str(markdown),
                            "--excel",
                            str(excel),
                        ]
                    ),
                    0,
                )

                workbook = load_workbook(excel)
                sheet = workbook["需求追溯"]
                sheet.append(
                    [sheet.cell(3, column).value for column in range(1, 6)]
                )
                if duplicate_rule is not None:
                    sheet["D4"] = duplicate_rule
                workbook.save(excel)
                workbook.close()
                before = {
                    path: hashlib.sha256(path.read_bytes()).digest()
                    for path in (markdown, excel)
                }
                output = directory_path / "must-not-exist.json"

                with redirect_stderr(io.StringIO()) as export_stderr:
                    export_code = case_baseline.main(
                        ["export", "--excel", str(excel), "--output", str(output)]
                    )
                with redirect_stderr(io.StringIO()) as sync_stderr:
                    sync_code = sync_artifacts_main(
                        ["--from-markdown", str(markdown), "--excel", str(excel)]
                    )

                self.assertEqual(export_code, 1)
                self.assertEqual(sync_code, 1)
                self.assertIn("重复追溯 ID", export_stderr.getvalue())
                self.assertIn("重复追溯 ID", sync_stderr.getvalue())
                self.assertFalse(output.exists())
                self.assertEqual(
                    {path: hashlib.sha256(path.read_bytes()).digest() for path in before},
                    before,
                )

    def test_cli_validates_read_only_and_sync_fixes_lists(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "cases.md"
            path.write_text(
                SAMPLE_CARD_MARKDOWN.replace(
                    "- 提交注册。", "- 提交注册。\n- 点击保存。"
                ),
                encoding="utf-8",
            )
            env = subprocess_env()
            script = str(ROOT / "scripts" / "validate_markdown_lists.py")
            failed = subprocess.run(
                [sys.executable, script, str(path)],
                capture_output=True,
                text=True,
                encoding="utf-8",
                env=env,
            )
            self.assertEqual(failed.returncode, 1)
            self.assertIn("必须全部使用有序列表", failed.stderr)
            self.assertIn("sync_artifacts.py", failed.stderr)
            self.assertEqual(sync_artifacts_main(["--from-markdown", str(path)]), 0)
            checked = subprocess.run(
                [sys.executable, script, str(path)],
                capture_output=True,
                text=True,
                encoding="utf-8",
                env=env,
            )
            self.assertEqual(checked.returncode, 0, checked.stderr)
            self.assertIn("Markdown 校验通过", checked.stdout)
            self.assertIn("（1 条用例）", checked.stdout)
            content = path.read_text(encoding="utf-8")
            self.assertIn("\n1. 提交注册。\n", content)
            self.assertIn("\n2. 点击保存。\n", content)
            self.assertEqual(
                [item.name for item in path.parent.iterdir()], [path.name]
            )

    def test_cli_missing_file(self):
        self.assertEqual(validate_markdown_main([str(ROOT / "不存在.md")]), 1)

    @staticmethod
    def _case_block(
        hashes: str,
        title: str,
        case_id: str,
        trace_id: str,
        test_data: str | None = None,
    ) -> str:
        lines = [
            f"{hashes} {case_id} {title}",
            "",
            f"> P0 · 功能测试 · 正向 · 等价类划分 · 追溯: {trace_id}",
            "",
            "**前置操作**",
            "",
            "- 用户未注册。",
            "",
        ]
        if test_data is not None:
            lines += ["**测试数据**", "", f"- {test_data}", ""]
        lines += [
            "**测试步骤**",
            "",
            "- 提交注册。",
            "",
            "**预期结果**",
            "",
            "- 注册成功。",
            "",
        ]
        return "\n".join(lines) + "\n"

    @staticmethod
    def _table_doc(
        catalog_rows: list[tuple[str, str, str]],
        tree: str,
        trace_rows: list[tuple[str, str]],
    ) -> str:
        count = len(catalog_rows)
        cat_rows = "".join(
            f"| {case_id} | {mod_col} | {title} | P0 | 功能测试 | 正向 |\n"
            for case_id, mod_col, title in catalog_rows
        )
        rows = "".join(
            f"| {trace_id} | 注册需求.md | 1.1 手机号 | 规则 {trace_id} | {case_id} |\n"
            for trace_id, case_id in trace_rows
        )
        return (
            "# 测试用例 - 2026-11-24 - [注册]\n\n"
            f"> 共 {count} 条用例（1 个模块） ｜ P0 {count} ｜ 正向 {count}\n\n"
            "## 用例目录\n\n"
            "| 用例 ID | 模块 | 用例标题 | 优先级 | 用例类型 | 用例性质 |\n"
            "| :--- | :--- | :--- | :--- | :--- | :--- |\n"
            + cat_rows
            + "\n"
            + tree
            + "## 需求追溯\n\n"
            "| 追溯 ID | 来源 | 定位 | 规则 | 关联用例 |\n"
            "| :--- | :--- | :--- | :--- | :--- |\n"
            + rows
        )

    def test_cli_rejects_ungrouped_cases_before_named_submodule(self):
        tree = (
            "## 注册模块\n\n"
            + self._case_block("###", "无分组用例", "TC-ZC-001", "TRACE-REG-001")
            + "### 子模块\n\n"
            + self._case_block("####", "分组用例", "TC-ZC-002", "TRACE-REG-002")
        )
        text = self._table_doc(
            [
                ("TC-ZC-001", "注册模块", "无分组用例"),
                ("TC-ZC-002", "注册模块 / 子模块", "分组用例"),
            ],
            tree,
            [("TRACE-REG-001", "TC-ZC-001"), ("TRACE-REG-002", "TC-ZC-002")],
        )
        errors = validate(text)
        self.assertTrue(
            any("无子模块用例必须排在具名子模块之后" in error for error in errors),
            errors,
        )
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "cases.md"
            path.write_text(text, encoding="utf-8")
            stderr = io.StringIO()
            with redirect_stderr(stderr), redirect_stdout(io.StringIO()):
                code = validate_markdown_main([str(path)])
            self.assertEqual(code, 1)
            self.assertIn("无子模块用例必须排在具名子模块之后", stderr.getvalue())

    def test_cli_blocks_same_name_group_and_placeholder_items(self):
        tree = (
            "## 注册模块\n\n"
            + "### 注册模块\n\n"
            + self._case_block(
                "####",
                "同名分组用例",
                "TC-ZC-001",
                "TRACE-REG-001",
                test_data="无。",
            )
        )
        text = self._table_doc(
            [("TC-ZC-001", "注册模块 / 注册模块", "同名分组用例")],
            tree,
            [("TRACE-REG-001", "TC-ZC-001")],
        )
        errors, _warnings = validate_markdown_lists.validate_with_warnings(text)
        self.assertTrue(any("group 不得与 module" in error for error in errors), errors)
        self.assertTrue(any("占位词" in error and "[]" in error for error in errors), errors)

        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "cases.md"
            path.write_text(text, encoding="utf-8")
            stdout = io.StringIO()
            stderr = io.StringIO()
            with redirect_stderr(stderr), redirect_stdout(stdout):
                code = validate_markdown_main(["--path", str(path)])
            self.assertEqual(code, 1)
            self.assertIn("group 不得与 module", stderr.getvalue())
            self.assertIn("占位词", stderr.getvalue())

            with redirect_stderr(io.StringIO()), redirect_stdout(io.StringIO()):
                with self.assertRaises(SystemExit) as context:
                    validate_markdown_main([str(path), "--path", str(path)])
            self.assertEqual(context.exception.code, 2)


class TraceabilityAndBaselineTests(unittest.TestCase):
    COVERED = {
        "id": "TRACE-A",
        "source": "需求.md",
        "location": "1.1 规则",
        "rule": "规则 A",
        "status": "已覆盖",
        "case_ids": ["TC-AA-001"],
    }
    PENDING = {
        "id": "TRACE-B",
        "source": "需求.md",
        "location": "1.2 规则",
        "status": "待确认",
        "issue": "未明确项",
        "assumption": "当前假设",
        "question": "确认问题？",
    }

    def test_validate_entries_accepts_covered_and_pending(self):
        matrix, errors = validate_traceability_entries(
            [deepcopy(self.COVERED), deepcopy(self.PENDING)]
        )
        self.assertEqual(errors, [])
        self.assertEqual(list(matrix), ["TRACE-A", "TRACE-B"])
        self.assertEqual(matrix["TRACE-A"]["case_ids"], ["TC-AA-001"])
        self.assertNotIn("rule", matrix["TRACE-B"])

    def test_validate_entries_rejects_unsupported_case_titles(self):
        entry = {**deepcopy(self.COVERED), "case_titles": ["提交合法注册"]}
        _, errors = validate_traceability_entries([entry])
        self.assertTrue(any("case_titles" in error for error in errors), errors)

    def test_validate_entries_rejects_invalid_id_characters(self):
        entry = {**deepcopy(self.COVERED), "id": "TRACE A[1]"}
        _, errors = validate_traceability_entries([entry])
        self.assertTrue(any("非法字符" in error for error in errors), errors)

    def test_validate_entries_rejects_duplicate_rule_triple(self):
        duplicate = {**deepcopy(self.COVERED), "id": "TRACE-A2"}
        _, errors = validate_traceability_entries([deepcopy(self.COVERED), duplicate])
        self.assertTrue(any("重复" in error for error in errors), errors)

    def test_validate_entries_rejects_pending_fields_on_covered(self):
        entry = {**deepcopy(self.COVERED), "issue": "不该出现"}
        _, errors = validate_traceability_entries([entry])
        self.assertTrue(any("不得填写待确认字段" in error for error in errors), errors)

    def test_validate_entries_requires_case_ids_for_covered(self):
        entry = {**deepcopy(self.COVERED), "case_ids": []}
        _, errors = validate_traceability_entries([entry])
        self.assertTrue(any("必须至少关联一个用例" in error for error in errors), errors)

    def test_validate_entries_rejects_case_ids_on_pending(self):
        entry = {**deepcopy(self.PENDING), "case_ids": ["TC-AA-001"]}
        _, errors = validate_traceability_entries([entry])
        self.assertTrue(any("不得关联用例" in error for error in errors), errors)

    def test_validate_entries_rejects_rule_on_pending(self):
        entry = {**deepcopy(self.PENDING), "rule": "不该出现在待确认条目的规则"}
        _, errors = validate_traceability_entries([entry])
        self.assertTrue(
            any("为待确认条目，不得填写 rule 字段" in error for error in errors),
            errors,
        )

    def test_validate_entries_enforces_external_spec_source_prefix(self):
        full_width = {**deepcopy(self.COVERED), "source": "外部规范：GB/T 25000.51"}
        _, errors = validate_traceability_entries([full_width])
        self.assertTrue(any("全角冒号" in error for error in errors), errors)

        for source in ("外部规范:", "外部规范:   "):
            with self.subTest(source=source):
                empty_name = {**deepcopy(self.COVERED), "source": source}
                _, errors = validate_traceability_entries([empty_name])
                self.assertTrue(
                    any("必须写明规范名称与版本" in error for error in errors), errors
                )

        accepted = {
            **deepcopy(self.COVERED),
            "source": "外部规范:GB/T 25000.51-2016",
        }
        _, errors = validate_traceability_entries([accepted])
        self.assertEqual(errors, [])

    def test_parse_and_format_trace_id_list(self):
        comma_ids, comma_errors = parse_trace_id_list("TRACE-A, TRACE-B")
        self.assertEqual(comma_ids, [])
        self.assertTrue(any("必须使用顿号" in error for error in comma_errors), comma_errors)
        ids, errors = parse_trace_id_list("TRACE-A、TRACE-B、TRACE-B")
        self.assertEqual(ids, ["TRACE-A", "TRACE-B"])
        self.assertTrue(any("重复" in error for error in errors), errors)
        self.assertEqual(parse_trace_id_list("")[0], [])
        self.assertEqual(
            format_trace_id_list([{"id": "TRACE-A"}, "TRACE-B"]),
            "TRACE-A、TRACE-B",
        )

    def test_describe_mismatch_covers_all_differences(self):
        self.assertEqual(describe_traceability_mismatch(["A", "B"], ["A", "B"]), "")
        self.assertIn(
            "顺序不一致", describe_traceability_mismatch(["A", "B"], ["B", "A"])
        )
        self.assertIn("缺失: B", describe_traceability_mismatch(["A", "B"], ["A"]))
        self.assertIn("多余: C", describe_traceability_mismatch(["A"], ["A", "C"]))

    def test_sync_upgrades_pending_coverage_in_case_order(self):
        traceability = [
            {
                "id": "TRACE-A",
                "source": "需求.md",
                "location": "1.1",
                "rule": "规则 A",
                "status": "待覆盖",
            }
        ]
        cases = [
            {"id": "TC-AA-001", "traceability_refs": ["TRACE-A"]},
            {"id": "TC-AA-002", "traceability_refs": ["TRACE-A"]},
        ]
        result, errors, warnings = sync_traceability_from_cases(traceability, cases)
        self.assertEqual(errors, [])
        self.assertEqual(warnings, [])
        self.assertEqual(result["TRACE-A"]["status"], "已覆盖")
        self.assertEqual(result["TRACE-A"]["case_ids"], ["TC-AA-001", "TC-AA-002"])
        self.assertEqual(traceability[0]["status"], "待覆盖")

    def test_sync_rejects_matrix_dict_input(self):
        matrix = {
            "TRACE-A": {
                "source": "需求.md",
                "location": "1.1",
                "rule": "规则 A",
                "status": "待覆盖",
            }
        }
        cases = [{"id": "TC-AA-001", "traceability_refs": ["TRACE-A"]}]
        result, errors, _warnings = sync_traceability_from_cases(matrix, cases)
        self.assertEqual(result, {})
        self.assertEqual(errors, ["追溯条目必须为数组。"])

    def test_sync_strips_status_whitespace_before_settling(self):
        pending = {**deepcopy(self.PENDING), "status": " 待确认 "}
        _, errors, _ = sync_traceability_from_cases(
            [pending], [{"id": "TC-AA-001", "traceability_refs": ["TRACE-B"]}]
        )
        self.assertTrue(any("不得引用待确认条目" in error for error in errors), errors)

        covering = {
            "id": "TRACE-A",
            "source": "需求.md",
            "location": "1.1",
            "rule": "规则 A",
            "status": " 待覆盖 ",
        }
        result, errors, _ = sync_traceability_from_cases(
            [covering], [{"id": "TC-AA-001", "traceability_refs": ["TRACE-A"]}]
        )
        self.assertEqual(errors, [])
        self.assertEqual(result["TRACE-A"]["status"], "已覆盖")

    def test_describe_mismatch_reports_duplicates_not_order(self):
        message = describe_traceability_mismatch(["A", "B"], ["A", "B", "B"])
        self.assertNotIn("顺序不一致", message)
        self.assertIn("重复项", message)

    def test_sync_blocks_reference_to_pending_entry(self):
        cases = [{"id": "TC-AA-001", "traceability_refs": ["TRACE-B"]}]
        _, errors, _ = sync_traceability_from_cases(
            [deepcopy(self.PENDING)], cases
        )
        self.assertTrue(any("不得引用待确认条目" in error for error in errors), errors)

    def test_sync_downgrades_coverage_without_cases(self):
        result, errors, warnings = sync_traceability_from_cases(
            [deepcopy(self.COVERED)], []
        )
        self.assertEqual(errors, [])
        self.assertEqual(result["TRACE-A"]["status"], "待覆盖")
        self.assertTrue(any("回退为待覆盖" in warning for warning in warnings), warnings)


class ExcelFormatTests(unittest.TestCase):
    """Self-contained Excel validation, including sheet layout rules."""

    def _assert_error(self, mutate, expected: str) -> None:
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "cases.xlsx"
            save_workbook_atomic(build_workbook_from_ir(valid_ir()), path)
            workbook = load_workbook(path)
            mutate(workbook)
            workbook.save(path)
            errors = validate_excel_file(path)
        self.assertTrue(any(expected in error for error in errors), errors)

    def test_valid_workbook_passes(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "cases.xlsx"
            save_workbook_atomic(build_workbook_from_ir(valid_ir()), path)
            self.assertEqual(validate_excel_file(path), [])
            self.assertEqual(validate_excel_main([str(path)]), 0)

    def test_bundled_template_matches_validator(self):
        path = ROOT / "assets" / "excel-test-case-template.xlsx"
        self.assertEqual(validate_excel_file(path), [])
        workbook = load_workbook(path)
        self.assertEqual(
            workbook.sheetnames, ["测试用例", "生成说明", "需求追溯", "待确认项"]
        )
        self.assertEqual(workbook["测试用例"]["B3"].value, "TC-SLXQ-001")
        self.assertEqual(workbook["测试用例"]["B4"].value, "TC-SLXQ-002")
        self.assertEqual(workbook["测试用例"]["C3"].value, "示例模块")
        self.assertEqual(workbook["测试用例"]["D3"].value, "示例功能")
        self.assertEqual(
            workbook["测试用例"]["E3"].value,
            "填写全部有效参数后创建成功",
        )
        self.assertEqual(workbook["测试用例"]["C4"].value, "示例模块")
        self.assertEqual(
            workbook["测试用例"]["E4"].value,
            "必填字段为空时保存被拦截",
        )
        self.assertEqual(workbook["生成说明"]["B4"].value, "2")
        self.assertEqual(workbook["生成说明"]["B5"].value, "1")
        self.assertEqual(workbook["生成说明"]["B6"].value, "P1 1 · P2 1")
        self.assertEqual(workbook["生成说明"]["B7"].value, "正向 1 · 反向 1")
        self.assertEqual(workbook["生成说明"]["B8"].value, "1")

    def test_sheet_layout_rules(self):
        self._assert_error(
            lambda workbook: workbook["测试用例"].__setitem__("B2", "用例编号"),
            "无法识别的工作表表头",
        )
        self._assert_error(
            lambda workbook: setattr(workbook["测试用例"], "freeze_panes", None),
            "必须冻结窗格至 A3",
        )
        self._assert_error(
            lambda workbook: setattr(
                workbook["测试用例"].auto_filter, "ref", "A2:N2"
            ),
            "筛选范围必须为 A2:N3",
        )
        self._assert_error(
            lambda workbook: workbook["测试用例"].merge_cells("A2:B2"),
            "必须恰好包含 A1:N1 合并标题区域",
        )

    def test_extra_column_rules(self):
        self._assert_error(
            lambda workbook: workbook["测试用例"].__setitem__("O3", "越界"),
            "只允许 A–N 共 14 列",
        )
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "cases.xlsx"
            save_workbook_atomic(build_workbook_from_ir(valid_ir()), path)
            workbook = load_workbook(path)
            workbook["测试用例"]["O3"] = " "
            workbook.save(path)
            self.assertEqual(validate_excel_file(path), [])

    def test_required_columns_and_enums(self):
        self._assert_error(
            lambda workbook: workbook["测试用例"].__setitem__("L3", None),
            "缺少必填字段“测试步骤”",
        )
        self._assert_error(
            lambda workbook: workbook["测试用例"].__setitem__("H3", "P9"), "priority"
        )
        self._assert_error(
            lambda workbook: workbook["测试用例"].__setitem__("G3", "非法极性"),
            "polarity",
        )
        self._assert_error(
            lambda workbook: workbook["测试用例"].__setitem__("I3", "随意方法"),
            "design_method",
        )
        self._assert_error(
            lambda workbook: workbook["测试用例"].__setitem__("F3", "异常测试"), "type"
        )

    def test_formula_cells_are_rejected(self):
        self._assert_error(
            lambda workbook: workbook["测试用例"].__setitem__("J3", "=1+1"),
            "包含公式",
        )
        self._assert_error(
            lambda workbook: workbook["需求追溯"].__setitem__("E3", "=1+1"),
            "包含公式",
        )
        self._assert_error(
            lambda workbook: workbook["生成说明"].__setitem__("B2", "=1+1"),
            "包含公式",
        )

    def test_info_sheet_rules(self):
        self._assert_error(
            lambda workbook: workbook["生成说明"].__setitem__("B2", ""), "不能为空"
        )
        self._assert_error(
            lambda workbook: workbook["生成说明"].__setitem__("B3", "2026-02-30"),
            "上线日期",
        )
        self._assert_error(
            lambda workbook: workbook["生成说明"].__setitem__("B4", "9"),
            "与实际用例行数 1 不一致",
        )
        self._assert_error(
            lambda workbook: workbook["生成说明"].delete_rows(10),
            "缺少字段“补充说明”",
        )
        self._assert_error(
            lambda workbook: workbook["生成说明"].__setitem__("C2", "多余"),
            "只允许 A–B 两列",
        )

    def test_case_list_cells_require_plain_single_or_numbered_multi(self):
        self._assert_error(
            lambda workbook: workbook["测试用例"].__setitem__("J3", "1. 已登录"),
            "仅 1 项时不得带编号前缀",
        )
        self._assert_error(
            lambda workbook: workbook["测试用例"].__setitem__(
                "L3", "1. 填写表单\n3. 提交表单"
            ),
            "第 2 行编号必须为“2. ”",
        )
        self._assert_error(
            lambda workbook: workbook["测试用例"].__setitem__(
                "M3", "提示成功\n列表刷新"
            ),
            "第 1 行必须以“1. ”编号开头",
        )

    def test_case_count_cell_must_be_text(self):
        self._assert_error(
            lambda workbook: workbook["生成说明"].__setitem__("B4", 1),
            "“用例数量”必须为纯文本",
        )

    def test_info_and_list_errors_hint_sync_artifacts_from_excel(self):
        cases = (
            (
                lambda workbook: workbook["生成说明"].__setitem__("B4", "9"),
                "与实际用例行数 1 不一致",
            ),
            (
                lambda workbook: workbook["生成说明"].__setitem__("B5", "99"),
                "与实际统计",
            ),
            (
                lambda workbook: workbook["测试用例"].__setitem__("J3", "1. 已登录"),
                "仅 1 项时不得带编号前缀",
            ),
        )
        for mutate, marker in cases:
            with self.subTest(marker=marker), tempfile.TemporaryDirectory() as directory:
                path = Path(directory) / "cases.xlsx"
                save_workbook_atomic(build_workbook_from_ir(valid_ir()), path)
                workbook = load_workbook(path)
                mutate(workbook)
                workbook.save(path)
                errors = validate_excel_file(path)
            self.assertTrue(
                any(
                    marker in error and "sync_artifacts.py --from-excel" in error
                    for error in errors
                ),
                errors,
            )

    def test_main_rejects_list_markers_and_numeric_count(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "cases.xlsx"
            save_workbook_atomic(build_workbook_from_ir(valid_ir()), path)
            workbook = load_workbook(path)
            workbook["测试用例"]["N3"] = "1. 删除本次注册的账号。"
            workbook["生成说明"]["B4"] = 1
            workbook.save(path)
            stderr = io.StringIO()
            with redirect_stderr(stderr), redirect_stdout(io.StringIO()):
                code = validate_excel_main([str(path)])
            self.assertEqual(code, 1)
            self.assertIn("仅 1 项时不得带编号前缀", stderr.getvalue())
            self.assertIn("“用例数量”必须为纯文本", stderr.getvalue())

    def test_baseline_comparison_covers_notes_sheet_name_and_cli(self):
        ir = valid_ir()
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            path = root / "cases.xlsx"
            baseline = root / "ir.json"
            save_workbook_atomic(build_workbook_from_ir(ir), path)
            baseline.write_text(json.dumps(ir, ensure_ascii=False), encoding="utf-8")

            self.assertEqual(validate_excel_file(path, baseline=ir), [])
            self.assertEqual(
                validate_excel_main(
                    [str(path), "--baseline", str(baseline)]
                ),
                0,
            )

            tampered = deepcopy(ir)
            tampered["meta"]["notes"] = "被改写的补充说明"
            errors = validate_excel_file(path, baseline=tampered)
            self.assertTrue(
                any("根备注补充说明不一致" in error for error in errors), errors
            )

            renamed = deepcopy(ir)
            renamed["meta"]["sheet_name"] = "自定义表"
            errors = validate_excel_file(path, baseline=renamed)
            self.assertTrue(
                any("缺少名为“自定义表”" in error for error in errors), errors
            )
            self.assertEqual(
                validate_excel_file(path, sheet_name="测试用例", baseline=renamed),
                [],
            )

            with redirect_stderr(io.StringIO()), redirect_stdout(io.StringIO()):
                with self.assertRaises(SystemExit) as context:
                    validate_excel_main([str(path), "--path", str(path)])
            self.assertEqual(context.exception.code, 2)

    def test_baseline_comparison_rejects_coverage_drift_and_case_order(self):
        ir = valid_ir_two_cases()
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            path = root / "cases.xlsx"
            save_workbook_atomic(build_workbook_from_ir(ir), path)
            self.assertEqual(validate_excel_file(path, baseline=ir), [])

            coverage_drift = deepcopy(ir)
            coverage_drift["meta"]["coverage"] = "覆盖全部流程"
            errors = validate_excel_file(path, baseline=coverage_drift)
            self.assertTrue(
                any("根备注覆盖范围不一致" in error for error in errors), errors
            )

            reordered = deepcopy(ir)
            reordered["cases"] = list(reversed(reordered["cases"]))
            errors = validate_excel_file(path, baseline=reordered)
            self.assertTrue(
                any("用例顺序不一致" in error for error in errors), errors
            )

    def test_info_sheet_requires_fixed_order_and_rejects_unknown_rows(self):
        self._assert_error(
            lambda workbook: (
                setattr(workbook["生成说明"]["A2"], "value", "上线日期"),
                setattr(workbook["生成说明"]["A3"], "value", "需求名称"),
            ),
            "第 2–10 行必须依次",
        )
        self._assert_error(
            lambda workbook: workbook["生成说明"].__setitem__("A11", "未知字段"),
            "未知字段或多余内容",
        )
        self._assert_error(
            lambda workbook: workbook["生成说明"].__setitem__("B11", "多余内容"),
            "未知字段或多余内容",
        )

    def test_sheet_name_validation_and_blank_fallback(self):
        validator = case_baseline.validate_sheet_name
        for name in ("", "   ", "x" * 32, "a/b", "a\\b", "a:b", "a?b", "a*b", "a[b", "a]b", "a\nb", "'name", "name'"):
            with self.subTest(name=name):
                self.assertTrue(validator(name), name)
        self.assertTrue(any("不能为空" in error for error in validator("   ")))
        self.assertEqual(validator("合法名称"), [])
        for name in ("x" * 32, "非法/名称", "'首引号", "尾引号'"):
            with self.subTest(meta_sheet_name=name):
                ir = valid_ir()
                ir["meta"]["sheet_name"] = name
                self.assertTrue(
                    any("meta.sheet_name" in error for error in validate_baseline(ir)),
                    validate_baseline(ir),
                )
                with self.assertRaises(ValueError):
                    build_workbook_from_ir(ir)
        workbook = build_workbook_from_ir(valid_ir(), sheet_name="   ")
        try:
            self.assertIn("测试用例", workbook.sheetnames)
        finally:
            workbook.close()
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "cases.xlsx"
            save_workbook_atomic(build_workbook_from_ir(valid_ir()), path)
            self.assertTrue(validate_excel_file(path, sheet_name=" "))

    def test_schema_version_must_be_present_and_exact_string(self):
        for value in ("99.0", 2.0, None):
            with self.subTest(value=value):
                ir = valid_ir()
                ir["schema_version"] = value
                self.assertTrue(
                    any("schema_version 必须为字符串 \"2.0\"" in error for error in validate_baseline(ir)),
                    validate_baseline(ir),
                )
        ir = valid_ir()
        ir.pop("schema_version")
        errors = validate_baseline(ir)
        self.assertTrue(any("schema_version 缺失" in error for error in errors), errors)

    def test_traceability_sheet_rules(self):
        self._assert_error(
            lambda workbook: workbook["需求追溯"].delete_rows(3),
            "至少需要 1 行有效数据",
        )
        self._assert_error(
            lambda workbook: workbook["需求追溯"].__setitem__("E2", "关联用例 ID"),
            "表头必须为",
        )
        self._assert_error(
            lambda workbook: workbook["需求追溯"].__setitem__("F3", "越界"),
            "只允许 A–E 共 5 列",
        )

    def test_pending_sheet_rules(self):
        def add_pending(workbook, row_values):
            sheet = workbook.create_sheet("待确认项")
            sheet["A1"] = "待确认项清单"
            sheet.merge_cells("A1:F1")
            for index, header in enumerate(PENDING_HEADERS, start=1):
                sheet.cell(row=2, column=index, value=header)
            for index, value in enumerate(row_values, start=1):
                sheet.cell(row=3, column=index, value=value)
            sheet.freeze_panes = "A3"
            sheet.auto_filter.ref = "A2:F3"

        row = [
            "TRACE-REG-Q01",
            "注册需求.md",
            "1.2 超时",
            "超时行为未定义",
            "暂按失败处理",
            "超时是否重试？",
        ]
        self._assert_error(
            lambda workbook: add_pending(workbook, [None] * 6), "禁止空壳工作表"
        )
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "cases.xlsx"
            save_workbook_atomic(build_workbook_from_ir(valid_ir()), path)
            workbook = load_workbook(path)
            add_pending(workbook, row)
            workbook["生成说明"]["B8"] = "1"
            workbook.save(path)
            self.assertEqual(validate_excel_file(path), [])

    def test_unexpected_sheet_rejected(self):
        self._assert_error(
            lambda workbook: workbook.create_sheet("Sheet"), "多余的工作表"
        )

    def test_main_sheet_links_must_match_trace_sheet(self):
        self._assert_error(
            lambda workbook: workbook["需求追溯"].__setitem__("E3", "TC-ZC-999"),
            "关联用例与正文引用不一致",
        )

    def test_missing_file_and_reserved_sheet_name(self):
        self.assertTrue(validate_excel_file(ROOT / "不存在.xlsx"))
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "cases.xlsx"
            save_workbook_atomic(build_workbook_from_ir(valid_ir()), path)
            self.assertTrue(
                any("保留名" in error for error in validate_excel_file(path, sheet_name="需求追溯"))
            )
            self.assertTrue(
                any("缺少名为" in error for error in validate_excel_file(path, sheet_name="不存在"))
            )

    def test_invalid_header_error_lists_expected_headers_and_fix_hint(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "cases.xlsx"
            save_workbook_atomic(build_workbook_from_ir(valid_ir()), path)
            workbook = load_workbook(path)
            workbook["测试用例"].cell(row=2, column=2).value = "错误表头"
            workbook.save(path)
            workbook.close()
            _, errors, _ = parse_excel_to_ir(path)
        joined = "\n".join(errors)
        self.assertIn("无法识别的工作表表头", joined)
        self.assertIn(" | ".join(case_baseline.CASE_HEADERS), joined)
        self.assertIn("references/excel-format.md", joined)
        self.assertIn("assets/excel-test-case-template.xlsx", joined)


class RoundTripAndSyncTests(unittest.TestCase):
    """Render, cross-validate and sync the two formats as one delivery."""

    def _write_ir(self, path: Path, ir: dict) -> None:
        path.write_text(json.dumps(ir, ensure_ascii=False), encoding="utf-8")

    def _render(self, directory: Path, ir: dict, extra: tuple[str, ...] = ()):
        baseline = directory / "ir.json"
        markdown = directory / "cases.md"
        excel = directory / "cases.xlsx"
        self._write_ir(baseline, ir)
        code = render_cases_main(
            [
                "--baseline",
                str(baseline),
                "--markdown",
                str(markdown),
                "--excel",
                str(excel),
                *extra,
            ]
        )
        return code, baseline, markdown, excel

    def _sync(self, markdown: Path, excel: Path | None, extra: tuple[str, ...] = ()):
        argv = ["--from-markdown", str(markdown)]
        if excel is not None:
            argv.extend(["--excel", str(excel)])
        return sync_artifacts_main([*argv, *extra])

    def _case_block(self, lines: list[str], marker: str) -> tuple[int, int]:
        start = next(
            index
            for index, line in enumerate(lines)
            if marker in line and line.lstrip().startswith("#")
        )
        end = start + 1
        while end < len(lines):
            if lines[end].lstrip().startswith("#"):
                break
            end += 1
        return start, end

    def test_render_cases_writes_both_formats(self):
        with tempfile.TemporaryDirectory() as directory:
            code, baseline, markdown, excel = self._render(Path(directory), valid_ir())
            self.assertEqual(code, 0)
            self.assertTrue(baseline.exists())
            self.assertEqual(validate(markdown.read_text(encoding="utf-8")), [])
            self.assertEqual(validate_excel_file(excel), [])

    def test_render_cases_assigns_ids_then_cleanup_removes_baseline(self):
        ir = valid_ir()
        ir["cases"][0]["id"] = "TC-NEW"
        ir["traceability"][0].update({"status": "待覆盖", "case_ids": []})
        with tempfile.TemporaryDirectory() as directory:
            code, baseline, markdown, excel = self._render(
                Path(directory),
                ir,
                ("--assign-ids", "--id-prefix", "TC-ZC"),
            )
            self.assertEqual(code, 0)
            self.assertTrue(baseline.exists())
            self.assertIn("### TC-ZC-001 ", markdown.read_text(encoding="utf-8"))
            self.assertEqual(validate_excel_file(excel), [])
            self.assertEqual(
                case_baseline.main(["cleanup", "--baseline", str(baseline)]), 0
            )
            self.assertFalse(baseline.exists())

    def test_render_cases_blocks_uncovered_entries(self):
        ir = valid_ir()
        ir["traceability"].append(
            {
                "id": "TRACE-REG-002",
                "source": "注册需求.md",
                "location": "1.3 验证码",
                "rule": "验证码 5 分钟内有效",
                "status": "待覆盖",
                "case_ids": [],
            }
        )
        with tempfile.TemporaryDirectory() as directory:
            code, _, markdown, excel = self._render(Path(directory), ir)
            self.assertEqual(code, 1)
            self.assertFalse(markdown.exists())
            self.assertFalse(excel.exists())

    def test_render_cases_requires_force_to_overwrite(self):
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            markdown = directory_path / "cases.md"
            markdown.write_text("旧文件", encoding="utf-8")
            code, _, _, _ = self._render(directory_path, valid_ir())
            self.assertEqual(code, 1)
            self.assertEqual(markdown.read_text(encoding="utf-8"), "旧文件")

    def test_render_cases_rejects_missing_design_method(self):
        ir = valid_ir()
        ir["cases"][0]["design_method"] = ""
        with tempfile.TemporaryDirectory() as directory:
            code, _, markdown, excel = self._render(Path(directory), ir)
            self.assertEqual(code, 1)
            self.assertFalse(markdown.exists())
            self.assertFalse(excel.exists())

    def test_render_ir_orders_cases_before_syncing_links(self):
        ir, errors, _ = build_render_ir(interleaved_ir())
        self.assertEqual(errors, [])
        self.assertEqual(
            [case["id"] for case in ir["cases"]],
            ["TC-ZC-001", "TC-ZC-003", "TC-ZC-002"],
        )
        self.assertEqual(
            ir["traceability"][0]["case_ids"],
            ["TC-ZC-001", "TC-ZC-003", "TC-ZC-002"],
        )
        self.assertEqual(validate_baseline(ir), [])

    def test_sync_assigns_ids_and_rejects_missing_design_method(self):
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            markdown = directory_path / "cases.md"
            excel = directory_path / "cases.xlsx"
            markdown.write_text(
                render_markdown(normalize_baseline(valid_ir_two_cases()))
                .replace("TC-ZC-002", "TC-NEW"),
                encoding="utf-8",
            )
            save_workbook_atomic(build_workbook_from_ir(valid_ir()), excel)
            code = self._sync(
                markdown,
                excel,
                ("--assign-ids", "--id-prefix", "TC-ZC"),
            )
            self.assertEqual(code, 0)
            self.assertIn("### TC-ZC-002 ", markdown.read_text(encoding="utf-8"))
            self.assertEqual(validate_excel_file(excel), [])
            sheet = load_workbook(excel)["测试用例"]
            self.assertEqual(sheet["B4"].value, "TC-ZC-002")
            self.assertEqual(sheet["I4"].value, "等价类划分")

            markdown.write_text(
                markdown.read_text(encoding="utf-8").replace(" · 等价类划分", "", 1),
                encoding="utf-8",
            )
            code_missing = self._sync(markdown, excel)
            self.assertEqual(code_missing, 1)
            self.assertIn("TC-ZC-002", markdown.read_text(encoding="utf-8"))

    def test_sync_blocks_lost_traceability(self):
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            markdown = directory_path / "cases.md"
            excel = directory_path / "cases.xlsx"
            _, tail = SAMPLE_CARD_MARKDOWN.split("## 需求追溯\n", 1)
            text = (
                "# 测试用例 - 2026-11-24 - [注册]\n\n"
                "> 共 0 条用例（0 个模块）\n\n"
                "## 用例目录\n\n"
                "| 用例 ID | 模块 | 用例标题 | 优先级 | 用例类型 | 用例性质 |\n"
                "| :--- | :--- | :--- | :--- | :--- | :--- |\n\n"
                "## 需求追溯\n"
                + tail
            )
            markdown.write_text(text, encoding="utf-8")
            save_workbook_atomic(build_workbook_from_ir(valid_ir()), excel)
            ir, errors, _warnings, _mapping = prepare_sync_ir(
                "markdown", markdown_path=markdown, excel_path=excel
            )
            self.assertEqual(ir, {})
            self.assertTrue(
                any("失去全部关联用例" in error for error in errors), errors
            )
            self.assertEqual(self._sync(markdown, excel), 1)
            self.assertEqual(markdown.read_text(encoding="utf-8"), text)

    def test_sync_renumbers_ids(self):
        ir = valid_ir_two_cases()
        ir["cases"][0]["id"] = "TC-ZC-007"
        ir["cases"][1]["id"] = "TC-ZC-009"
        ir["traceability"][0]["case_ids"] = ["TC-ZC-007", "TC-ZC-009"]
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            markdown = directory_path / "cases.md"
            excel = directory_path / "cases.xlsx"
            markdown.write_text(render_markdown(normalize_baseline(ir)), encoding="utf-8")
            save_workbook_atomic(build_workbook_from_ir(ir), excel)
            stdout = io.StringIO()
            with redirect_stdout(stdout), redirect_stderr(io.StringIO()):
                code = sync_artifacts_main(
                    [
                        "--from-markdown",
                        str(markdown),
                        "--excel",
                        str(excel),
                        "--renumber",
                        "--id-prefix",
                        "TC-ZC",
                    ]
                )
            self.assertEqual(code, 0)
            self.assertIn("TC-ZC-007 -> TC-ZC-001", stdout.getvalue())
            self.assertIn("TC-ZC-009 -> TC-ZC-002", stdout.getvalue())
            content = markdown.read_text(encoding="utf-8")
            self.assertIn("### TC-ZC-001 ", content)
            self.assertIn("### TC-ZC-002 ", content)
            self.assertNotIn("TC-ZC-007", content)
            sheet = load_workbook(excel)["测试用例"]
            self.assertEqual([sheet["B3"].value, sheet["B4"].value], ["TC-ZC-001", "TC-ZC-002"])

    def test_sync_rejects_cross_requirement_or_date_metadata(self):
        for field, value, expected_old in (
            ("B2", "其他需求", "其他需求"),
            ("B3", "2026-11-25", "2026-11-25"),
        ):
            with self.subTest(cell=field), tempfile.TemporaryDirectory() as directory:
                directory_path = Path(directory)
                _, _, markdown, excel = self._render(directory_path, valid_ir())
                workbook = load_workbook(excel)
                try:
                    workbook["生成说明"][field] = value
                    workbook.save(excel)
                finally:
                    workbook.close()
                before = hashlib.sha256(markdown.read_bytes() + excel.read_bytes()).digest()
                code = self._sync(markdown, excel)
                after = hashlib.sha256(markdown.read_bytes() + excel.read_bytes()).digest()
                self.assertEqual(code, 1)
                self.assertEqual(after, before)

                stderr = io.StringIO()
                with redirect_stderr(stderr), redirect_stdout(io.StringIO()):
                    code = sync_artifacts_main(
                        [
                            "--from-markdown",
                            str(markdown),
                            "--excel",
                            str(excel),
                            "--update-meta",
                        ]
                    )
                self.assertEqual(code, 0)
                self.assertIn(expected_old, stderr.getvalue())
                self.assertIn("-> 新值", stderr.getvalue())
                sheet = load_workbook(excel)["生成说明"]
                try:
                    restored = sheet[field].value
                finally:
                    sheet.parent.close()
                expected = "注册" if field == "B2" else "2026-11-24"
                self.assertEqual(restored, expected)

    def test_sync_keeps_existing_excel_meta(self):
        ir = valid_ir()
        ir["meta"]["coverage"] = "覆盖注册主流程"
        ir["meta"]["notes"] = "基于需求文档生成"
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            code, _, markdown, excel = self._render(directory_path, ir)
            self.assertEqual(code, 0)
            self.assertEqual(self._sync(markdown, excel), 0)
            info = load_workbook(excel)["生成说明"]
            values = {
                info.cell(row=row, column=1).value: info.cell(row=row, column=2).value
                for row in range(2, 11)
            }
        self.assertEqual(values["覆盖范围"], "覆盖注册主流程")
        self.assertEqual(values["补充说明"], "基于需求文档生成")

    def test_sync_markdown_only(self):
        with tempfile.TemporaryDirectory() as directory:
            markdown = Path(directory) / "cases.md"
            markdown.write_text(
                render_markdown(normalize_baseline(valid_ir_two_cases())),
                encoding="utf-8",
            )
            self.assertEqual(self._sync(markdown, None), 0)
            self.assertEqual(validate(markdown.read_text(encoding="utf-8")), [])

    def test_export_ir_from_both_formats_preserves_pending(self):
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            code, _, markdown, excel = self._render(directory_path, pending_ir())
            self.assertEqual(code, 0)
            exported = directory_path / "exported.json"
            self.assertEqual(
                case_baseline.main(
                    [
                        "export",
                        "--markdown",
                        str(markdown),
                        "--excel",
                        str(excel),
                        "--output",
                        str(exported),
                    ]
                ),
                0,
            )
            data = json.loads(exported.read_text(encoding="utf-8"))
            self.assertEqual([case["id"] for case in data["cases"]], ["TC-ZC-001"])
            self.assertEqual(data["cases"][0]["design_method"], "等价类划分")
            self.assertEqual(data["meta"]["coverage"], "覆盖注册主流程")
            pending = [
                entry for entry in data["traceability"] if entry["status"] == "待确认"
            ]
            self.assertEqual(pending[0]["question"], "超时是否重试？")

            data["traceability"] = [
                entry for entry in data["traceability"] if entry["status"] != "待确认"
            ]
            baseline = directory_path / "cleared.json"
            baseline.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
            cleared_md = directory_path / "cleared.md"
            cleared_xlsx = directory_path / "cleared.xlsx"
            self.assertEqual(
                render_cases_main(
                    [
                        "--baseline",
                        str(baseline),
                        "--markdown",
                        str(cleared_md),
                        "--excel",
                        str(cleared_xlsx),
                    ]
                ),
                0,
            )
            self.assertEqual(
                load_workbook(cleared_xlsx).sheetnames,
                ["测试用例", "生成说明", "需求追溯"],
            )
            self.assertNotIn(
                "## 待确认项", cleared_md.read_text(encoding="utf-8")
            )
            cleared_out = directory_path / "cleared_out.json"
            self.assertEqual(
                case_baseline.main(
                    [
                        "export",
                        "--markdown",
                        str(cleared_md),
                        "--excel",
                        str(cleared_xlsx),
                        "--output",
                        str(cleared_out),
                    ]
                ),
                0,
            )
            cleared = json.loads(cleared_out.read_text(encoding="utf-8"))
            self.assertFalse(
                any(entry["status"] == "待确认" for entry in cleared["traceability"])
            )

    def test_sync_manual_edit_preserves_gap_and_backfills_new_case(self):
        ir = valid_ir()
        first = ir["cases"][0]
        third = deepcopy(first)
        third.update(
            {
                "id": "TC-ZC-003",
                "title": "边界手机号注册成功",
                "design_method": "边界值分析",
            }
        )
        fifth = deepcopy(first)
        fifth.update(
            {
                "id": "TC-ZC-005",
                "title": "异常手机号注册失败",
                "polarity": "反向",
                "design_method": "错误推测法",
            }
        )
        ir["cases"] = [first, third, fifth]
        ir["traceability"][0]["case_ids"] = ["TC-ZC-001", "TC-ZC-003", "TC-ZC-005"]

        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            code, _, markdown, excel = self._render(directory_path, ir)
            self.assertEqual(code, 0)

            lines = markdown.read_text(encoding="utf-8").splitlines()
            lines = [
                line.replace(
                    "合法手机号注册成功",
                    "合法手机号提交成功",
                )
                for line in lines
            ]
            start, end = self._case_block(lines, "TC-ZC-003 ")
            del lines[start:end]

            start, end = self._case_block(lines, "TC-ZC-001 ")
            clone = list(lines[start:end])
            clone[0] = clone[0].replace(
                "TC-ZC-001 合法手机号提交成功",
                "新增无号场景",
            )
            clone = [
                line.replace("P0 · 功能测试 · 正向 · 等价类划分", "P2 · 功能测试 · 反向 · 等价类划分")
                for line in clone
            ]
            insert_at, _ = self._case_block(lines, "TC-ZC-005 ")
            lines[insert_at:insert_at] = clone
            markdown.write_text("\n".join(lines) + "\n", encoding="utf-8")

            self.assertEqual(
                self._sync(
                    markdown,
                    excel,
                    ("--assign-ids", "--id-prefix", "TC-ZC"),
                ),
                0,
            )
            content = markdown.read_text(encoding="utf-8")
            self.assertIn("### TC-ZC-006 新增无号场景", content)
            self.assertNotIn("TC-ZC-003", content)
            self.assertIn("> P2 · 功能测试 · 反向 · 等价类划分", content)
            self.assertEqual(validate(content), [])
            self.assertEqual(validate_excel_file(excel), [])
            sheet = load_workbook(excel)["测试用例"]
            self.assertEqual(
                [sheet.cell(row, 2).value for row in range(3, 6)],
                ["TC-ZC-001", "TC-ZC-006", "TC-ZC-005"],
            )
            self.assertEqual(
                [sheet.cell(row, 9).value for row in range(3, 6)],
                ["等价类划分", "等价类划分", "错误推测法"],
            )
            self.assertEqual(sheet["E3"].value, "合法手机号提交成功")

    def test_sync_write_failure_rolls_back_both_files(self):
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            code, _, markdown, excel = self._render(directory_path, valid_ir())
            self.assertEqual(code, 0)
            before_markdown = markdown.read_bytes()
            before_excel = excel.read_bytes()
            original_replace = validation_utils.replace_file_atomic
            calls = {"count": 0}

            def flaky_replace(source, target):
                calls["count"] += 1
                if calls["count"] == 2:
                    raise PermissionError(13, "locked", str(target))
                return original_replace(source, target)

            with mock.patch.object(
                validation_utils, "replace_file_atomic", side_effect=flaky_replace
            ):
                self.assertEqual(self._sync(markdown, excel), 1)

            self.assertEqual(markdown.read_bytes(), before_markdown)
            self.assertEqual(excel.read_bytes(), before_excel)
            self.assertEqual(
                sorted(path.name for path in directory_path.iterdir()),
                ["cases.md", "cases.xlsx", "ir.json"],
            )

    def test_bundle_detects_id_trace_and_pending_mismatch(self):
        mutations = (
            ("TC-ZC-001", "TC-ZC-099", "TC-ZC-099"),
            ("手机号必须为11位数字", "手机号必须为10位数字", "rule"),
            ("超时是否重试？", "超时是否重试或失败？", "question"),
        )
        for old, new, marker in mutations:
            with self.subTest(marker=marker):
                with tempfile.TemporaryDirectory() as directory:
                    directory_path = Path(directory)
                    code, _, markdown, excel = self._render(
                        directory_path, pending_ir()
                    )
                    self.assertEqual(code, 0)
                    markdown.write_text(
                        markdown.read_text(encoding="utf-8").replace(old, new),
                        encoding="utf-8",
                    )
                    errors = validate_bundle(
                        markdown_path=markdown, excel_path=excel
                    )
                self.assertTrue(errors)
                if marker == "TC-ZC-099":
                    self.assertTrue(
                        any(marker in error for error in errors), errors
                    )
                elif marker == "rule":
                    self.assertTrue(
                        any(
                            "TRACE-REG-001" in error and "rule" in error
                            for error in errors
                        ),
                        errors,
                    )
                else:
                    self.assertTrue(
                        any(
                            "TRACE-REG-Q01" in error and "question" in error
                            for error in errors
                        ),
                        errors,
                    )

    def test_markdown_only_render_without_openpyxl(self):
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            blocker = directory_path / "blocker"
            blocker.mkdir()
            (blocker / "sitecustomize.py").write_text(
                "import sys\n"
                "\n"
                "class _BlockOpenpyxl:\n"
                "    def find_spec(self, fullname, path=None, target=None):\n"
                "        if fullname == 'openpyxl' or fullname.startswith('openpyxl.'):\n"
                "            raise ImportError('openpyxl blocked for markdown-only test')\n"
                "        return None\n"
                "\n"
                "sys.meta_path.insert(0, _BlockOpenpyxl())\n",
                encoding="utf-8",
            )
            baseline = directory_path / "ir.json"
            markdown = directory_path / "cases.md"
            markdown_only = directory_path / "markdown-only.md"
            exported = directory_path / "exported.json"
            baseline.write_text(
                json.dumps(valid_ir(), ensure_ascii=False), encoding="utf-8"
            )
            env = {**subprocess_env(), "PYTHONPATH": str(blocker)}

            def run(*args: str) -> subprocess.CompletedProcess:
                return subprocess.run(
                    [sys.executable, *args],
                    cwd=directory_path,
                    env=env,
                    text=True,
                    encoding="utf-8",
                    capture_output=True,
                )

            blocked = run("-c", "import openpyxl")
            self.assertNotEqual(blocked.returncode, 0)
            self.assertIn("blocked", blocked.stderr)

            commands = (
                (
                    str(ROOT / "scripts" / "render_cases.py"),
                    "--baseline",
                    str(baseline),
                    "--markdown",
                    str(markdown),
                ),
                (
                    str(ROOT / "scripts" / "render_markdown_cases.py"),
                    "--baseline",
                    str(baseline),
                    "--output",
                    str(markdown_only),
                ),
                (str(ROOT / "scripts" / "validate_markdown_lists.py"), str(markdown)),
                (
                    str(ROOT / "scripts" / "validate_traceability_bundle.py"),
                    "--markdown",
                    str(markdown),
                ),
                (
                    str(ROOT / "scripts" / "case_baseline.py"),
                    "export",
                    "--markdown",
                    str(markdown),
                    "--output",
                    str(exported),
                ),
                (
                    str(ROOT / "scripts" / "sync_artifacts.py"),
                    "--from-markdown",
                    str(markdown),
                ),
            )
            for command in commands:
                with self.subTest(script=Path(command[0]).name):
                    result = run(*command)
                    self.assertEqual(
                        result.returncode,
                        0,
                        f"{Path(command[0]).name} 失败:\n{result.stdout}\n{result.stderr}",
                    )
            self.assertEqual(validate(markdown.read_text(encoding="utf-8")), [])
            self.assertTrue(exported.is_file())

    def test_bundle_reports_cross_format_field_diff(self):
        with tempfile.TemporaryDirectory() as directory:
            code, _, markdown, excel = self._render(Path(directory), valid_ir())
            self.assertEqual(code, 0)
            markdown.write_text(
                markdown.read_text(encoding="utf-8").replace(
                    "合法手机号", "非法手机号"
                ),
                encoding="utf-8",
            )
            errors = validate_bundle(markdown_path=markdown, excel_path=excel)
        self.assertTrue(any("title 不一致" in error for error in errors), errors)

    def test_bundle_blocks_module_and_metadata_differences(self):
        mutations = (
            ("module", lambda workbook: workbook["测试用例"].__setitem__("C3", "[其他模块] 合法手机号注册成功"), "module 不一致"),
            ("requirement_name", lambda workbook: workbook["生成说明"].__setitem__("B2", "其他需求"), "需求名称不一致"),
            ("release_date", lambda workbook: workbook["生成说明"].__setitem__("B3", "2026-11-25"), "上线日期不一致"),
        )
        for field, mutate, expected in mutations:
            with self.subTest(field=field), tempfile.TemporaryDirectory() as directory:
                _, _, markdown, excel = self._render(Path(directory), valid_ir())
                workbook = load_workbook(excel)
                try:
                    mutate(workbook)
                    workbook.save(excel)
                finally:
                    workbook.close()
                errors = validate_bundle(markdown_path=markdown, excel_path=excel)
                direct_differences = case_baseline.describe_ir_differences(
                    valid_ir(), parse_excel_to_ir(excel)[0], "Markdown", "Excel"
                )
            self.assertTrue(any(expected in error for error in errors), errors)
            self.assertTrue(any(expected in error for error in direct_differences), direct_differences)

    def test_bundled_assets_pass_cross_format_validation(self):
        assets = ROOT / "assets"
        errors = validate_bundle(
            markdown_path=assets / "md-test-case-template.md",
            excel_path=assets / "excel-test-case-template.xlsx",
            baseline_path=assets / "example-cases-baseline.json",
            xmind_path=assets / "xmind-test-case-template.xmind",
        )
        self.assertEqual(errors, [])

    def test_bundle_coverage_only_skips_layout(self):
        with tempfile.TemporaryDirectory() as directory:
            code, _, markdown, excel = self._render(Path(directory), valid_ir())
            self.assertEqual(code, 0)
            workbook = load_workbook(excel)
            try:
                workbook["测试用例"].freeze_panes = None
                workbook.save(excel)
            finally:
                workbook.close()
            self.assertTrue(validate_bundle(markdown_path=markdown, excel_path=excel))
            coverage = validate_bundle(
                markdown_path=markdown, excel_path=excel, coverage_only=True
            )
        self.assertEqual(coverage, [])

    def test_bundle_coverage_only_skips_baseline_validation_after_parse_error(self):
        markdown_ir = valid_ir()
        excel_ir = valid_ir()
        with (
            mock.patch(
                "validate_traceability_bundle.parse_markdown_to_ir",
                return_value=(markdown_ir, ["markdown parse error"], []),
            ),
            mock.patch(
                "validate_traceability_bundle.parse_excel_to_ir",
                return_value=(excel_ir, [], []),
            ),
            mock.patch(
                "validate_traceability_bundle.validate_baseline",
                wraps=validate_baseline,
            ) as validate_mock,
        ):
            errors = validate_bundle(
                markdown_path=Path("cases.md"),
                excel_path=Path("cases.xlsx"),
                coverage_only=True,
            )
        self.assertIn("markdown parse error", errors)
        self.assertEqual(validate_mock.call_count, 1)

    def test_bundle_coverage_only_runs_semantic_validation_after_clean_parse(self):
        ir = valid_ir()
        ir["cases"][0]["traceability_refs"] = ["TRACE-MISSING"]
        with (
            mock.patch(
                "validate_traceability_bundle.parse_markdown_to_ir",
                return_value=(ir, [], []),
            ),
            mock.patch(
                "validate_traceability_bundle.parse_excel_to_ir",
                return_value=(ir, [], []),
            ),
        ):
            errors = validate_bundle(
                markdown_path=Path("cases.md"),
                excel_path=Path("cases.xlsx"),
                coverage_only=True,
            )
        self.assertTrue(any("不存在的追溯 ID" in error for error in errors), errors)

    def test_bundle_coverage_only_rejects_semantic_errors_in_both_sources(self):
        cases = []

        missing_case = valid_ir()
        missing_case["traceability"][0]["case_ids"] = ["TC-WRONG-999"]
        cases.append(("不存在的用例 ID", missing_case, "TC-WRONG-999"))

        pending_reference = valid_ir()
        pending_reference["traceability"].append(
            {
                "id": "TRACE-REG-Q01",
                "source": "注册需求.md",
                "location": "1.2 超时",
                "status": "待确认",
                "issue": "超时行为未定义",
                "assumption": "暂按失败处理",
                "question": "超时是否重试？",
            }
        )
        pending_reference["cases"][0]["traceability_refs"] = ["TRACE-REG-Q01"]
        cases.append(("引用待确认条目", pending_reference, "不得引用待确认条目"))

        placeholder = valid_ir()
        placeholder["cases"][0]["steps"] = ["[待确认]"]
        cases.append(("残留待确认标记", placeholder, "不得保留 [待确认] 标记"))

        duplicate_case_id = valid_ir_two_cases()
        duplicate_case_id["cases"][1]["id"] = duplicate_case_id["cases"][0]["id"]
        duplicate_case_id["traceability"][0]["case_ids"] = ["TC-ZC-001"]
        cases.append(("重复用例 ID", duplicate_case_id, "用例 ID 重复"))

        for label, ir, expected in cases:
            with self.subTest(error=label):
                with (
                    mock.patch(
                        "validate_traceability_bundle.parse_markdown_to_ir",
                        return_value=(deepcopy(ir), [], []),
                    ),
                    mock.patch(
                        "validate_traceability_bundle.parse_excel_to_ir",
                        return_value=(deepcopy(ir), [], []),
                    ),
                ):
                    errors = validate_bundle(
                        markdown_path=Path("cases.md"),
                        excel_path=Path("cases.xlsx"),
                        coverage_only=True,
                    )
                self.assertTrue(any(expected in error for error in errors), errors)


    def test_bundle_requires_a_file(self):
        self.assertEqual(validate_bundle(), ["必须提供 Markdown、Excel 或 XMind 至少一个文件。"])


class CaseBaselineTests(unittest.TestCase):
    def test_validate_accepts_minimal_ir(self):
        ir = valid_ir()
        self.assertEqual(validate_baseline(ir), [])

    def test_module_and_rendered_prefix_in_title_are_rejected(self):
        ir = valid_ir()
        ir["cases"][0]["module"] = "模块]名称"
        errors = validate_baseline(ir)
        self.assertTrue(any("module 不得包含“]”" in error for error in errors), errors)

        for title in ("[注册模块]", "[注册模块] 标题", "[注册模块]_标题", "[注册模块]　标题"):
            with self.subTest(title=title):
                ir = valid_ir()
                ir["cases"][0]["title"] = title
                errors = validate_baseline(ir)
                self.assertTrue(any("title 不得包含模块前缀“[注册模块]”" in error for error in errors), errors)

    def test_validate_rejects_any_leading_bracket_title(self):
        ir = valid_ir()
        ir["cases"][0]["title"] = "[旧模块] 合法手机号注册成功"
        errors = validate_baseline(ir)
        self.assertTrue(
            any("不得以方括号标记“[旧模块]”开头" in error for error in errors),
            errors,
        )

    def test_validate_rejects_malformed_case_ids(self):
        for case_id in ("TC-001", "case1", "TC-A-001", "TC-ZC-01"):
            with self.subTest(case_id=case_id):
                ir = valid_ir()
                ir["cases"][0]["id"] = case_id
                ir["traceability"][0]["case_ids"] = [case_id]
                errors = validate_baseline(ir)
                self.assertTrue(
                    any("不符合格式" in error for error in errors), errors
                )

    def test_title_id_detection_is_case_insensitive_and_multi_hyphen(self):
        for title, expected in (
            ("小写 tc-zc-001 混入标题", "tc-zc-001"),
            ("多连字符 TC-A-B-C-12 混入标题", "TC-A-B-C-12"),
        ):
            with self.subTest(title=title):
                ir = valid_ir()
                ir["cases"][0]["title"] = title
                errors = validate_baseline(ir)
                self.assertTrue(
                    any(
                        f"不得包含用例 ID '{expected}'" in error for error in errors
                    ),
                    errors,
                )

    def test_title_id_detection_excludes_partial_matches(self):
        pattern = case_baseline.CASE_ID_IN_TITLE_PATTERN
        self.assertIsNotNone(pattern.search("前缀 TC-ZC-001 后缀"))
        for title in ("xTC-ZC-001 注册成功", "TC-ZC-001a 注册成功"):
            with self.subTest(title=title):
                self.assertIsNone(pattern.search(title))

    def test_validate_case_id_rejects_non_ascii_and_trailing_whitespace(self):
        self.assertIsNone(case_baseline.validate_case_id("TC-ZC-001"))
        for case_id in (
            "TC-ZC-١٢٣",
            "TC-ZC-001\n",
            "TC-ZC-001 ",
            "\nTC-ZC-001",
        ):
            with self.subTest(case_id=case_id):
                self.assertIsNotNone(case_baseline.validate_case_id(case_id), case_id)

    def test_validate_rejects_meta_violations(self):
        for mutate, expected in (
            (lambda ir: ir["meta"].update(case_count=1), "case_count"),
            (lambda ir: ir["meta"].update(requirement_name=" "), "requirement_name"),
            (lambda ir: ir["meta"].update(release_date="2026-02-30"), "release_date"),
            (lambda ir: ir["meta"].update(sheet_name="需求追溯"), "保留名"),
        ):
            with self.subTest(expected=expected):
                ir = valid_ir()
                mutate(ir)
                self.assertTrue(
                    any(expected in error for error in validate_baseline(ir)),
                    validate_baseline(ir),
                )

    def test_validate_rejects_title_pollution_and_duplicates(self):
        for title, expected in (
            ("正向-提交注册", "不得以"),
            ("提交注册-P1", "不得以"),
        ):
            with self.subTest(title=title):
                ir = valid_ir()
                ir["cases"][0]["title"] = title
                self.assertTrue(
                    any(expected in error for error in validate_baseline(ir)),
                    validate_baseline(ir),
                )

        ir = valid_ir()
        duplicate = deepcopy(ir["cases"][0])
        duplicate["title"] = "另一个标题"
        ir["cases"].append(duplicate)
        ir["traceability"][0]["case_ids"] = ["TC-ZC-001"]
        self.assertTrue(any("用例 ID 重复" in error for error in validate_baseline(ir)))

    def test_validate_requires_valid_design_method(self):
        ir = valid_ir()
        ir["cases"][0]["design_method"] = ""
        self.assertTrue(
            any("design_method" in error for error in validate_baseline(ir))
        )

        ir = valid_ir()
        ir["cases"][0]["design_method"] = "判定表"
        self.assertTrue(
            any("design_method" in error for error in validate_baseline(ir))
        )

    def test_validate_rejects_pending_reference_and_broken_links(self):
        ir = valid_ir()
        ir["traceability"].append(
            {
                "id": "TRACE-REG-Q01",
                "source": "注册需求.md",
                "location": "1.2 超时",
                "status": "待确认",
                "issue": "超时行为未定义",
                "assumption": "暂按失败处理",
                "question": "超时是否重试？",
            }
        )
        ir["cases"][0]["traceability_refs"] = ["TRACE-REG-Q01"]
        errors = validate_baseline(ir)
        self.assertTrue(any("不得引用待确认条目" in error for error in errors), errors)

        ir = valid_ir()
        ir["traceability"][0]["case_ids"] = ["TC-ZC-999"]
        self.assertTrue(any("不一致" in error for error in validate_baseline(ir)))

    def test_assign_ids_preserves_gaps_and_uses_max_plus_one(self):
        cases = [{"id": "TC-ZC-001"}, {"id": "TC-ZC-003"}, {"id": "TC-NEW"}]
        assigned = assign_missing_ids(cases)
        self.assertEqual(assigned, ["TC-ZC-004"])
        self.assertNotIn("TC-ZC-002", [case["id"] for case in cases])

    def test_assign_ids_infers_prefix_and_keeps_ids_unique(self):
        cases = [
            {"id": "TC-AA-001"},
            {"id": "TC-AA-002"},
            {"id": "TC-BB-001"},
            {"id": "TC-NEW"},
            {"id": "NEW"},
        ]
        assigned = assign_missing_ids(cases)
        self.assertEqual(assigned, ["TC-AA-003", "TC-AA-004"])
        self.assertEqual(len({case["id"] for case in cases}), len(cases))

    def test_renumber_multi_prefix_syncs_links(self):
        cases = [
            {"id": "TC-AA-010", "module": "M", "type": "功能测试", "group": ""},
            {"id": "TC-BB-020", "module": "M", "type": "功能测试", "group": ""},
        ]
        traceability = [
            {
                "id": "TRACE-1",
                "status": "已覆盖",
                "case_ids": ["TC-AA-010", "TC-BB-020"],
            }
        ]
        mapping = renumber_cases(cases, traceability)
        self.assertEqual([case["id"] for case in cases], ["TC-AA-001", "TC-BB-001"])
        self.assertEqual(mapping["TC-BB-020"], "TC-BB-001")
        self.assertEqual(traceability[0]["case_ids"], ["TC-AA-001", "TC-BB-001"])

    def test_assign_ids_rejects_malformed_id_prefix(self):
        cases = [{"id": "TC-NEW"}]
        with self.assertRaises(ValueError) as raised:
            assign_missing_ids(cases, "BAD")
        self.assertIn("id-prefix", str(raised.exception))
        self.assertEqual(cases[0]["id"], "TC-NEW")

    def test_renumber_rejects_non_standard_case_ids(self):
        cases = [{"id": "CUSTOM", "module": "M", "type": "功能测试", "group": ""}]
        with self.assertRaises(ValueError) as raised:
            renumber_cases(cases, [], id_prefix="TC-ZC")
        self.assertIn("不符合格式", str(raised.exception))
        self.assertEqual(cases[0]["id"], "CUSTOM")

        for malformed in ("TC-001", "TC-A-001", "TC-ZC-001\n"):
            with self.subTest(malformed=malformed):
                cases = [
                    {"id": malformed, "module": "M", "type": "功能测试", "group": ""}
                ]
                with self.assertRaises(ValueError):
                    renumber_cases(cases, [])
                self.assertEqual(cases[0]["id"], malformed)

    def test_renumber_continuous_for_single_prefix_and_buckets_for_multi(self):
        cases = [{"id": "TC-ZC-005"}, {"id": "TC-ZC-009"}]
        traceability = [{"id": "TRACE-1", "case_ids": ["TC-ZC-005", "TC-ZC-009"]}]
        mapping = renumber_cases(cases, traceability)
        self.assertEqual([case["id"] for case in cases], ["TC-ZC-001", "TC-ZC-002"])
        self.assertEqual(traceability[0]["case_ids"], ["TC-ZC-001", "TC-ZC-002"])
        self.assertEqual(mapping["TC-ZC-009"], "TC-ZC-002")

        cases = [
            {"id": "TC-AA-005", "module": "M", "type": "功能测试", "group": ""},
            {"id": "TC-BB-009", "module": "M", "type": "功能测试", "group": ""},
            {"id": "TC-AA-010", "module": "M", "type": "功能测试", "group": ""},
        ]
        renumber_cases(cases, [])
        self.assertEqual(
            [case["id"] for case in cases], ["TC-AA-001", "TC-BB-001", "TC-AA-002"]
        )

        cases = [{"id": "TC-AA-005", "module": "M", "type": "功能测试", "group": ""}]
        renumber_cases(cases, [], id_prefix="TC-ZZ")
        self.assertEqual(cases[0]["id"], "TC-ZZ-001")

    def test_canonical_tree_order_groups_by_first_appearance(self):
        cases = [
            {"id": "1", "module": "B", "type": "功能测试", "group": ""},
            {"id": "2", "module": "A", "type": "功能测试", "group": ""},
            {"id": "3", "module": "B", "type": "功能测试", "group": ""},
        ]
        self.assertEqual([case["id"] for case in canonical_tree_order(cases)], ["1", "3", "2"])

    def test_canonical_tree_order_nests_groups_like_the_rendered_tree(self):
        cases = [
            {"id": "C1", "module": "M1", "type": "功能测试", "group": "G1"},
            {"id": "C2", "module": "M2", "type": "功能测试", "group": "G1"},
            {"id": "C3", "module": "M1", "type": "功能测试", "group": "G2"},
        ]
        self.assertEqual(
            [case["id"] for case in canonical_tree_order(cases)], ["C1", "C3", "C2"]
        )

    def test_markdown_and_excel_render_the_same_case_order(self):
        ir = valid_ir()
        template = ir["cases"][0]
        ir["cases"] = []
        for index, (module, group) in enumerate(
            (("M1", "G1"), ("M2", "G1"), ("M1", "G2")), start=1
        ):
            case = deepcopy(template)
            case.update(
                id=f"TC-ZC-00{index}",
                module=module,
                group=group,
                title=f"用例{index}",
            )
            ir["cases"].append(case)
        ir["traceability"][0]["case_ids"] = ["TC-ZC-001", "TC-ZC-003", "TC-ZC-002"]

        text = render_markdown(normalize_baseline(ir))
        markdown_order = []
        for line in text.splitlines():
            match = re.match(r"^###{1,2}\s+(TC-ZC-\d+)\s+", line.strip())
            if match:
                markdown_order.append(match.group(1))
        sheet = build_workbook_from_ir(ir)["测试用例"]
        excel_order = [
            sheet.cell(row=row, column=2).value for row in range(3, 6)
        ]
        self.assertEqual(markdown_order, ["TC-ZC-001", "TC-ZC-003", "TC-ZC-002"])
        self.assertEqual(excel_order, markdown_order)

    def test_renumber_keeps_case_ids_in_case_order(self):
        cases = [
            {"id": "TC-AA-001", "module": "B", "type": "功能测试", "group": ""},
            {"id": "TC-AA-002", "module": "A", "type": "功能测试", "group": ""},
            {"id": "TC-AA-003", "module": "B", "type": "功能测试", "group": ""},
        ]
        entries = [
            {
                "id": "TRACE-1",
                "source": "需求.md",
                "location": "1.1",
                "rule": "规则",
                "status": "已覆盖",
                "case_ids": ["TC-AA-001", "TC-AA-002", "TC-AA-003"],
            }
        ]
        renumber_cases(cases, entries)
        self.assertEqual(entries[0]["case_ids"], [case["id"] for case in cases])

    def test_merge_with_excel_only_and_unreadable_source(self):
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            excel = directory_path / "cases.xlsx"
            save_workbook_atomic(build_workbook_from_ir(valid_ir()), excel)

            merged, errors, _ = merge_artifacts_to_ir(excel_path=excel)
            self.assertEqual(errors, [])
            self.assertEqual(merged["cases"][0]["id"], "TC-ZC-001")

            merged, errors, _ = merge_artifacts_to_ir(
                md_path=directory_path / "missing.md", excel_path=excel
            )
            self.assertEqual(merged, {})
            self.assertTrue(any("无法读取 Markdown" in error for error in errors), errors)

    def test_merge_markdown_and_excel_preserves_unified_fields_without_warnings(self):
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            markdown = directory_path / "cases.md"
            excel = directory_path / "cases.xlsx"
            ir = normalize_baseline(valid_ir())
            markdown.write_text(render_markdown(ir), encoding="utf-8")
            save_workbook_atomic(build_workbook_from_ir(valid_ir()), excel)

            merged, errors, warnings = merge_artifacts_to_ir(
                md_path=markdown, excel_path=excel
            )
        self.assertEqual(errors, [])
        self.assertEqual(warnings, [])
        expected = ir["cases"][0]
        actual = merged["cases"][0]
        self.assertEqual(actual["design_method"], expected["design_method"])
        self.assertEqual(actual["polarity"], expected["polarity"])

    def test_markdown_round_trip_preserves_core_fields(self):
        ir = normalize_baseline(valid_ir())
        text = render_markdown(ir)
        self.assertIn("> P0 · 功能测试 · 正向 · 等价类划分 · 追溯: TRACE-REG-001", text)
        self.assertNotIn("## 待确认项", text)
        self.assertLess(text.index("**前置操作**"), text.index("**测试数据**"))
        self.assertLess(text.index("**测试数据**"), text.index("**测试步骤**"))
        self.assertLess(text.index("**测试步骤**"), text.index("**预期结果**"))
        self.assertLess(text.index("**预期结果**"), text.index("**后置操作**"))

        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "cases.md"
            path.write_text(text, encoding="utf-8")
            parsed, errors, _ = parse_markdown_to_ir(path)
        self.assertEqual(errors, [])
        self.assertEqual(parsed["meta"]["coverage"], ir["meta"]["coverage"])
        self.assertEqual(parsed["meta"]["notes"], ir["meta"]["notes"])
        original = ir["cases"][0]
        restored = parsed["cases"][0]
        for field in (
            "id",
            "module",
            "type",
            "polarity",
            "title",
            "design_method",
            "priority",
            "pre_operations",
            "test_data",
            "steps",
            "expected_results",
            "post_operations",
            "traceability_refs",
        ):
            self.assertEqual(original[field], restored[field], field)
        self.assertEqual(parsed["traceability"][0]["case_ids"], ["TC-ZC-001"])

    def test_markdown_render_includes_pending_section(self):
        ir = valid_ir()
        ir["traceability"].append(
            {
                "id": "TRACE-REG-Q01",
                "source": "注册需求.md",
                "location": "1.2 超时",
                "status": "待确认",
                "issue": "超时行为未定义",
                "assumption": "暂按失败处理",
                "question": "超时是否重试？",
            }
        )
        text = render_markdown(normalize_baseline(ir))
        self.assertIn("## 待确认项", text)
        self.assertLess(text.index("## 待确认项"), text.index("## 用例目录"))
        self.assertIn("超时是否重试？", text)

    def test_markdown_parser_merges_continuation_and_warns(self):
        text = (
            "# 测试用例 - 2026-11-24 - [注册]\n\n"
            "> 共 1 条用例（1 个模块） ｜ P0 1 ｜ 正向 1\n\n"
            "## 用例目录\n\n"
            "| 用例 ID | 模块 | 用例标题 | 优先级 | 用例类型 | 用例性质 |\n"
            "| :--- | :--- | :--- | :--- | :--- | :--- |\n"
            "| TC-ZC-001 | 注册模块 | 成功 | P0 | 功能测试 | 正向 |\n\n"
            "## 注册模块\n\n"
            "### TC-ZC-001 成功\n\n"
            "> P0 · 功能测试 · 正向 · 等价类划分 · 追溯: TRACE-1\n\n"
            "**前置操作**\n\n"
            "- 用户未注册。\n\n"
            "**测试步骤**\n\n"
            "- 提交注册。\n"
            "  由脚本自动提交。\n\n"
            "**预期结果**\n\n"
            "- 注册成功。\n\n"
            "## 需求追溯\n\n"
            "| 追溯 ID | 来源 | 定位 | 规则 | 关联用例 |\n"
            "| :--- | :--- | :--- | :--- | :--- |\n"
            "| TRACE-1 | 需求.md | 1.1 | 规则 | TC-ZC-001 |\n"
        )
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "cases.md"
            path.write_text(text, encoding="utf-8")
            parsed, errors, warnings = parse_markdown_to_ir(path)
        self.assertEqual(errors, [])
        self.assertEqual(
            parsed["cases"][0]["steps"], ["提交注册。；由脚本自动提交。"]
        )
        self.assertTrue(any("合并" in warning for warning in warnings), warnings)

    def test_markdown_parser_rejects_unsupported_fields_and_pollution(self):
        base = render_markdown(normalize_baseline(valid_ir()))
        cases = (
            (base.replace("**测试数据**", "**备注**"), "不支持字段"),
            (base.replace("## 需求追溯", "## 其他小节"), "缺少唯一"),
            (base.replace("### TC-ZC-001 合法手机号", "### TC-ZC-001 TC-ZC-099-合法手机号"), "不得包含用例 ID"),
            (base.replace("### TC-ZC-001 合法手机号", "### 合法手机号"), "缺少用例 ID"),
        )
        for text, expected in cases:
            with self.subTest(expected=expected):
                with tempfile.TemporaryDirectory() as directory:
                    path = Path(directory) / "cases.md"
                    path.write_text(text, encoding="utf-8")
                    _, errors, _ = parse_markdown_to_ir(path)
                self.assertTrue(any(expected in error for error in errors), errors)

    def test_excel_round_trip(self):
        workbook = build_workbook_from_ir(valid_ir())
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "cases.xlsx"
            save_workbook_atomic(workbook, path)
            parsed, errors, _ = parse_excel_to_ir(path)
        self.assertEqual(errors, [])
        case = parsed["cases"][0]
        self.assertEqual(case["id"], "TC-ZC-001")
        self.assertEqual(case["module"], "注册模块")
        self.assertEqual(case["group"], "")
        self.assertEqual(case["title"], "合法手机号注册成功")
        self.assertEqual(case["polarity"], "正向")
        self.assertEqual(case["design_method"], "等价类划分")
        self.assertEqual(case["steps"], ["提交合法手机号。"])
        self.assertEqual(case["traceability_refs"], ["TRACE-REG-001"])

    def test_excel_titles_with_bracket_tags_and_hyphens_round_trip_without_loss(self):
        ir = valid_ir()
        templates = (
            ("TC-ZC-001", "查询列表 [GET]"),
            ("TC-ZC-002", "场景1 [登录]"),
            ("TC-ZC-003", "手机号-边界-场景"),
        )
        cases = []
        for case_id, title in templates:
            case = deepcopy(ir["cases"][0])
            case.update({"id": case_id, "title": title})
            cases.append(case)
        ir["cases"] = cases
        ir["traceability"][0]["case_ids"] = [case_id for case_id, _ in templates]

        workbook = build_workbook_from_ir(ir)
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "cases.xlsx"
            save_workbook_atomic(workbook, path)
            sheet = load_workbook(path)["测试用例"]
            rendered_modules = [sheet.cell(row, 3).value for row in range(3, 6)]
            rendered_titles = [sheet.cell(row, 5).value for row in range(3, 6)]
            parsed, errors, _ = parse_excel_to_ir(path)

        self.assertEqual(rendered_modules, ["注册模块"] * 3)
        self.assertEqual(
            rendered_titles,
            ["查询列表 [GET]", "场景1 [登录]", "手机号-边界-场景"],
        )
        self.assertEqual(errors, [])
        self.assertEqual([case["module"] for case in parsed["cases"]], ["注册模块"] * 3)
        self.assertEqual([case["title"] for case in parsed["cases"]], [title for _, title in templates])

    def test_excel_title_format_errors_do_not_cascade_to_empty_module(self):
        def errors_for_title(title):
            with tempfile.TemporaryDirectory() as directory:
                path = Path(directory) / "cases.xlsx"
                save_workbook_atomic(build_workbook_from_ir(valid_ir()), path)
                workbook = load_workbook(path)
                workbook["测试用例"]["E3"] = title
                workbook.save(path)
                errors = validate_excel_file(path)
            return errors

        empty_errors = errors_for_title(None)
        self.assertEqual(len(empty_errors), 1, empty_errors)
        self.assertTrue(any("title 不能为空" in error for error in empty_errors), empty_errors)
        self.assertFalse(any("module 不能为空" in error for error in empty_errors), empty_errors)

        for title, expected in (
            ("[模块] 标题", "方括号"),
            ("正向-提交注册", "不得以"),
            ("提交注册-P1", "不得以"),
        ):
            with self.subTest(title=title):
                errors = errors_for_title(title)
                self.assertTrue(
                    any(expected in error for error in errors),
                    errors,
                )
                self.assertFalse(any("module 不能为空" in error for error in errors), errors)

    def test_excel_test_type_module_and_case_ids_in_titles_are_rejected(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "cases.xlsx"
            save_workbook_atomic(build_workbook_from_ir(valid_ir()), path)
            workbook = load_workbook(path)
            workbook["测试用例"]["C3"] = "功能测试"
            workbook.save(path)
            errors = validate_excel_file(path)
        self.assertTrue(any("不能使用用例类型名" in error for error in errors), errors)

        ir = valid_ir()
        ir["cases"][0]["title"] = "执行 TC-ZC-001 后注册成功"
        self.assertTrue(
            any("不得包含用例 ID" in error for error in validate_baseline(ir)),
            validate_baseline(ir),
        )
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "cases.xlsx"
            save_workbook_atomic(build_workbook_from_ir(valid_ir()), path)
            workbook = load_workbook(path)
            workbook["测试用例"]["E3"] = "执行 TC-ZC-001 后注册成功"
            workbook.save(path)
            errors = validate_excel_file(path)
        self.assertTrue(any("不得包含用例 ID" in error for error in errors), errors)

    def test_traceability_and_pending_sheet_titles_are_validated(self):
        for sheet_name, title, expected in (
            ("需求追溯", "错误标题", "需求追溯表"),
            ("待确认项", "错误标题", "待确认项清单"),
        ):
            with self.subTest(sheet=sheet_name):
                ir = pending_ir()
                workbook = build_workbook_from_ir(ir)
                with tempfile.TemporaryDirectory() as directory:
                    path = Path(directory) / "cases.xlsx"
                    save_workbook_atomic(workbook, path)
                    edited = load_workbook(path)
                    edited[sheet_name]["A1"] = title
                    edited.save(path)
                    errors = validate_excel_file(path)
                self.assertTrue(any(expected in error for error in errors), errors)

    def test_validate_reads_raw_fields_before_normalizing(self):
        ir = valid_ir()
        ir["meta"]["case_count"] = 99
        self.assertTrue(any("case_count" in error for error in validate_baseline(ir)))

        ir = valid_ir()
        ir["cases"][0]["traceability_refs"] = ["TRACE-REG-001", "TRACE-REG-001"]
        self.assertTrue(any("重复项" in error for error in validate_baseline(ir)))

        ir = valid_ir()
        ir["meta"]["notes"] = "[待确认] 备注"
        self.assertTrue(
            any("meta 不得保留" in error for error in validate_baseline(ir))
        )

        ir = valid_ir()
        ir["cases"][0]["requirement_id"] = "REQ-1"
        ir["cases"][0]["notes"] = "旧备注"
        errors = validate_baseline(ir)
        self.assertTrue(any("requirement_id" in error for error in errors), errors)
        self.assertTrue(any("notes" in error for error in errors), errors)

    def test_draft_validation_skips_unassigned_links(self):
        ir = valid_ir()
        ir["traceability"][0]["status"] = "待覆盖"
        ir["traceability"][0]["case_ids"] = []
        self.assertEqual(
            validate_baseline(ir, require_finalized_traceability=False), []
        )
        self.assertTrue(validate_baseline(ir))

        ir["cases"][0]["id"] = "TC-NEW"
        self.assertEqual(
            validate_baseline(
                ir, require_finalized_traceability=False, allow_unassigned_ids=True
            ),
            [],
        )

    def test_markdown_parser_reports_exact_line_and_merges_sub_items(self):
        text = (
            "# 测试用例 - 2026-11-24 - [注册]\n\n"
            "> 共 1 条用例（1 个模块） ｜ P0 1 ｜ 正向 1\n\n"
            "## 用例目录\n\n"
            "| 用例 ID | 模块 | 用例标题 | 优先级 | 用例类型 | 用例性质 |\n"
            "| :--- | :--- | :--- | :--- | :--- | :--- |\n"
            "| TC-ZC-001 | 注册模块 | 成功 | P0 | 功能测试 | 正向 |\n\n"
            "## 注册模块\n\n"
            "### TC-ZC-001 成功\n\n"
            "> P0 · 功能测试 · 正向 · 等价类划分 · 追溯: TRACE-1\n\n"
            "**前置操作**\n\n"
            "- 用户未注册。\n\n"
            "**测试步骤**\n\n"
            "- 提交注册。\n"
            "  - 补充子项说明。\n\n"
            "**预期结果**\n\n"
            "- 注册成功。\n\n"
            "## 需求追溯\n\n"
            "| 追溯 ID | 来源 | 定位 | 规则 | 关联用例 |\n"
            "| :--- | :--- | :--- | :--- | :--- |\n"
            "| TRACE-1 | 需求.md | 1.1 | 规则 | TC-ZC-001 |\n"
        )
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "cases.md"
            path.write_text(text, encoding="utf-8")
            parsed, errors, warnings = parse_markdown_to_ir(path)
        self.assertEqual(errors, [])
        self.assertEqual(parsed["cases"][0]["steps"], ["提交注册。；补充子项说明。"])
        self.assertTrue(any("第 24 行" in warning for warning in warnings), warnings)

    def test_duplicate_field_does_not_pollute_previous_field(self):
        base = render_markdown(normalize_baseline(valid_ir()))
        marker = "**预期结果**"
        text = base.replace(
            marker, "**测试步骤**\n\n- 被吞掉的步骤。\n\n" + marker, 1
        )
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "cases.md"
            path.write_text(text, encoding="utf-8")
            parsed, errors, _ = parse_markdown_to_ir(path)
        self.assertTrue(any("重复出现" in error for error in errors), errors)
        self.assertEqual(parsed["cases"][0]["steps"], ["提交合法手机号。"])

    def test_traceability_section_strictness(self):
        base = render_markdown(normalize_baseline(valid_ir()))
        pending_header = (
            "| 追溯 ID | 来源 | 定位 | 未明确项 | 当前测试假设 | 确认问题 |\n"
        )
        before_catalog, after_catalog = base.split("## 用例目录", 1)
        empty_separator = (
            before_catalog
            + "## 待确认项\n\n"
            + pending_header
            + "| | | | | | |\n\n## 用例目录"
            + after_catalog
        )
        empty_table = (
            before_catalog
            + "## 待确认项\n\n"
            + pending_header
            + "| :--- | :--- | :--- | :--- | :--- | :--- |\n\n## 用例目录"
            + after_catalog
        )
        blank_data_row = (
            before_catalog
            + "## 待确认项\n\n"
            + pending_header
            + "| :--- | :--- | :--- | :--- | :--- | :--- |\n"
            + "|   |   |   |   |   |   |\n\n## 用例目录"
            + after_catalog
        )
        sub_heading_in_trace = base + "\n### 其他小节\n\n| a | b |\n| - | - |\n"
        for doc, expected in (
            (empty_separator, "缺少标准分隔行"),
            (empty_table, "表格不得为空"),
            (blank_data_row, "表格不得为空"),
            (sub_heading_in_trace, "不得包含子标题"),
        ):
            with self.subTest(expected=expected):
                with tempfile.TemporaryDirectory() as directory:
                    path = Path(directory) / "cases.md"
                    path.write_text(doc, encoding="utf-8")
                    _, errors, _ = parse_markdown_to_ir(path)
                self.assertTrue(
                    any(expected in error for error in errors), errors
                )

    def test_traceability_section_requires_its_tables(self):
        base = render_markdown(normalize_baseline(valid_ir()))
        before_catalog, after_catalog = base.split("## 用例目录", 1)
        cases = (
            (base.split("## 需求追溯")[0] + "## 需求追溯\n", "缺少表格"),
            (before_catalog + "## 待确认项\n\n## 用例目录" + after_catalog, "缺少表格"),
            (base + "\n### 待确认项\n", "不得包含子标题"),
        )
        for text, expected in cases:
            with self.subTest(expected=expected):
                with tempfile.TemporaryDirectory() as directory:
                    path = Path(directory) / "cases.md"
                    path.write_text(text, encoding="utf-8")
                    _, errors, _ = parse_markdown_to_ir(path)
                self.assertTrue(any(expected in error for error in errors), errors)

    def test_render_cli_validates_the_raw_ir(self):
        import render_markdown_cases

        ir = valid_ir()
        ir["meta"]["case_count"] = 99
        with tempfile.TemporaryDirectory() as directory:
            baseline = Path(directory) / "ir.json"
            baseline.write_text(json.dumps(ir, ensure_ascii=False), encoding="utf-8")
            code = render_markdown_cases.main(
                ["--baseline", str(baseline), "--output", str(Path(directory) / "c.md")]
            )
        self.assertEqual(code, 1)

    def test_clis_report_locked_files_instead_of_raising(self):
        import case_baseline
        import render_excel_cases
        import render_markdown_cases

        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            baseline = directory_path / "ir.json"
            baseline.write_text(
                json.dumps(valid_ir(), ensure_ascii=False), encoding="utf-8"
            )
            locked = FileLockedError("文件被占用，无法写入。")

            with mock.patch.object(
                render_markdown_cases, "write_text_atomic", side_effect=locked
            ):
                self.assertEqual(
                    render_markdown_cases.main(
                        [
                            "--baseline",
                            str(baseline),
                            "--output",
                            str(directory_path / "cases.md"),
                        ]
                    ),
                    1,
                )

            with mock.patch.object(
                case_baseline, "write_text_atomic", side_effect=locked
            ):
                self.assertEqual(
                    case_baseline.main(["assign-ids", "--baseline", str(baseline)]), 1
                )

            argv = [
                "render_excel_cases.py",
                "--baseline",
                str(baseline),
                "--output",
                str(directory_path / "cases.xlsx"),
            ]
            with mock.patch.object(
                render_excel_cases, "save_workbook_atomic", side_effect=locked
            ):
                self.assertEqual(render_excel_cases.main(argv[1:]), 1)

    def test_merge_artifacts_requires_input_and_valid_primary(self):
        merged, errors, warnings = merge_artifacts_to_ir()
        self.assertEqual(merged, {})
        self.assertEqual(
            errors, ["必须提供 Markdown、Excel 或 XMind 至少一个输入文件。"]
        )
        self.assertEqual(warnings, [])

        merged, errors, _warnings = merge_artifacts_to_ir(
            md_path=Path("dummy.md"), primary="docx"
        )
        self.assertEqual(merged, {})
        self.assertEqual(errors, ["primary 只能为 markdown、excel 或 xmind。"])


def bracketed_ir() -> dict:
    """Same module, titles carrying different bracket tags outside the leading position."""
    ir = valid_ir()
    base = ir["cases"][0]
    cases = []
    for index, title in enumerate(("场景1 [登录]", "场景2 [风控]", "场景3 [登录]"), start=1):
        case = deepcopy(base)
        case.update(
            {"id": f"TC-CS-{index:03d}", "module": "用户中心", "group": "", "title": title}
        )
        case["traceability_refs"] = ["TRACE-1"]
        cases.append(case)
    ir["cases"] = cases
    ir["traceability"] = [
        {
            "id": "TRACE-1",
            "source": "用户需求.md",
            "location": "1.1 登录",
            "rule": "登录成功",
            "status": "已覆盖",
            "case_ids": ["TC-CS-001", "TC-CS-002", "TC-CS-003"],
        }
    ]
    return ir


class ReviewFixTests(unittest.TestCase):
    """Regressions for the blocking review items."""

    def _assert_markdown_error(self, text: str, expected: str) -> None:
        errors = validate(text)
        self.assertTrue(any(expected in error for error in errors), errors)

    def _assert_excel_error(self, mutate, expected: str, ir=None) -> None:
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "cases.xlsx"
            save_workbook_atomic(build_workbook_from_ir(ir or valid_ir()), path)
            workbook = load_workbook(path)
            mutate(workbook)
            workbook.save(path)
            errors = validate_excel_file(path)
        self.assertTrue(any(expected in error for error in errors), errors)

    def _write_ir(self, path: Path, ir: dict) -> None:
        path.write_text(json.dumps(ir, ensure_ascii=False), encoding="utf-8")

    def _render(self, directory: Path, ir: dict):
        baseline = directory / "ir.json"
        markdown = directory / "cases.md"
        excel = directory / "cases.xlsx"
        self._write_ir(baseline, ir)
        code = render_cases_main(
            [
                "--baseline",
                str(baseline),
                "--markdown",
                str(markdown),
                "--excel",
                str(excel),
            ]
        )
        return code, baseline, markdown, excel

    def test_count_declaration_must_exist_and_be_unique(self):
        self._assert_markdown_error(
            SAMPLE_CARD_MARKDOWN.replace("> 共 1 条用例（1 个模块） ｜ P0 1 ｜ 正向 1\n\n", ""),
            "缺少统计概览行",
        )
        duplicated = SAMPLE_CARD_MARKDOWN.replace(
            "> 共 1 条用例（1 个模块） ｜ P0 1 ｜ 正向 1",
            "> 共 1 条用例（1 个模块） ｜ P0 1 ｜ 正向 1\n\n> 共 1 条用例（1 个模块） ｜ P0 1 ｜ 正向 1",
        )
        self._assert_markdown_error(duplicated, "重复出现")

    def test_reference_order_must_match_trace_table(self):
        text = SAMPLE_CARD_MARKDOWN.replace(
            "| TRACE-REG-001 | 注册需求.md | 1.1 手机号 | 手机号必须为11位数字 | TC-ZC-001 |",
            "| TRACE-REG-001 | 注册需求.md | 1.1 手机号 | 手机号必须为11位数字 | TC-ZC-001 |\n"
            "| TRACE-REG-002 | 注册需求.md | 1.2 验证码 | 验证码 5 分钟内有效 | TC-ZC-001 |",
        )
        ordered = text.replace(
            "追溯: TRACE-REG-001", "追溯: TRACE-REG-001、TRACE-REG-002"
        )
        self.assertEqual(validate(ordered), [])
        reversed_text = text.replace(
            "追溯: TRACE-REG-001", "追溯: TRACE-REG-002、TRACE-REG-001"
        )
        self._assert_markdown_error(reversed_text, "追溯引用顺序与追溯表不一致")

    def test_stray_headings_and_empty_nodes_rejected(self):
        stray = SAMPLE_CARD_MARKDOWN.replace(
            "### TC-ZC-001 提交合法注册",
            "# 其他说明\n\n### TC-ZC-001 提交合法注册",
        )
        self._assert_markdown_error(stray, "模块正文中不得出现一级标题")
        empty_nodes = SAMPLE_CARD_MARKDOWN.replace(
            "\n## 需求追溯",
            "\n### 空子模块\n\n## 空模块\n\n## 需求追溯",
        )
        errors = validate(empty_nodes)
        self.assertTrue(
            any("子模块“空子模块”下没有任何用例" in error for error in errors), errors
        )
        self.assertTrue(
            any("功能模块“空模块”下没有任何用例" in error for error in errors), errors
        )

    def test_trace_section_is_not_scanned_for_list_markers(self):
        errors = validate(SAMPLE_CARD_MARKDOWN + "\n**测试步骤**\n\n- 甲\n- 乙\n")
        self.assertTrue(any("表外内容" in error for error in errors), errors)
        self.assertFalse(any("有序列表" in error for error in errors), errors)

    def test_markdown_cli_counts_parsed_cases(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "cases.md"
            path.write_text(
                SAMPLE_CARD_MARKDOWN.replace(
                    "- 提交注册。", "- 提交注册。### TC-FAKE-999 假标题"
                ),
                encoding="utf-8",
            )
            result = subprocess.run(
                [
                    sys.executable,
                    str(ROOT / "scripts" / "validate_markdown_lists.py"),
                    str(path),
                ],
                capture_output=True,
                text=True,
                encoding="utf-8",
                env=subprocess_env(),
            )
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertIn("（1 条用例）", result.stdout)

    def test_excel_duplicate_trace_ids_rejected(self):
        def duplicate_row(workbook):
            sheet = workbook["需求追溯"]
            for column in range(1, 6):
                sheet.cell(row=4, column=column, value=sheet.cell(row=3, column=column).value)

        self._assert_excel_error(duplicate_row, "追溯 ID 重复")

        def pending_same_id(workbook):
            sheet = workbook.create_sheet("待确认项")
            sheet["A1"] = "待确认项清单"
            sheet.merge_cells("A1:F1")
            for index, header in enumerate(PENDING_HEADERS, start=1):
                sheet.cell(row=2, column=index, value=header)
            values = [
                "TRACE-REG-001",
                "注册需求.md",
                "1.2 超时",
                "未定义",
                "暂按失败处理",
                "是否重试？",
            ]
            for index, value in enumerate(values, start=1):
                sheet.cell(row=3, column=index, value=value)
            sheet.freeze_panes = "A3"
            sheet.auto_filter.ref = "A2:F3"

        self._assert_excel_error(pending_same_id, "追溯 ID 重复")

    def test_excel_titles_and_info_layout_required(self):
        self._assert_excel_error(
            lambda workbook: workbook["测试用例"].__setitem__("A1", None),
            "主工作表 A1 标题不能为空",
        )
        self._assert_excel_error(
            lambda workbook: workbook["生成说明"].__setitem__("A1", None),
            "生成说明 A1 标题不能为空",
        )
        self._assert_excel_error(
            lambda workbook: workbook["生成说明"].unmerge_cells("A1:B1"),
            "A1:B1 合并标题区域",
        )
        self._assert_excel_error(
            lambda workbook: workbook["测试用例"].__setitem__("O1", "=1+1"),
            "包含公式",
        )
        self._assert_excel_error(
            lambda workbook: workbook["需求追溯"].__setitem__("E2", "=1+1"),
            "包含公式",
        )

    def test_sync_accepts_stale_count_declaration(self):
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            markdown = directory_path / "cases.md"
            excel = directory_path / "cases.xlsx"
            text = render_markdown(normalize_baseline(valid_ir_two_cases()))
            text = text.replace(
                "> 共 2 条用例（1 个模块） ｜ P0 1 · P1 1 ｜ 正向 1 · 反向 1",
                "> 共 1 条用例（1 个模块）",
            )
            markdown.write_text(text, encoding="utf-8")
            save_workbook_atomic(build_workbook_from_ir(valid_ir_two_cases()), excel)
            code = sync_artifacts_main(
                ["--from-markdown", str(markdown), "--excel", str(excel)]
            )
            self.assertEqual(code, 0)
            self.assertIn(
                "> 共 2 条用例（1 个模块） ｜ P0 1 · P1 1 ｜ 正向 1 · 反向 1",
                markdown.read_text(encoding="utf-8"),
            )

    def test_sync_supports_custom_sheet_name(self):
        ir = valid_ir()
        ir["meta"]["sheet_name"] = "自定义用例"
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            markdown = directory_path / "cases.md"
            excel = directory_path / "cases.xlsx"
            save_workbook_atomic(build_workbook_from_ir(ir), excel)
            markdown.write_text(render_markdown(normalize_baseline(ir)), encoding="utf-8")
            code = sync_artifacts_main(
                [
                    "--from-markdown",
                    str(markdown),
                    "--excel",
                    str(excel),
                    "--sheet-name",
                    "自定义用例",
                ]
            )
            self.assertEqual(code, 0)
            self.assertEqual(load_workbook(excel).sheetnames[0], "自定义用例")

    def test_render_creates_missing_directories(self):
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            baseline = directory_path / "ir.json"
            self._write_ir(baseline, valid_ir())
            markdown = directory_path / "TCD" / "2026-11-24" / "Markdown" / "cases.md"
            excel = directory_path / "TCD" / "2026-11-24" / "Excel" / "cases.xlsx"
            code = render_cases_main(
                [
                    "--baseline",
                    str(baseline),
                    "--markdown",
                    str(markdown),
                    "--excel",
                    str(excel),
                ]
            )
            self.assertEqual(code, 0)
            self.assertTrue(markdown.is_file())
            self.assertTrue(excel.is_file())

    def test_render_accepts_stale_traceability_links(self):
        ir = valid_ir()
        ir["traceability"][0]["case_ids"] = ["TC-ZC-999"]
        rendered, errors, _ = build_render_ir(ir)
        self.assertEqual(errors, [])
        self.assertEqual(rendered["traceability"][0]["case_ids"], ["TC-ZC-001"])

    def test_render_handles_bracketed_titles(self):
        with tempfile.TemporaryDirectory() as directory:
            code, _, _, excel = self._render(Path(directory), bracketed_ir())
            self.assertEqual(code, 0)
            self.assertEqual(validate_excel_file(excel), [])

    def test_render_rejects_leading_bracket_titles(self):
        ir = valid_ir()
        ir["cases"][0]["title"] = "[登录]_场景1"
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            baseline = directory_path / "ir.json"
            self._write_ir(baseline, ir)
            stderr = io.StringIO()
            with redirect_stderr(stderr):
                code = render_cases_main(
                    [
                        "--baseline",
                        str(baseline),
                        "--markdown",
                        str(directory_path / "cases.md"),
                        "--excel",
                        str(directory_path / "cases.xlsx"),
                    ]
                )
            self.assertEqual(code, 1)
            self.assertIn("不得以方括号标记“[登录]”开头", stderr.getvalue())
            self.assertFalse((directory_path / "cases.md").exists())
            self.assertFalse((directory_path / "cases.xlsx").exists())

    def test_merge_does_not_resurrect_deleted_fields(self):
        text = render_markdown(normalize_baseline(valid_ir()))
        block = "**后置操作**\n\n- 删除本次注册的账号。"
        self.assertIn(block, text)
        text = text.replace(block, "")
        with tempfile.TemporaryDirectory() as directory:
            markdown = Path(directory) / "cases.md"
            excel = Path(directory) / "cases.xlsx"
            markdown.write_text(text, encoding="utf-8")
            save_workbook_atomic(build_workbook_from_ir(valid_ir()), excel)
            merged, errors, _ = merge_artifacts_to_ir(md_path=markdown, excel_path=excel)
        self.assertEqual(errors, [])
        self.assertEqual(merged["cases"][0]["post_operations"], [])

    def test_bundle_baseline_compares_and_reads_raw(self):
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            code, baseline, markdown, excel = self._render(directory_path, valid_ir())
            self.assertEqual(code, 0)
            markdown.write_text(
                markdown.read_text(encoding="utf-8").replace(
                    "合法手机号", "非法手机号"
                ),
                encoding="utf-8",
            )
            errors = validate_bundle(
                markdown_path=markdown, excel_path=excel, baseline_path=baseline
            )
            self.assertTrue(
                any("基线 IR" in error and "title" in error for error in errors),
                errors,
            )

            raw = json.loads(baseline.read_text(encoding="utf-8"))
            raw["meta"]["case_count"] = 999
            baseline.write_text(json.dumps(raw, ensure_ascii=False), encoding="utf-8")
            errors = validate_bundle(markdown_path=markdown, baseline_path=baseline)
        self.assertTrue(any("case_count" in error for error in errors), errors)

    def test_corrupted_excel_reports_error(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "bad.xlsx"
            path.write_bytes(b"not a zip")
            ir, errors, _ = parse_excel_to_ir(path)
        self.assertEqual(ir, {})
        self.assertTrue(any("无法读取 Excel 文件" in error for error in errors), errors)

    def test_commit_reports_backup_failure(self):
        with tempfile.TemporaryDirectory() as directory:
            target = Path(directory) / "cases.md"
            target.write_text("旧文件", encoding="utf-8")
            temp = Path(directory) / "cases.tmp"
            temp.write_text("新文件", encoding="utf-8")
            with mock.patch.object(
                validation_utils, "copy_to_temp", side_effect=OSError("占用")
            ):
                errors = commit_files_atomic([(target, temp)])
            self.assertTrue(any("备份文件失败" in error for error in errors), errors)
            self.assertEqual(target.read_text(encoding="utf-8"), "旧文件")


class ExcelRenderTests(unittest.TestCase):
    def test_workbook_layout_and_row_heights(self):
        workbook = build_workbook_from_ir(valid_ir())
        self.assertEqual(workbook.sheetnames, ["测试用例", "生成说明", "需求追溯"])
        sheet = workbook["测试用例"]
        self.assertEqual(
            [sheet.cell(row=2, column=column).value for column in range(1, 15)],
            [
                "追溯 ID",
                "用例 ID",
                "模块",
                "子模块",
                "用例标题",
                "用例类型",
                "用例性质",
                "优先级",
                "设计方法",
                "前置操作",
                "测试数据",
                "测试步骤",
                "预期结果",
                "后置操作",
            ],
        )
        self.assertEqual(sheet["A3"].value, "TRACE-REG-001")
        self.assertEqual(sheet["B3"].value, "TC-ZC-001")
        self.assertEqual(sheet["C3"].value, "注册模块")
        self.assertEqual(sheet["E3"].value, "合法手机号注册成功")
        self.assertEqual(sheet["G3"].value, "正向")
        self.assertEqual(sheet["J3"].value, "用户未注册。")
        self.assertEqual(sheet.freeze_panes, "A3")
        self.assertEqual(sheet.auto_filter.ref, "A2:N3")
        self.assertEqual(sheet.column_dimensions["A"].width, 22)
        self.assertEqual(sheet["A3"].data_type, "s")
        height = sheet.row_dimensions[3].height
        self.assertGreaterEqual(height, 24)
        self.assertLessEqual(height, 409)

    def test_formula_like_input_remains_plain_text(self):
        ir = pending_ir()
        ir["traceability"][0].update(
            {
                "id": "=1+1",
                "source": "+1+1",
                "location": "-1+1",
                "rule": "+1+1",
            }
        )
        ir["cases"][0]["traceability_refs"] = ["=1+1"]
        ir["cases"][0].update(
            {
                "title": "-1+1",
                "pre_operations": ["@SUM(1)"],
                "test_data": ["=1+1"],
                "steps": ["+1+1"],
                "expected_results": ["-1+1"],
                "post_operations": ["@SUM(1)"],
            }
        )
        ir["meta"]["requirement_name"] = "=1+1"
        ir["meta"].pop("title", None)
        ir["meta"]["coverage"] = "=1+1"
        ir["meta"]["notes"] = "+1+1"
        ir["traceability"][1].update(
            {
                "source": "+1+1",
                "location": "-1+1",
                "issue": "=1+1",
                "assumption": "+1+1",
                "question": "-1+1",
            }
        )

        workbook = build_workbook_from_ir(ir)
        text_cells = {
            "测试用例": ("A3", "C3", "E3", "J3", "K3", "L3", "M3", "N3"),
            "生成说明": ("B2", "B9", "B10"),
            "需求追溯": ("A3", "B3", "C3", "D3", "E3"),
            "待确认项": ("A3", "B3", "C3", "D3", "E3", "F3"),
        }
        for sheet_name, cells in text_cells.items():
            for cell in cells:
                with self.subTest(sheet=sheet_name, cell=cell):
                    self.assertEqual(
                        workbook[sheet_name][cell].data_type,
                        "s",
                        f"{sheet_name}!{cell} 必须按纯文本保存",
                    )

        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "cases.xlsx"
            save_workbook_atomic(workbook, path)
            self.assertEqual(validate_excel_file(path), [])
            loaded = load_workbook(path)
            self.assertEqual(loaded["测试用例"]["C3"].value, "注册模块")
            self.assertEqual(loaded["测试用例"]["E3"].value, "-1+1")
            self.assertEqual(loaded["测试用例"]["E3"].data_type, "s")
            self.assertEqual(loaded["测试用例"]["K3"].value, "=1+1")
            self.assertEqual(loaded["生成说明"]["B2"].value, "=1+1")
            self.assertEqual(loaded["生成说明"]["B9"].value, "=1+1")
            self.assertEqual(loaded["待确认项"]["F3"].value, "-1+1")

            workbook = build_workbook_from_ir(valid_ir())
            workbook["测试用例"]["J3"] = "=1+1"
            save_workbook_atomic(workbook, path)
            _, errors, _ = parse_excel_to_ir(path)
        self.assertTrue(any("包含公式" in error for error in errors), errors)

    def test_workbook_lock_is_friendly_and_cleans_temp(self):
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            path = directory_path / "cases.xlsx"
            original_replace = os.replace

            def locked_replace(source, target):
                if Path(target) == path:
                    raise PermissionError(13, "locked", str(path))
                return original_replace(source, target)

            with mock.patch(
                "render_excel_cases.os.replace", side_effect=locked_replace
            ):
                with self.assertRaises(FileLockedError) as context:
                    save_workbook_atomic(build_workbook_from_ir(valid_ir()), path)
            self.assertIn("文件被占用", str(context.exception))
            self.assertIn(str(path), str(context.exception))
            self.assertEqual(list(directory_path.iterdir()), [])

    def test_info_sheet_uses_shared_row_height_and_strips_sheet_name(self):
        ir = valid_ir()
        ir["meta"]["coverage"] = "a\nb\nc"
        workbook = build_workbook_from_ir(ir)
        self.assertEqual(workbook["生成说明"].row_dimensions[9].height, 56)
        self.assertEqual(
            build_workbook_from_ir(valid_ir(), sheet_name=" 测试用例 ").sheetnames[0],
            "测试用例",
        )
        self.assertEqual(
            build_workbook_from_ir(valid_ir(), sheet_name="   ").sheetnames[0],
            "测试用例",
        )

    def test_pending_sheet_is_conditional(self):
        ir = valid_ir()
        workbook = build_workbook_from_ir(ir)
        self.assertNotIn("待确认项", workbook.sheetnames)

        ir["traceability"].append(
            {
                "id": "TRACE-REG-Q01",
                "source": "注册需求.md",
                "location": "1.2 超时",
                "status": "待确认",
                "issue": "超时行为未定义",
                "assumption": "暂按失败处理",
                "question": "超时是否重试？",
            }
        )
        workbook = build_workbook_from_ir(ir)
        self.assertEqual(
            workbook.sheetnames, ["测试用例", "生成说明", "需求追溯", "待确认项"]
        )
        pending = workbook["待确认项"]
        self.assertEqual(pending["A3"].value, "TRACE-REG-Q01")
        self.assertEqual(pending["F3"].value, "超时是否重试？")

    def test_reserved_sheet_name_and_missing_design_method_rejected(self):
        ir = valid_ir()
        ir["meta"]["sheet_name"] = "需求追溯"
        with self.assertRaisesRegex(ValueError, "保留名"):
            build_workbook_from_ir(ir)

        ir = valid_ir()
        ir["cases"][0]["design_method"] = ""
        with self.assertRaisesRegex(ValueError, "design_method"):
            build_workbook_from_ir(ir)

    def test_cli_renders_both_formats_from_ir(self):
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            baseline = directory_path / "ir.json"
            markdown = directory_path / "cases.md"
            excel = directory_path / "cases.xlsx"
            baseline.write_text(
                json.dumps(valid_ir(), ensure_ascii=False), encoding="utf-8"
            )
            env = subprocess_env()
            md_result = subprocess.run(
                [
                    sys.executable,
                    str(ROOT / "scripts" / "render_markdown_cases.py"),
                    "--baseline",
                    str(baseline),
                    "--output",
                    str(markdown),
                ],
                capture_output=True,
                text=True,
                encoding="utf-8",
                env=env,
            )
            self.assertEqual(md_result.returncode, 0, md_result.stderr)
            xlsx_result = subprocess.run(
                [
                    sys.executable,
                    str(ROOT / "scripts" / "render_excel_cases.py"),
                    "--baseline",
                    str(baseline),
                    "--output",
                    str(excel),
                ],
                capture_output=True,
                text=True,
                encoding="utf-8",
                env=env,
            )
            self.assertEqual(xlsx_result.returncode, 0, xlsx_result.stderr)
            self.assertIn("TC-ZC-001", markdown.read_text(encoding="utf-8"))
            self.assertEqual(
                load_workbook(excel).sheetnames,
                ["测试用例", "生成说明", "需求追溯"],
            )


class ValidationUtilsTests(unittest.TestCase):
    def test_accepts_iso_date_and_placeholder(self):
        self.assertTrue(is_valid_date_or_placeholder("2026-11-19"))
        self.assertTrue(is_valid_date_or_placeholder(" 2026-11-19 "))
        self.assertTrue(is_valid_date_or_placeholder("未指定日期"))

    def test_rejects_compact_invalid_and_empty(self):
        for value in ("20261119", "2026-02-30", "2026-1-1", "", None, "2026/11/19"):
            with self.subTest(value=value):
                self.assertFalse(is_valid_date_or_placeholder(value))

    def test_configure_utf8_stdio_fixes_redirected_streams(self):
        code = (
            "import sys\n"
            f"sys.path.insert(0, {str(ROOT / 'scripts')!r})\n"
            "from validation_utils import configure_utf8_stdio\n"
            "configure_utf8_stdio()\n"
            "print('中文标准输出')\n"
            "print('中文标准错误', file=sys.stderr)\n"
        )
        env = os.environ.copy()
        for key in ("PYTHONIOENCODING", "PYTHONUTF8"):
            env.pop(key, None)
        result = subprocess.run(
            [sys.executable, "-c", code],
            capture_output=True,
            env=env,
            timeout=60,
        )
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertIn("中文标准输出", result.stdout.decode("utf-8"))
        self.assertIn("中文标准错误", result.stderr.decode("utf-8"))

    def test_estimate_row_height_uses_tallest_column(self):
        # Three short cells must not add up; the tallest column decides.
        self.assertEqual(estimate_row_height(["a", "b", "c"], [40, 40, 40]), 24)
        self.assertEqual(estimate_row_height(["a\nb"], [40]), 40)
        self.assertEqual(estimate_row_height([], []), 24)

    def test_estimate_row_height_grows_past_180_and_caps_at_409(self):
        tall = estimate_row_height(["中" * 300], [44])
        self.assertGreater(tall, 180)
        self.assertLessEqual(tall, 409)
        self.assertEqual(estimate_row_height(["中" * 5000], [44]), 409)

    def test_normalize_list_items_keeps_numeric_prefixes_without_space(self):
        self.assertEqual(
            normalize_list_items(["-1+1", "1.5 秒", "+1+1"]),
            ["-1+1", "1.5 秒", "+1+1"],
        )

    def test_normalize_list_items_strips_redundant_markers(self):
        self.assertEqual(
            normalize_list_items("1. 甲\n2. 乙\n\n- 丙"),
            ["甲", "乙", "丙"],
        )
        self.assertEqual(normalize_list_items(None), [])
        self.assertEqual(
            normalize_list_items(["甲", None, "乙"]),
            ["甲", "乙"],
        )

    def test_format_excel_multiline_numbers_multiple_items(self):
        self.assertEqual(format_excel_multiline([]), "")
        self.assertEqual(format_excel_multiline(["只有一条"]), "只有一条")
        self.assertEqual(format_excel_multiline(["甲", "乙"]), "1. 甲\n2. 乙")
        self.assertEqual(format_excel_multiline(["甲", None, "乙"]), "1. 甲\n2. 乙")

    def test_validate_excel_multiline_format_accepts_plain_and_numbered_cells(self):
        validate = validation_utils.validate_excel_multiline_format
        for value in (None, "", "仅一项", "-1+1", "1.5 秒", "1. 甲\n2. 乙", ["仅一项"]):
            with self.subTest(value=value):
                self.assertEqual(validate(value), [])

    def test_validate_excel_multiline_format_rejects_markers_and_gaps(self):
        validate = validation_utils.validate_excel_multiline_format
        self.assertTrue(
            any("仅 1 项时不得带编号前缀" in error for error in validate("1. 仅一项"))
        )
        gaps = validate("1. 甲\n3. 丙")
        self.assertTrue(any("第 2 行编号必须为“2. ”" in error for error in gaps), gaps)
        unnumbered = validate("甲\n乙")
        self.assertTrue(
            any("第 1 行必须以“1. ”编号开头" in error for error in unnumbered),
            unnumbered,
        )
        self.assertEqual(validate("\n\n"), [])

    def test_validate_excel_multiline_format_rejects_prefix_only_and_bodyless_lines(
        self,
    ):
        validate = validation_utils.validate_excel_multiline_format
        for value in ("1.", "1. ", "1.    "):
            with self.subTest(single=value):
                errors = validate(value)
                self.assertTrue(
                    any("仅 1 项时不得带编号前缀" in error for error in errors),
                    errors,
                )

        bodyless = validate("1. 甲\n2. ")
        self.assertTrue(
            any("第 2 行“2. ”后的正文不能为空" in error for error in bodyless),
            bodyless,
        )
        self.assertFalse(
            any("必须以“2. ”编号开头" in error for error in bodyless), bodyless
        )

        leading_zeros = validate("01. 甲\n02. 乙")
        self.assertTrue(
            any("第 1 行编号必须为“1. ”" in error for error in leading_zeros),
            leading_zeros,
        )
        self.assertTrue(
            any("第 2 行编号必须为“2. ”" in error for error in leading_zeros),
            leading_zeros,
        )

        self.assertEqual(validate("1. 甲\n2. 乙"), [])
        self.assertEqual(validate("1.5 秒"), [])
        self.assertEqual(validate("-1+1"), [])

    def test_md_table_cells_escape_and_split_pipes(self):
        self.assertEqual(escape_md_table_cell("a|b"), "a\\|b")
        self.assertEqual(escape_md_table_cell(None), "")
        self.assertEqual(split_md_table_row("| a \\| b | c |"), ["a | b", "c"])

    def test_md_table_cells_round_trip_backslashes_and_detect_unescaped_pipe(self):
        for value in ("a|b", r"a\|b", r"a\\|b", "foo\\", r"C:\dir\file"):
            with self.subTest(value=value):
                encoded = escape_md_table_cell(value)
                self.assertEqual(split_md_table_row(f"| {encoded} | tail |"), [value, "tail"])
        self.assertEqual(split_md_table_row(r"| a \\| b |"), ["a " + "\\", "b"])

    def test_estimate_row_height_normalizes_crlf(self):
        # Usable width is 38; a trailing "\r" would push this line onto a second row.
        self.assertEqual(estimate_row_height(["a" * 38 + "\r\nx"], [40]), 40)

    def test_write_text_atomic_reports_lock_and_cleans_temp(self):
        with tempfile.TemporaryDirectory() as directory:
            target = Path(directory) / "out.md"
            target.write_text("old", encoding="utf-8")
            with mock.patch(
                "validation_utils.os.replace",
                side_effect=PermissionError(13, "locked", str(target)),
            ):
                with self.assertRaises(FileLockedError) as context:
                    write_text_atomic(target, "new")
            self.assertIn("文件被占用", str(context.exception))
            self.assertIn(str(target), str(context.exception))
            self.assertEqual(target.read_text(encoding="utf-8"), "old")
            temp_files = [
                path for path in Path(directory).iterdir() if path.suffix == ".tmp"
            ]
            self.assertEqual(temp_files, [])


class DraftSettlementTests(unittest.TestCase):
    """Scenario 1: draft traceability links settle from cases[].traceability_refs."""

    def _settled_ir(self, status: str, case_ids) -> dict:
        ir = valid_ir()
        ir["traceability"][0].update({"status": status, "case_ids": case_ids})
        return ir

    def test_render_cases_settles_draft_links_without_assign_ids(self):
        for status, case_ids in (
            ("已覆盖", []),
            ("待覆盖", ["TC-ZC-001"]),
            ("已覆盖", ["", "OLD-1", "OLD-1"]),
            ("待覆盖", ["", "OLD-1", "OLD-1"]),
        ):
            with self.subTest(status=status, case_ids=case_ids):
                with tempfile.TemporaryDirectory() as directory:
                    directory_path = Path(directory)
                    baseline = directory_path / "ir.json"
                    baseline.write_text(
                        json.dumps(self._settled_ir(status, case_ids), ensure_ascii=False),
                        encoding="utf-8",
                    )
                    markdown = directory_path / "cases.md"
                    excel = directory_path / "cases.xlsx"
                    code = render_cases_main(
                        [
                            "--baseline",
                            str(baseline),
                            "--markdown",
                            str(markdown),
                            "--excel",
                            str(excel),
                        ]
                    )
                    self.assertEqual(code, 0)
                    self.assertIn("TC-ZC-001", markdown.read_text(encoding="utf-8"))
                    self.assertEqual(validate_excel_file(excel), [])

    def test_single_format_clis_settle_draft_links(self):
        for status, case_ids in (
            ("已覆盖", []),
            ("待覆盖", ["", "OLD-1", "OLD-1"]),
        ):
            with self.subTest(status=status):
                with tempfile.TemporaryDirectory() as directory:
                    directory_path = Path(directory)
                    baseline = directory_path / "ir.json"
                    baseline.write_text(
                        json.dumps(self._settled_ir(status, case_ids), ensure_ascii=False),
                        encoding="utf-8",
                    )
                    markdown = directory_path / "cases.md"
                    excel = directory_path / "cases.xlsx"
                    self.assertEqual(
                        render_markdown_main(
                            ["--baseline", str(baseline), "--output", str(markdown)]
                        ),
                        0,
                    )
                    self.assertEqual(
                        render_excel_cases.main(
                            ["--baseline", str(baseline), "--output", str(excel)]
                        ),
                        0,
                    )
                    self.assertIn("TC-ZC-001", markdown.read_text(encoding="utf-8"))
                    self.assertEqual(validate_excel_file(excel), [])

    def test_prepare_render_ir_backfills_case_ids_from_refs(self):
        ir, errors, _ = prepare_render_ir(
            self._settled_ir("待覆盖", ["", "OLD-1", "OLD-1"])
        )
        self.assertEqual(errors, [])
        self.assertEqual(ir["traceability"][0]["case_ids"], ["TC-ZC-001"])
        self.assertEqual(ir["traceability"][0]["status"], "已覆盖")

    def test_pending_entry_with_case_ids_is_rejected_in_draft(self):
        ir = pending_ir()
        ir["traceability"][1]["case_ids"] = ["TC-ZC-001"]
        _, errors, _ = prepare_render_ir(ir)
        self.assertTrue(
            any("不得关联用例" in error for error in errors), errors
        )

    def test_non_array_case_ids_rejected_and_kept_out_of_result(self):
        entries, errors = validate_traceability_entries(
            [{"id": "T-1", "source": "s", "location": "l", "rule": "r",
              "status": "已覆盖", "case_ids": "TC-ZC-001"}],
            allow_unsettled_links=True,
        )
        self.assertEqual(entries, {})
        self.assertTrue(any("必须为数组" in error for error in errors), errors)

    def test_single_format_clis_still_reject_placeholder_ids(self):
        ir = valid_ir()
        ir["cases"][0]["id"] = "TC-NEW"
        ir["traceability"][0].update({"status": "待覆盖", "case_ids": []})
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            baseline = directory_path / "ir.json"
            baseline.write_text(json.dumps(ir, ensure_ascii=False), encoding="utf-8")
            markdown = directory_path / "cases.md"
            excel = directory_path / "cases.xlsx"
            self.assertEqual(
                render_markdown_main(
                    ["--baseline", str(baseline), "--output", str(markdown)]
                ),
                1,
            )
            self.assertEqual(
                render_excel_cases.main(
                    ["--baseline", str(baseline), "--output", str(excel)]
                ),
                1,
            )
            self.assertFalse(markdown.exists())
            self.assertFalse(excel.exists())

    def test_check_cli_still_blocks_unsettled_and_malformed_case_ids(self):
        cases = (
            ("已覆盖", []),
            ("待覆盖", ["TC-ZC-001"]),
            ("已覆盖", ["", "OLD-1"]),
            ("已覆盖", "TC-ZC-001"),
        )
        for status, case_ids in cases:
            with self.subTest(status=status, case_ids=case_ids):
                with tempfile.TemporaryDirectory() as directory:
                    baseline = Path(directory) / "ir.json"
                    baseline.write_text(
                        json.dumps(self._settled_ir(status, case_ids), ensure_ascii=False),
                        encoding="utf-8",
                    )
                    self.assertEqual(
                        case_baseline.main(["check", "--baseline", str(baseline)]), 1
                    )


class DraftCheckCliTests(unittest.TestCase):
    """`case_baseline.py check --draft` is a read-only draft pre-check."""

    def _write(self, directory: Path, ir: dict) -> Path:
        baseline = directory / "ir.json"
        baseline.write_text(json.dumps(ir, ensure_ascii=False), encoding="utf-8")
        return baseline

    def _draft_ir(self) -> dict:
        ir = valid_ir()
        ir["traceability"][0].update({"status": "待覆盖"})
        ir["traceability"][0].pop("case_ids")
        return ir

    def test_draft_passes_omitted_case_ids_and_reads_only(self):
        ir = self._draft_ir()
        with tempfile.TemporaryDirectory() as directory:
            baseline = self._write(Path(directory), ir)
            digest = hashlib.sha256(baseline.read_bytes()).hexdigest()
            stdout = io.StringIO()
            stderr = io.StringIO()
            with redirect_stdout(stdout), redirect_stderr(stderr):
                code = case_baseline.main(
                    ["check", "--baseline", str(baseline), "--draft"]
                )
            self.assertEqual(code, 0)
            self.assertIn("校验通过（起草态预检）：共 1 条用例，已覆盖追溯 1 条，待确认 0 条。", stdout.getvalue())
            self.assertNotIn("模拟补号", stdout.getvalue())
            self.assertEqual(hashlib.sha256(baseline.read_bytes()).hexdigest(), digest)

    def test_draft_blocks_same_name_group(self):
        ir = self._draft_ir()
        ir["cases"][0]["group"] = ir["cases"][0]["module"]
        with tempfile.TemporaryDirectory() as directory:
            baseline = self._write(Path(directory), ir)
            stderr = io.StringIO()
            with redirect_stderr(stderr):
                code = case_baseline.main(
                    ["check", "--baseline", str(baseline), "--draft"]
                )
            self.assertEqual(code, 1)
            self.assertIn("group 不得与 module", stderr.getvalue())

    def test_default_check_still_blocks_draft_ir(self):
        with tempfile.TemporaryDirectory() as directory:
            baseline = self._write(Path(directory), self._draft_ir())
            with redirect_stderr(io.StringIO()):
                self.assertEqual(case_baseline.main(["check", "--baseline", str(baseline)]), 1)

    def test_draft_assign_ids_reports_simulated_ids_without_writing(self):
        ir = valid_ir_two_cases()
        ir["cases"][1]["id"] = "TC-NEW"
        ir["traceability"][0]["status"] = "待覆盖"
        ir["traceability"][0].pop("case_ids")
        with tempfile.TemporaryDirectory() as directory:
            baseline = self._write(Path(directory), ir)
            digest = hashlib.sha256(baseline.read_bytes()).hexdigest()
            stdout = io.StringIO()
            with redirect_stdout(stdout):
                code = case_baseline.main(
                    ["check", "--baseline", str(baseline), "--draft", "--assign-ids"]
                )
            self.assertEqual(code, 0)
            self.assertIn(
                "模拟补号 1 条：TC-ZC-002（只读预检，未写回 IR）。", stdout.getvalue()
            )
            self.assertEqual(hashlib.sha256(baseline.read_bytes()).hexdigest(), digest)

    def test_draft_blocks_missing_design_method(self):
        ir = self._draft_ir()
        ir["cases"][0]["design_method"] = ""
        with tempfile.TemporaryDirectory() as directory:
            baseline = self._write(Path(directory), ir)
            stderr = io.StringIO()
            with redirect_stderr(stderr):
                code = case_baseline.main(
                    [
                        "check",
                        "--baseline",
                        str(baseline),
                        "--draft",
                    ]
                )
            self.assertEqual(code, 1)
            self.assertIn("design_method", stderr.getvalue())

    def test_draft_blocks_unreferenced_trace_entry(self):
        ir = self._draft_ir()
        ir["traceability"].append(
            {
                "id": "TRACE-REG-002",
                "source": "注册需求.md",
                "location": "1.3 注册频率",
                "rule": "同一手机号每日最多注册 3 次",
                "status": "已覆盖",
            }
        )
        with tempfile.TemporaryDirectory() as directory:
            baseline = self._write(Path(directory), ir)
            stderr = io.StringIO()
            with redirect_stderr(stderr):
                code = case_baseline.main(
                    ["check", "--baseline", str(baseline), "--draft"]
                )
            self.assertEqual(code, 1)
            self.assertIn("TRACE-REG-002", stderr.getvalue())
            self.assertIn("待覆盖", stderr.getvalue())

    def test_assign_ids_without_draft_is_rejected_by_parser(self):
        with tempfile.TemporaryDirectory() as directory:
            baseline = self._write(Path(directory), valid_ir())
            with redirect_stderr(io.StringIO()):
                with self.assertRaises(SystemExit) as context:
                    case_baseline.main(
                        ["check", "--baseline", str(baseline), "--assign-ids"]
                    )
            self.assertEqual(context.exception.code, 2)


class StructureGuardTests(unittest.TestCase):
    """Scenario 8: module/group structure and placeholder-item blocking guards."""

    def test_validate_rejects_case_type_as_module(self):
        for module in ("回归测试", "功能测试"):
            with self.subTest(module=module):
                ir = valid_ir()
                ir["cases"][0]["module"] = module
                errors = validate_baseline(ir)
                self.assertTrue(
                    any("不能使用用例类型名" in error for error in errors), errors
                )
        ir = valid_ir()
        ir["cases"][0]["polarity"] = ""
        self.assertTrue(
            any("polarity" in error for error in validate_baseline(ir))
        )

    def test_validate_baseline_blocks_same_name_group_and_tolerates_bad_items(self):
        ir = valid_ir()
        ir["cases"][0]["group"] = ir["cases"][0]["module"]
        errors = validate_baseline(ir)
        self.assertTrue(any("group 不得与 module" in error for error in errors), errors)
        bad_payload = {
            **valid_ir(),
            "cases": ["not-a-dict", None, {"module": None, "group": None}],
        }
        bad_errors = validate_baseline(bad_payload)
        self.assertTrue(len(bad_errors) >= 1)

    def test_prepare_render_ir_blocks_same_name_group(self):
        ir = valid_ir()
        ir["cases"][0]["group"] = "注册模块"
        settled, errors, _warnings = prepare_render_ir(ir)
        self.assertEqual(settled, {})
        self.assertTrue(any("group 不得与 module" in error for error in errors), errors)

    def test_prepare_sync_ir_blocks_same_name_group(self):
        ir = valid_ir()
        ir["cases"][0]["group"] = "注册模块"
        with tempfile.TemporaryDirectory() as directory:
            markdown = Path(directory) / "cases.md"
            markdown.write_text(render_markdown(normalize_baseline(ir)), encoding="utf-8")
            synced, sync_errors, _warnings, _mapping = prepare_sync_ir("markdown", markdown_path=markdown)
        self.assertEqual(synced, {})
        self.assertTrue(
            any("group 不得与 module" in error for error in sync_errors), sync_errors
        )

    def test_placeholder_only_arrays_are_rejected_while_semantic_values_pass(self):
        for field, word in (
            ("post_operations", "无"),
            ("post_operations", " 暂无 "),
            ("post_operations", "None"),
            ("test_data", "N/A"),
        ):
            with self.subTest(field=field, word=word):
                ir = valid_ir()
                ir["cases"][0][field] = [word]
                errors = validate_baseline(ir)
                self.assertTrue(
                    any(field in error and "占位词" in error and "[]" in error for error in errors),
                    errors,
                )

        for field, value in (
            ("test_data", ["@SUM(1)"]),
            ("test_data", ["无", "另一个值"]),
            ("test_data", ["类型：无"]),
        ):
            with self.subTest(allowed_field=field, value=value):
                ir = valid_ir()
                ir["cases"][0][field] = value
                self.assertEqual(validate_baseline(ir), [])

    def test_placeholder_error_surfaces_from_prepare_render_ir(self):
        ir = valid_ir()
        ir["cases"][0]["post_operations"] = ["无"]
        settled, errors, _warnings = prepare_render_ir(ir)
        self.assertEqual(settled, {})
        self.assertTrue(
            any("post_operations" in error and "[]" in error for error in errors),
            errors,
        )

    def test_placeholder_error_surfaces_from_prepare_sync_ir(self):
        ir = valid_ir()
        ir["cases"][0]["post_operations"] = ["无"]
        with tempfile.TemporaryDirectory() as directory:
            markdown = Path(directory) / "cases.md"
            markdown.write_text(render_markdown(normalize_baseline(ir)), encoding="utf-8")
            synced, sync_errors, _warnings, _mapping = prepare_sync_ir("markdown", markdown_path=markdown)
        self.assertEqual(synced, {})
        self.assertTrue(
            any("post_operations" in error and "[]" in error for error in sync_errors),
            sync_errors,
        )


class CleanupCommandTests(unittest.TestCase):
    """Scenario 3: cleanup runs only after inspect, and never eats deliverables."""

    def _run(self, *args: str) -> subprocess.CompletedProcess:
        return subprocess.run(
            [sys.executable, str(ROOT / "scripts" / "case_baseline.py"), *args],
            text=True,
            encoding="utf-8",
            capture_output=True,
            env=subprocess_env(),
        )

    def test_cleanup_removes_valid_ir(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "ir.json"
            path.write_text(json.dumps(valid_ir(), ensure_ascii=False), encoding="utf-8")
            result = self._run("cleanup", "--baseline", str(path))
            self.assertEqual(result.returncode, 0, result.stderr)
            self.assertIn("已清理临时 IR", result.stdout)
            self.assertFalse(path.exists())

    def test_cleanup_accepts_utf8_bom_ir(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "ir.json"
            path.write_text(json.dumps(valid_ir(), ensure_ascii=False), encoding="utf-8-sig")
            result = self._run("cleanup", "--baseline", str(path))
            self.assertEqual(result.returncode, 0, result.stderr)
            self.assertIn("已清理临时 IR", result.stdout)
            self.assertFalse(path.exists())

    def test_cleanup_is_idempotent_when_missing(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "ir.json"
            result = self._run("cleanup", "--baseline", str(path))
            self.assertEqual(result.returncode, 0, result.stderr)
            self.assertIn("不存在，无需清理", result.stdout)

    def test_cleanup_refuses_non_ir_targets(self):
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            markdown = directory_path / "cases.md"
            markdown.write_text("# 测试用例", encoding="utf-8")
            excel = directory_path / "cases.xlsx"
            save_workbook_atomic(build_workbook_from_ir(valid_ir()), excel)
            other_json = directory_path / "other.json"
            other_json.write_text('{"a": 1}', encoding="utf-8")
            broken_json = directory_path / "broken.json"
            broken_json.write_text("not json", encoding="utf-8")
            for target in (markdown, excel, other_json, broken_json, directory_path):
                with self.subTest(target=target.name):
                    result = self._run("cleanup", "--baseline", str(target))
                    self.assertEqual(result.returncode, 1, result.stdout)
                    self.assertIn("拒绝清理", result.stderr)
                    self.assertTrue(target.exists())


class ExcelTitleConsistencyTests(unittest.TestCase):
    """Scenario 4: the workbook title must agree with 生成说明."""

    def _assert_error(self, mutate, expected: str) -> None:
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "cases.xlsx"
            save_workbook_atomic(build_workbook_from_ir(valid_ir()), path)
            workbook = load_workbook(path)
            mutate(workbook)
            workbook.save(path)
            errors = validate_excel_file(path)
        self.assertTrue(any(expected in error for error in errors), errors)

    def test_bad_title_format_is_rejected(self):
        self._assert_error(
            lambda workbook: workbook["测试用例"].__setitem__("A1", "注册用例"),
            "主工作表 A1 标题必须为",
        )

    def test_invalid_title_date_is_rejected(self):
        self._assert_error(
            lambda workbook: workbook["测试用例"].__setitem__(
                "A1", "测试用例 - 2026-02-30 - [注册]"
            ),
            "标题中的日期必须为有效",
        )

    def test_title_and_info_mismatch_are_rejected(self):
        self._assert_error(
            lambda workbook: workbook["测试用例"].__setitem__(
                "A1", "测试用例 - 2026-11-25 - [注册]"
            ),
            "上线日期“2026-11-25”与生成说明“2026-11-24”不一致",
        )
        self._assert_error(
            lambda workbook: workbook["测试用例"].__setitem__(
                "A1", "测试用例 - 2026-11-24 - [登录]"
            ),
            "需求名称“登录”与生成说明“注册”不一致",
        )

    def test_placeholder_date_title_is_allowed(self):
        ir = valid_ir()
        ir["meta"]["release_date"] = "未指定日期"
        ir["meta"].pop("title")
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "cases.xlsx"
            save_workbook_atomic(build_workbook_from_ir(ir), path)
            self.assertEqual(validate_excel_file(path), [])


class ZeroLeakGuardTests(unittest.TestCase):
    """Scenario 2: an entry no case references can never render as covered."""

    def test_unreferenced_entry_with_stale_case_ids_blocks_render(self):
        for status in ("已覆盖", "待覆盖"):
            with self.subTest(status=status):
                ir = valid_ir()
                ir["traceability"].append(
                    {
                        "id": "TRACE-REG-002",
                        "source": "注册需求.md",
                        "location": "1.3 验证码",
                        "rule": "验证码 5 分钟内有效",
                        "status": status,
                        "case_ids": ["TC-ZC-999"],
                    }
                )
                with tempfile.TemporaryDirectory() as directory:
                    directory_path = Path(directory)
                    baseline = directory_path / "ir.json"
                    baseline.write_text(
                        json.dumps(ir, ensure_ascii=False), encoding="utf-8"
                    )
                    markdown = directory_path / "cases.md"
                    code = render_cases_main(
                        ["--baseline", str(baseline), "--markdown", str(markdown)]
                    )
                    self.assertEqual(code, 1)
                    self.assertFalse(markdown.exists())

    def test_prepare_render_ir_falls_back_to_pending_coverage(self):
        ir = valid_ir()
        ir["traceability"].append(
            {
                "id": "TRACE-REG-002",
                "source": "注册需求.md",
                "location": "1.3 验证码",
                "rule": "验证码 5 分钟内有效",
                "status": "已覆盖",
                "case_ids": ["TC-ZC-999"],
            }
        )
        _, errors, warnings = prepare_render_ir(ir)
        self.assertTrue(
            any("TRACE-REG-002" in error and "待覆盖" in error for error in errors),
            errors,
        )
        self.assertTrue(
            any("TRACE-REG-002" in warning and "回退" in warning for warning in warnings),
            warnings,
        )


class CascadeErrorTests(unittest.TestCase):
    """Scenario 3: one broken entry must not spray 'missing trace ID' errors."""

    def _draft_errors(self, mutate) -> list[str]:
        ir = valid_ir()
        mutate(ir)
        return validate_baseline(
            ir,
            allow_unsettled_coverage=True,
            require_finalized_traceability=False,
            check_traceability_links=False,
        )

    def test_covered_with_empty_case_ids_has_no_missing_id_error(self):
        ir = valid_ir()
        ir["traceability"][0]["case_ids"] = []
        errors = validate_baseline(ir)
        self.assertTrue(
            any("必须至少关联一个用例" in error for error in errors), errors
        )
        self.assertFalse(any("不存在" in error for error in errors), errors)

    def test_missing_rule_reports_only_the_entry_error(self):
        errors = self._draft_errors(lambda ir: ir["traceability"][0].pop("rule"))
        self.assertTrue(any("rule 不能为空" in error for error in errors), errors)
        self.assertFalse(any("不存在" in error for error in errors), errors)

    def test_missing_source_reports_only_the_entry_error(self):
        errors = self._draft_errors(lambda ir: ir["traceability"][0].update(source=""))
        self.assertTrue(any("source 与 location 不能为空" in error for error in errors), errors)
        self.assertFalse(any("不存在" in error for error in errors), errors)

    def test_referenced_pending_entry_still_reports_pending_reference(self):
        ir = pending_ir()
        ir["traceability"][1]["case_ids"] = ["TC-ZC-001"]
        ir["cases"][0]["traceability_refs"] = ["TRACE-REG-001", "TRACE-REG-Q01"]
        errors = validate_baseline(ir)
        self.assertTrue(
            any("不得引用待确认条目 'TRACE-REG-Q01'" in error for error in errors),
            errors,
        )
        self.assertFalse(any("不存在" in error for error in errors), errors)

    def test_typo_id_still_reports_missing_trace_id(self):
        errors = self._draft_errors(
            lambda ir: ir["cases"][0].update(traceability_refs=["TRACE-REG-999"])
        )
        self.assertTrue(
            any("引用了不存在的追溯 ID 'TRACE-REG-999'" in error for error in errors),
            errors,
        )


class ExampleAssetTests(unittest.TestCase):
    """Scenario 4: the shipped sample IR must stay checkable and renderable."""

    def test_sample_passes_check_and_renders_four_sheets(self):
        sample = ROOT / "assets" / "example-cases-baseline.json"
        before = sample.read_bytes()
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            baseline = directory_path / "ir.json"
            baseline.write_bytes(before)
            self.assertEqual(
                case_baseline.main(["check", "--baseline", str(baseline)]), 0
            )
            markdown = directory_path / "cases.md"
            excel = directory_path / "cases.xlsx"
            xmind = directory_path / "cases.xmind"
            self.assertEqual(
                render_cases_main(
                    [
                        "--baseline",
                        str(baseline),
                        "--markdown",
                        str(markdown),
                        "--excel",
                        str(excel),
                        "--xmind",
                        str(xmind),
                    ]
                ),
                0,
            )
            self.assertEqual(validate_excel_file(excel), [])
            self.assertEqual(
                load_workbook(excel).sheetnames,
                ["测试用例", "生成说明", "需求追溯", "待确认项"],
            )
            self.assertEqual(
                validate_bundle(markdown_path=markdown, excel_path=excel, xmind_path=xmind), []
            )
            template_md = ROOT / "assets" / "md-test-case-template.md"
            self.assertEqual(
                markdown.read_text(encoding="utf-8"),
                template_md.read_text(encoding="utf-8"),
            )
            template_xmind = ROOT / "assets" / "xmind-test-case-template.xmind"
            self.assertEqual(hashlib.sha256(xmind.read_bytes()).digest(), hashlib.sha256(template_xmind.read_bytes()).digest())
            self.assertEqual(validate_xmind_cases.validate_xmind_file(template_xmind), [])
        self.assertEqual(sample.read_bytes(), before)

    def test_xmind_only_render_runs_without_openpyxl_importable(self):
        sample = ROOT / "assets" / "example-cases-baseline.json"
        with tempfile.TemporaryDirectory() as directory:
            output = Path(directory) / "cases.xmind"
            code = (
                f"import runpy,sys; sys.path.insert(0,{str(ROOT / 'scripts')!r}); sys.modules['openpyxl']=None; "
                "sys.argv=['render_cases.py','--baseline',sys.argv[1],"
                "'--xmind',sys.argv[2]]; "
                f"runpy.run_path({str(ROOT / 'scripts' / 'render_cases.py')!r}, run_name='__main__')"
            )
            result = subprocess.run(
                [sys.executable, "-c", code, str(sample), str(output)],
                capture_output=True,
                text=True,
                encoding="utf-8",
            )
            self.assertEqual(result.returncode, 0, result.stderr)
            self.assertTrue(output.is_file())


class WritePreflightTests(unittest.TestCase):
    """Scenario 5: permission, directory and lock pre-flight attribution."""

    def test_missing_target_with_unwritable_parent(self):
        with tempfile.TemporaryDirectory() as directory:
            target = Path(directory) / "cases.md"
            with mock.patch.object(
                validation_utils, "_is_parent_writable", return_value=False
            ):
                errors = _check_targets_writable([target])
        self.assertEqual(len(errors), 1)
        self.assertIn("输出目录不可写", errors[0])
        self.assertNotIn("被占用", errors[0])

    def test_replace_reports_unwritable_parent_only_when_unwritable(self):
        with tempfile.TemporaryDirectory() as directory:
            target = Path(directory) / "cases.md"
            temp = Path(directory) / "cases.tmp"
            temp.write_text("新", encoding="utf-8")
            with mock.patch.object(
                validation_utils, "_is_parent_writable", return_value=False
            ), mock.patch.object(
                validation_utils.os,
                "replace",
                side_effect=PermissionError(13, "denied", str(target)),
            ):
                with self.assertRaises(PermissionError) as context:
                    replace_file_atomic(temp, target)
            self.assertIn("输出目录不可写", str(context.exception))

            temp.write_text("新", encoding="utf-8")
            with mock.patch.object(
                validation_utils, "_is_parent_writable", return_value=True
            ), mock.patch.object(
                validation_utils.os,
                "replace",
                side_effect=PermissionError(13, "denied", str(target)),
            ):
                with self.assertRaises(PermissionError) as context:
                    replace_file_atomic(temp, target)
            self.assertNotIn("输出目录不可写", str(context.exception))
            self.assertNotIn("被占用", str(context.exception))

    def test_readonly_target_skips_backup_and_replace(self):
        with tempfile.TemporaryDirectory() as directory:
            target = Path(directory) / "cases.md"
            target.write_text("旧", encoding="utf-8")
            temp = sibling_temp_path(target)
            temp.write_text("新", encoding="utf-8")
            with mock.patch.object(
                validation_utils, "_is_readonly_or_unwritable", return_value=True
            ), mock.patch.object(
                validation_utils, "copy_to_temp"
            ) as copy_mock, mock.patch.object(
                validation_utils, "replace_file_atomic"
            ) as replace_mock:
                errors = commit_files_atomic([(target, temp)])
        self.assertEqual(len(errors), 1)
        self.assertIn("文件不可写", errors[0])
        self.assertNotIn("被占用", errors[0])
        copy_mock.assert_not_called()
        replace_mock.assert_not_called()

    def test_non_permission_oserror_keeps_its_own_text(self):
        with tempfile.TemporaryDirectory() as directory:
            target = Path(directory) / "cases.md"
            target.write_text("x", encoding="utf-8")
            with mock.patch.object(
                validation_utils.os, "name", "nt"
            ), mock.patch.object(
                validation_utils, "_is_readonly_or_unwritable", return_value=False
            ), mock.patch.object(
                Path, "open", side_effect=OSError(28, "No space left on device")
            ):
                errors = _check_targets_writable([target])
        self.assertEqual(len(errors), 1)
        self.assertNotIn("被占用", errors[0])
        self.assertIn("No space left", errors[0])

    def test_commit_passes_through_readonly_and_dir_permission_errors(self):
        for message, expected in (
            ("文件不可写（只读或权限不足）：x", "文件不可写"),
            ("输出目录不可写（权限不足），无法写入：x", "输出目录不可写"),
        ):
            with self.subTest(expected=expected):
                with tempfile.TemporaryDirectory() as directory:
                    target = Path(directory) / "cases.md"
                    target.write_text("旧", encoding="utf-8")
                    temp = sibling_temp_path(target)
                    temp.write_text("新", encoding="utf-8")
                    with mock.patch.object(
                        validation_utils,
                        "replace_file_atomic",
                        side_effect=PermissionError(message),
                    ):
                        errors = commit_files_atomic([(target, temp)])
                self.assertEqual(len(errors), 1)
                self.assertIn(expected, errors[0])
                self.assertNotIn("文件被占用", errors[0])

    def test_windows_share_lock_on_second_target_touches_nothing(self):
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            first = directory_path / "a.md"
            second = directory_path / "b.md"
            first.write_text("旧甲", encoding="utf-8")
            second.write_text("旧乙", encoding="utf-8")
            first_temp = sibling_temp_path(first)
            first_temp.write_text("新甲", encoding="utf-8")
            second_temp = sibling_temp_path(second)
            second_temp.write_text("新乙", encoding="utf-8")
            first_bytes = first.read_bytes()

            original_open = Path.open
            share_violation = PermissionError(13, "locked", str(second))
            share_violation.winerror = 32

            def locked_open(self, mode="r", *args, **kwargs):
                if self == second and mode == "r+b":
                    raise share_violation
                return original_open(self, mode, *args, **kwargs)

            with mock.patch.object(
                validation_utils.os, "name", "nt"
            ), mock.patch.object(Path, "open", locked_open), mock.patch.object(
                validation_utils, "copy_to_temp"
            ) as copy_mock, mock.patch.object(
                validation_utils, "replace_file_atomic"
            ) as replace_mock:
                errors = commit_files_atomic(
                    [(first, first_temp), (second, second_temp)]
                )
            self.assertEqual(len(errors), 1)
            self.assertIn("文件被占用", errors[0])
            self.assertEqual(first.read_bytes(), first_bytes)
            copy_mock.assert_not_called()
            replace_mock.assert_not_called()

    def test_workbook_save_reports_readonly_target(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "cases.xlsx"
            workbook = build_workbook_from_ir(valid_ir())
            with mock.patch.object(
                validation_utils, "_is_readonly_or_unwritable", return_value=True
            ), mock.patch.object(
                render_excel_cases.os,
                "replace",
                side_effect=PermissionError(13, "denied", str(path)),
            ):
                path.write_bytes(b"old")
                with self.assertRaises(PermissionError) as context:
                    save_workbook_atomic(workbook, path)
            self.assertIn("文件不可写", str(context.exception))
            self.assertEqual(path.read_bytes(), b"old")
            leftovers = [p.name for p in Path(directory).iterdir() if p.name != path.name]
            self.assertEqual(leftovers, [])


class RenderFailureHintTests(unittest.TestCase):
    """Scenario 5 tail: rollback-failure hints and temporary IR retention."""

    def _render_failure(self, rollback_fails: bool):
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            baseline = directory_path / "ir.json"
            baseline.write_text(json.dumps(valid_ir(), ensure_ascii=False), encoding="utf-8")
            markdown = directory_path / "cases.md"
            excel = directory_path / "cases.xlsx"
            excel.write_bytes(b"old")
            if not rollback_fails:
                # A pre-existing first target rolls back by restoring its backup,
                # so only the never-existed case reaches the unlink-based rollback.
                markdown.write_text("旧 Markdown", encoding="utf-8")

            real_replace = validation_utils.replace_file_atomic

            def flaky_replace(source, target):
                # Staging also goes through replace_file_atomic, so fail on the
                # commit of the Excel target instead of counting calls.
                if Path(target) == excel:
                    raise PermissionError(13, "locked", str(target))
                return real_replace(source, target)

            argv = [
                "--baseline",
                str(baseline),
                "--markdown",
                str(markdown),
                "--excel",
                str(excel),
                "--force",
            ]
            stderr = io.StringIO()
            with mock.patch.object(
                validation_utils, "replace_file_atomic", side_effect=flaky_replace
            ):
                if rollback_fails:
                    original_unlink = Path.unlink

                    def failing_unlink(self, missing_ok=False):
                        if self.name == "cases.md":
                            raise OSError("回滚失败模拟")
                        return original_unlink(self, missing_ok=missing_ok)

                    with mock.patch.object(
                        Path, "unlink", failing_unlink
                    ), redirect_stderr(stderr):
                        code = render_cases_main(argv)
                else:
                    with redirect_stderr(stderr):
                        code = render_cases_main(argv)
            return code, stderr.getvalue(), baseline.exists()

    def test_failure_without_rollback_error_keeps_temp_ir(self):
        code, stderr, baseline_exists = self._render_failure(rollback_fails=False)
        self.assertEqual(code, 1)
        self.assertIn("其余目标文件均未变更", stderr)
        self.assertIn("临时 IR 已保留", stderr)
        self.assertTrue(baseline_exists)

    def test_failure_with_rollback_error_reports_manual_restore(self):
        code, stderr, baseline_exists = self._render_failure(rollback_fails=True)
        self.assertEqual(code, 1)
        self.assertIn("回滚失败", stderr)
        self.assertIn("临时 IR 仍保留", stderr)
        self.assertTrue(baseline_exists)

    def _sync_failure(self, rollback_fails: bool):
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            baseline = directory_path / "ir.json"
            baseline.write_text(json.dumps(valid_ir(), ensure_ascii=False), encoding="utf-8")
            markdown = directory_path / "cases.md"
            excel = directory_path / "cases.xlsx"
            self.assertEqual(
                render_cases_main(
                    [
                        "--baseline",
                        str(baseline),
                        "--markdown",
                        str(markdown),
                        "--excel",
                        str(excel),
                    ]
                ),
                0,
            )
            markdown.write_text(
                markdown.read_text(encoding="utf-8").replace(
                    "合法手机号", "非法手机号"
                ),
                encoding="utf-8",
            )
            real_replace = validation_utils.replace_file_atomic

            def flaky_replace(source, target):
                if Path(target) == excel:
                    raise PermissionError(13, "locked", str(target))
                return real_replace(source, target)

            stderr = io.StringIO()
            with mock.patch.object(
                validation_utils, "replace_file_atomic", side_effect=flaky_replace
            ):
                if rollback_fails:
                    # Both targets exist, so rollback restores backups through
                    # os.replace; fail only that second replace of the Markdown.
                    real_os_replace = os.replace
                    seen = {"count": 0}

                    def failing_replace(source, target):
                        if Path(target) == markdown:
                            seen["count"] += 1
                            if seen["count"] == 2:
                                raise OSError("回滚失败模拟")
                        return real_os_replace(source, target)

                    with mock.patch.object(
                        validation_utils.os, "replace", failing_replace
                    ), redirect_stderr(stderr):
                        code = sync_artifacts_main(
                            ["--from-markdown", str(markdown), "--excel", str(excel)]
                        )
                else:
                    with redirect_stderr(stderr):
                        code = sync_artifacts_main(
                            ["--from-markdown", str(markdown), "--excel", str(excel)]
                        )
            return code, stderr.getvalue()

    def test_sync_failure_without_rollback_error_keeps_original_files(self):
        code, stderr = self._sync_failure(rollback_fails=False)
        self.assertEqual(code, 1)
        self.assertIn("其余目标文件均未变更", stderr)
        self.assertNotIn("回滚失败", stderr)

    def test_sync_failure_with_rollback_error_reports_manual_restore(self):
        code, stderr = self._sync_failure(rollback_fails=True)
        self.assertEqual(code, 1)
        self.assertIn("回滚失败", stderr)
        self.assertIn("请先按上方备份路径手工恢复", stderr)


class InspectSummaryTests(unittest.TestCase):
    """Scenario 6: the read-only inspect summary."""

    def _render(self, directory: Path, ir: dict) -> tuple[Path, Path]:
        baseline = directory / "ir.json"
        baseline.write_text(json.dumps(ir, ensure_ascii=False), encoding="utf-8")
        markdown = directory / "cases.md"
        excel = directory / "cases.xlsx"
        self.assertEqual(
            render_cases_main(
                [
                    "--baseline",
                    str(baseline),
                    "--markdown",
                    str(markdown),
                    "--excel",
                    str(excel),
                ]
            ),
            0,
        )
        return markdown, excel

    def test_single_sources_and_multi_source_sections(self):
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            markdown, excel = self._render(directory_path, pending_ir())
            baseline = directory_path / "ir.json"
            before = {
                path: hashlib.sha256(path.read_bytes()).hexdigest()
                for path in (markdown, excel, baseline)
            }

            for kwargs, expected in (
                ({"markdown_path": markdown}, "=== Markdown ==="),
                ({"excel_path": excel}, "=== Excel ==="),
                ({"baseline_path": baseline}, "=== Baseline IR ==="),
            ):
                with self.subTest(source=expected):
                    lines, errors = inspect_artifacts(**kwargs)
                    self.assertEqual(errors, [])
                    self.assertEqual(lines[0], expected)

            lines, errors = inspect_artifacts(
                markdown_path=markdown, excel_path=excel, baseline_path=baseline
            )
            self.assertEqual(errors, [])
            self.assertEqual(
                [line for line in lines if line.startswith("=== ")],
                ["=== Baseline IR ===", "=== Markdown ===", "=== Excel ==="],
            )
            self.assertIn("工作表：测试用例、生成说明、需求追溯、待确认项", lines)
            for path, digest in before.items():
                self.assertEqual(hashlib.sha256(path.read_bytes()).hexdigest(), digest)

    def test_requires_at_least_one_source(self):
        self.assertEqual(
            inspect_artifacts(), ([], ["必须提供 --markdown、--excel、--xmind 或 --baseline 至少一个。"])
        )

    def _id_line_for(self, count: int) -> str:
        ir = valid_ir()
        base = ir["cases"][0]
        cases = []
        for index in range(1, count + 1):
            case = deepcopy(base)
            case.update({"id": f"TC-ZC-{index:03d}", "title": f"场景 {index}"})
            cases.append(case)
        ir["cases"] = cases
        ir["traceability"][0]["case_ids"] = [case["id"] for case in cases]
        with tempfile.TemporaryDirectory() as directory:
            baseline = Path(directory) / "ir.json"
            baseline.write_text(json.dumps(ir, ensure_ascii=False), encoding="utf-8")
            lines, errors = inspect_artifacts(baseline_path=baseline)
        self.assertEqual(errors, [])
        return next(line for line in lines if line.startswith("用例 ID："))

    def test_thirty_ids_are_listed_in_full(self):
        id_line = self._id_line_for(30)
        self.assertNotIn("…", id_line)
        self.assertIn("TC-ZC-001、TC-ZC-002", id_line)
        self.assertIn("TC-ZC-029、TC-ZC-030", id_line)
        self.assertIn("TC-ZC-015", id_line)
        self.assertTrue(id_line.endswith("TC-ZC-030"))

    def test_id_list_truncates_beyond_thirty(self):
        id_line = self._id_line_for(31)
        self.assertIn("TC-ZC-001、TC-ZC-002、TC-ZC-003、TC-ZC-004、TC-ZC-005", id_line)
        self.assertIn("TC-ZC-027、TC-ZC-028、TC-ZC-029、TC-ZC-030、TC-ZC-031", id_line)
        self.assertIn("（共 31 条）", id_line)
        self.assertNotIn("TC-ZC-015", id_line)

    def test_ids_expand_hits_and_report_misses(self):
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            markdown, _ = self._render(directory_path, valid_ir())
            lines, errors = inspect_artifacts(
                markdown_path=markdown, ids=["TC-ZC-001", "TC-MISSING"]
            )
        self.assertEqual(errors, [])
        self.assertIn("--- TC-ZC-001 ---", lines)
        self.assertIn("未找到用例: TC-MISSING", lines)

    def test_ids_detail_includes_pre_operations_and_test_data(self):
        with tempfile.TemporaryDirectory() as directory:
            markdown, _ = self._render(Path(directory), valid_ir())
            lines, errors = inspect_artifacts(markdown_path=markdown, ids=["TC-ZC-001"])
        self.assertEqual(errors, [])
        positions = [
            next(index for index, line in enumerate(lines) if line.startswith(label + "："))
            for label in ("前置操作", "测试数据", "测试步骤", "预期结果", "后置操作")
        ]
        self.assertEqual(positions, sorted(positions))
        self.assertIn("前置操作：用户未注册。", lines)
        self.assertIn("测试数据：手机号: <测试手机号>", lines)

    def test_markdown_reports_coverage_field_when_present_or_empty(self):
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            baseline = directory_path / "ir.json"
            baseline.write_text(json.dumps(valid_ir(), ensure_ascii=False), encoding="utf-8")
            markdown = directory_path / "cases.md"
            self.assertEqual(
                render_cases_main(
                    ["--baseline", str(baseline), "--markdown", str(markdown)]
                ),
                0,
            )
            lines, errors = inspect_artifacts(markdown_path=markdown)
            omitted_cov = directory_path / "omitted_cov.md"
            ir_no_cov = valid_ir()
            ir_no_cov["meta"]["coverage"] = ""
            omitted_cov.write_text(
                render_markdown(normalize_baseline(ir_no_cov)), encoding="utf-8"
            )
            omitted_lines, omitted_errors = inspect_artifacts(markdown_path=omitted_cov)
        self.assertEqual(errors, [])
        self.assertIn("覆盖范围：覆盖注册主流程", lines)
        self.assertEqual(omitted_errors, [])
        self.assertIn("覆盖范围：（空）", omitted_lines)

    def test_summary_reports_notes_and_full_pending_quadruple(self):
        ir = pending_ir()
        ir["meta"]["notes"] = "第一行\n第二行"
        lines = case_baseline._inspect_summary(ir, "Baseline IR", [])
        self.assertIn("补充说明：第一行\n第二行", lines)
        self.assertIn(
            "待确认 TRACE-REG-Q01（注册需求.md｜1.2 超时）："
            "未明确=超时行为未定义｜假设=暂按失败处理｜问题=超时是否重试？",
            lines,
        )

    def test_summary_notes_fallback_per_source(self):
        ir = pending_ir()
        ir["meta"]["notes"] = ""
        self.assertIn("补充说明：（空）", case_baseline._inspect_summary(ir, "Excel", []))
        self.assertIn("补充说明：（空）", case_baseline._inspect_summary(ir, "Markdown", []))

    def test_summary_reports_priority_and_polarity(self):
        lines = case_baseline._inspect_summary(valid_ir_two_cases(), "Baseline IR", [])
        self.assertIn("按优先级：P0 1 · P1 1", lines)
        self.assertIn("按用例性质：正向 1 · 反向 1", lines)
        empty = valid_ir()
        empty["cases"] = []
        empty["traceability"] = []
        empty_lines = case_baseline._inspect_summary(empty, "Baseline IR", [])
        self.assertIn("按优先级：（无）", empty_lines)
        self.assertIn("按用例性质：（无）", empty_lines)

    def test_markdown_design_method_hint(self):
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            markdown, _ = self._render(directory_path, valid_ir())
            lines, errors = inspect_artifacts(markdown_path=markdown, ids=["TC-ZC-001"])
        self.assertEqual(errors, [])
        self.assertIn("用例类型：功能测试；设计方法：等价类划分", lines)

        ir_no_dm = valid_ir()
        ir_no_dm["cases"][0]["design_method"] = ""
        omitted_lines = case_baseline._inspect_summary(ir_no_dm, "Markdown", ["TC-ZC-001"])
        self.assertIn("用例类型：功能测试；设计方法：（空）", omitted_lines)

    def test_merged_three_sources_single_block(self):
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            markdown, excel = self._render(directory_path, pending_ir())
            baseline = directory_path / "ir.json"
            lines, errors = inspect_artifacts(
                markdown_path=markdown,
                excel_path=excel,
                baseline_path=baseline,
                ids=["TC-ZC-001"],
                trace_ids=["TRACE-REG-001"],
                merged=True,
            )
        self.assertEqual(errors, [])
        self.assertEqual(
            [line for line in lines if line.startswith("=== ")],
            ["=== 合并摘要（Markdown + Excel + Baseline IR） ==="],
        )
        self.assertIn("工作表：测试用例、生成说明、需求追溯、待确认项", lines)
        self.assertIn("覆盖范围：覆盖注册主流程", lines)
        self.assertIn("补充说明：基于需求文档生成", lines)
        self.assertIn("按模块：注册模块(1)", lines)
        self.assertIn("用例类型：功能测试；设计方法：等价类划分", lines)
        self.assertEqual(lines.count("--- TC-ZC-001 ---"), 1)
        self.assertEqual(lines.count("--- TRACE-REG-001 ---"), 1)
        self.assertFalse(any("警告：" in line for line in lines))

    def test_merged_excel_restores_module_and_matches_baseline_ir(self):
        ir = valid_ir()
        ir["cases"][0]["title"] = "合法手机号注册成功"
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            _, excel = self._render(directory_path, ir)
            baseline = directory_path / "ir.json"
            lines, errors = inspect_artifacts(
                excel_path=excel, baseline_path=baseline, merged=True
            )
        self.assertEqual(errors, [])
        self.assertEqual(lines[0], "=== 合并摘要（Excel + Baseline IR） ===")
        self.assertIn("按模块：注册模块(1)", lines)

    def test_merged_warns_on_cross_source_mismatch(self):
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            markdown, _ = self._render(directory_path, valid_ir())
            baseline = directory_path / "ir.json"
            other = valid_ir()
            other["meta"]["requirement_name"] = "注册二"
            other["meta"].pop("title")
            baseline.write_text(json.dumps(other, ensure_ascii=False), encoding="utf-8")
            lines, errors = inspect_artifacts(
                markdown_path=markdown, baseline_path=baseline, merged=True
            )
        self.assertEqual(errors, [])
        self.assertTrue(
            any(
                line.startswith("警告：跨源摘要不一致（") and "需求名称" in line
                for line in lines
            ),
            lines,
        )

    def test_merged_single_source_degrades_to_plain_summary(self):
        with tempfile.TemporaryDirectory() as directory:
            markdown, _ = self._render(Path(directory), valid_ir())
            lines, errors = inspect_artifacts(markdown_path=markdown, merged=True)
        self.assertEqual(errors, [])
        self.assertEqual(lines[0], "=== Markdown ===")

    def test_merged_markdown_excel_fills_missing_fields(self):
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            markdown, excel = self._render(directory_path, pending_ir())
            lines, errors = inspect_artifacts(
                markdown_path=markdown,
                excel_path=excel,
                ids=["TC-ZC-001"],
                merged=True,
            )
        self.assertEqual(errors, [])
        self.assertEqual(lines[0], "=== 合并摘要（Markdown + Excel） ===")
        self.assertIn("工作表：测试用例、生成说明、需求追溯、待确认项", lines)
        self.assertIn("覆盖范围：覆盖注册主流程", lines)
        self.assertIn("补充说明：基于需求文档生成", lines)
        self.assertIn("用例类型：功能测试；设计方法：等价类划分", lines)

    def test_merged_markdown_ir_uses_ir_meta_and_design_method(self):
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            markdown, _ = self._render(directory_path, valid_ir())
            baseline = directory_path / "ir.json"
            lines, errors = inspect_artifacts(
                markdown_path=markdown,
                baseline_path=baseline,
                ids=["TC-ZC-001"],
                merged=True,
            )
        self.assertEqual(errors, [])
        self.assertEqual(lines[0], "=== 合并摘要（Markdown + Baseline IR） ===")
        self.assertIn("补充说明：基于需求文档生成", lines)
        self.assertIn("用例类型：功能测试；设计方法：等价类划分", lines)
        self.assertFalse(any(line.startswith("工作表：") for line in lines))

    def test_single_and_merged_excel_extract_module_from_title_prefix(self):
        ir = valid_ir()
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            _, excel = self._render(directory_path, ir)
            baseline = directory_path / "ir.json"
            single_lines, single_errors = inspect_artifacts(excel_path=excel)
            lines, errors = inspect_artifacts(
                excel_path=excel, baseline_path=baseline, merged=True
            )
        self.assertEqual(single_errors, [])
        self.assertIn("按模块：注册模块(1)", single_lines)
        self.assertEqual(errors, [])
        self.assertIn("按模块：注册模块(1)", lines)

    def test_merged_excel_without_module_prefix_is_rejected(self):
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            ir = valid_ir()
            _, excel = self._render(directory_path, ir)
            workbook = load_workbook(excel)
            workbook["测试用例"]["C3"] = ""
            workbook["测试用例"]["E3"] = "[旧模块] 合法手机号注册成功"
            workbook.save(excel)
            parsed, errors, _ = parse_excel_to_ir(excel)
            file_errors = validate_excel_file(excel)
        self.assertEqual(errors, [])
        self.assertEqual(parsed["cases"][0]["module"], "")
        self.assertTrue(any("module 不能为空" in error for error in file_errors), file_errors)
        self.assertTrue(any("方括号" in error for error in file_errors), file_errors)

    def test_merged_is_read_only(self):
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            markdown, excel = self._render(directory_path, pending_ir())
            baseline = directory_path / "ir.json"
            before = {
                path: hashlib.sha256(path.read_bytes()).hexdigest()
                for path in (markdown, excel, baseline)
            }
            inspect_artifacts(
                markdown_path=markdown,
                excel_path=excel,
                baseline_path=baseline,
                ids=["TC-ZC-001"],
                trace_ids=["TRACE-REG-001"],
                merged=True,
            )
            after = {
                path: hashlib.sha256(path.read_bytes()).hexdigest()
                for path in (markdown, excel, baseline)
            }
        self.assertEqual(before, after)

    def test_trace_ids_expand_covered_pending_and_misses(self):
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            markdown, excel = self._render(directory_path, pending_ir())
            baseline = directory_path / "ir.json"
            before = {
                path: hashlib.sha256(path.read_bytes()).hexdigest()
                for path in (markdown, excel, baseline)
            }
            lines, errors = inspect_artifacts(
                markdown_path=markdown,
                excel_path=excel,
                baseline_path=baseline,
                trace_ids=["TRACE-REG-001", "TRACE-REG-Q01", "TRACE-MISSING"],
            )
            after = {
                path: hashlib.sha256(path.read_bytes()).hexdigest()
                for path in (markdown, excel, baseline)
            }
        self.assertEqual(errors, [])
        self.assertEqual(before, after)
        expected = [
            "--- TRACE-REG-001 ---",
            "状态：已覆盖",
            "来源：注册需求.md",
            "定位：1.1 手机号",
            "规则：手机号必须为11位数字",
            "关联用例：TC-ZC-001",
            "--- TRACE-REG-Q01 ---",
            "状态：待确认",
            "来源：注册需求.md",
            "定位：1.2 超时",
            "未明确项：超时行为未定义",
            "当前测试假设：暂按失败处理",
            "确认问题：超时是否重试？",
            "未找到追溯条目: TRACE-MISSING",
        ]
        for source in ("Markdown", "Excel", "Baseline IR"):
            with self.subTest(source=source):
                start = lines.index(f"=== {source} ===")
                end = next(
                    (
                        index
                        for index in range(start + 1, len(lines))
                        if lines[index].startswith("=== ")
                    ),
                    len(lines),
                )
                block = lines[start:end]
                position = -1
                for line in expected:
                    position = block.index(line, position + 1)
                pending_start = block.index("--- TRACE-REG-Q01 ---")
                pending_end = next(
                    (
                        index
                        for index in range(pending_start + 1, len(block))
                        if block[index].startswith(("--- ", "未找到追溯条目"))
                    ),
                    len(block),
                )
                pending_block = block[pending_start:pending_end]
                self.assertFalse(
                    any(
                        line.startswith(("规则：", "关联用例："))
                        for line in pending_block
                    ),
                    pending_block,
                )

    def test_excel_inspect_reports_module_from_title_prefix(self):
        with tempfile.TemporaryDirectory() as directory:
            _, excel = self._render(Path(directory), valid_ir())
            lines, errors = inspect_artifacts(excel_path=excel)
        self.assertEqual(errors, [])
        self.assertIn("按模块：注册模块(1)", lines)
        self.assertFalse(any("（未标注）" in line for line in lines))

    def test_malformed_refs_do_not_crash(self):
        for refs in ("TRACE-REG-001", 123, None):
            with self.subTest(refs=refs):
                ir = valid_ir()
                ir["cases"][0]["traceability_refs"] = refs
                lines = case_baseline._inspect_summary(ir, "IR", ["TC-ZC-001"])
                self.assertIn("追溯 ID：（无）", lines)

    def test_missing_excel_reports_error(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "missing.xlsx"
            lines, errors = inspect_artifacts(excel_path=path)
        self.assertEqual(lines, [])
        self.assertEqual(len(errors), 1)
        self.assertIn("Excel:", errors[0])
        self.assertIn("文件不存在", errors[0])


class InspectCatalogTests(unittest.TestCase):
    """P0-1: `inspect --list` prints the full case and traceability catalog."""

    def _render(self, directory: Path, ir: dict) -> tuple[Path, Path, Path]:
        baseline = directory / "ir.json"
        baseline.write_text(json.dumps(ir, ensure_ascii=False), encoding="utf-8")
        markdown = directory / "cases.md"
        excel = directory / "cases.xlsx"
        self.assertEqual(
            render_cases_main(
                [
                    "--baseline",
                    str(baseline),
                    "--markdown",
                    str(markdown),
                    "--excel",
                    str(excel),
                ]
            ),
            0,
        )
        return baseline, markdown, excel

    def _write_ir(self, directory: Path, ir: dict) -> Path:
        baseline = directory / "ir.json"
        baseline.write_text(json.dumps(ir, ensure_ascii=False), encoding="utf-8")
        return baseline

    def _section(self, lines: list[str], header: str) -> list[str]:
        start = lines.index(header)
        end = next(
            (
                index
                for index in range(start + 1, len(lines))
                if lines[index].startswith("===")
            ),
            len(lines),
        )
        return lines[start + 1 : end]

    def test_merged_signature_counts_ignore_case_order(self):
        first = valid_ir_two_cases()
        second = valid_ir_two_cases()
        second["cases"].reverse()
        lines = case_baseline._merged_sources(
            [("Markdown", first), ("Excel", second)], None, [], None
        )
        self.assertFalse(
            any(line.startswith("警告：跨源摘要不一致") for line in lines), lines
        )

    def test_merged_signature_flags_module_type_priority_and_polarity(self):
        for field, label in (
            ("module", "按模块"),
            ("type", "按用例类型"),
            ("priority", "按优先级"),
            ("polarity", "按用例性质"),
        ):
            with self.subTest(field=field):
                base = valid_ir_two_cases()
                other = valid_ir_two_cases()
                other["cases"][1][field] = "差异值"
                lines = case_baseline._merged_sources(
                    [("Markdown", base), ("Excel", other)], None, [], None
                )
                self.assertTrue(
                    any(
                        line.startswith("警告：跨源摘要不一致（") and label in line
                        for line in lines
                    ),
                    (field, lines),
                )

    def test_merged_summary_reports_priority_and_polarity(self):
        lines = case_baseline._merged_sources(
            [("Markdown", valid_ir_two_cases()), ("Excel", valid_ir_two_cases())],
            None,
            [],
            None,
        )
        self.assertIn("按优先级：P0 1 · P1 1", lines)
        self.assertIn("按用例性质：正向 1 · 反向 1", lines)

    def test_inspect_list_module_cell_includes_group_when_present(self):
        ir = valid_ir()
        ir["cases"][0]["group"] = "示例功能"
        with tempfile.TemporaryDirectory() as directory:
            baseline = self._write_ir(Path(directory), ir)
            lines, errors = inspect_artifacts(baseline_path=baseline, list_catalog=True)
        self.assertEqual(errors, [])
        self.assertEqual(
            self._section(lines, "=== 用例目录 ==="),
            ["TC-ZC-001 | 注册模块 / 示例功能 | 功能测试 | P0 | 合法手机号注册成功"],
        )

    def test_inspect_list_module_cell_omits_empty_group(self):
        with tempfile.TemporaryDirectory() as directory:
            baseline = self._write_ir(Path(directory), valid_ir())
            lines, errors = inspect_artifacts(baseline_path=baseline, list_catalog=True)
        self.assertEqual(errors, [])
        self.assertEqual(
            self._section(lines, "=== 用例目录 ==="),
            ["TC-ZC-001 | 注册模块 | 功能测试 | P0 | 合法手机号注册成功"],
        )
        self.assertEqual(
            case_baseline._case_module_cell({"module": "", "group": "示例功能"}),
            "示例功能",
        )
        self.assertEqual(case_baseline._case_module_cell({"module": "", "group": ""}), "")

    def test_placeholder_token_boundaries_and_case_normalization(self):
        find = case_baseline._find_placeholder_token
        for text, expected in (
            ("[待确认] 手机号规则", "[待确认]"),
            ("待补充超时说明", "待补充"),
            ("[待确认] 与 TODO 并存", "[待确认]"),
            ("TODO", "TODO"),
            ("todo", "TODO"),
            ("Tbd", "TBD"),
            ("TODO:", "TODO"),
            ("TODO1", "TODO"),
            ("TBD2", "TBD"),
            ("TODO_K_MENU_CODE", "TODO"),
        ):
            with self.subTest(text=text):
                self.assertEqual(find(text), expected)
                self.assertTrue(case_baseline._contains_placeholder_token(text))
        for text in ("MASTODON", "PHOTODOC", "TODOS", "ATBD"):
            with self.subTest(text=text):
                self.assertIsNone(find(text))
                self.assertFalse(case_baseline._contains_placeholder_token(text))

    def test_markdown_single_source_lists_full_catalog(self):
        with tempfile.TemporaryDirectory() as directory:
            _, markdown, _ = self._render(Path(directory), valid_ir())
            lines, errors = inspect_artifacts(markdown_path=markdown, list_catalog=True)
        self.assertEqual(errors, [])
        self.assertEqual(
            self._section(lines, "=== 用例目录 ==="),
            ["TC-ZC-001 | 注册模块 | 功能测试 | P0 | 合法手机号注册成功"],
        )
        self.assertEqual(
            self._section(lines, "=== 追溯目录 ==="),
            ["TRACE-REG-001 | 已覆盖 | TC-ZC-001"],
        )

    def test_excel_single_source_lists_fixed_five_columns(self):
        with tempfile.TemporaryDirectory() as directory:
            _, _, excel = self._render(Path(directory), valid_ir())
            lines, errors = inspect_artifacts(excel_path=excel, list_catalog=True)
        self.assertEqual(errors, [])
        self.assertEqual(
            self._section(lines, "=== 用例目录 ==="),
            ["TC-ZC-001 | 注册模块 | 功能测试 | P0 | 合法手机号注册成功"],
        )

    def test_case_detail_includes_module_group_and_polarity(self):
        ir = valid_ir()
        ir["cases"][0].update({"group": "示例功能", "polarity": "正向"})
        with tempfile.TemporaryDirectory() as directory:
            baseline, markdown, excel = self._render(Path(directory), ir)
            baseline_lines, baseline_errors = inspect_artifacts(
                baseline_path=baseline, ids=["TC-ZC-001"]
            )
            markdown_lines, markdown_errors = inspect_artifacts(
                markdown_path=markdown, ids=["TC-ZC-001"]
            )
            excel_lines, excel_errors = inspect_artifacts(
                excel_path=excel, ids=["TC-ZC-001"]
            )
            merged_lines, merged_errors = inspect_artifacts(
                excel_path=excel,
                baseline_path=baseline,
                merged=True,
                ids=["TC-ZC-001"],
            )
        self.assertEqual(baseline_errors, [])
        self.assertEqual(markdown_errors, [])
        self.assertEqual(excel_errors, [])
        self.assertEqual(merged_errors, [])
        expected = "模块：注册模块；子模块：示例功能；用例性质：正向"
        self.assertIn(expected, baseline_lines)
        self.assertIn(expected, markdown_lines)
        self.assertIn(expected, excel_lines)
        self.assertIn(expected, merged_lines)

    def test_merged_excel_and_ir_uses_known_empty_group_without_excel_hint(self):
        ir = valid_ir()
        ir["cases"][0]["group"] = ""
        with tempfile.TemporaryDirectory() as directory:
            baseline, _markdown, excel = self._render(Path(directory), ir)
            lines, errors = inspect_artifacts(
                excel_path=excel,
                baseline_path=baseline,
                merged=True,
                ids=["TC-ZC-001"],
            )
        self.assertEqual(errors, [])
        self.assertIn("模块：注册模块；子模块：（无）；用例性质：正向", lines)
        self.assertFalse(any("不含子模块" in line for line in lines), lines)

    def test_markdown_and_baseline_single_source_use_empty_group_label(self):
        ir = valid_ir()
        ir["cases"][0]["group"] = ""
        with tempfile.TemporaryDirectory() as directory:
            baseline, markdown, _excel = self._render(Path(directory), ir)
            markdown_lines, markdown_errors = inspect_artifacts(
                markdown_path=markdown, ids=["TC-ZC-001"]
            )
            baseline_lines, baseline_errors = inspect_artifacts(
                baseline_path=baseline, ids=["TC-ZC-001"]
            )
        self.assertEqual(markdown_errors, [])
        self.assertEqual(baseline_errors, [])
        expected = "模块：注册模块；子模块：（无）；用例性质：正向"
        self.assertIn(expected, markdown_lines)
        self.assertIn(expected, baseline_lines)

    def test_draft_inspect_summary_reports_draft_traceability(self):
        ir = valid_ir()
        ir["traceability"][0]["status"] = " 待覆盖 "
        ir["traceability"][0].pop("case_ids")
        lines = case_baseline._inspect_summary(ir, "Baseline IR", [], list_catalog=False)
        self.assertIn("已覆盖追溯：0 条；待覆盖（起草态）：1 条；待确认：0 条", lines)

    def test_merged_inspect_signatures_normalize_malformed_refs(self):
        markdown_ir = valid_ir()
        excel_ir = valid_ir()
        baseline_ir = valid_ir()
        baseline_ir["traceability"][0]["status"] = " 待覆盖 "
        baseline_ir["traceability"][0].pop("case_ids")
        baseline_ir["cases"][0]["traceability_refs"] = [None, " TRACE-REG-001 "]
        lines = case_baseline._merged_sources(
            [
                ("Markdown", markdown_ir),
                ("Excel", excel_ir),
                ("Baseline IR", baseline_ir),
            ],
            None,
            [],
            None,
        )
        self.assertFalse(any(line.startswith("警告：跨源摘要不一致") for line in lines), lines)
        baseline_ir["cases"][0]["traceability_refs"] = "TRACE-REG-001"
        lines = case_baseline._merged_sources(
            [("Markdown", markdown_ir), ("Excel", excel_ir), ("Baseline IR", baseline_ir)],
            None,
            [],
            None,
        )
        self.assertTrue(any(line.startswith("警告：跨源摘要不一致") for line in lines), lines)

    def test_merged_inspect_flags_orphan_draft_traceability(self):
        markdown_ir = valid_ir()
        excel_ir = valid_ir()
        baseline_ir = valid_ir()
        baseline_ir["traceability"][0]["status"] = "待覆盖"
        baseline_ir["traceability"][0].pop("case_ids", None)
        baseline_ir["cases"][0]["traceability_refs"] = []
        lines = case_baseline._merged_sources(
            [
                ("Markdown", markdown_ir),
                ("Excel", excel_ir),
                ("Baseline IR", baseline_ir),
            ],
            None,
            [],
            None,
        )
        self.assertIn(
            "警告：跨源摘要不一致（已覆盖追溯数）。",
            lines,
        )

    def test_baseline_ir_sorts_tree_order_and_derives_case_ids(self):
        with tempfile.TemporaryDirectory() as directory:
            baseline = self._write_ir(Path(directory), interleaved_ir())
            lines, errors = inspect_artifacts(baseline_path=baseline, list_catalog=True)
        self.assertEqual(errors, [])
        self.assertEqual(
            [row.split(" | ")[0] for row in self._section(lines, "=== 用例目录 ===")],
            ["TC-ZC-001", "TC-ZC-003", "TC-ZC-002"],
        )
        self.assertEqual(
            self._section(lines, "=== 追溯目录 ==="),
            ["TRACE-REG-001 | 待覆盖 | TC-ZC-001、TC-ZC-003、TC-ZC-002"],
        )

    def test_baseline_ir_keeps_declared_case_ids(self):
        ir = interleaved_ir()
        ir["traceability"][0]["case_ids"] = ["TC-ZC-002"]
        with tempfile.TemporaryDirectory() as directory:
            baseline = self._write_ir(Path(directory), ir)
            lines, errors = inspect_artifacts(baseline_path=baseline, list_catalog=True)
        self.assertEqual(errors, [])
        self.assertEqual(
            self._section(lines, "=== 追溯目录 ==="),
            ["TRACE-REG-001 | 待覆盖 | TC-ZC-002"],
        )

    def test_merged_markdown_and_excel_lists_catalog_once(self):
        with tempfile.TemporaryDirectory() as directory:
            _, markdown, excel = self._render(Path(directory), valid_ir_two_cases())
            lines, errors = inspect_artifacts(
                markdown_path=markdown,
                excel_path=excel,
                merged=True,
                list_catalog=True,
            )
        self.assertEqual(errors, [])
        self.assertEqual(
            [line for line in lines if line.startswith("=== ")],
            ["=== 合并摘要（Markdown + Excel） ===", "=== 用例目录 ===", "=== 追溯目录 ==="],
        )
        self.assertEqual(
            self._section(lines, "=== 用例目录 ==="),
            [
                "TC-ZC-001 | 注册模块 | 功能测试 | P0 | 合法手机号注册成功",
                "TC-ZC-002 | 注册模块 | 功能测试 | P1 | 错误手机号注册失败",
            ],
        )
        self.assertEqual(
            self._section(lines, "=== 追溯目录 ==="),
            ["TRACE-REG-001 | 已覆盖 | TC-ZC-001、TC-ZC-002"],
        )

    def test_merged_excel_module_matches_baseline_ir(self):
        ir = valid_ir()
        with tempfile.TemporaryDirectory() as directory:
            baseline, _, excel = self._render(Path(directory), ir)
            lines, errors = inspect_artifacts(
                excel_path=excel,
                baseline_path=baseline,
                merged=True,
                list_catalog=True,
            )
        self.assertEqual(errors, [])
        self.assertEqual(
            self._section(lines, "=== 用例目录 ==="),
            ["TC-ZC-001 | 注册模块 | 功能测试 | P0 | 合法手机号注册成功"],
        )

    def test_catalog_lists_more_than_thirty_cases_in_full(self):
        ir = valid_ir()
        base = ir["cases"][0]
        cases = []
        for index in range(1, 36):
            case = deepcopy(base)
            case.update({"id": f"TC-ZC-{index:03d}", "title": f"场景 {index}"})
            cases.append(case)
        ir["cases"] = cases
        ir["traceability"][0]["case_ids"] = []
        with tempfile.TemporaryDirectory() as directory:
            baseline = self._write_ir(Path(directory), ir)
            lines, errors = inspect_artifacts(baseline_path=baseline, list_catalog=True)
        self.assertEqual(errors, [])
        rows = self._section(lines, "=== 用例目录 ===")
        self.assertEqual(len(rows), 35)
        self.assertFalse(any("…" in row for row in rows))
        self.assertEqual(rows[0].split(" | ")[0], "TC-ZC-001")
        self.assertEqual(rows[-1].split(" | ")[0], "TC-ZC-035")
        trace_row = self._section(lines, "=== 追溯目录 ===")[0]
        self.assertIn("TC-ZC-015", trace_row)
        self.assertTrue(trace_row.endswith("TC-ZC-035"))

    def test_catalog_precedes_requested_details(self):
        with tempfile.TemporaryDirectory() as directory:
            baseline, markdown, _ = self._render(Path(directory), valid_ir())
            lines, errors = inspect_artifacts(
                markdown_path=markdown,
                baseline_path=baseline,
                merged=True,
                ids=["TC-ZC-001"],
                trace_ids=["TRACE-REG-001"],
                list_catalog=True,
            )
        self.assertEqual(errors, [])
        positions = {
            label: lines.index(label)
            for label in (
                "=== 用例目录 ===",
                "=== 追溯目录 ===",
                "--- TC-ZC-001 ---",
                "--- TRACE-REG-001 ---",
            )
        }
        self.assertLess(positions["=== 用例目录 ==="], positions["=== 追溯目录 ==="])
        self.assertLess(positions["=== 追溯目录 ==="], positions["--- TC-ZC-001 ---"])
        self.assertLess(positions["--- TC-ZC-001 ---"], positions["--- TRACE-REG-001 ---"])

    def test_pending_entry_lists_no_cases(self):
        for with_case_ids in (False, True):
            with self.subTest(with_case_ids=with_case_ids):
                ir = pending_ir()
                if with_case_ids:
                    ir["traceability"][1]["case_ids"] = ["TC-ZC-001"]
                with tempfile.TemporaryDirectory() as directory:
                    baseline = self._write_ir(Path(directory), ir)
                    lines, errors = inspect_artifacts(
                        baseline_path=baseline, list_catalog=True
                    )
                self.assertEqual(errors, [])
                self.assertIn(
                    "TRACE-REG-Q01 | 待确认 | （无）",
                    self._section(lines, "=== 追溯目录 ==="),
                )

    def test_retained_ir_without_case_ids_derives_deduped_in_order(self):
        ir = valid_ir_two_cases()
        ir["traceability"][0].pop("case_ids")
        ir["cases"][1]["traceability_refs"] = ["TRACE-REG-001", "TRACE-REG-001"]
        with tempfile.TemporaryDirectory() as directory:
            baseline = self._write_ir(Path(directory), ir)
            lines, errors = inspect_artifacts(baseline_path=baseline, list_catalog=True)
        self.assertEqual(errors, [])
        self.assertEqual(
            self._section(lines, "=== 追溯目录 ==="),
            ["TRACE-REG-001 | 已覆盖 | TC-ZC-001、TC-ZC-002"],
        )

    def test_merged_excel_trace_source_derives_in_source_order(self):
        ir = valid_ir()
        base = ir["cases"][0]
        specs = (
            ("模块甲", "功能测试", "场景一"),
            ("模块甲", "回归测试", "场景二"),
            ("模块乙", "功能测试", "场景三"),
        )
        cases = []
        for index, (module, type_name, title) in enumerate(specs, start=1):
            case = deepcopy(base)
            case.update(
                {
                    "id": f"TC-DM-{index:03d}",
                    "module": module,
                    "type": type_name,
                    "title": title,
                    "traceability_refs": ["TRACE-1"],
                }
            )
            cases.append(case)
        ir["cases"] = cases
        ir["traceability"] = [
            {
                "id": "TRACE-1",
                "source": "需求.md",
                "location": "1 规则",
                "rule": "示例规则",
                "status": "已覆盖",
                "case_ids": [case["id"] for case in cases],
            }
        ]
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            workbook_path = directory_path / "cases.xlsx"
            save_workbook_atomic(build_workbook_from_ir(ir), workbook_path)
            workbook = load_workbook(workbook_path)
            sheet = workbook["需求追溯"]
            sheet.delete_rows(3, sheet.max_row - 2)
            workbook.save(workbook_path)
            workbook.close()

            baseline_ir = deepcopy(ir)
            baseline_ir["traceability"][0].pop("case_ids")
            baseline = self._write_ir(directory_path, baseline_ir)
            lines, errors = inspect_artifacts(
                excel_path=workbook_path,
                baseline_path=baseline,
                merged=True,
                list_catalog=True,
            )
        self.assertEqual(errors, [])
        self.assertEqual(
            [row.split(" | ")[0] for row in self._section(lines, "=== 用例目录 ===")],
            ["TC-DM-001", "TC-DM-002", "TC-DM-003"],
        )
        self.assertEqual(
            self._section(lines, "=== 追溯目录 ==="),
            ["TRACE-1 | 已覆盖 | TC-DM-001、TC-DM-002、TC-DM-003"],
        )

    def test_cli_accepts_list_flag(self):
        with tempfile.TemporaryDirectory() as directory:
            baseline = self._write_ir(Path(directory), valid_ir())
            stdout = io.StringIO()
            with redirect_stdout(stdout), redirect_stderr(io.StringIO()):
                code = case_baseline.main(
                    ["inspect", "--baseline", str(baseline), "--list"]
                )
        self.assertEqual(code, 0)
        output = stdout.getvalue()
        self.assertIn("=== 用例目录 ===\nTC-ZC-001", output)
        self.assertIn("=== 追溯目录 ===\nTRACE-REG-001", output)


class IdCommandGuardTests(unittest.TestCase):
    """P0-2: assign-ids/renumber guards and the render_cases writeback hint."""

    def _write(self, directory: Path, ir: dict) -> Path:
        baseline = directory / "ir.json"
        baseline.write_text(json.dumps(ir, ensure_ascii=False), encoding="utf-8")
        return baseline

    def _run(self, argv: list[str]) -> tuple[int, str, str]:
        stdout = io.StringIO()
        stderr = io.StringIO()
        with redirect_stdout(stdout), redirect_stderr(stderr):
            code = case_baseline.main(argv)
        return code, stdout.getvalue(), stderr.getvalue()

    def _assert_blocked(self, mutate, expected: str) -> None:
        ir = valid_ir_two_cases()
        mutate(ir)
        with tempfile.TemporaryDirectory() as directory:
            baseline = self._write(Path(directory), ir)
            digest = hashlib.sha256(baseline.read_bytes()).hexdigest()
            code, _, stderr = self._run(["renumber", "--baseline", str(baseline)])
            self.assertEqual(code, 1)
            self.assertIn(expected, stderr)
            self.assertEqual(hashlib.sha256(baseline.read_bytes()).hexdigest(), digest)

    def test_renumber_rejects_empty_placeholder_invalid_and_duplicate(self):
        cases = (
            (lambda ir: ir["cases"][1].update({"id": ""}), "缺少用例 ID"),
            (lambda ir: ir["cases"][1].update({"id": "TC-NEW"}), "缺少用例 ID"),
            (lambda ir: ir["cases"][1].update({"id": "TC ZC 002"}), "含非法字符"),
            (lambda ir: ir["cases"][1].update({"id": "TC-ZC-001"}), "用例 ID 重复"),
        )
        for mutate, expected in cases:
            with self.subTest(expected=expected):
                self._assert_blocked(mutate, expected)

    def test_renumber_rejects_non_standard_case_ids(self):
        ir = interleaved_ir()
        ir["cases"][0]["id"] = "CUSTOM"
        with tempfile.TemporaryDirectory() as directory:
            baseline = self._write(Path(directory), ir)
            digest = hashlib.sha256(baseline.read_bytes()).hexdigest()
            code, _, stderr = self._run(["renumber", "--baseline", str(baseline)])
            self.assertEqual(code, 1)
            self.assertIn("不符合格式", stderr)
            self.assertEqual(hashlib.sha256(baseline.read_bytes()).hexdigest(), digest)

    def test_renumber_rejects_dict_traceability(self):
        self._assert_blocked(
            lambda ir: ir.__setitem__("traceability", {"TRACE-REG-001": {}}),
            "traceability 必须是数组",
        )

    def test_assign_ids_rejects_malformed_id_prefix(self):
        ir = valid_ir()
        ir["cases"][0]["id"] = "TC-NEW"
        with tempfile.TemporaryDirectory() as directory:
            baseline = self._write(Path(directory), ir)
            digest = hashlib.sha256(baseline.read_bytes()).hexdigest()
            code, _, stderr = self._run(
                ["assign-ids", "--baseline", str(baseline), "--id-prefix", "BAD"]
            )
            self.assertEqual(code, 1)
            self.assertIn("id-prefix", stderr)
            self.assertEqual(hashlib.sha256(baseline.read_bytes()).hexdigest(), digest)

    def test_renumber_single_prefix_uses_tree_order_and_prints_changes(self):
        ir = interleaved_ir()
        ir["cases"][0]["id"] = "TC-FO-007"
        ir["cases"][1]["id"] = "TC-BA-003"
        ir["cases"][2]["id"] = "TC-FO-009"
        with tempfile.TemporaryDirectory() as directory:
            baseline = self._write(Path(directory), ir)
            code, stdout, _ = self._run(
                ["renumber", "--baseline", str(baseline), "--id-prefix", "TC-ZC"]
            )
            self.assertEqual(code, 0)
            self.assertIn("已重排 3 条用例 ID，变更 3 条。", stdout)
            self.assertIn("TC-FO-007 -> TC-ZC-001", stdout)
            self.assertIn("TC-FO-009 -> TC-ZC-002", stdout)
            self.assertIn("TC-BA-003 -> TC-ZC-003", stdout)
            written = json.loads(baseline.read_text(encoding="utf-8"))

            code, stdout, _ = self._run(
                ["renumber", "--baseline", str(baseline), "--id-prefix", "TC-ZC"]
            )
            self.assertEqual(code, 0)
            self.assertIn("已重排 3 条用例 ID，变更 0 条。", stdout)
            self.assertNotIn(" -> ", stdout)

        self.assertEqual(
            [case["id"] for case in written["cases"]],
            ["TC-ZC-001", "TC-ZC-002", "TC-ZC-003"],
        )
        self.assertEqual(written["traceability"][0]["case_ids"], [])

    def test_renumber_multi_prefix_counts_each_prefix_by_tree_order(self):
        ir = interleaved_ir()
        ir["cases"][0]["id"] = "TC-AA-005"
        ir["cases"][1]["id"] = "TC-BB-009"
        ir["cases"][2]["id"] = "TC-AA-002"
        with tempfile.TemporaryDirectory() as directory:
            baseline = self._write(Path(directory), ir)
            code, stdout, _ = self._run(["renumber", "--baseline", str(baseline)])
            self.assertEqual(code, 0)
            self.assertIn("已重排 3 条用例 ID，变更 2 条。", stdout)
            self.assertIn("TC-AA-005 -> TC-AA-001", stdout)
            self.assertIn("TC-BB-009 -> TC-BB-001", stdout)
            self.assertNotIn("TC-AA-002 ->", stdout)
            written = json.loads(baseline.read_text(encoding="utf-8"))
        self.assertEqual(
            [case["id"] for case in written["cases"]],
            ["TC-AA-001", "TC-AA-002", "TC-BB-001"],
        )

    def test_assign_ids_rejects_duplicate_and_invalid_ids(self):
        cases = (
            (lambda ir: ir["cases"][1].update({"id": "TC-ZC-001"}), "用例 ID 重复"),
            (lambda ir: ir["cases"][1].update({"id": "TC[ZC]002"}), "含非法字符"),
        )
        for mutate, expected in cases:
            with self.subTest(expected=expected):
                ir = valid_ir_two_cases()
                mutate(ir)
                with tempfile.TemporaryDirectory() as directory:
                    baseline = self._write(Path(directory), ir)
                    digest = hashlib.sha256(baseline.read_bytes()).hexdigest()
                    code, _, stderr = self._run(
                        ["assign-ids", "--baseline", str(baseline)]
                    )
                    self.assertEqual(code, 1)
                    self.assertIn(expected, stderr)
                    self.assertEqual(
                        hashlib.sha256(baseline.read_bytes()).hexdigest(), digest
                    )

    def test_assign_ids_cli_still_assigns_placeholders(self):
        ir = valid_ir()
        ir["cases"][0]["id"] = "TC-NEW"
        with tempfile.TemporaryDirectory() as directory:
            baseline = self._write(Path(directory), ir)
            code, stdout, _ = self._run(
                ["assign-ids", "--baseline", str(baseline), "--id-prefix", "TC-ZC"]
            )
            self.assertEqual(code, 0)
            self.assertIn("已补号 1 条：TC-ZC-001", stdout)
            written = json.loads(baseline.read_text(encoding="utf-8"))
        self.assertEqual(written["cases"][0]["id"], "TC-ZC-001")

    def _render_assign_ids(self, ir: dict) -> tuple[int, str]:
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            baseline = self._write(directory_path, ir)
            stderr = io.StringIO()
            with redirect_stdout(io.StringIO()), redirect_stderr(stderr):
                code = render_cases_main(
                    [
                        "--baseline",
                        str(baseline),
                        "--markdown",
                        str(directory_path / "cases.md"),
                        "--assign-ids",
                        "--id-prefix",
                        "TC-ZC",
                    ]
                )
            return code, stderr.getvalue()

    def test_render_assign_ids_hints_writeback(self):
        ir = valid_ir()
        ir["cases"][0]["id"] = "TC-NEW"
        ir["traceability"][0].update({"status": "待覆盖", "case_ids": []})

        code, stderr = self._render_assign_ids(ir)
        self.assertEqual(code, 0)
        self.assertIn("提示：本次渲染分配了新 ID（TC-ZC-001）", stderr)
        self.assertIn("assign-ids", stderr)

    def test_render_assign_ids_hints_nothing_when_no_id_assigned(self):
        code, stderr = self._render_assign_ids(valid_ir())
        self.assertEqual(code, 0)
        self.assertNotIn("本次渲染分配了新 ID", stderr)

    def test_render_rejects_non_iterable_cases_without_crashing(self):
        ir = valid_ir()
        ir["cases"] = 123
        code, stderr = self._render_assign_ids(ir)
        self.assertEqual(code, 1)
        self.assertIn("cases 必须为非空数组", stderr)


class OpenpyxlBlockedInspectTests(unittest.TestCase):
    """Scenario 7: inspect must work without openpyxl except for --excel."""

    def test_inspect_markdown_and_baseline_without_openpyxl(self):
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            blocker = directory_path / "blocker"
            blocker.mkdir()
            (blocker / "sitecustomize.py").write_text(
                "import sys\n"
                "\n"
                "class _BlockOpenpyxl:\n"
                "    def find_spec(self, fullname, path=None, target=None):\n"
                "        if fullname == 'openpyxl' or fullname.startswith('openpyxl.'):\n"
                "            raise ImportError('openpyxl blocked for inspect test')\n"
                "        return None\n"
                "\n"
                "sys.meta_path.insert(0, _BlockOpenpyxl())\n",
                encoding="utf-8",
            )
            baseline = directory_path / "ir.json"
            baseline.write_text(json.dumps(valid_ir(), ensure_ascii=False), encoding="utf-8")
            markdown = directory_path / "cases.md"
            self.assertEqual(
                render_cases_main(["--baseline", str(baseline), "--markdown", str(markdown)]),
                0,
            )
            env = {**subprocess_env(), "PYTHONPATH": str(blocker)}

            def run(*args: str) -> subprocess.CompletedProcess:
                return subprocess.run(
                    [sys.executable, *args],
                    cwd=directory_path,
                    env=env,
                    text=True,
                    encoding="utf-8",
                    capture_output=True,
                )

            self.assertNotEqual(run("-c", "import openpyxl").returncode, 0)

            script = str(ROOT / "scripts" / "case_baseline.py")
            for command, expected in (
                ((script, "inspect", "--markdown", str(markdown)), "=== Markdown ==="),
                ((script, "inspect", "--baseline", str(baseline)), "=== Baseline IR ==="),
                (
                    (
                        script,
                        "inspect",
                        "--markdown",
                        str(markdown),
                        "--trace-ids",
                        "TRACE-REG-001",
                    ),
                    "--- TRACE-REG-001 ---",
                ),
                (
                    (
                        script,
                        "inspect",
                        "--markdown",
                        str(markdown),
                        "--baseline",
                        str(baseline),
                        "--merged",
                    ),
                    "=== 合并摘要（Markdown + Baseline IR） ===",
                ),
            ):
                with self.subTest(expected=expected):
                    result = run(*command)
                    self.assertEqual(result.returncode, 0, result.stderr)
                    self.assertIn(expected, result.stdout)
                    self.assertNotIn("openpyxl", result.stderr)

            excel = directory_path / "cases.xlsx"
            save_workbook_atomic(build_workbook_from_ir(valid_ir()), excel)
            result = run(script, "inspect", "--excel", str(excel))
            self.assertEqual(result.returncode, 1)
            self.assertIn("openpyxl", result.stderr)


class StrictSchemaRejectionTests(unittest.TestCase):
    """Unsupported workbook headers and case field aliases are rejected explicitly."""

    UNSUPPORTED_HEADERS = (
        "需求/追踪 ID",
        "用例 ID",
        "用例标题",
        "用例类型",
        "设计方法",
        "优先级",
        "前置条件",
        "测试数据",
        "执行步骤",
        "预期结果",
        "备注",
    )

    def test_unsupported_workbook_headers_are_rejected(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "测试用例"
        sheet["A1"] = "测试用例 - 未指定日期 - [注册]"
        for index, header in enumerate(self.UNSUPPORTED_HEADERS, start=1):
            sheet.cell(row=2, column=index, value=header)
        with tempfile.TemporaryDirectory() as directory:
            target = Path(directory) / "unsupported_headers.xlsx"
            workbook.save(target)
            _, errors, _ = parse_excel_to_ir(target)
        self.assertTrue(any("无法识别的工作表表头" in error for error in errors), errors)

    def test_alias_case_fields_are_rejected(self):
        for field in ("preconditions", "post_cleanup"):
            with self.subTest(field=field):
                ir = valid_ir()
                ir["cases"][0][field] = ["旧值"]
                errors = validate_baseline(ir)
                self.assertTrue(
                    any(field in error and "不支持字段" in error for error in errors),
                    errors,
                )


class TitleConsistencyTests(unittest.TestCase):
    def _write(self, directory: Path, ir: dict) -> Path:
        baseline = directory / "ir.json"
        baseline.write_text(json.dumps(ir, ensure_ascii=False), encoding="utf-8")
        return baseline

    def test_validate_rejects_title_meta_mismatch(self):
        ir = valid_ir()
        ir["meta"]["release_date"] = "2026-11-25"
        errors = validate_baseline(ir)
        self.assertTrue(any("meta.title" in error for error in errors), errors)

    def test_validate_rejects_title_mismatch_when_requirement_name_changes(self):
        ir = valid_ir()
        ir["meta"]["requirement_name"] = "登录"
        errors = validate_baseline(ir)
        self.assertTrue(any("meta.title" in error for error in errors), errors)

    def test_validate_does_not_cascade_title_error_for_invalid_date(self):
        ir = valid_ir()
        ir["meta"]["release_date"] = "2026-02-30"
        errors = validate_baseline(ir)
        self.assertTrue(any("meta.release_date" in error for error in errors), errors)
        self.assertFalse(any("meta.title" in error for error in errors), errors)

    def test_validate_accepts_omitted_title_and_derives(self):
        ir = valid_ir()
        del ir["meta"]["title"]
        self.assertEqual(validate_baseline(ir), [])

    def test_render_blocks_title_mismatch_before_writing(self):
        for with_excel in (False, True):
            with self.subTest(with_excel=with_excel):
                with tempfile.TemporaryDirectory() as directory:
                    directory_path = Path(directory)
                    ir = valid_ir()
                    ir["meta"]["release_date"] = "2026-11-25"
                    baseline = self._write(directory_path, ir)
                    markdown = directory_path / "cases.md"
                    excel = directory_path / "cases.xlsx"
                    command = [
                        sys.executable,
                        str(ROOT / "scripts" / "render_cases.py"),
                        "--baseline",
                        str(baseline),
                        "--markdown",
                        str(markdown),
                    ]
                    if with_excel:
                        command.extend(["--excel", str(excel)])
                    result = subprocess.run(
                        command,
                        capture_output=True,
                        text=True,
                        encoding="utf-8",
                        env=subprocess_env(),
                    )
                    self.assertNotEqual(result.returncode, 0)
                    self.assertIn("meta.title", result.stderr)
                    self.assertFalse(markdown.exists())
                    self.assertFalse(excel.exists())

    def test_render_derives_title_after_removal(self):
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            ir = valid_ir()
            ir["meta"]["release_date"] = "2026-11-25"
            del ir["meta"]["title"]
            baseline = self._write(directory_path, ir)
            markdown = directory_path / "cases.md"
            result = subprocess.run(
                [
                    sys.executable,
                    str(ROOT / "scripts" / "render_cases.py"),
                    "--baseline",
                    str(baseline),
                    "--markdown",
                    str(markdown),
                ],
                capture_output=True,
                text=True,
                encoding="utf-8",
                env=subprocess_env(),
            )
            self.assertEqual(result.returncode, 0, result.stderr)
            self.assertIn(
                "# 测试用例 - 2026-11-25 - [注册]",
                markdown.read_text(encoding="utf-8"),
            )


class StageThreeResourceAndOutputTests(unittest.TestCase):
    def _write_workbook(self, path: Path, *, include_main: bool = True) -> None:
        workbook = build_workbook_from_ir(valid_ir())
        if not include_main:
            workbook.remove(workbook["测试用例"])
        save_workbook_atomic(workbook, path)

    def test_parse_excel_closes_workbook_on_success_and_early_return(self):
        import openpyxl

        for sheet_name, expected_error in (
            ("测试用例", None),
            ("不存在", "缺少主工作表"),
        ):
            with self.subTest(sheet_name=sheet_name), tempfile.TemporaryDirectory() as d:
                path = Path(d) / "cases.xlsx"
                self._write_workbook(path)
                real_load = openpyxl.load_workbook
                loaded = []

                def load(*args, **kwargs):
                    workbook = real_load(*args, **kwargs)
                    close = mock.Mock(wraps=workbook.close)
                    workbook.close = close
                    loaded.append((workbook, close))
                    return workbook

                with mock.patch.object(case_baseline, "_require_openpyxl", return_value=mock.Mock(load_workbook=load)):
                    _ir, errors, _warnings = parse_excel_to_ir(path, sheet_name=sheet_name)
                self.assertEqual(len(loaded), 1)
                loaded[0][1].assert_called_once_with()
                if expected_error:
                    self.assertTrue(any(expected_error in error for error in errors), errors)
                else:
                    self.assertEqual(errors, [])

    def test_parse_excel_closes_workbook_after_header_error(self):
        import openpyxl

        with tempfile.TemporaryDirectory() as d:
            path = Path(d) / "cases.xlsx"
            workbook = build_workbook_from_ir(valid_ir())
            workbook["测试用例"]["B2"] = "错误表头"
            save_workbook_atomic(workbook, path)
            real_load = openpyxl.load_workbook
            closed = []

            def load(*args, **kwargs):
                loaded = real_load(*args, **kwargs)
                close = mock.Mock(wraps=loaded.close)
                loaded.close = close
                closed.append(close)
                return loaded

            with mock.patch.object(case_baseline, "_require_openpyxl", return_value=mock.Mock(load_workbook=load)):
                _ir, errors, _warnings = parse_excel_to_ir(path)
            self.assertTrue(any("无法识别的工作表表头" in error for error in errors), errors)
            closed[0].assert_called_once_with()

    def test_inspect_loads_excel_only_once(self):
        import openpyxl

        with tempfile.TemporaryDirectory() as d:
            path = Path(d) / "cases.xlsx"
            self._write_workbook(path)
            real_load = openpyxl.load_workbook
            with mock.patch.object(openpyxl, "load_workbook", wraps=real_load) as load:
                _lines, errors = inspect_artifacts(excel_path=path)
            self.assertEqual(errors, [])
            self.assertEqual(load.call_count, 1)

    def test_inspect_merged_does_not_leak_sheet_names_when_excel_parse_fails(self):
        with tempfile.TemporaryDirectory() as d:
            directory = Path(d)
            markdown = directory / "cases.md"
            markdown.write_text(render_markdown(normalize_baseline(valid_ir())), encoding="utf-8")
            excel = directory / "bad.xlsx"
            self._write_workbook(excel)
            lines, errors = inspect_artifacts(
                markdown_path=markdown,
                excel_path=excel,
                sheet_name="不存在",
                merged=True,
            )
            self.assertTrue(any("Excel: 工作簿缺少主工作表" in error for error in errors), errors)
            markdown_summary = lines[lines.index("=== Markdown ===") :]
            self.assertFalse(any(line.startswith("工作表：") for line in markdown_summary), lines)

    def test_validate_excel_closes_workbook_on_success_and_missing_sheet(self):
        import openpyxl

        with tempfile.TemporaryDirectory() as d:
            path = Path(d) / "cases.xlsx"
            self._write_workbook(path)
            real_load = openpyxl.load_workbook
            for sheet_name, expected_error in (("测试用例", None), ("不存在", "缺少名为")):
                loaded = []

                def load(*args, **kwargs):
                    workbook = real_load(*args, **kwargs)
                    close = mock.Mock(wraps=workbook.close)
                    workbook.close = close
                    loaded.append(close)
                    return workbook

                with self.subTest(sheet_name=sheet_name), mock.patch.object(openpyxl, "load_workbook", side_effect=load):
                    errors = validate_excel_file(path, sheet_name=sheet_name)
                self.assertEqual(len(loaded), 2)
                for close in loaded:
                    close.assert_called_once_with()
                if expected_error:
                    self.assertTrue(any(expected_error in error for error in errors), errors)
                else:
                    self.assertEqual(errors, [])

    def test_render_markdown_validates_before_creating_output(self):
        with tempfile.TemporaryDirectory() as d:
            directory = Path(d)
            baseline = directory / "ir.json"
            output = directory / "out" / "cases.md"
            baseline.write_text(json.dumps(valid_ir(), ensure_ascii=False), encoding="utf-8")
            before = set(directory.rglob("*"))
            with mock.patch.object(render_markdown_cases, "validate_markdown", return_value=["自校验失败"], create=True) as validator:
                code = render_markdown_main(["--baseline", str(baseline), "--output", str(output)])
            self.assertEqual(code, 1)
            validator.assert_called_once()
            self.assertFalse(output.exists())
            self.assertEqual(set(directory.rglob("*")), before)

    def test_render_markdown_validation_failure_preserves_existing_output(self):
        with tempfile.TemporaryDirectory() as d:
            directory = Path(d)
            baseline = directory / "ir.json"
            output = directory / "cases.md"
            baseline.write_text(json.dumps(valid_ir(), ensure_ascii=False), encoding="utf-8")
            output.write_text("previous markdown", encoding="utf-8")
            before = set(directory.iterdir())
            with mock.patch.object(render_markdown_cases, "validate_markdown", return_value=["invalid"]):
                code = render_markdown_main([
                    "--baseline", str(baseline), "--output", str(output), "--force"
                ])
            self.assertEqual(code, 1)
            self.assertEqual(output.read_text(encoding="utf-8"), "previous markdown")
            self.assertEqual(set(directory.iterdir()), before)

    def test_render_excel_validates_staged_file_before_commit(self):
        with tempfile.TemporaryDirectory() as d:
            directory = Path(d)
            baseline = directory / "ir.json"
            output = directory / "out" / "cases.xlsx"
            baseline.write_text(json.dumps(valid_ir(), ensure_ascii=False), encoding="utf-8")
            with mock.patch.object(render_excel_cases, "validate_excel_file", return_value=["自校验失败"], create=True), \
                 mock.patch.object(render_excel_cases, "commit_files_atomic", wraps=commit_files_atomic, create=True) as commit:
                code = render_excel_cases.main(["--baseline", str(baseline), "--output", str(output)])
            self.assertEqual(code, 1)
            commit.assert_not_called()
            self.assertFalse(output.exists())
            self.assertEqual(list(output.parent.glob(f".{output.name}.*")), [])

    def _baseline_and_output(self, directory: Path) -> tuple[Path, Path]:
        baseline = directory / "ir.json"
        output = directory / "new" / "cases.xlsx"
        baseline.write_text(json.dumps(valid_ir(), ensure_ascii=False), encoding="utf-8")
        return baseline, output

    def test_render_excel_failure_paths_leave_no_staged_files(self):
        failures = (
            ("mkdir", lambda: mock.patch.object(Path, "mkdir", side_effect=OSError("no write"))),
            ("save", lambda: mock.patch.object(render_excel_cases, "save_workbook_atomic", side_effect=OSError("save failed"))),
            ("validate exception", lambda: mock.patch.object(render_excel_cases, "validate_excel_file", side_effect=RuntimeError("validate failed"))),
            ("unexpected exception", lambda: mock.patch.object(render_excel_cases, "validate_excel_file", side_effect=KeyError("unexpected"))),
            ("commit error", lambda: mock.patch.object(render_excel_cases, "commit_files_atomic", return_value=["commit failed"])),
        )
        for label, patcher_factory in failures:
            with self.subTest(label=label), tempfile.TemporaryDirectory() as d:
                baseline, output = self._baseline_and_output(Path(d))
                with patcher_factory():
                    code = render_excel_cases.main(["--baseline", str(baseline), "--output", str(output)])
                self.assertEqual(code, 1)
                if output.parent.exists():
                    self.assertEqual(list(output.parent.iterdir()), [])

    def test_render_excel_creates_parent_and_passes_custom_sheet_to_validator(self):
        with tempfile.TemporaryDirectory() as d:
            baseline, output = self._baseline_and_output(Path(d))
            calls = []

            def validate(path, sheet_name="测试用例"):
                calls.append((Path(path), sheet_name))
                return validate_excel_file(Path(path), sheet_name=sheet_name)

            with mock.patch.object(render_excel_cases, "validate_excel_file", side_effect=validate):
                code = render_excel_cases.main([
                    "--baseline", str(baseline), "--output", str(output),
                    "--sheet-name", "自定义用例", "--force",
                ])
            self.assertEqual(code, 0)
            self.assertEqual(calls[0][1], "自定义用例")
            self.assertTrue(output.is_file())
            workbook = load_workbook(output)
            try:
                self.assertEqual(workbook.sheetnames[0], "自定义用例")
            finally:
                workbook.close()

    def test_render_excel_validation_failure_preserves_existing_output(self):
        with tempfile.TemporaryDirectory() as d:
            baseline, output = self._baseline_and_output(Path(d))
            output.parent.mkdir(parents=True)
            output.write_bytes(b"previous")
            before = output.read_bytes()
            with mock.patch.object(render_excel_cases, "validate_excel_file", return_value=["invalid"]):
                code = render_excel_cases.main([
                    "--baseline", str(baseline), "--output", str(output), "--force"
                ])
            self.assertEqual(code, 1)
            self.assertEqual(output.read_bytes(), before)
            self.assertEqual(list(output.parent.glob(f".{output.name}.*")), [])


class StageThreeCliWriteBackTests(unittest.TestCase):
    def _write_raw(self, path: Path, raw: dict) -> None:
        path.write_text(json.dumps(raw, ensure_ascii=False), encoding="utf-8")

    def test_assign_ids_preserves_omitted_derived_fields(self):
        with tempfile.TemporaryDirectory() as d:
            path = Path(d) / "ir.json"
            raw = valid_ir()
            raw["cases"][0]["id"] = "TC-NEW"
            raw["traceability"][0].update(status="待覆盖", case_ids=[])
            raw["traceability"][0].pop("case_ids")
            raw["meta"].pop("title")
            self._write_raw(path, raw)
            self.assertEqual(case_baseline.main(["assign-ids", "--baseline", str(path)]), 0)
            saved = json.loads(path.read_text(encoding="utf-8"))
            self.assertNotIn("title", saved["meta"])
            self.assertNotIn("case_ids", saved["traceability"][0])
            saved["meta"]["release_date"] = "2026-12-01"
            path.write_text(json.dumps(saved, ensure_ascii=False), encoding="utf-8")
            self.assertEqual(
                case_baseline.main(["check", "--baseline", str(path), "--draft"]), 0
            )

    def test_assign_ids_rejects_unsupported_raw_structure_without_write(self):
        for mutate, expected in (
            (lambda raw: raw["meta"].update(case_count=1), "case_count"),
            (lambda raw: raw.update(schema_version=2.0), "schema_version"),
            (lambda raw: raw.update(schema_version="99.0"), "schema_version"),
            (lambda raw: raw.update(schema_version=None), "schema_version"),
            (lambda raw: raw["cases"][0].update(preconditions=[]), "不支持字段"),
            (lambda raw: raw.update(traceability="bad"), "traceability"),
            (lambda raw: raw["traceability"][0].update(case_titles=[]), "case_titles"),
            (lambda raw: raw["traceability"][0].update(case_ids="TC-A"), "case_ids 必须为数组"),
            (lambda raw: raw["traceability"][0].update(case_ids=7), "case_ids 必须为数组"),
        ):
            with self.subTest(expected=expected), tempfile.TemporaryDirectory() as d:
                path = Path(d) / "ir.json"
                raw = valid_ir()
                mutate(raw)
                self._write_raw(path, raw)
                before = hashlib.sha256(path.read_bytes()).hexdigest()
                stderr = io.StringIO()
                with redirect_stderr(stderr):
                    code = case_baseline.main(["assign-ids", "--baseline", str(path)])
                self.assertEqual(code, 1)
                self.assertIn(expected, stderr.getvalue())
                self.assertEqual(hashlib.sha256(path.read_bytes()).hexdigest(), before)

    def test_check_id_prefix_requires_draft_assign_ids(self):
        with tempfile.TemporaryDirectory() as d:
            path = Path(d) / "ir.json"
            self._write_raw(path, valid_ir())
            with self.assertRaises(SystemExit) as raised:
                case_baseline.main(["check", "--baseline", str(path), "--id-prefix", "TC-X"])
            self.assertEqual(raised.exception.code, 2)

    def test_check_draft_assign_ids_prefix_is_simulated_without_writeback(self):
        with tempfile.TemporaryDirectory() as d:
            path = Path(d) / "ir.json"
            raw = valid_ir()
            raw["cases"][0]["id"] = "TC-NEW"
            self._write_raw(path, raw)
            before = hashlib.sha256(path.read_bytes()).hexdigest()
            stdout = io.StringIO()
            with redirect_stdout(stdout):
                code = case_baseline.main([
                    "check", "--baseline", str(path), "--draft", "--assign-ids",
                    "--id-prefix", "TC-DEMO",
                ])
            self.assertEqual(code, 0)
            self.assertIn("TC-DEMO-001", stdout.getvalue())
            self.assertEqual(hashlib.sha256(path.read_bytes()).hexdigest(), before)

    def test_renumber_preserves_raw_fields_and_matches_shared_algorithm(self):
        with tempfile.TemporaryDirectory() as d:
            path = Path(d) / "ir.json"
            raw = valid_ir_two_cases()
            raw["cases"][0].update(id="TC-OL-009", module="模块甲", group="第二组")
            raw["cases"][1].update(id="TC-NE-007", module="模块乙", group="第一组")
            third = deepcopy(raw["cases"][0])
            third.update(
                id="TC-LE-001", module="模块甲", group="第一组", title="额外同组用例"
            )
            raw["cases"].append(third)
            raw["meta"].pop("title")
            raw["traceability"][0]["case_ids"] = [
                " TC-OL-009 ",
                "TC-LE-001 ",
                " TC-NE-007 ",
                "TC-OL-009",
            ]
            original_cases = deepcopy(raw["cases"])
            original_meta = deepcopy(raw["meta"])
            original_trace = deepcopy(raw["traceability"])
            expected_cases = [case_baseline.normalize_case(case) for case in raw["cases"]]
            expected_trace = deepcopy(raw["traceability"])
            expected_trace[0]["case_ids"] = [value.strip() for value in expected_trace[0]["case_ids"]]
            expected_mapping = renumber_cases(expected_cases, expected_trace)
            self._write_raw(path, raw)

            self.assertEqual(case_baseline.main(["renumber", "--baseline", str(path)]), 0)
            saved = json.loads(path.read_text(encoding="utf-8"))
            self.assertNotIn("title", saved["meta"])
            self.assertEqual(saved["meta"], original_meta)
            self.assertEqual([case["id"] for case in saved["cases"]], [case["id"] for case in expected_cases])
            self.assertEqual(saved["traceability"][0]["case_ids"], expected_trace[0]["case_ids"])
            original_by_title = {case["title"]: case for case in original_cases}
            for saved_case in saved["cases"]:
                original_case = deepcopy(original_by_title[saved_case["title"]])
                original_case["id"] = saved_case["id"]
                self.assertEqual(saved_case, original_case)
            expected_trace_raw = original_trace[0]
            expected_trace_raw["case_ids"] = expected_trace[0]["case_ids"]
            self.assertEqual(saved["traceability"][0], expected_trace_raw)
            self.assertEqual(
                set(expected_mapping), {"TC-OL-009", "TC-NE-007", "TC-LE-001"}
            )

    def test_renumber_does_not_inject_omitted_case_ids(self):
        with tempfile.TemporaryDirectory() as d:
            path = Path(d) / "ir.json"
            raw = valid_ir()
            raw["meta"].pop("title")
            raw["traceability"][0].pop("case_ids")
            self._write_raw(path, raw)
            self.assertEqual(case_baseline.main(["renumber", "--baseline", str(path)]), 0)
            saved = json.loads(path.read_text(encoding="utf-8"))
            self.assertNotIn("title", saved["meta"])
            self.assertNotIn("case_ids", saved["traceability"][0])

    def test_renumber_normalizes_case_ids_in_traceability_list(self):
        with tempfile.TemporaryDirectory() as d:
            path = Path(d) / "ir.json"
            raw = valid_ir_two_cases()
            raw["cases"][0]["id"] = "TC-OL-008"
            raw["cases"][1]["id"] = "TC-NE-004"
            covered = raw["traceability"][0]
            covered["case_ids"] = [" TC-OL-008 ", " TC-NE-004 ", "TC-OL-008"]
            pending = {
                "id": "TRACE-Q01",
                "status": "待确认",
                "case_ids": [" TC-OL-008 "],
            }
            raw["traceability"] = [covered, pending]
            self._write_raw(path, raw)

            self.assertEqual(case_baseline.main(["renumber", "--baseline", str(path)]), 0)
            saved = json.loads(path.read_text(encoding="utf-8"))
            self.assertEqual(
                saved["traceability"][0]["case_ids"],
                ["TC-OL-001", "TC-NE-001"],
            )
            self.assertEqual(
                saved["traceability"][1]["case_ids"], [" TC-OL-008 "]
            )

    def test_dict_traceability_is_rejected_everywhere(self):
        ir = valid_ir()
        ir["traceability"] = {entry["id"]: entry for entry in ir["traceability"]}
        errors = validate_baseline(ir)
        self.assertTrue(any("数组" in error for error in errors), errors)
        with tempfile.TemporaryDirectory() as d:
            path = Path(d) / "ir.json"
            self._write_raw(path, ir)
            with redirect_stderr(io.StringIO()) as err:
                code_check = case_baseline.main(["check", "--baseline", str(path)])
            self.assertEqual(code_check, 1)
            self.assertIn("追溯条目必须为数组", err.getvalue())
            with redirect_stderr(io.StringIO()) as err_assign:
                code_assign = case_baseline.main(["assign-ids", "--baseline", str(path)])
            self.assertEqual(code_assign, 1)
            self.assertIn("traceability 必须是数组", err_assign.getvalue())
            with redirect_stderr(io.StringIO()) as err2:
                code_renum = case_baseline.main(["renumber", "--baseline", str(path)])
            self.assertEqual(code_renum, 1)
            self.assertIn("数组", err2.getvalue())


class TreeHierarchyTests(unittest.TestCase):
    def _build_ir(self, specs: list[tuple[str, str, str, str]]) -> dict:
        ir = valid_ir()
        template = deepcopy(ir["cases"][0])
        cases = []
        for index, (module, group, case_type, title) in enumerate(specs, start=1):
            case = deepcopy(template)
            case.update(
                {
                    "id": f"TC-V3-{index:03d}",
                    "module": module,
                    "group": group,
                    "type": case_type,
                    "title": title,
                    "polarity": "反向" if index % 2 == 0 else "正向",
                    "priority": f"P{(index - 1) % 4}",
                    "traceability_refs": ["TRACE-REG-001"],
                }
            )
            cases.append(case)
        ir["cases"] = cases
        ordered = canonical_tree_order(cases)
        ir["traceability"][0]["case_ids"] = [case["id"] for case in ordered]
        return ir

    @staticmethod
    def _reorder_case_blocks(text: str, wanted_ids: list[str]) -> str:
        lines = text.splitlines(keepends=True)
        trace_index = next(
            index for index, line in enumerate(lines) if line.startswith("## 需求追溯")
        )
        starts = [
            index
            for index, line in enumerate(lines[:trace_index])
            if re.match(r"^###{1,2}\s+(TC-[A-Z0-9-]+-\d+)\s+", line)
        ]
        blocks: dict[str, list[str]] = {}
        for position, start in enumerate(starts):
            end = starts[position + 1] if position + 1 < len(starts) else trace_index
            block = lines[start:end]
            cid = re.match(r"^###{1,2}\s+(TC-[A-Z0-9-]+-\d+)\s+", block[0]).group(1)
            blocks[cid] = block
        header_lines = list(lines[: starts[0]])
        catalog_rows = {}
        row_positions = []
        for idx, line in enumerate(header_lines):
            match = re.match(r"^\|\s*(TC-[A-Z0-9-]+-\d+)\s*\|", line)
            if match:
                catalog_rows[match.group(1)] = line
                row_positions.append(idx)
        for pos, cid in zip(row_positions, wanted_ids):
            header_lines[pos] = catalog_rows[cid]
        return "".join(
            header_lines
            + sum((blocks[cid] for cid in wanted_ids), [])
            + lines[trace_index:]
        )

    def test_canonical_order_groups_types_and_ungrouped_last(self):
        cases = [
            {"id": "u1", "module": "M", "group": "", "type": "功能测试"},
            {"id": "g1s", "module": "M", "group": "G1", "type": "安全测试"},
            {"id": "g2", "module": "M", "group": "G2", "type": "功能测试"},
            {"id": "g1f", "module": "M", "group": "G1", "type": "功能测试"},
            {"id": "u2", "module": "M", "group": "", "type": "回归测试"},
            {"id": "g1r", "module": "M", "group": "G1", "type": "回归测试"},
        ]
        ordered = canonical_tree_order(cases)
        self.assertEqual(
            [case["id"] for case in ordered], ["g1f", "g1r", "g1s", "g2", "u1", "u2"]
        )
        normalized_cases = [
            {"id": "a", "module": " M ", "group": "   ", "type": "功能测试"},
            {"id": "b", "module": "M", "group": None, "type": "功能测试"},
            {"id": "c", "module": "M", "type": "功能测试"},
            {"id": "d", "module": "M", "group": "子模块", "type": "功能测试"},
        ]
        normalized_order = canonical_tree_order(normalized_cases)
        self.assertEqual(len(normalized_order), len(normalized_cases))
        self.assertEqual([case["id"] for case in normalized_order], ["d", "a", "b", "c"])

    def test_trace_case_ids_compare_by_canonical_rank(self):
        ir = self._build_ir(
            [("M", "", "功能测试", "无分组"), ("M", "组A", "功能测试", "具名分组")]
        )
        ir["traceability"][0]["case_ids"] = ["TC-V3-001", "TC-V3-002"]
        self.assertEqual(validate_baseline(ir), [])
        prepared, errors = case_baseline.prepare_baseline_for_comparison(ir)
        self.assertEqual(errors, [])
        self.assertEqual(
            case_baseline._sort_case_ids_by_rank(
                ir["traceability"][0]["case_ids"],
                {case["id"]: index for index, case in enumerate(canonical_tree_order(ir["cases"]))},
            ),
            ["TC-V3-002", "TC-V3-001"],
        )
        ir["traceability"][0]["case_ids"].pop()
        self.assertTrue(any("关联用例与正文引用不一致" in error for error in validate_baseline(ir)))

    def test_draft_trace_case_ids_compare_by_canonical_rank(self):
        ir = self._build_ir(
            [("M", "", "功能测试", "无分组"), ("M", "组A", "功能测试", "具名分组")]
        )
        ir["traceability"].append(
            {
                "id": "TRACE-DRAFT",
                "source": "注册需求.md",
                "location": "1.2 补充规则",
                "rule": "关联案例按 canonical 树顺序处理",
                "status": "待覆盖",
            }
        )
        for case in ir["cases"]:
            case["traceability_refs"].append("TRACE-DRAFT")
        ir["traceability"][0]["case_ids"] = ["TC-V3-001", "TC-V3-002"]
        prepared, errors = case_baseline.prepare_baseline_for_comparison(ir)
        self.assertEqual(errors, [])
        self.assertEqual(
            prepared["traceability"][0]["case_ids"], ["TC-V3-002", "TC-V3-001"]
        )

    def test_canonical_order_is_idempotent_and_markdown_round_trips(self):
        ir = self._build_ir(
            [
                ("M", "分组一", "安全测试", "同组安全"),
                ("M", "", "回归测试", "无分组回归"),
                ("M", "分组一", "功能测试", "同组功能"),
                ("M", "分组二", "回归测试", "另一组回归"),
            ]
        )
        ordered = canonical_tree_order(ir["cases"])
        self.assertEqual(canonical_tree_order(ordered), ordered)
        seed = random.Random(20261124)
        allowed = validation_utils.ALLOWED_CASE_TYPES
        for round_number in range(200):
            specs = [
                (
                    seed.choice(("模块甲", "模块乙")),
                    seed.choice(("", "分组一", "分组二")),
                    seed.choice(allowed),
                    f"场景{round_number}-{index}",
                )
                for index in range(4)
            ]
            sample = self._build_ir(specs)
            rendered = render_markdown(normalize_baseline(sample))
            parsed, errors, _warnings = case_baseline.parse_markdown_text(rendered)
            self.assertEqual(errors, [], (round_number, errors))
            self.assertEqual(
                [case["id"] for case in canonical_tree_order(parsed["cases"])],
                [case["id"] for case in canonical_tree_order(sample["cases"])],
            )
            self.assertEqual(
                canonical_tree_order(canonical_tree_order(parsed["cases"])),
                canonical_tree_order(parsed["cases"]),
            )

    def test_group_guards_and_special_group_round_trip(self):
        for case_type in validation_utils.ALLOWED_CASE_TYPES:
            ir = valid_ir()
            ir["cases"][0]["group"] = case_type
            errors = validate_baseline(ir)
            self.assertTrue(any("group 不能使用用例类型名" in error for error in errors), errors)
        ir = valid_ir()
        ir["cases"][0]["group"] = "安全测试管理"
        self.assertEqual(validate_baseline(ir), [])
        ir["cases"][0]["group"] = "[特殊] 分组"
        self.assertTrue(any("group 不得以“[”开头" in error for error in validate_baseline(ir)))

        special = self._build_ir(
            [
                ("M", "正向-特殊分组-P0", "功能测试", "特殊组用例甲"),
                ("M", "反向-带空格的 分组-P2", "功能测试", "特殊组用例乙"),
            ]
        )
        text = render_markdown(normalize_baseline(special))
        parsed, errors, _warnings = case_baseline.parse_markdown_text(text)
        self.assertEqual(errors, [])
        self.assertEqual(validate_baseline(parsed), [])
        self.assertEqual([case["group"] for case in parsed["cases"]], ["正向-特殊分组-P0", "反向-带空格的 分组-P2"])

    def test_type_labels_parse_enum_and_title_whitespace_is_rejected(self):
        for case_type in validation_utils.ALLOWED_CASE_TYPES:
            ir = valid_ir()
            ir["cases"][0]["type"] = case_type
            text = render_markdown(normalize_baseline(ir))
            parsed, errors, _warnings = case_baseline.parse_markdown_text(text)
            self.assertEqual(errors, [])
            self.assertEqual(parsed["cases"][0]["type"], case_type)

        invalid = SAMPLE_CARD_MARKDOWN.replace("P0 · 功能测试", "P0 · 冒烟测试")
        _parsed, errors, _warnings = case_baseline.parse_markdown_text(invalid)
        self.assertTrue(any("无法识别的标记" in error for error in errors), errors)
        self.assertTrue(any("缺少用例类型" in error for error in errors), errors)
        raw = valid_ir()
        raw["cases"][0]["title"] = " 标题 "
        self.assertTrue(any("title 不得包含首尾空白" in error for error in validate_baseline(raw)))
        trailing = SAMPLE_CARD_MARKDOWN.replace("### TC-ZC-001 提交合法注册", "### TC-ZC-001 提交合法注册 ")
        self.assertTrue(any("用例标题不得包含首尾空白" in error for error in validate(trailing)), validate(trailing))

    def test_malformed_card_headings_and_block_skip_boundary(self):
        lowercase_prio = SAMPLE_CARD_MARKDOWN.replace("P0 · 功能测试", "p0 · 功能测试")
        _ir, errors, _warnings = case_baseline.parse_markdown_text(lowercase_prio)
        self.assertTrue(any("优先级必须为大写 P0..P4" in error for error in errors), errors)

        bracket_id = SAMPLE_CARD_MARKDOWN.replace(
            "### TC-ZC-001 提交合法注册",
            "### [TC-ZC-001] 提交合法注册",
        )
        _ir, errors, _warnings = case_baseline.parse_markdown_text(bracket_id)
        self.assertTrue(any("不得使用方括号" in error for error in errors), errors)

        lines = [
            "### TC-BAD-001 破损卡片",
            "> P0 · 功能测试 · 正向 · 等价类划分 · 追溯: TRACE-REG-001",
            "**测试步骤**",
            "### TC-ZC-002 后续同级用例",
        ]
        self.assertEqual(case_baseline._find_card_block_end(lines, 0), 3)

    def test_deep_heading_and_missing_attr_errors_are_bounded(self):
        overdeep = SAMPLE_CARD_MARKDOWN.replace(
            "### TC-ZC-001 提交合法注册",
            "##### TC-ZC-001 非法五级标题",
        )
        _ir, parse_errors, _warnings = case_baseline.parse_markdown_text(overdeep)
        self.assertLessEqual(len(parse_errors), 2, parse_errors)
        self.assertTrue(
            all("五级及更深标题" in error or "统计概览" in error for error in parse_errors),
            parse_errors,
        )
        validate_errors = validate(overdeep)
        self.assertTrue(any("不得使用五级及更深标题" in error for error in validate_errors), validate_errors)
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "overdeep.md"
            path.write_text(overdeep, encoding="utf-8")
            result = subprocess.run(
                [
                    sys.executable,
                    str(ROOT / "scripts" / "validate_markdown_lists.py"),
                    str(path),
                ],
                capture_output=True,
                text=True,
                encoding="utf-8",
                env=subprocess_env(),
            )
        self.assertEqual(result.returncode, 1, result.stderr)
        self.assertIn("不得使用五级及更深标题", result.stderr)

        no_attr = SAMPLE_CARD_MARKDOWN.replace(
            "> P0 · 功能测试 · 正向 · 等价类划分 · 追溯: TRACE-REG-001\n\n", ""
        )
        _ir, no_attr_errors, _warnings = case_baseline.parse_markdown_text(no_attr)
        self.assertTrue(
            any("属性行" in error for error in no_attr_errors),
            no_attr_errors,
        )

    def test_render_bundle_and_inspect_use_canonical_tree_order(self):
        ir = self._build_ir(
            [
                ("模块甲", "", "回归测试", "无分组回归"),
                ("模块甲", "子模块甲", "安全测试", "子模块安全"),
                ("模块甲", "子模块甲", "功能测试", "子模块功能"),
            ]
        )
        with tempfile.TemporaryDirectory() as directory:
            folder = Path(directory)
            baseline = folder / "ir.json"
            markdown = folder / "cases.md"
            excel = folder / "cases.xlsx"
            baseline.write_text(json.dumps(ir, ensure_ascii=False), encoding="utf-8")
            code = render_cases_main(
                [
                    "--baseline", str(baseline), "--markdown", str(markdown),
                    "--excel", str(excel), "--force",
                ]
            )
            self.assertEqual(code, 0)
            self.assertEqual(
                validate_bundle(markdown_path=markdown, excel_path=excel, baseline_path=baseline),
                [],
            )
            output = io.StringIO()
            with redirect_stdout(output):
                inspect_code = case_baseline.main(
                    ["inspect", "--markdown", str(markdown), "--excel", str(excel), "--merged", "--list"]
                )
            self.assertEqual(inspect_code, 0)
            ids = [
                line.split(" | ")[0]
                for line in output.getvalue().splitlines()
                if line.startswith("TC-V3-")
            ]
            self.assertEqual(ids, ["TC-V3-003", "TC-V3-002", "TC-V3-001"])

    def test_markdown_excel_order_gate_and_ungrouped_trace_rank(self):
        ir = self._build_ir(
            [
                ("M", "同组", "功能测试", "功能一"),
                ("M", "同组", "回归测试", "回归用例"),
                ("M", "同组", "功能测试", "功能二"),
            ]
        )
        with tempfile.TemporaryDirectory() as directory:
            folder = Path(directory)
            baseline = folder / "ir.json"
            markdown = folder / "cases.md"
            excel = folder / "cases.xlsx"
            baseline.write_text(json.dumps(ir, ensure_ascii=False), encoding="utf-8")
            self.assertEqual(
                render_cases_main(["--baseline", str(baseline), "--markdown", str(markdown), "--excel", str(excel), "--force"]),
                0,
            )
            manual = self._reorder_case_blocks(
                markdown.read_text(encoding="utf-8"), ["TC-V3-001", "TC-V3-002", "TC-V3-003"]
            )
            markdown.write_text(manual, encoding="utf-8")
            errors = validate_bundle(markdown_path=markdown, excel_path=excel, baseline_path=baseline)
            self.assertTrue(any("用例顺序不一致" in error for error in errors), errors)
            md_only_errors = validate(manual, ir)
            self.assertTrue(any("用例顺序不一致" in error for error in md_only_errors), md_only_errors)
            _merged, merge_errors, _warnings = merge_artifacts_to_ir(
                md_path=markdown, excel_path=excel, require_consistency=True
            )
            self.assertTrue(any("用例顺序不一致" in error for error in merge_errors), merge_errors)

        ungrouped = self._build_ir(
            [
                ("M", "", "功能测试", "无分组功能一"),
                ("M", "", "回归测试", "无分组回归"),
                ("M", "", "功能测试", "无分组功能二"),
            ]
        )
        ungrouped["traceability"][0]["case_ids"] = [
            case["id"] for case in reversed(canonical_tree_order(ungrouped["cases"]))
        ]
        self.assertEqual(validate_baseline(ungrouped), [])
        prepared, errors = case_baseline.prepare_baseline_for_comparison(ungrouped)
        self.assertEqual(errors, [])
        with tempfile.TemporaryDirectory() as directory:
            excel_path = Path(directory) / "cases.xlsx"
            save_workbook_atomic(build_workbook_from_ir(prepared), excel_path)
            excel_ir, excel_errors, _warnings = parse_excel_to_ir(excel_path)
        self.assertEqual(excel_errors, [])
        self.assertEqual(
            case_baseline.describe_ir_differences(prepared, excel_ir),
            [],
        )


class XMindPhaseOneTests(unittest.TestCase):
    """Phase-1 controlled requirements: AUD-21, AUD-23 and REV-03."""

    @staticmethod
    def _write_zip(path: Path, entries: dict[str, bytes]) -> None:
        with zipfile.ZipFile(path, "w") as archive:
            for name, data in entries.items():
                archive.writestr(name, data)

    def test_rev03_root_notes_state_machine_keeps_blank_lines(self):
        notes = {
            "plain": {
                "content": "【覆盖范围】\n第一段\n\n第二段\n\n\n【补充说明】\n\n补充一\n\n补充二\n"
            }
        }
        self.assertEqual(
            case_baseline._parse_xmind_root_notes({"notes": notes}, []),
            ("第一段\n\n第二段", "补充一\n\n补充二"),
        )

    def test_rev03_multiline_notes_round_trip_through_render(self):
        ir = valid_ir()
        ir["meta"]["coverage"] = "第一段\n\n第二段（中间有空行）"
        ir["meta"]["notes"] = "补充一\n\n补充二"
        sheets = json.loads(build_xmind_files(ir)["content.json"])
        content = sheets[0]["rootTopic"]["notes"]["plain"]["content"]
        self.assertIn("【覆盖范围】\n第一段\n\n第二段（中间有空行）", content)
        self.assertIn("【补充说明】\n补充一\n\n补充二", content)

        parsed, errors, _warnings, _titles = case_baseline._parse_xmind_from_content(
            sheets
        )
        self.assertEqual(errors, [])
        self.assertEqual(parsed["meta"]["coverage"], ir["meta"]["coverage"])
        self.assertEqual(parsed["meta"]["notes"], ir["meta"]["notes"])

    def test_rev03_single_section_notes_round_trip(self):
        for coverage, notes in (("仅覆盖范围", ""), ("", "仅补充说明")):
            with self.subTest(coverage=coverage, notes=notes):
                ir = valid_ir()
                ir["meta"]["coverage"] = coverage
                ir["meta"]["notes"] = notes
                sheets = json.loads(build_xmind_files(ir)["content.json"])
                parsed, errors, _warnings, _titles = (
                    case_baseline._parse_xmind_from_content(sheets)
                )
                self.assertEqual(errors, [])
                self.assertEqual(parsed["meta"]["coverage"], coverage)
                self.assertEqual(parsed["meta"]["notes"], notes)

    def test_aud21_archive_failure_short_circuits_parsing(self):
        with tempfile.TemporaryDirectory() as directory:
            bad = Path(directory) / "bad.xmind"
            bad.write_bytes(b"not a zip archive")
            with mock.patch.object(
                validate_xmind_cases, "_parse_xmind_from_content"
            ) as parser, mock.patch.object(
                validate_xmind_cases, "describe_ir_differences"
            ) as differ:
                ir, errors = validate_xmind_cases.validate_xmind_file_with_ir(
                    bad, baseline=valid_ir()
                )
        self.assertEqual(ir, {})
        self.assertTrue(any("无法读取 XMind 文件" in error for error in errors), errors)
        parser.assert_not_called()
        differ.assert_not_called()

    def test_aud21_incomplete_structure_short_circuits_parsing(self):
        valid_files = build_xmind_files(valid_ir())
        variants = {
            "坏 JSON": {**valid_files, "content.json": b"{not json"},
            "缺少 manifest": {
                name: data
                for name, data in valid_files.items()
                if name != "manifest.json"
            },
            "metadata 根类型错误": {**valid_files, "metadata.json": b"[]"},
        }
        for label, entries in variants.items():
            with self.subTest(label=label), tempfile.TemporaryDirectory() as directory:
                path = Path(directory) / "case.xmind"
                self._write_zip(path, entries)
                with mock.patch.object(
                    validate_xmind_cases, "_parse_xmind_from_content"
                ) as parser, mock.patch.object(
                    validate_xmind_cases, "describe_ir_differences"
                ) as differ:
                    ir, errors = validate_xmind_cases.validate_xmind_file_with_ir(
                        path, baseline=valid_ir()
                    )
                self.assertEqual(ir, {})
                self.assertTrue(errors)
                parser.assert_not_called()
                differ.assert_not_called()

    def test_aud21_cli_invalid_baseline_returns_1(self):
        with tempfile.TemporaryDirectory() as directory:
            xmind = Path(directory) / "case.xmind"
            xmind.write_bytes(build_xmind_bytes(valid_ir()))
            bad_baseline = Path(directory) / "bad.json"
            bad_baseline.write_text("{not json", encoding="utf-8")
            stderr = io.StringIO()
            with redirect_stderr(stderr), redirect_stdout(io.StringIO()):
                code = validate_xmind_cases.main(
                    [str(xmind), "--baseline", str(bad_baseline)]
                )
        self.assertEqual(code, 1)
        self.assertIn("IR 文件 JSON 格式错误", stderr.getvalue())

    def test_aud23_list_items_use_shared_normalizer_across_formats(self):
        ir = valid_ir()
        ir["cases"][0]["steps"] = ["2. 打开页面", "3. 提交表单"]
        prepared, errors, _warnings = prepare_render_ir(ir)
        self.assertEqual(errors, [])
        expected = ["打开页面", "提交表单"]
        self.assertEqual(prepared["cases"][0]["steps"], expected)

        xmind_sheets = json.loads(build_xmind_files(prepared)["content.json"])
        case_topic = xmind_sheets[0]["rootTopic"]["children"]["attached"][0][
            "children"
        ]["attached"][0]
        field_titles = {
            field["title"]: [
                item["title"] for item in field["children"]["attached"]
            ]
            for field in case_topic["children"]["attached"]
        }
        self.assertEqual(field_titles["测试步骤"], ["1. 打开页面", "2. 提交表单"])

        markdown_ir, markdown_errors, _ = case_baseline.parse_markdown_text(
            render_markdown(prepared)
        )
        self.assertEqual(markdown_errors, [])
        xmind_ir, xmind_errors, _w, _t = case_baseline._parse_xmind_from_content(
            xmind_sheets
        )
        self.assertEqual(xmind_errors, [])
        with tempfile.TemporaryDirectory() as directory:
            excel_path = Path(directory) / "cases.xlsx"
            save_workbook_atomic(build_workbook_from_ir(prepared), excel_path)
            excel_ir, excel_errors, _ = parse_excel_to_ir(excel_path)
        self.assertEqual(excel_errors, [])
        for label, parsed in (
            ("Markdown", markdown_ir),
            ("Excel", excel_ir),
            ("XMind", xmind_ir),
        ):
            with self.subTest(format=label):
                self.assertEqual(parsed["cases"][0]["steps"], expected)



class XMindAuditFixTests(unittest.TestCase):
    """Regression tests for the phase-1 audit findings (M1/m1/m2/n1-n3)."""

    @staticmethod
    def _pack(entries: dict[str, bytes], compression: int = zipfile.ZIP_STORED) -> bytes:
        buffer = io.BytesIO()
        with zipfile.ZipFile(buffer, "w", compression) as archive:
            for name, data in entries.items():
                archive.writestr(name, data)
        return buffer.getvalue()

    def _validate_bytes(self, data: bytes, baseline=None):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "case.xmind"
            path.write_bytes(data)
            return validate_xmind_cases.validate_xmind_file_with_ir(
                path, baseline=baseline
            )

    def _read_bytes(self, data: bytes):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "case.xmind"
            path.write_bytes(data)
            return case_baseline.read_xmind_archive_safe(path)

    def test_corrupt_deflate_stream_returns_chinese_error_without_traceback(self):
        files = build_xmind_files(valid_ir())
        data = bytearray(self._pack(files, zipfile.ZIP_DEFLATED))
        index = data.find(b"content.json") + len("content.json") + 5
        data[index] ^= 0xFF

        ir, errors = self._validate_bytes(bytes(data))
        self.assertEqual(ir, {})
        self.assertEqual(len(errors), 1)
        self.assertIn("无法读取 XMind 文件", errors[0])

        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "corrupt.xmind"
            path.write_bytes(bytes(data))
            stderr = io.StringIO()
            with redirect_stderr(stderr), redirect_stdout(io.StringIO()):
                code = validate_xmind_cases.main([str(path)])
        self.assertEqual(code, 1)
        self.assertNotIn("Traceback", stderr.getvalue())
        self.assertIn("无法读取 XMind 文件", stderr.getvalue())

    def test_corrupt_stored_stream_bad_crc_returns_chinese_error(self):
        files = build_xmind_files(valid_ir())
        data = bytearray(self._pack(files))
        index = data.find(b"content.json") + len("content.json") + 2
        data[index] ^= 0xFF
        entries, errors = self._read_bytes(bytes(data))
        self.assertEqual(entries, {})
        self.assertTrue(errors)
        self.assertIn("无法读取 XMind 文件", errors[0])


    def test_deeply_nested_json_returns_chinese_error(self):
        files = build_xmind_files(valid_ir())
        deep = b"[" * 3000 + b"]" * 3000
        ir, errors = self._validate_bytes(
            self._pack({**files, "content.json": deep})
        )
        self.assertEqual(ir, {})
        self.assertTrue(any("嵌套层级过深" in error for error in errors), errors)

    def test_baseline_compares_coverage_and_notes(self):
        ir = valid_ir()
        ir["meta"]["coverage"] = "多行覆盖\n\n第二段"
        ir["meta"]["notes"] = "说明一\n\n说明二"
        files = build_xmind_files(ir)
        _parsed, errors = self._validate_bytes(self._pack(files), baseline=ir)
        self.assertEqual(errors, [])

        content = json.loads(files["content.json"])
        content[0]["rootTopic"]["notes"]["plain"]["content"] = (
            "【覆盖范围】\n多行覆盖\n\n第二段\n\n【补充说明】\n被篡改的说明"
        )
        _parsed, errors = self._validate_bytes(
            self._pack(
                {
                    **files,
                    "content.json": json.dumps(
                        content, ensure_ascii=False
                    ).encode("utf-8"),
                }
            ),
            baseline=ir,
        )
        self.assertTrue(
            any("根备注补充说明不一致" in error for error in errors), errors
        )

    def test_same_line_section_header_is_rejected(self):
        files = build_xmind_files(valid_ir())
        content = json.loads(files["content.json"])
        content[0]["rootTopic"]["notes"]["plain"]["content"] = (
            "【覆盖范围】同行正文\n第二行"
        )
        _parsed, errors = self._validate_bytes(
            self._pack(
                {
                    **files,
                    "content.json": json.dumps(content, ensure_ascii=False).encode(
                        "utf-8"
                    ),
                }
            )
        )
        self.assertTrue(any("必须独占一行" in error for error in errors), errors)

    def test_archive_rejects_path_traversal(self):
        files = build_xmind_files(valid_ir())
        entries, errors = self._read_bytes(
            self._pack({**files, "../evil.txt": b"x"})
        )
        self.assertEqual(entries, {})
        self.assertIn("非法归档路径", errors[0])

    def test_archive_rejects_duplicate_entries(self):
        files = build_xmind_files(valid_ir())
        buffer = io.BytesIO()
        with zipfile.ZipFile(buffer, "w") as archive:
            for name, data in files.items():
                archive.writestr(name, data)
            archive.writestr("content.json", b"{}")
        entries, errors = self._read_bytes(buffer.getvalue())
        self.assertEqual(entries, {})
        self.assertIn("重复条目", errors[0])

    def test_archive_rejects_encrypted_entries(self):
        files = build_xmind_files(valid_ir())
        data = bytearray(self._pack(files))
        local = data.find(b"PK\x03\x04")
        central = data.find(b"PK\x01\x02")
        data[local + 6] |= 0x01
        data[central + 8] |= 0x01
        entries, errors = self._read_bytes(bytes(data))
        self.assertEqual(entries, {})
        self.assertIn("加密条目", errors[0])

    def test_archive_rejects_compression_bomb(self):
        files = build_xmind_files(valid_ir())
        bomb = {**files, "content.json": b"\x00" * (3 * 1024 * 1024)}
        entries, errors = self._read_bytes(
            self._pack(bomb, zipfile.ZIP_DEFLATED)
        )
        self.assertEqual(entries, {})
        self.assertIn("压缩比", errors[0])

    def test_aud22_legal_large_and_small_high_ratio_fixtures(self):
        ir = valid_ir()
        ir["meta"]["notes"] = __import__("base64").b64encode(os.urandom(2 * 1024 * 1024)).decode("ascii")
        legal = self._pack(build_xmind_files(ir), zipfile.ZIP_DEFLATED)
        with zipfile.ZipFile(io.BytesIO(legal)) as archive:
            info = archive.getinfo("content.json")
            expanded_size = len(archive.read(info))
            ratio = expanded_size / info.compress_size
        self.assertGreater(expanded_size, 2 * 1024 * 1024)
        self.assertLessEqual(ratio, 200)
        entries, errors = self._read_bytes(legal)
        self.assertTrue(entries)
        self.assertEqual(errors, [])
        _ir, validation_errors = self._validate_bytes(legal)
        self.assertEqual(validation_errors, [])

        small = self._pack(
            {**build_xmind_files(valid_ir()), "small.bin": b"0" * (1024 * 1024)},
            zipfile.ZIP_DEFLATED,
        )
        with zipfile.ZipFile(io.BytesIO(small)) as archive:
            info = archive.getinfo("small.bin")
            self.assertLess(info.file_size, 2 * 1024 * 1024)
            self.assertGreater(info.file_size / info.compress_size, 200)
        entries, errors = self._read_bytes(small)
        self.assertTrue(entries)
        self.assertEqual(errors, [])

    def test_aud22_large_high_ratio_fixture_is_rejected(self):
        bomb = {**build_xmind_files(valid_ir()), "bomb.bin": b"0" * (3 * 1024 * 1024)}
        packed = self._pack(bomb, zipfile.ZIP_DEFLATED)
        with zipfile.ZipFile(io.BytesIO(packed)) as archive:
            info = archive.getinfo("bomb.bin")
            self.assertGreater(info.file_size, 2 * 1024 * 1024)
            self.assertGreater(info.file_size / info.compress_size, 200)
        entries, errors = self._read_bytes(packed)
        self.assertEqual(entries, {})
        self.assertTrue(errors)
        self.assertIn("压缩比", errors[0])

    def test_aud33_recursion_error_and_lzma_error_are_handled(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "case.xmind"
            path.write_bytes(self._pack(build_xmind_files(valid_ir())))
            with mock.patch.object(case_baseline.json, "loads", side_effect=RecursionError("deep")):
                ir, errors = validate_xmind_cases.validate_xmind_file_with_ir(path)
            self.assertEqual(ir, {})
            self.assertTrue(errors)
            self.assertFalse(any("Traceback" in error for error in errors))

            if validation_utils._lzma is None:
                self.skipTest("lzma unavailable")
            with mock.patch.object(
                validation_utils.zipfile.ZipExtFile,
                "read",
                side_effect=validation_utils._lzma.LZMAError("bad stream"),
            ):
                entries, errors = case_baseline.read_xmind_archive_safe(path)
            self.assertEqual(entries, {})
            self.assertTrue(errors)

    def test_archive_rejects_too_many_entries(self):
        files = build_xmind_files(valid_ir())
        many = dict(files)
        for index in range(70):
            many[f"extra-{index}.txt"] = b"x"
        entries, errors = self._read_bytes(self._pack(many))
        self.assertEqual(entries, {})
        self.assertIn("条目数", errors[0])

    def test_archive_extra_entry_error_hints_sync_artifacts_from_xmind(self):
        files = {**build_xmind_files(valid_ir()), "extra.txt": b"x"}
        _ir, errors = self._validate_bytes(self._pack(files))
        self.assertTrue(
            any(
                "归档包含多余文件" in error
                and "sync_artifacts.py --from-xmind" in error
                for error in errors
            ),
            errors,
        )

    def test_module_labels_are_rejected(self):
        files = build_xmind_files(valid_ir())
        content = json.loads(files["content.json"])
        content[0]["rootTopic"]["children"]["attached"][0]["labels"] = ["非法"]
        _parsed, errors = self._validate_bytes(
            self._pack(
                {
                    **files,
                    "content.json": json.dumps(content, ensure_ascii=False).encode(
                        "utf-8"
                    ),
                }
            )
        )
        self.assertTrue(
            any("模块" in error and "labels" in error for error in errors), errors
        )

    def test_metadata_and_manifest_extra_top_level_keys_are_rejected(self):
        files = build_xmind_files(valid_ir())
        for name, label in (("metadata.json", "metadata.json"), ("manifest.json", "manifest.json")):
            with self.subTest(name=name):
                payload = json.loads(files[name])
                payload["extra"] = {}
                _parsed, errors = self._validate_bytes(
                    self._pack(
                        {
                            **files,
                            name: json.dumps(
                                payload, ensure_ascii=False
                            ).encode("utf-8"),
                        }
                    )
                )
                self.assertTrue(
                    any(label in error and "多余键" in error for error in errors),
                    errors,
                )

    def test_metadata_version_fields_missing_or_invalid_are_rejected(self):
        files = build_xmind_files(valid_ir())
        base_metadata = json.loads(files["metadata.json"])
        cases = (
            ("缺少 dataStructureVersion", {k: v for k, v in base_metadata.items() if k != "dataStructureVersion"}, "dataStructureVersion"),
            ("dataStructureVersion 版本过旧", {**base_metadata, "dataStructureVersion": "2"}, "dataStructureVersion"),
            ("dataStructureVersion 类型非字符串", {**base_metadata, "dataStructureVersion": 3}, "dataStructureVersion"),
            ("缺少 layoutEngineVersion", {k: v for k, v in base_metadata.items() if k != "layoutEngineVersion"}, "layoutEngineVersion"),
            ("layoutEngineVersion 版本错误", {**base_metadata, "layoutEngineVersion": "4"}, "layoutEngineVersion"),
            ("layoutEngineVersion 类型非字符串", {**base_metadata, "layoutEngineVersion": 5}, "layoutEngineVersion"),
        )
        for label, bad_metadata, expected_key in cases:
            with self.subTest(label=label):
                _parsed, errors = self._validate_bytes(
                    self._pack(
                        {
                            **files,
                            "metadata.json": json.dumps(
                                bad_metadata, ensure_ascii=False
                            ).encode("utf-8"),
                        }
                    )
                )
                self.assertTrue(
                    any(
                        expected_key in error
                        and "必须为" in error
                        and "sync_artifacts.py --from-xmind" in error
                        for error in errors
                    ),
                    errors,
                )

class XMindOrchestrationAndSyncTests(unittest.TestCase):
    def test_render_cases_supports_all_seven_output_combinations(self):
        combinations = (
            ("--markdown",), ("--excel",), ("--xmind",),
            ("--markdown", "--excel"), ("--markdown", "--xmind"),
            ("--excel", "--xmind"), ("--markdown", "--excel", "--xmind"),
        )
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            baseline = root / "baseline.json"
            baseline.write_text(json.dumps(valid_ir(), ensure_ascii=False), encoding="utf-8")
            for index, formats in enumerate(combinations, start=1):
                with self.subTest(formats=formats):
                    argv = ["--baseline", str(baseline)]
                    paths = {}
                    for fmt in formats:
                        ext = {"--markdown": "md", "--excel": "xlsx", "--xmind": "xmind"}[fmt]
                        path = root / f"case-{index}.{ext}"
                        paths[fmt] = path
                        argv.extend([fmt, str(path)])
                    self.assertEqual(render_cases_main(argv), 0)
                    self.assertTrue(all(path.is_file() for path in paths.values()))
                    self.assertEqual(
                        validate_bundle(
                            markdown_path=paths.get("--markdown"),
                            excel_path=paths.get("--excel"),
                            xmind_path=paths.get("--xmind"),
                        ),
                        [],
                    )

    def test_export_inspect_and_sync_xmind(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            baseline = root / "baseline.json"
            baseline.write_text(json.dumps(valid_ir(), ensure_ascii=False), encoding="utf-8")
            md, xm = root / "case.md", root / "case.xmind"
            self.assertEqual(render_cases_main(["--baseline", str(baseline), "--markdown", str(md), "--xmind", str(xm)]), 0)
            exported, errors, _warnings = merge_artifacts_to_ir(xmind_path=xm)
            self.assertEqual(errors, [])
            self.assertEqual(len(exported["cases"]), 1)
            lines, errors = inspect_artifacts(xmind_path=xm, merged=True, list_catalog=True)
            self.assertEqual(errors, [])
            self.assertIn("画布：测试用例、需求追溯", "\n".join(lines))
            self.assertEqual(
                sync_artifacts.main(["--from-markdown", str(md), "--xmind", str(xm)]),
                0,
            )


class XMindStageThreeCoverageTests(unittest.TestCase):
    """AUD-34-1: phase-3 coverage gaps for determinism, guards and traceability."""

    @staticmethod
    def _pack(entries: dict[str, bytes]) -> bytes:
        buffer = io.BytesIO()
        with zipfile.ZipFile(buffer, "w") as archive:
            for name, data in entries.items():
                archive.writestr(name, data)
        return buffer.getvalue()

    @classmethod
    def _attached(cls, topic: dict) -> list[dict]:
        children = topic.get("children")
        if not isinstance(children, dict):
            return []
        attached = children.get("attached")
        return list(attached) if isinstance(attached, list) else []

    @classmethod
    def _find(cls, topic: dict, title: str) -> dict | None:
        if isinstance(topic, dict) and topic.get("title") == title:
            return topic
        if not isinstance(topic, dict):
            return None
        for child in cls._attached(topic):
            found = cls._find(child, title)
            if found is not None:
                return found
        return None

    @classmethod
    def _collect_ids(cls, sheets: list) -> list[str]:
        ids: list[str] = []

        def walk(topic: dict) -> None:
            ids.append(topic.get("id"))
            for child in cls._attached(topic):
                walk(child)

        for sheet in sheets:
            ids.append(sheet.get("id"))
            walk(sheet.get("rootTopic") or {})
        return ids

    def _validate_entries(
        self,
        entries: dict[str, bytes],
        baseline: dict | None = None,
        sheet_name: str = "测试用例",
    ) -> tuple[dict, list[str]]:
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "case.xmind"
            path.write_bytes(self._pack(entries))
            return validate_xmind_cases.validate_xmind_file_with_ir(
                path, sheet_name=sheet_name, baseline=baseline
            )

    def _validate_mutated(
        self,
        mutate,
        ir: dict | None = None,
        baseline: dict | None = None,
        sheet_name: str = "测试用例",
    ) -> tuple[dict, list[str]]:
        files = build_xmind_files(ir or valid_ir(), sheet_name=sheet_name)
        content = json.loads(files["content.json"])
        mutate(content)
        mutated = {
            **files,
            "content.json": json.dumps(content, ensure_ascii=False).encode("utf-8"),
        }
        return self._validate_entries(
            mutated, baseline=baseline, sheet_name=sheet_name
        )

    @staticmethod
    def _case_topic(content: list) -> dict:
        module = XMindStageThreeCoverageTests._attached(content[0]["rootTopic"])[0]
        return XMindStageThreeCoverageTests._attached(module)[0]

    @staticmethod
    def _grouped_ir() -> dict:
        ir = valid_ir()
        ir["cases"][0]["group"] = "校验规则"
        return ir

    def _interleaved_ir(self) -> dict:
        ir = valid_ir()
        case = ir["cases"][0]
        case.update({"id": "TC-ZC-001", "title": "交错追溯用例"})
        case["traceability_refs"] = ["TRACE-C1", "TRACE-C2"]
        ir["traceability"] = [
            {
                "id": "TRACE-C1",
                "source": "需求.md",
                "location": "1.1",
                "rule": "规则一",
                "status": "已覆盖",
                "case_ids": ["TC-ZC-001"],
            },
            {
                "id": "TRACE-P1",
                "source": "需求.md",
                "location": "1.2",
                "status": "待确认",
                "issue": "未明确一",
                "assumption": "假设一",
                "question": "问题一",
            },
            {
                "id": "TRACE-C2",
                "source": "需求.md",
                "location": "1.3",
                "rule": "规则二",
                "status": "已覆盖",
                "case_ids": ["TC-ZC-001"],
            },
            {
                "id": "TRACE-P2",
                "source": "需求.md",
                "location": "1.4",
                "status": "待确认",
                "issue": "未明确二",
                "assumption": "假设二",
                "question": "问题二",
            },
        ]
        return ir

    # 1. 确定性 ---------------------------------------------------------
    def test_determinism_build_and_cli_sha256(self):
        ir = valid_ir_two_cases()
        first = build_xmind_bytes(ir)
        second = build_xmind_bytes(deepcopy(ir))
        self.assertEqual(first, second)
        first_sha = hashlib.sha256(first).hexdigest()
        self.assertEqual(first_sha, hashlib.sha256(second).hexdigest())

        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            baseline = root / "ir.json"
            baseline.write_text(
                json.dumps(ir, ensure_ascii=False), encoding="utf-8"
            )
            first_path = root / "first.xmind"
            second_path = root / "second.xmind"
            self.assertEqual(
                render_xmind_cases.main(
                    ["--baseline", str(baseline), "--output", str(first_path)]
                ),
                0,
            )
            self.assertEqual(
                render_xmind_cases.main(
                    ["--baseline", str(baseline), "--output", str(second_path)]
                ),
                0,
            )
            self.assertEqual(first_path.read_bytes(), second_path.read_bytes())
            self.assertEqual(
                hashlib.sha256(first_path.read_bytes()).hexdigest(), first_sha
            )

    def test_zip_entries_are_stored_with_fixed_timestamp(self):
        data = build_xmind_bytes(valid_ir())
        with zipfile.ZipFile(io.BytesIO(data)) as archive:
            infos = archive.infolist()
            self.assertEqual(
                [info.filename for info in infos],
                ["content.json", "metadata.json", "manifest.json"],
            )
            for info in infos:
                self.assertEqual(info.compress_type, zipfile.ZIP_STORED)
                self.assertEqual(info.date_time, (1980, 1, 1, 0, 0, 0))

    def test_metadata_has_expected_versions_creator_and_active_sheet(self):
        files = build_xmind_files(valid_ir())
        metadata = json.loads(files["metadata.json"])
        content = json.loads(files["content.json"])
        self.assertEqual(
            set(metadata),
            {"dataStructureVersion", "layoutEngineVersion", "creator", "activeSheetId"},
        )
        self.assertEqual(metadata["dataStructureVersion"], "3")
        self.assertEqual(metadata["layoutEngineVersion"], "5")
        self.assertEqual(set(metadata["creator"]), {"name", "version"})
        self.assertTrue(metadata["creator"]["name"])
        self.assertTrue(metadata["creator"]["version"])
        self.assertEqual(metadata["activeSheetId"], content[0]["id"])

    # 2. AUD-03 防碰撞 ---------------------------------------------------
    def test_aud03_colon_paths_render_and_ids_are_unique(self):
        ir = valid_ir()
        base = ir["cases"][0]
        cases = []
        for index, suffix in enumerate(("一", "二", "三"), start=1):
            case = deepcopy(base)
            case.update(
                {
                    "id": f"TC-ZF-00{index}",
                    "module": "支付:风控",
                    "group": "校验:规则",
                    "title": f"冒号路径用例{suffix}",
                }
            )
            cases.append(case)
        ir["cases"] = cases
        ir["traceability"][0]["case_ids"] = [case["id"] for case in cases]

        files = build_xmind_files(ir)
        _parsed, errors = self._validate_entries(files)
        self.assertEqual(errors, [])

        ids = self._collect_ids(json.loads(files["content.json"]))
        self.assertEqual(len(ids), 44)
        self.assertEqual(len(ids), len(set(ids)))

    # 3. AUD-06 特殊分组名 -----------------------------------------------
    def test_aud06_special_group_renders_round_trips_and_validates(self):
        ir = valid_ir()
        ir["cases"][0]["group"] = "正向-子分组-P0"
        files = build_xmind_files(ir)
        _parsed, errors = self._validate_entries(files)
        self.assertEqual(errors, [])

        parsed, parse_errors, _warnings, _titles = (
            case_baseline._parse_xmind_from_content(json.loads(files["content.json"]))
        )
        self.assertEqual(parse_errors, [])
        self.assertEqual(parsed["cases"][0]["group"], "正向-子分组-P0")
        self.assertEqual(validate_baseline(parsed), [])

        reserved = deepcopy(ir)
        reserved["cases"][0]["group"] = ALLOWED_CASE_TYPES[0]
        self.assertTrue(
            any(
                "不能使用用例类型名" in error
                for error in validate_baseline(reserved)
            )
        )
        bracketed = deepcopy(ir)
        bracketed["cases"][0]["group"] = "[非法]"
        self.assertTrue(
            any("不得以“[”开头" in error for error in validate_baseline(bracketed))
        )

    # 4. AUD-05 / AUD-09 交错追溯 ----------------------------------------
    def test_aud05_interleaved_traceability_splits_canvases_and_passes(self):
        ir = self._interleaved_ir()
        files = build_xmind_files(ir)
        content = json.loads(files["content.json"])
        self.assertEqual(
            [sheet["title"] for sheet in content], ["测试用例", "需求追溯", "待确认项"]
        )
        self.assertEqual(
            [topic["title"] for topic in self._attached(content[1]["rootTopic"])],
            ["TRACE-C1", "TRACE-C2"],
        )
        self.assertEqual(
            [topic["title"] for topic in self._attached(content[2]["rootTopic"])],
            ["TRACE-P1", "TRACE-P2"],
        )
        _parsed, errors = self._validate_entries(files, baseline=ir)
        self.assertEqual(errors, [])

        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            baseline = root / "ir.json"
            baseline.write_text(
                json.dumps(ir, ensure_ascii=False), encoding="utf-8"
            )
            markdown = root / "case.md"
            xmind = root / "case.xmind"
            self.assertEqual(
                render_cases_main(
                    [
                        "--baseline", str(baseline),
                        "--markdown", str(markdown),
                        "--xmind", str(xmind),
                    ]
                ),
                0,
            )
            self.assertEqual(
                validate_bundle(
                    markdown_path=markdown,
                    xmind_path=xmind,
                    baseline_path=baseline,
                ),
                [],
            )

    def test_aud05_same_status_order_swap_is_rejected(self):
        ir = self._interleaved_ir()
        files = build_xmind_files(ir)

        covered = json.loads(files["content.json"])
        covered_entries = covered[1]["rootTopic"]["children"]["attached"]
        covered_entries[0], covered_entries[1] = covered_entries[1], covered_entries[0]
        _parsed, errors = self._validate_entries(
            {
                **files,
                "content.json": json.dumps(
                    covered, ensure_ascii=False
                ).encode("utf-8"),
            },
            baseline=ir,
        )
        self.assertTrue(
            any("追溯引用顺序与追溯表不一致" in error for error in errors), errors
        )

        pending = json.loads(files["content.json"])
        pending_entries = pending[2]["rootTopic"]["children"]["attached"]
        pending_entries[0], pending_entries[1] = pending_entries[1], pending_entries[0]
        _parsed, errors = self._validate_entries(
            {
                **files,
                "content.json": json.dumps(
                    pending, ensure_ascii=False
                ).encode("utf-8"),
            },
            baseline=ir,
        )
        self.assertTrue(
            any("追溯条目顺序不一致" in error for error in errors), errors
        )

    # 5. AUD-07 逐层类型守卫 ---------------------------------------------
    def test_aud07_type_tampering_returns_chinese_errors_without_crash(self):
        def root(content):
            return content[0]["rootTopic"]

        def case_topic(content):
            return self._find(root(content), "TC-ZC-001 合法手机号注册成功")

        variants = {
            "notes 非对象": lambda content: root(content).__setitem__("notes", "bad"),
            "notes.plain 非对象": lambda content: root(content).__setitem__(
                "notes", {"plain": "bad"}
            ),
            "notes.plain.content 非字符串": lambda content: root(content).__setitem__(
                "notes", {"plain": {"content": 123}}
            ),
            "children 非对象": lambda content: root(content).__setitem__(
                "children", "bad"
            ),
            "children.attached 非数组": lambda content: root(content).__setitem__(
                "children", {"attached": {"x": 1}}
            ),
            "children.attached 含非对象项": lambda content: root(content).__setitem__(
                "children", {"attached": ["bad"]}
            ),
            "labels 非数组": lambda content: root(content).__setitem__("labels", "bad"),
            "labels 含非字符串项": lambda content: case_topic(content).__setitem__(
                "labels", [1, 2, 3]
            ),
            "rootTopic 为 null": lambda content: content[0].__setitem__("rootTopic", None),
            "rootTopic 为数组": lambda content: content[0].__setitem__("rootTopic", []),
            "sheet 非对象": lambda content: content.__setitem__(0, "bad"),
        }
        for label, mutate in variants.items():
            with self.subTest(label=label):
                try:
                    _parsed, errors = self._validate_mutated(mutate)
                except (AttributeError, TypeError) as exc:  # pragma: no cover
                    self.fail(f"{label} 抛出 {type(exc).__name__}: {exc}")
                self.assertTrue(errors, label)
                self.assertTrue(
                    any(
                        re.search(r"[一-鿿]", error) for error in errors
                    ),
                    errors,
                )

    # 6. AUD-10 缺 meta.title -------------------------------------------
    def test_aud10_missing_title_is_generated(self):
        ir = valid_ir()
        ir["meta"].pop("title")
        files = build_xmind_files(ir)
        content = json.loads(files["content.json"])
        self.assertEqual(
            content[0]["rootTopic"]["title"],
            "测试用例 - 2026-11-24 - [注册]",
        )
        _parsed, errors = self._validate_entries(files)
        self.assertEqual(errors, [])

    # 7. AUD-16 多追溯引用顺序 -------------------------------------------
    def test_aud16_multiple_refs_follow_trace_order(self):
        case = deepcopy(valid_ir()["cases"][0])
        case["traceability_refs"] = ["TRACE-C1", "TRACE-C2"]
        forward = render_xmind_cases._build_case_topic(
            case, {"TRACE-C1": 0, "TRACE-C2": 1}, 2
        )
        self.assertEqual(forward["labels"][-1], "追溯: TRACE-C1、TRACE-C2")
        reversed_order = render_xmind_cases._build_case_topic(
            case, {"TRACE-C2": 0, "TRACE-C1": 1}, 2
        )
        self.assertEqual(reversed_order["labels"][-1], "追溯: TRACE-C2、TRACE-C1")

        ir = self._interleaved_ir()
        ir["cases"][0]["traceability_refs"] = ["TRACE-C1", "TRACE-C2"]
        parsed, errors, _w, _t = case_baseline._parse_xmind_from_content(
            json.loads(build_xmind_files(ir)["content.json"])
        )
        self.assertEqual(errors, [])
        self.assertEqual(
            parsed["cases"][0]["traceability_refs"], ["TRACE-C1", "TRACE-C2"]
        )

    # 8. AUD-17 独立 CLI -------------------------------------------------
    def test_aud17_cli_rejects_directory_and_invalid_ir(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            baseline = root / "ir.json"
            baseline.write_text(
                json.dumps(valid_ir(), ensure_ascii=False), encoding="utf-8"
            )
            output_dir = root / "outdir"
            output_dir.mkdir()

            stderr = io.StringIO()
            with redirect_stderr(stderr), redirect_stdout(io.StringIO()):
                code = render_xmind_cases.main(
                    ["--baseline", str(baseline), "--output", str(output_dir)]
                )
            self.assertEqual(code, 1)
            self.assertIn("不能是目录", stderr.getvalue())

            stderr = io.StringIO()
            with redirect_stderr(stderr), redirect_stdout(io.StringIO()):
                code = render_xmind_cases.main(
                    ["--baseline", str(output_dir), "--output", str(root / "x.xmind")]
                )
            self.assertEqual(code, 1)
            self.assertTrue(stderr.getvalue().strip())
            self.assertFalse((root / "x.xmind").exists())

        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            baseline = root / "bad.json"
            baseline.write_text(
                json.dumps(
                    {
                        "schema_version": "2.0",
                        "meta": {},
                        "cases": [],
                        "traceability": [],
                    },
                    ensure_ascii=False,
                ),
                encoding="utf-8",
            )
            output = root / "invalid.xmind"
            stderr = io.StringIO()
            with redirect_stderr(stderr), redirect_stdout(io.StringIO()):
                code = render_xmind_cases.main(
                    ["--baseline", str(baseline), "--output", str(output)]
                )
            self.assertEqual(code, 1)
            self.assertTrue(stderr.getvalue().strip())
            self.assertFalse(output.exists())
            self.assertEqual(
                sorted(path.name for path in root.iterdir()), ["bad.json"]
            )

    def test_aud17_cli_force_and_sheet_name(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            baseline = root / "ir.json"
            baseline.write_text(
                json.dumps(valid_ir(), ensure_ascii=False), encoding="utf-8"
            )
            target = root / "case.xmind"
            self.assertEqual(
                render_xmind_cases.main(
                    ["--baseline", str(baseline), "--output", str(target)]
                ),
                0,
            )
            original = target.read_bytes()
            target.write_bytes(b"stale")

            stderr = io.StringIO()
            with redirect_stderr(stderr), redirect_stdout(io.StringIO()):
                code = render_xmind_cases.main(
                    ["--baseline", str(baseline), "--output", str(target)]
                )
            self.assertEqual(code, 1)
            self.assertIn("已存在", stderr.getvalue())
            self.assertEqual(target.read_bytes(), b"stale")

            self.assertEqual(
                render_xmind_cases.main(
                    [
                        "--baseline", str(baseline),
                        "--output", str(target),
                        "--force",
                    ]
                ),
                0,
            )
            self.assertEqual(target.read_bytes(), original)

            custom = root / "custom.xmind"
            self.assertEqual(
                render_xmind_cases.main(
                    [
                        "--baseline", str(baseline),
                        "--output", str(custom),
                        "--sheet-name", "自定义画布",
                    ]
                ),
                0,
            )
            with zipfile.ZipFile(custom) as archive:
                content = json.loads(archive.read("content.json").decode("utf-8"))
            self.assertEqual(content[0]["title"], "自定义画布")
            self.assertEqual(
                validate_xmind_cases.validate_xmind_file(
                    custom, sheet_name="自定义画布"
                ),
                [],
            )

            fallback_ir = valid_ir()
            fallback_ir["meta"]["sheet_name"] = "自定义默认"
            fallback_baseline = root / "fallback.json"
            fallback_baseline.write_text(
                json.dumps(fallback_ir, ensure_ascii=False), encoding="utf-8"
            )
            fallback = root / "fallback.xmind"
            self.assertEqual(
                render_xmind_cases.main(
                    ["--baseline", str(fallback_baseline), "--output", str(fallback)]
                ),
                0,
            )
            with zipfile.ZipFile(fallback) as archive:
                content = json.loads(archive.read("content.json").decode("utf-8"))
            self.assertEqual(content[0]["title"], "自定义默认")

    # 10. B 组：画布与层级 ------------------------------------------------
    def test_b_group_canvas_and_hierarchy_guards(self):
        def root(content):
            return content[0]["rootTopic"]

        def first_module(content):
            return self._attached(root(content))[0]

        def first_item(content):
            case = self._case_topic(content)
            steps = self._find(case, "测试步骤")
            return self._attached(steps)[0]

        grouped = self._grouped_ir()

        def nested_group(content):
            group = self._attached(self._attached(root(content))[0])[0]
            group["children"]["attached"].append(
                {"id": "nested-group", "class": "topic", "title": "嵌套分组"}
            )

        def deep_topic(content):
            first_item(content)["children"] = {
                "attached": [
                    {"id": "deep-topic", "class": "topic", "title": "更深一层"}
                ]
            }

        variants = [
            (
                "缺 structureClass",
                lambda content: root(content).pop("structureClass"),
                "structureClass 必须为",
                None,
            ),
            (
                "错误 structureClass",
                lambda content: root(content).__setitem__(
                    "structureClass", "org.xmind.ui.map"
                ),
                "structureClass 必须为",
                None,
            ),
            (
                "缺 class",
                lambda content: first_module(content).pop("class"),
                '"class": "topic"',
                None,
            ),
            (
                "重复主题 id",
                lambda content: first_module(content).__setitem__(
                    "id", root(content)["id"]
                ),
                "id 重复",
                None,
            ),
            (
                "空模块",
                lambda content: first_module(content).__setitem__("title", ""),
                "模块节点的 title 必须为非空字符串",
                None,
            ),
            ("嵌套分组", nested_group, "禁止嵌套子模块", grouped),
            (
                "多余画布",
                lambda content: content.append(
                    {
                        "id": "extra-sheet",
                        "class": "sheet",
                        "title": "多余画布",
                        "rootTopic": {
                            "id": "extra-root",
                            "class": "topic",
                            "title": "多余画布",
                        },
                    }
                ),
                "包含多余画布",
                None,
            ),
            (
                "缺需求追溯画布",
                lambda content: content.pop(1),
                "缺少“需求追溯”画布",
                None,
            ),
            ("深度超过 6 层", deep_topic, "嵌套深度超过 6 层", grouped),
        ]
        for label, mutate, expected, ir in variants:
            with self.subTest(label=label):
                _parsed, errors = self._validate_mutated(mutate, ir=ir)
                self.assertTrue(errors, label)
                self.assertTrue(
                    any(expected in error for error in errors),
                    f"{label}: {errors}",
                )

    # 11. C 组：字段、标签与枚举 -----------------------------------------
    def test_c_group_field_label_and_enum_guards(self):
        case_title = "TC-ZC-001 合法手机号注册成功"

        def case_topic(content):
            return self._find(content[0]["rootTopic"], case_title)

        def field(content, label):
            return self._find(case_topic(content), label)

        def swap_fields(content):
            fields = case_topic(content)["children"]["attached"]
            data_index = next(
                index for index, node in enumerate(fields) if node["title"] == "测试数据"
            )
            steps_index = next(
                index for index, node in enumerate(fields) if node["title"] == "测试步骤"
            )
            fields[data_index], fields[steps_index] = (
                fields[steps_index],
                fields[data_index],
            )

        def remove_expected(content):
            fields = case_topic(content)["children"]["attached"]
            fields.remove(field(content, "预期结果"))

        def unnumbered_items(content):
            steps = field(content, "测试步骤")
            items = steps["children"]["attached"]
            items.append(deepcopy(items[0]))

        def leaf_with_child(content):
            item = self._attached(field(content, "测试步骤"))[0]
            item["children"] = {
                "attached": [
                    {"id": "leaf-child", "class": "topic", "title": "非法子节点"}
                ]
            }

        variants = [
            ("字段乱序", swap_fields, "字段顺序必须为"),
            ("缺必填字段", remove_expected, "缺少必填字段“预期结果”"),
            ("多项漏编号", unnumbered_items, "编号开头"),
            ("叶节点带子节点", leaf_with_child, "列表项不得包含子节点"),
            (
                "labels 长度非法",
                lambda content: case_topic(content).__setitem__(
                    "labels", case_topic(content)["labels"][:2]
                ),
                "labels 长度必须为 5",
            ),
            (
                "labels 缺失 1 项",
                lambda content: case_topic(content).__setitem__(
                    "labels",
                    [
                        case_topic(content)["labels"][0],
                        case_topic(content)["labels"][1],
                        case_topic(content)["labels"][2],
                        case_topic(content)["labels"][4],
                    ],
                ),
                "labels 长度必须为 5，实际为 4",
            ),
            (
                "labels 缺设计方法",
                lambda content: case_topic(content)["labels"].__setitem__(3, ""),
                "labels 第 4 项必须为",
            ),
            (
                "labels[0] 非枚举",
                lambda content: case_topic(content)["labels"].__setitem__(
                    0, "非法类型"
                ),
                "labels 第 1 项必须为",
            ),
            (
                "[待确认] 残留",
                lambda content: self._attached(field(content, "预期结果"))[0].__setitem__(
                    "title", "[待确认] 结果待定"
                ),
                "不得保留 [待确认] 标记",
            ),
        ]
        for label, mutate, expected in variants:
            with self.subTest(label=label):
                _parsed, errors = self._validate_mutated(mutate)
                self.assertTrue(errors, label)
                self.assertTrue(
                    any(expected in error for error in errors),
                    f"{label}: {errors}",
                )

    # 12. D 组：追溯一致性 ------------------------------------------------
    def test_d_group_traceability_guards(self):
        def trace_entry(content):
            return self._attached(content[1]["rootTopic"])[0]

        def drop_leaf(content):
            trace_entry(content)["children"]["attached"].pop()

        def mismatch_case_link(content):
            for child in self._attached(trace_entry(content)):
                if child["title"].startswith("关联用例: "):
                    child["title"] = "关联用例: TC-ZC-999"
                    return
            self.fail("未找到关联用例子叶")

        variants = [
            ("追溯条目缺子叶", drop_leaf, "必须恰好包含 4 个子节点"),
            ("关联用例不一致", mismatch_case_link, "关联用例与正文引用不一致"),
            (
                "已覆盖条目标签错误",
                lambda content: trace_entry(content).__setitem__(
                    "labels", ["待确认"]
                ),
                'labels 必须为 ["已覆盖"]',
            ),
        ]
        for label, mutate, expected in variants:
            with self.subTest(label=label):
                _parsed, errors = self._validate_mutated(mutate)
                self.assertTrue(errors, label)
                self.assertTrue(
                    any(expected in error for error in errors),
                    f"{label}: {errors}",
                )

    # 12b. 关联用例列：尾逗号、空项、重复项
    def test_trace_link_rejects_trailing_empty_and_duplicate_ids(self):
        def set_link(link_text: str):
            def mutate(content: dict) -> None:
                entry = self._attached(content[1]["rootTopic"])[0]
                for child in self._attached(entry):
                    if child["title"].startswith("关联用例: "):
                        child["title"] = f"关联用例: {link_text}"
                        return
                self.fail("未找到关联用例子叶")

            return mutate

        variants = [
            ("尾顿号", "TC-ZC-001、", "空项"),
            ("中间空项", "TC-ZC-001、 、TC-ZC-002", "空项"),
            ("重复项", "TC-ZC-001、TC-ZC-001", "重复"),
            ("逗号拒绝", "TC-ZC-001, TC-ZC-002", "不得使用逗号"),
        ]
        for label, link_text, expected in variants:
            with self.subTest(label=label):
                files = build_xmind_files(valid_ir())
                content = json.loads(files["content.json"])
                set_link(link_text)(content)
                mutated = {
                    **files,
                    "content.json": json.dumps(
                        content, ensure_ascii=False
                    ).encode("utf-8"),
                }
                _parsed, errors = self._validate_entries(mutated)
                self.assertTrue(
                    any(expected in error for error in errors),
                    f"{label}: {errors}",
                )

    # 12c. design_method 必填 + labels 固定 5 项
    def test_xmind_requires_design_method_and_five_labels(self):
        files = build_xmind_files(valid_ir())
        content = json.loads(files["content.json"])
        case_topic = self._case_topic(content)
        self.assertEqual(len(case_topic["labels"]), 5)
        self.assertEqual(case_topic["labels"][1], "正向")
        self.assertEqual(case_topic["labels"][3], "等价类划分")

        missing = valid_ir()
        missing["cases"][0]["design_method"] = ""
        with self.assertRaises(ValueError) as context:
            build_xmind_files(missing)
        self.assertIn("design_method", str(context.exception))

        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            baseline = root / "ir.json"
            baseline.write_text(
                json.dumps(missing, ensure_ascii=False), encoding="utf-8"
            )
            output = root / "case.xmind"
            stderr = io.StringIO()
            with redirect_stderr(stderr), redirect_stdout(io.StringIO()):
                code = render_xmind_cases.main(
                    ["--baseline", str(baseline), "--output", str(output)]
                )
            self.assertEqual(code, 1)
            self.assertIn("design_method", stderr.getvalue())
            self.assertFalse(output.exists())


class XMindOrchestrationCoverageTests(unittest.TestCase):
    """AUD-34-1 item 13 + AUD-18: bundle, export/inspect/sync and lock rollback."""

    @staticmethod
    def _render_three(root: Path, ir: dict | None = None) -> tuple[Path, Path, Path]:
        baseline = root / "ir.json"
        baseline.write_text(
            json.dumps(ir or valid_ir_two_cases(), ensure_ascii=False),
            encoding="utf-8",
        )
        markdown = root / "case.md"
        excel = root / "case.xlsx"
        xmind = root / "case.xmind"
        code = render_cases_main(
            [
                "--baseline", str(baseline),
                "--markdown", str(markdown),
                "--excel", str(excel),
                "--xmind", str(xmind),
            ]
        )
        if code != 0:
            raise AssertionError(f"render_cases 退出码 {code}")
        return markdown, excel, xmind

    def test_bundle_all_format_combinations(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            markdown, excel, xmind = self._render_three(root)
            combinations = [
                (["--xmind", str(xmind)], 0),
                (["--markdown", str(markdown), "--xmind", str(xmind)], 0),
                (["--excel", str(excel), "--xmind", str(xmind)], 0),
                (
                    [
                        "--markdown", str(markdown),
                        "--excel", str(excel),
                        "--xmind", str(xmind),
                    ],
                    0,
                ),
                (
                    ["--coverage-only", "--markdown", str(markdown), "--xmind", str(xmind)],
                    0,
                ),
                (
                    ["--coverage-only", "--excel", str(excel), "--xmind", str(xmind)],
                    0,
                ),
                (
                    [
                        "--coverage-only",
                        "--markdown", str(markdown),
                        "--excel", str(excel),
                        "--xmind", str(xmind),
                    ],
                    0,
                ),
            ]
            for argv, expected in combinations:
                with self.subTest(argv=argv):
                    with redirect_stderr(io.StringIO()), redirect_stdout(
                        io.StringIO()
                    ):
                        self.assertEqual(validate_bundle_main(argv), expected)

            with redirect_stderr(io.StringIO()), redirect_stdout(io.StringIO()):
                with self.assertRaises(SystemExit) as context:
                    validate_bundle_main(["--coverage-only", "--xmind", str(xmind)])
            self.assertEqual(context.exception.code, 2)

    def test_bundle_rejects_excel_xmind_notes_drift(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            _markdown, excel, xmind = self._render_three(root)
            self.assertEqual(
                validate_bundle(excel_path=excel, xmind_path=xmind), []
            )

            workbook = load_workbook(excel)
            workbook["生成说明"]["B10"] = "被改写的补充说明"
            workbook.save(excel)

            stderr = io.StringIO()
            with redirect_stderr(stderr), redirect_stdout(io.StringIO()):
                code = validate_bundle_main(
                    ["--excel", str(excel), "--xmind", str(xmind)]
                )
            self.assertEqual(code, 1)
            self.assertIn("根备注补充说明不一致", stderr.getvalue())
            self.assertIn("Excel=", stderr.getvalue())
            self.assertIn("XMind=", stderr.getvalue())

    def test_bundle_requires_design_method_across_formats(self):
        complete = valid_ir_two_cases()
        incomplete = deepcopy(complete)
        incomplete["cases"][0]["design_method"] = ""
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            baseline = root / "ir.json"
            baseline.write_text(
                json.dumps(incomplete, ensure_ascii=False), encoding="utf-8"
            )
            markdown = root / "case.md"
            save_md_text = render_markdown(normalize_baseline(complete))
            markdown.write_text(save_md_text, encoding="utf-8")
            excel = root / "case.xlsx"
            save_workbook_atomic(build_workbook_from_ir(complete), excel)

            md_stderr = io.StringIO()
            with redirect_stderr(md_stderr), redirect_stdout(io.StringIO()):
                self.assertEqual(
                    validate_bundle_main(
                        ["--markdown", str(markdown), "--baseline", str(baseline)]
                    ),
                    1,
                )
            self.assertIn("design_method", md_stderr.getvalue())

            stderr = io.StringIO()
            with redirect_stderr(stderr), redirect_stdout(io.StringIO()):
                code = validate_bundle_main(
                    ["--excel", str(excel), "--baseline", str(baseline)]
                )
            self.assertEqual(code, 1)
            self.assertIn("design_method", stderr.getvalue())

    def test_export_inspect_and_sync_remaining_combinations(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            markdown, excel, xmind = self._render_three(root)
            combos = {
                "xmind": ["--xmind", str(xmind)],
                "md+xmind": ["--markdown", str(markdown), "--xmind", str(xmind)],
                "excel+xmind": ["--excel", str(excel), "--xmind", str(xmind)],
                "three": [
                    "--markdown", str(markdown),
                    "--excel", str(excel),
                    "--xmind", str(xmind),
                ],
            }
            for name, argv in combos.items():
                with self.subTest(export=name):
                    output = root / f"export-{name}.json"
                    with redirect_stderr(io.StringIO()), redirect_stdout(
                        io.StringIO()
                    ):
                        code = case_baseline.main(
                            ["export", *argv, "--output", str(output)]
                        )
                    self.assertEqual(code, 0)
                    exported = json.loads(output.read_text(encoding="utf-8"))
                    self.assertEqual(len(exported["cases"]), 2)

            stdout = io.StringIO()
            with redirect_stderr(io.StringIO()), redirect_stdout(stdout):
                code = case_baseline.main(
                    ["inspect", "--xmind", str(xmind), "--list"]
                )
            self.assertEqual(code, 0)
            self.assertIn("画布：测试用例、需求追溯", stdout.getvalue())

            stdout = io.StringIO()
            with redirect_stderr(io.StringIO()), redirect_stdout(stdout):
                code = case_baseline.main(
                    [
                        "inspect",
                        "--markdown", str(markdown),
                        "--excel", str(excel),
                        "--xmind", str(xmind),
                        "--merged",
                        "--list",
                    ]
                )
            self.assertEqual(code, 0)
            self.assertNotIn("跨源摘要不一致", stdout.getvalue())

            no_dm_md = root / "no-dm.md"
            no_dm_md.write_text(
                markdown.read_text(encoding="utf-8").replace(" · 等价类划分", ""),
                encoding="utf-8",
            )
            new_xmind = root / "synced.xmind"
            stderr = io.StringIO()
            with redirect_stderr(stderr), redirect_stdout(io.StringIO()):
                code = sync_artifacts_main(
                    [
                        "--from-markdown", str(no_dm_md),
                        "--xmind", str(new_xmind),
                    ]
                )
            self.assertEqual(code, 1)
            self.assertFalse(new_xmind.is_file())
            self.assertIn("设计方法", stderr.getvalue())

            direct_xmind = root / "synced-direct.xmind"
            with redirect_stderr(io.StringIO()), redirect_stdout(io.StringIO()):
                self.assertEqual(
                    sync_artifacts_main(
                        [
                            "--from-markdown", str(markdown),
                            "--xmind", str(direct_xmind),
                        ]
                    ),
                    0,
                )
            self.assertTrue(direct_xmind.is_file())

            synced_excel = root / "synced.xlsx"
            synced_xmind = root / "synced-three.xmind"
            with redirect_stderr(io.StringIO()), redirect_stdout(io.StringIO()):
                self.assertEqual(
                    sync_artifacts_main(
                        [
                            "--from-markdown", str(markdown),
                            "--excel", str(synced_excel),
                            "--xmind", str(synced_xmind),
                        ]
                    ),
                    0,
                )
            self.assertTrue(synced_excel.is_file())
            self.assertTrue(synced_xmind.is_file())

    def test_render_lock_rollback_keeps_targets_untouched(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            baseline = root / "ir.json"
            baseline.write_text(
                json.dumps(valid_ir(), ensure_ascii=False), encoding="utf-8"
            )
            markdown = root / "case.md"
            excel = root / "case.xlsx"
            xmind = root / "case.xmind"
            real_replace = validation_utils.replace_file_atomic

            def flaky_replace(temp_path, target_path):
                target = Path(target_path)
                if target.suffix == ".xmind" and not target.name.startswith("."):
                    raise FileLockedError(
                        f"文件被占用，无法写入：{target}（如 XMind）。"
                    )
                return real_replace(temp_path, target_path)

            stderr = io.StringIO()
            with mock.patch.object(
                validation_utils, "replace_file_atomic", side_effect=flaky_replace
            ), redirect_stderr(stderr), redirect_stdout(io.StringIO()):
                code = render_cases_main(
                    [
                        "--baseline", str(baseline),
                        "--markdown", str(markdown),
                        "--excel", str(excel),
                        "--xmind", str(xmind),
                    ]
                )
            self.assertEqual(code, 1)
            self.assertFalse(markdown.exists())
            self.assertFalse(excel.exists())
            self.assertFalse(xmind.exists())
            self.assertTrue(baseline.is_file())
            self.assertEqual(
                [path.name for path in root.iterdir() if path.name.startswith(".")],
                [],
            )
            self.assertIn("写出文件失败", stderr.getvalue())
            self.assertIn("XMind", stderr.getvalue())

    def test_aud18_bundle_parses_xmind_only_once(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            markdown, _excel, xmind = self._render_three(root)

            real_validate = validate_traceability_bundle.validate_xmind_file_with_ir
            with mock.patch.object(
                validate_traceability_bundle,
                "validate_xmind_file_with_ir",
                side_effect=real_validate,
            ) as patched:
                self.assertEqual(
                    validate_bundle(markdown_path=markdown, xmind_path=xmind), []
                )
            self.assertEqual(patched.call_count, 1)

            real_parse = validate_traceability_bundle.parse_xmind_to_ir
            with mock.patch.object(
                validate_traceability_bundle,
                "parse_xmind_to_ir",
                side_effect=real_parse,
            ) as patched:
                self.assertEqual(
                    validate_bundle(
                        markdown_path=markdown,
                        xmind_path=xmind,
                        coverage_only=True,
                    ),
                    [],
                )
            self.assertEqual(patched.call_count, 1)

    def test_aud34_3_sync_new_xmind_requires_design_method(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            markdown = root / "case.md"
            complete_md = render_markdown(normalize_baseline(valid_ir()))
            markdown.write_text(
                complete_md.replace(" · 等价类划分", ""),
                encoding="utf-8",
            )
            xmind = root / "new.xmind"

            _ir, errors, _warnings, mapping = prepare_sync_ir(
                "markdown", markdown_path=markdown, xmind_path=xmind
            )
            self.assertEqual(mapping, {})
            self.assertTrue(
                any("设计方法" in error for error in errors), errors
            )

            stderr = io.StringIO()
            with redirect_stderr(stderr), redirect_stdout(io.StringIO()):
                code = sync_artifacts_main(
                    ["--from-markdown", str(markdown), "--xmind", str(xmind)]
                )
            self.assertEqual(code, 1)
            self.assertFalse(xmind.is_file())
            self.assertIn("同步失败，未写出任何文件", stderr.getvalue())
            self.assertIn("设计方法", stderr.getvalue())

            markdown.write_text(complete_md, encoding="utf-8")
            with redirect_stderr(io.StringIO()), redirect_stdout(io.StringIO()):
                code = sync_artifacts_main(
                    ["--from-markdown", str(markdown), "--xmind", str(xmind)]
                )
            self.assertEqual(code, 0)
            self.assertTrue(xmind.is_file())


class Phase3MergeAndCliTests(unittest.TestCase):
    """Phase 3: merge whitelist, sheet-name precedence, inspect extras and CLI guards."""

    def _render_all(self, directory: Path, ir: dict) -> tuple[Path, Path, Path]:
        baseline = directory / "ir.json"
        baseline.write_text(json.dumps(ir, ensure_ascii=False), encoding="utf-8")
        markdown = directory / "cases.md"
        excel = directory / "cases.xlsx"
        xmind = directory / "cases.xmind"
        self.assertEqual(
            render_cases_main(
                [
                    "--baseline",
                    str(baseline),
                    "--markdown",
                    str(markdown),
                    "--excel",
                    str(excel),
                    "--xmind",
                    str(xmind),
                ]
            ),
            0,
        )
        return markdown, excel, xmind

    def test_merge_matrix_keeps_fields_for_every_primary(self):
        ir = valid_ir()
        ir["cases"][0].update({"group": "示例功能", "polarity": "正向"})
        combos = (
            ("markdown", ("markdown", "excel")),
            ("markdown", ("markdown", "xmind")),
            ("markdown", ("markdown", "excel", "xmind")),
            ("excel", ("excel", "markdown")),
            ("excel", ("excel", "xmind")),
            ("excel", ("excel", "markdown", "xmind")),
            ("xmind", ("xmind", "markdown")),
            ("xmind", ("xmind", "excel")),
            ("xmind", ("xmind", "markdown", "excel")),
        )
        with tempfile.TemporaryDirectory() as directory:
            markdown, excel, xmind = self._render_all(Path(directory), ir)
            paths = {"markdown": markdown, "excel": excel, "xmind": xmind}
            for primary, names in combos:
                kwargs = {
                    f"{name}_path": paths[name]
                    for name in names
                    if name != "markdown"
                }
                kwargs["md_path"] = markdown if "markdown" in names else None
                with self.subTest(primary=primary, sources=names):
                    merged, errors, _warnings = merge_artifacts_to_ir(
                        primary=primary, **kwargs
                    )
                    self.assertEqual(errors, [])
                    case = merged["cases"][0]
                    self.assertEqual(case["id"], "TC-ZC-001")
                    self.assertEqual(case["title"], "合法手机号注册成功")
                    self.assertEqual(case["priority"], "P0")
                    self.assertEqual(case["design_method"], "等价类划分")
                    self.assertEqual(case["group"], "示例功能")
                    self.assertEqual(case["polarity"], "正向")
                    self.assertEqual(case["pre_operations"], ["用户未注册。"])
                    self.assertEqual(case["test_data"], ["手机号: <测试手机号>"])
                    self.assertEqual(case["steps"], ["提交合法手机号。"])
                    self.assertEqual(case["expected_results"], ["注册成功。"])
                    self.assertEqual(case["post_operations"], ["删除本次注册的账号。"])
                    self.assertEqual(case["traceability_refs"], ["TRACE-REG-001"])
                    self.assertEqual(merged["meta"]["coverage"], "覆盖注册主流程")
                    self.assertEqual(merged["meta"]["requirement_name"], "注册")
                    self.assertEqual(merged["meta"]["release_date"], "2026-11-24")

    def test_markdown_primary_never_resurrects_deleted_fields(self):
        ir = valid_ir()
        ir["cases"][0].update({"group": "示例功能", "polarity": "反向"})
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            _markdown, excel, xmind = self._render_all(directory_path, ir)
            edited = deepcopy(ir)
            edited["cases"][0]["group"] = ""
            edited["cases"][0]["post_operations"] = []
            markdown = directory_path / "edited.md"
            markdown.write_text(
                render_markdown(normalize_baseline(edited)), encoding="utf-8"
            )
            merged, errors, _warnings = merge_artifacts_to_ir(
                md_path=markdown,
                excel_path=excel,
                xmind_path=xmind,
                primary="markdown",
            )
        self.assertEqual(errors, [])
        case = merged["cases"][0]
        self.assertEqual(case["group"], "")
        self.assertEqual(case["post_operations"], [])
        self.assertEqual(case["design_method"], "等价类划分")

    def test_xmind_primary_backfills_notes_from_excel_only(self):
        empty_meta = valid_ir()
        empty_meta["meta"]["coverage"] = ""
        empty_meta["meta"]["notes"] = ""
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            _markdown, excel, xmind = self._render_all(directory_path, empty_meta)
            workbook = load_workbook(excel)
            try:
                info = workbook["生成说明"]
                for row in range(2, 11):
                    if info.cell(row=row, column=1).value == "覆盖范围":
                        info.cell(row=row, column=2).value = "Excel 覆盖范围"
                    if info.cell(row=row, column=1).value == "补充说明":
                        info.cell(row=row, column=2).value = "Excel 补充说明"
                workbook.save(excel)
            finally:
                workbook.close()
            merged, errors, _warnings = merge_artifacts_to_ir(
                xmind_path=xmind, excel_path=excel, primary="xmind"
            )
        self.assertEqual(errors, [])
        self.assertEqual(merged["meta"]["coverage"], "Excel 覆盖范围")
        self.assertEqual(merged["meta"]["notes"], "Excel 补充说明")
        self.assertEqual(merged["cases"][0]["group"], "")
        self.assertEqual(merged["cases"][0]["polarity"], "正向")

    def test_sheet_name_follows_c3_four_level_precedence(self):
        supplement = [("Excel", {"meta": {"sheet_name": "辅助表"}})]

        explicit_base = {"meta": {"sheet_name": "测试用例"}}
        case_baseline._resolve_sheet_name(explicit_base, supplement, "显式表")
        self.assertEqual(explicit_base["meta"]["sheet_name"], "显式表")

        supplement_base = {"meta": {"sheet_name": "测试用例"}}
        case_baseline._resolve_sheet_name(supplement_base, supplement, None)
        self.assertEqual(supplement_base["meta"]["sheet_name"], "辅助表")

        default_explicit_base = {"meta": {"sheet_name": "测试用例"}}
        case_baseline._resolve_sheet_name(
            default_explicit_base, supplement, "测试用例"
        )
        self.assertEqual(default_explicit_base["meta"]["sheet_name"], "辅助表")

        custom_base = {"meta": {"sheet_name": "主源表"}}
        case_baseline._resolve_sheet_name(custom_base, supplement, None)
        self.assertEqual(custom_base["meta"]["sheet_name"], "主源表")

        plain = {"meta": {"sheet_name": "测试用例"}}
        case_baseline._resolve_sheet_name(
            plain, [("Excel", {"meta": {"sheet_name": "测试用例"}})], None
        )
        self.assertEqual(plain["meta"]["sheet_name"], "测试用例")

    def test_canonicalize_traceability_refs_keeps_unknown_and_duplicates(self):
        cases = [
            {
                "id": "TC-ZC-001",
                "traceability_refs": ["TRACE-3", "TRACE-1", "UNKNOWN", "TRACE-2", "TRACE-1"],
            }
        ]
        traceability = [{"id": "TRACE-1"}, {"id": "TRACE-2"}, {"id": "TRACE-3"}]
        case_baseline.canonicalize_case_traceability_refs(cases, traceability)
        self.assertEqual(
            cases[0]["traceability_refs"],
            ["TRACE-1", "TRACE-1", "TRACE-2", "TRACE-3", "UNKNOWN"],
        )

    def test_prepare_render_ir_canonicalizes_refs(self):
        ir = valid_ir_two_cases()
        ir["traceability"] = [
            {
                "id": "TRACE-B",
                "source": "需求.md",
                "location": "1",
                "rule": "规则 B",
                "status": "已覆盖",
                "case_ids": ["TC-ZC-001", "TC-ZC-002"],
            },
            {
                "id": "TRACE-A",
                "source": "需求.md",
                "location": "2",
                "rule": "规则 A",
                "status": "已覆盖",
                "case_ids": ["TC-ZC-001"],
            },
        ]
        ir["cases"][0]["traceability_refs"] = ["TRACE-A", "TRACE-B"]
        ir["cases"][1]["traceability_refs"] = ["TRACE-B"]
        settled, errors, _warnings = prepare_render_ir(ir)
        self.assertEqual(errors, [])
        self.assertEqual(settled["cases"][0]["traceability_refs"], ["TRACE-B", "TRACE-A"])
        self.assertEqual(settled["cases"][1]["traceability_refs"], ["TRACE-B"])

    def test_render_force_is_stateless(self):
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            baseline = directory_path / "ir.json"
            markdown = directory_path / "cases.md"
            baseline.write_text(json.dumps(valid_ir(), ensure_ascii=False), encoding="utf-8")
            argv = ["--baseline", str(baseline), "--markdown", str(markdown)]
            self.assertEqual(render_cases_main(argv), 0)
            markdown.write_text("SENTINEL", encoding="utf-8")
            self.assertEqual(render_cases_main(argv), 1)
            self.assertEqual(markdown.read_text(encoding="utf-8"), "SENTINEL")
            self.assertTrue(baseline.is_file())
            self.assertEqual(render_cases_main([*argv, "--force"]), 0)
            self.assertIn("### TC-ZC-001 ", markdown.read_text(encoding="utf-8"))
            self.assertEqual(
                sorted(path.name for path in directory_path.iterdir()),
                ["cases.md", "ir.json"],
            )

    def test_render_rejects_orphan_id_prefix_and_removed_cleanup_flag(self):
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            baseline = directory_path / "ir.json"
            baseline.write_text(json.dumps(valid_ir(), ensure_ascii=False), encoding="utf-8")
            markdown = directory_path / "cases.md"
            base_argv = [
                "--baseline",
                str(baseline),
                "--markdown",
                str(markdown),
            ]
            with redirect_stderr(io.StringIO()), self.assertRaises(SystemExit) as context:
                render_cases_main([*base_argv, "--id-prefix", "TC-ZC"])
            self.assertEqual(context.exception.code, 2)
            self.assertFalse(markdown.exists())
            self.assertTrue(baseline.is_file())
            with redirect_stderr(io.StringIO()), self.assertRaises(SystemExit) as context:
                render_cases_main([*base_argv, "--cleanup-baseline"])
            self.assertEqual(context.exception.code, 2)
            self.assertFalse(markdown.exists())
            self.assertTrue(baseline.is_file())

    def test_sync_rejects_orphan_arguments(self):
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            markdown = directory_path / "cases.md"
            markdown.write_text(
                render_markdown(normalize_baseline(valid_ir())), encoding="utf-8"
            )
            original = markdown.read_bytes()
            targets = (directory_path / "cases.xlsx", directory_path / "cases.xmind")
            orphans = (
                ("--id-prefix", "TC-ZC"),
                ("--sheet-name", "自定义用例"),
                ("--update-meta",),
            )
            for extra in orphans:
                with self.subTest(extra=extra):
                    with redirect_stderr(io.StringIO()), self.assertRaises(
                        SystemExit
                    ) as context:
                        sync_artifacts_main(
                            ["--from-markdown", str(markdown), *extra]
                        )
                    self.assertEqual(context.exception.code, 2)
                    self.assertEqual(markdown.read_bytes(), original)
                    for target in targets:
                        self.assertFalse(target.exists())

    def test_inspect_search_placeholders_and_health(self):
        ir = valid_ir()
        case = ir["cases"][0]
        case["title"] = "必填项校验"
        case["steps"] = [f"步骤{i}" for i in range(1, 9)] + ["TODO 补充必填项"]
        with tempfile.TemporaryDirectory() as directory:
            baseline = Path(directory) / "ir.json"
            baseline.write_text(json.dumps(ir, ensure_ascii=False), encoding="utf-8")
            lines, errors = inspect_artifacts(
                baseline_path=baseline, search="必填", placeholders=True
            )
            miss_lines, miss_errors = inspect_artifacts(
                baseline_path=baseline, search="不存在的词"
            )
        self.assertEqual(errors, [])
        self.assertEqual(miss_errors, [])
        self.assertIn("[Baseline IR] TC-ZC-001 | 命中字段：用例标题、测试步骤", lines)
        self.assertTrue(
            any("TODO" in line and "测试步骤 第 9 条" in line for line in lines), lines
        )
        self.assertTrue(
            any(line.startswith("提示：") and "超过建议上限" in line for line in lines),
            lines,
        )
        self.assertTrue(
            any(line.startswith("提示：") and "含占位词“TODO”" in line for line in lines),
            lines,
        )
        self.assertIn("未找到包含“不存在的词”的用例。", miss_lines)

    def test_inspect_flags_priority_imbalance(self):
        ir = valid_ir()
        base_case = ir["cases"][0]
        cases = []
        for index in range(1, 11):
            case = deepcopy(base_case)
            case.update({"id": f"TC-ZC-{index:03d}", "title": f"场景 {index}"})
            cases.append(case)
        ir["cases"] = cases
        ir["traceability"][0]["case_ids"] = [case["id"] for case in cases]
        with tempfile.TemporaryDirectory() as directory:
            baseline = Path(directory) / "ir.json"
            baseline.write_text(json.dumps(ir, ensure_ascii=False), encoding="utf-8")
            lines, errors = inspect_artifacts(
                baseline_path=baseline, search="场景 1"
            )
        self.assertEqual(errors, [])
        self.assertTrue(
            any(
                line.startswith("提示：")
                and "优先级分布失衡" in line
                and "P0 占比 10/10" in line
                for line in lines
            ),
            lines,
        )

    def test_inspect_new_flags_combine_with_existing_options(self):
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            markdown, excel, _xmind = self._render_all(directory_path, valid_ir())
            baseline = directory_path / "ir.json"
            lines, errors = inspect_artifacts(
                markdown_path=markdown,
                excel_path=excel,
                baseline_path=baseline,
                merged=True,
                list_catalog=True,
                ids=["TC-ZC-001"],
                trace_ids=["TRACE-REG-001"],
                search="注册",
                placeholders=True,
            )
        self.assertEqual(errors, [])
        headers = [line for line in lines if line.startswith("=== ")]
        self.assertEqual(headers[0], "=== 合并摘要（Markdown + Excel + Baseline IR） ===")
        self.assertIn("=== 用例目录 ===", headers)
        self.assertIn("=== 追溯目录 ===", headers)
        self.assertIn("--- TC-ZC-001 ---", lines)
        self.assertIn("--- TRACE-REG-001 ---", lines)
        self.assertIn(
            "TC-ZC-001 | 命中字段：用例标题、模块、前置操作、预期结果、后置操作",
            lines,
        )
        self.assertIn("未发现占位项。", lines)

    def _many_cases(self, count: int, priority: str) -> dict:
        ir = valid_ir()
        base_case = ir["cases"][0]
        cases = []
        for index in range(1, count + 1):
            case = deepcopy(base_case)
            case.update(
                {
                    "id": f"TC-ZC-{index:03d}",
                    "title": f"场景 {index}",
                    "priority": priority,
                }
            )
            cases.append(case)
        ir["cases"] = cases
        ir["traceability"][0]["case_ids"] = [case["id"] for case in cases]
        return ir

    def _inspect_health(self, ir: dict) -> list[str]:
        with tempfile.TemporaryDirectory() as directory:
            baseline = Path(directory) / "ir.json"
            baseline.write_text(json.dumps(ir, ensure_ascii=False), encoding="utf-8")
            lines, errors = inspect_artifacts(baseline_path=baseline)
        self.assertEqual(errors, [])
        return lines

    def test_inspect_health_reports_without_extra_flags(self):
        ir = valid_ir()
        ir["cases"][0]["steps"] = [f"步骤{i}" for i in range(1, 10)]
        lines = self._inspect_health(ir)
        self.assertTrue(
            any(line.startswith("提示：") and "超过建议上限" in line for line in lines),
            lines,
        )

    def test_inspect_health_silent_for_healthy_data(self):
        lines = self._inspect_health(valid_ir())
        self.assertFalse(
            any(
                line.startswith("提示：")
                and any(
                    marker in line
                    for marker in ("同名子模块", "占位词", "超过建议上限", "优先级分布失衡")
                )
                for line in lines
            ),
            lines,
        )

    def test_inspect_health_flags_same_name_group(self):
        ir = valid_ir()
        ir["cases"][0]["group"] = "注册模块"
        lines = self._inspect_health(ir)
        self.assertTrue(
            any("同名子模块" in line for line in lines if line.startswith("提示：")),
            lines,
        )

    def test_inspect_health_priority_boundaries(self):
        for count, p4 in ((10, 6), (10, 5), (9, 9)):
            with self.subTest(count=count, p4=p4):
                ir = self._many_cases(count, "P1")
                for case in ir["cases"][:p4]:
                    case["priority"] = "P4"
                lines = self._inspect_health(ir)
                imbalance = [
                    line for line in lines if "优先级分布失衡" in line
                ]
                if count == 10 and p4 == 6:
                    self.assertTrue(imbalance, lines)
                    self.assertIn("P4 占比 6/10", imbalance[0])
                else:
                    self.assertEqual(imbalance, [], lines)

    def test_inspect_health_not_concatenated_across_sources(self):
        ir = self._many_cases(5, "P0")
        ir["cases"][0]["steps"] = [f"步骤{i}" for i in range(1, 10)]
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            baseline = directory_path / "ir.json"
            baseline.write_text(json.dumps(ir, ensure_ascii=False), encoding="utf-8")
            markdown = directory_path / "cases.md"
            excel = directory_path / "cases.xlsx"
            self.assertEqual(
                render_cases_main(
                    [
                        "--baseline",
                        str(baseline),
                        "--markdown",
                        str(markdown),
                        "--excel",
                        str(excel),
                    ]
                ),
                0,
            )
            lines, errors = inspect_artifacts(
                markdown_path=markdown, excel_path=excel
            )
        self.assertEqual(errors, [])
        self.assertFalse(
            any("优先级分布失衡" in line for line in lines), lines
        )
        self.assertTrue(
            any(line.startswith("提示：[Markdown] ") for line in lines), lines
        )
        self.assertTrue(
            any(line.startswith("提示：[Excel] ") for line in lines), lines
        )

    def test_inspect_merged_excel_xmind_group_hint_uses_xmind(self):
        ir = valid_ir()
        ir["cases"][0]["group"] = ""
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            baseline = directory_path / "ir.json"
            baseline.write_text(json.dumps(ir, ensure_ascii=False), encoding="utf-8")
            excel = directory_path / "cases.xlsx"
            xmind = directory_path / "cases.xmind"
            self.assertEqual(
                render_cases_main(
                    [
                        "--baseline",
                        str(baseline),
                        "--excel",
                        str(excel),
                        "--xmind",
                        str(xmind),
                    ]
                ),
                0,
            )
            lines, errors = inspect_artifacts(
                excel_path=excel,
                xmind_path=xmind,
                merged=True,
                ids=["TC-ZC-001"],
            )
        self.assertEqual(errors, [])
        self.assertIn("模块：注册模块；子模块：（无）；用例性质：正向", lines)
        self.assertFalse(
            any("其他源无此用例" in line for line in lines), lines
        )

    def test_merge_fallback_primary_uses_effective_source(self):
        ir = valid_ir()
        ir["cases"][0].update(
            {
                "group": "示例功能",
                "test_data": ["手机号: <测试手机号>"],
                "post_operations": ["删除本次注册的账号。"],
            }
        )
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            _markdown, excel, xmind = self._render_all(directory_path, ir)
            edited = deepcopy(ir)
            edited["cases"][0]["group"] = ""
            edited["cases"][0]["test_data"] = []
            edited["cases"][0]["post_operations"] = []
            markdown = directory_path / "edited.md"
            markdown.write_text(
                render_markdown(normalize_baseline(edited)), encoding="utf-8"
            )
            merged, errors, _warnings = merge_artifacts_to_ir(
                md_path=markdown, xmind_path=xmind, primary="excel"
            )
            self.assertEqual(errors, [])
            case = merged["cases"][0]
            self.assertEqual(case["group"], "")
            self.assertEqual(case["test_data"], [])
            self.assertEqual(case["post_operations"], [])

            excel_merged, excel_errors, warnings = merge_artifacts_to_ir(excel_path=excel)
            self.assertEqual(excel_errors, [])
            self.assertEqual(warnings, [])
            self.assertEqual(excel_merged["cases"][0]["polarity"], "正向")
            self.assertEqual(excel_merged["cases"][0]["group"], "示例功能")

    def test_merge_fallback_to_xmind_uses_xmind_whitelist(self):
        empty_meta = valid_ir()
        empty_meta["meta"]["coverage"] = ""
        empty_meta["meta"]["notes"] = ""
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            _markdown, excel, xmind = self._render_all(directory_path, empty_meta)
            workbook = load_workbook(excel)
            try:
                info = workbook["生成说明"]
                for row in range(2, 11):
                    if info.cell(row=row, column=1).value == "覆盖范围":
                        info.cell(row=row, column=2).value = "Excel 覆盖范围"
                workbook.save(excel)
            finally:
                workbook.close()
            merged, errors, _warnings = merge_artifacts_to_ir(
                excel_path=excel, xmind_path=xmind
            )
        self.assertEqual(errors, [])
        self.assertEqual(merged["meta"]["coverage"], "Excel 覆盖范围")

    def test_orphan_guards_reject_empty_string_arguments(self):
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            baseline = directory_path / "ir.json"
            baseline.write_text(json.dumps(valid_ir(), ensure_ascii=False), encoding="utf-8")
            with redirect_stderr(io.StringIO()), self.assertRaises(SystemExit) as context:
                render_cases_main(
                    [
                        "--baseline",
                        str(baseline),
                        "--markdown",
                        str(directory_path / "cases.md"),
                        "--id-prefix",
                        "",
                    ]
                )
            self.assertEqual(context.exception.code, 2)

            markdown = directory_path / "sync.md"
            markdown.write_text(
                render_markdown(normalize_baseline(valid_ir())), encoding="utf-8"
            )
            for extra in (
                ("--id-prefix", ""),
                ("--sheet-name", ""),
            ):
                with self.subTest(extra=extra):
                    with redirect_stderr(io.StringIO()), self.assertRaises(
                        SystemExit
                    ) as context:
                        sync_artifacts_main(
                            ["--from-markdown", str(markdown), *extra]
                        )
                    self.assertEqual(context.exception.code, 2)

    def test_sync_custom_sheet_name_round_trip_for_xmind(self):
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            markdown = directory_path / "cases.md"
            markdown.write_text(
                render_markdown(normalize_baseline(valid_ir())), encoding="utf-8"
            )
            xmind = directory_path / "cases.xmind"
            first_argv = [
                "--from-markdown",
                str(markdown),
                "--xmind",
                str(xmind),
                "--sheet-name",
                "自定义画布",
            ]
            with redirect_stdout(io.StringIO()), redirect_stderr(io.StringIO()):
                self.assertEqual(sync_artifacts_main(first_argv), 0)
            self.assertTrue(xmind.is_file())
            second_argv = [
                "--from-markdown",
                str(markdown),
                "--xmind",
                str(xmind),
                "--sheet-name",
                "自定义画布",
            ]
            with redirect_stdout(io.StringIO()), redirect_stderr(io.StringIO()):
                self.assertEqual(sync_artifacts_main(second_argv), 0)
            parsed, errors, _warnings, _titles = case_baseline._parse_xmind_with_sheets(
                xmind, sheet_name="自定义画布", strict_count=False
            )
            self.assertEqual(errors, [])
            self.assertEqual(parsed["meta"]["sheet_name"], "自定义画布")
            with redirect_stdout(io.StringIO()), redirect_stderr(io.StringIO()):
                self.assertEqual(
                    validate_xmind_cases.main(
                        [
                            "--path",
                            str(xmind),
                            "--sheet-name",
                            "自定义画布",
                        ]
                    ),
                    0,
                )

    def test_markdown_only_sync_has_no_design_method_warning(self):
        with tempfile.TemporaryDirectory() as directory:
            markdown = Path(directory) / "cases.md"
            markdown.write_text(
                render_markdown(normalize_baseline(valid_ir())), encoding="utf-8"
            )
            _ir, errors, warnings, _mapping = prepare_sync_ir("markdown", markdown_path=markdown)
        self.assertEqual(errors, [])
        self.assertFalse(
            any("design_method" in warning for warning in warnings), warnings
        )

    def test_markdown_only_export_then_check_closes_the_loop(self):
        with tempfile.TemporaryDirectory() as directory:
            directory_path = Path(directory)
            baseline = directory_path / "ir.json"
            baseline.write_text(
                json.dumps(valid_ir(), ensure_ascii=False), encoding="utf-8"
            )
            markdown = directory_path / "cases.md"
            self.assertEqual(
                render_cases_main(
                    ["--baseline", str(baseline), "--markdown", str(markdown)]
                ),
                0,
            )
            exported = directory_path / "exported.json"
            self.assertEqual(
                case_baseline.main(
                    ["export", "--markdown", str(markdown), "--output", str(exported)]
                ),
                0,
            )
            self.assertEqual(
                case_baseline.main(["check", "--baseline", str(exported)]), 0
            )


class OfficeInputAuditTests(unittest.TestCase):
    @staticmethod
    def _build_docx(
        path: Path,
        *,
        include_extended: bool = True,
        include_notes: bool = True,
        include_media: bool = True,
        include_embeddings: bool = False,
        extra_comment_count: int = 0,
    ) -> None:
        doc_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            "<w:body>"
            "<w:p>"
            '<w:commentRangeStart w:id="1"/>'
            "<w:r><w:t>第一章 登录与安全需求正文第一段用于验证六十字符上下文锚点定位是否准确无误，这里追加足够长的描述文本以确保总长度超过六十个字符并被精确截取。</w:t></w:r>"
            '<w:commentRangeEnd w:id="1"/>'
            "</w:p>"
            "<w:tbl>"
            "<w:tr><w:tc><w:p><w:r><w:t>字段名</w:t></w:r></w:p></w:tc>"
            "<w:tc><w:p><w:r><w:t>约束说明</w:t></w:r></w:p></w:tc></w:tr>"
            "<w:tr><w:tc><w:p><w:r><w:t>mobile</w:t></w:r></w:p></w:tc>"
            "<w:tc><w:p><w:r><w:t>11位数字</w:t></w:r></w:p></w:tc></w:tr>"
            "</w:tbl>"
            "</w:body></w:document>"
        )
        comment_nodes = [
            '<w:comment w:id="1" w:author="产品经理" w:date="2026-12-08T10:00:00Z">'
            '<w:p w14:paraId="PARA0001"><w:r><w:t>手机号须支持国际区号前校验</w:t></w:r></w:p>'
            "</w:comment>"
        ]
        for idx in range(2, 2 + extra_comment_count):
            comment_nodes.append(
                f'<w:comment w:id="{idx}" w:author="审阅人" w:date="2026-12-08T10:00:00Z">'
                f'<w:p><w:r><w:t>批量批注内容第{idx}条：{("中文字段说明" * 12)}</w:t></w:r></w:p>'
                "</w:comment>"
            )
        comments_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
            'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">'
            + "".join(comment_nodes)
            + "</w:comments>"
        )
        with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("word/document.xml", doc_xml)
            zf.writestr("word/comments.xml", comments_xml)
            if include_extended:
                zf.writestr(
                    "word/commentsExtended.xml",
                    '<?xml version="1.0" encoding="UTF-8"?>'
                    '<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">'
                    '<w15:commentEx w15:paraId="PARA0001" w15:done="0"/>'
                    "</w15:commentsEx>",
                )
            if include_notes:
                zf.writestr(
                    "word/footnotes.xml",
                    '<?xml version="1.0" encoding="UTF-8"?>'
                    '<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                    '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:t>---</w:t></w:r></w:p></w:footnote>'
                    '<w:footnote w:id="1"><w:p><w:r><w:t>脚注：历史数据迁移另见附录A</w:t></w:r></w:p></w:footnote>'
                    "</w:footnotes>",
                )
                zf.writestr(
                    "word/endnotes.xml",
                    '<?xml version="1.0" encoding="UTF-8"?>'
                    '<w:endnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                    '<w:endnote w:id="1"><w:p><w:r><w:t>尾注：外部接口超时默认 5 秒</w:t></w:r></w:p></w:endnote>'
                    "</w:endnotes>",
                )
            if include_media:
                zf.writestr("word/media/image1.png", b"\x89PNG\r\n\x1a\n" + b"0" * 32)
            if include_embeddings:
                zf.writestr("word/embeddings/oleObject1.bin", audit_office_inputs.OLE2_MAGIC)

    @staticmethod
    def _build_long_docx(path: Path, text: str) -> None:
        escaped = (
            text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
        )
        doc_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            f"<w:body><w:p><w:r><w:t>{escaped}</w:t></w:r></w:p></w:body></w:document>"
        )
        with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("word/document.xml", doc_xml)

    @staticmethod
    def _run_cli(argv: list[str]) -> tuple[int, str]:
        stdout = io.StringIO()
        stderr = io.StringIO()
        with redirect_stdout(stdout), redirect_stderr(stderr):
            code = audit_office_inputs.main(argv)
        return code, stdout.getvalue() + stderr.getvalue()

    @staticmethod
    def _run_text(argv: list[str]) -> tuple[int, str, str]:
        stdout = io.StringIO()
        stderr = io.StringIO()
        with redirect_stdout(stdout), redirect_stderr(stderr):
            code = audit_office_inputs.main(argv)
        return code, stdout.getvalue(), stderr.getvalue()

    def _run_cli_error(self, argv: list[str]) -> tuple[int, str]:
        stderr = io.StringIO()
        with redirect_stderr(stderr), self.assertRaises(SystemExit) as context:
            audit_office_inputs.main(argv)
        return context.exception.code, stderr.getvalue()

    @staticmethod
    def _build_xlsx(path: Path) -> None:
        wb_xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            "<sheets>"
            '<sheet name="总览表" sheetId="1" r:id="rId1"/>'
            '<sheet name="核心规则表" sheetId="2" r:id="rId2"/>'
            "</sheets></workbook>"
        )
        wb_rels = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>'
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
            "</Relationships>"
        )
        sheet1_rels = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments2.xml"/>'
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/threadedComment" Target="../threadedComments/threadedComment1.xml"/>'
            "</Relationships>"
        )
        comments2 = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            "<authors><author>业务方</author></authors>"
            '<commentList><comment ref="C5" authorId="0"><text><r><t>传统批注：上限按元取整</t></r></text></comment></commentList>'
            "</comments>"
        )
        persons = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<personList xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments">'
            '<person displayName="架构师" id="{P-1}"/>'
            "</personList>"
        )
        threaded1 = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments">'
            '<threadedComment ref="D8" dT="2026-12-08T10:00:00" personId="{P-1}" id="{TC-1}" done="1">'
            "<text>串式批注：需补幂等字段</text></threadedComment></ThreadedComments>"
        )
        with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("xl/workbook.xml", wb_xml)
            zf.writestr("xl/_rels/workbook.xml.rels", wb_rels)
            zf.writestr("xl/worksheets/sheet1.xml", "<worksheet/>")
            zf.writestr("xl/worksheets/sheet2.xml", "<worksheet/>")
            zf.writestr("xl/worksheets/_rels/sheet1.xml.rels", sheet1_rels)
            zf.writestr("xl/comments2.xml", comments2)
            zf.writestr("xl/persons/person.xml", persons)
            zf.writestr("xl/threadedComments/threadedComment1.xml", threaded1)
            zf.writestr("xl/media/proto.png", b"\x89PNG\r\n\x1a\n" + b"1" * 16)

    def test_docx_audit_extracts_implicit_layers_and_body_without_duplication(self):
        with tempfile.TemporaryDirectory() as d:
            docx = Path(d) / "spec.docx"
            self._build_docx(docx)
            stdout = io.StringIO()
            with redirect_stdout(stdout), redirect_stderr(io.StringIO()):
                code = audit_office_inputs.main([str(docx), "--json", "--body", "--offset", "0", "--limit", "500"])
            self.assertEqual(code, 0)
            data = json.loads(stdout.getvalue())[0]
            self.assertEqual(data["stats"], {"paragraphs": 1, "tables": 1})
            self.assertEqual(len(data["comments"]), 1)
            self.assertFalse(data["comments"][0]["done"])
            self.assertEqual(len(data["comments"][0]["anchor"]), 60)
            self.assertEqual([f["text"] for f in data["footnotes"]], ["脚注：历史数据迁移另见附录A"])
            self.assertEqual([e["text"] for e in data["endnotes"]], ["尾注：外部接口超时默认 5 秒"])
            self.assertEqual(data["media"][0]["name"], "word/media/image1.png")
            body_text = data["body_slice"]["text"]
            self.assertEqual(body_text.count("mobile"), 1)
            self.assertIn("字段名 | 约束说明", body_text)
            self.assertIn("mobile | 11位数字", body_text)

    def test_xlsx_audit_maps_sheets_via_rels_and_warns_on_body_flag(self):
        with tempfile.TemporaryDirectory() as d:
            xlsx = Path(d) / "rules.xlsx"
            self._build_xlsx(xlsx)
            stdout = io.StringIO()
            with redirect_stdout(stdout), redirect_stderr(io.StringIO()):
                code = audit_office_inputs.main([str(xlsx), "--json", "--body"])
            self.assertEqual(code, 0)
            data = json.loads(stdout.getvalue())[0]
            self.assertEqual(data["sheets"], ["总览表", "核心规则表"])
            by_kind = {c["kind"]: c for c in data["comments"]}
            self.assertEqual(by_kind["cell_comment"]["sheet"], "核心规则表")
            self.assertEqual(by_kind["cell_comment"]["ref"], "C5")
            self.assertEqual(by_kind["threaded_comment"]["sheet"], "核心规则表")
            self.assertEqual(by_kind["threaded_comment"]["author"], "架构师")
            self.assertTrue(by_kind["threaded_comment"]["done"])
            self.assertTrue(any("--body 仅适用于 .docx" in n for n in data["notices"]))

    def test_audit_utf8_truncation_and_full_override(self):
        with tempfile.TemporaryDirectory() as d:
            docx = Path(d) / "large.docx"
            self._build_docx(docx, include_extended=False, include_notes=False, include_media=False, extra_comment_count=60)
            out_capped = io.StringIO()
            with redirect_stdout(out_capped):
                code = audit_office_inputs.main([str(docx), "--max-output-bytes", "600"])
            self.assertEqual(code, 0)
            self.assertIn("字节上限", out_capped.getvalue())
            out_full = io.StringIO()
            with redirect_stdout(out_full):
                code_full = audit_office_inputs.main([str(docx), "--full"])
            self.assertEqual(code_full, 0)
            self.assertIn("#61", out_full.getvalue())

    def test_audit_rejects_ole2_encrypted_corrupt_and_zip_bomb(self):
        with tempfile.TemporaryDirectory() as d:
            root = Path(d)
            ole2 = root / "ole2.docx"
            ole2.write_bytes(audit_office_inputs.OLE2_MAGIC + b"\x00" * 32)
            corrupt = root / "bad.docx"
            corrupt.write_bytes(b"not-a-zip")
            encrypted = root / "enc.xlsx"
            with zipfile.ZipFile(encrypted, "w") as zf:
                zf.writestr("EncryptionInfo", b"enc")
                zf.writestr("EncryptedPackage", b"enc")
            bomb = root / "bomb.docx"
            with zipfile.ZipFile(bomb, "w", compression=zipfile.ZIP_DEFLATED) as zf:
                zf.writestr("word/document.xml", b"A" * (3 * 1024 * 1024))
            for bad, needle in (
                (ole2, "OLE2"),
                (corrupt, "无法作为 OOXML ZIP 解析"),
                (encrypted, "已加密"),
                (bomb, "压缩比"),
            ):
                with self.subTest(bad=bad.name):
                    stderr = io.StringIO()
                    with redirect_stderr(stderr):
                        code = audit_office_inputs.main([str(bad)])
                    self.assertEqual(code, 1)
                    self.assertIn(needle, stderr.getvalue())

    def _audit_json(self, argv: list[str]) -> dict:
        code, output = self._run_cli(argv)
        self.assertEqual(code, 0, output)
        return json.loads(output)[0]

    def test_audit_body_pagination_covers_nine_thousand_chinese_chars(self):
        body = "需求" * 4500
        self.assertEqual(len(body), 9000)
        with tempfile.TemporaryDirectory() as d:
            docx = Path(d) / "long.docx"
            self._build_long_docx(docx, body)
            pages = []
            offset = 0
            while True:
                data = self._audit_json(
                    [
                        str(docx),
                        "--json",
                        "--body",
                        "--offset",
                        str(offset),
                        "--limit",
                        "6000",
                    ]
                )
                body_slice = data["body_slice"]
                self.assertEqual(body_slice["offset"], offset)
                self.assertEqual(body_slice["total_chars"], 9000)
                self.assertEqual(
                    body_slice["returned_chars"], len(body_slice["text"])
                )
                pages.append(body_slice["text"])
                if body_slice["next_offset"] is None:
                    self.assertFalse(body_slice["offset_exceeds_total"])
                    break
                offset = body_slice["next_offset"]
            self.assertEqual(len(pages), 2)
            self.assertEqual(pages[0], body[:6000])
            self.assertEqual(pages[1], body[6000:])
            self.assertEqual("".join(pages), body)

    def test_audit_body_offset_boundaries(self):
        body = "边界" * 50
        with tempfile.TemporaryDirectory() as d:
            docx = Path(d) / "boundary.docx"
            self._build_long_docx(docx, body)
            total = len(body)
            at_end = self._audit_json(
                [
                    str(docx),
                    "--json",
                    "--body",
                    "--offset",
                    str(total),
                    "--limit",
                    "100",
                ]
            )["body_slice"]
            self.assertEqual(at_end["text"], "")
            self.assertEqual(at_end["returned_chars"], 0)
            self.assertIsNone(at_end["next_offset"])
            self.assertFalse(at_end["offset_exceeds_total"])
            past_end = self._audit_json(
                [
                    str(docx),
                    "--json",
                    "--body",
                    "--offset",
                    str(total + 1),
                    "--limit",
                    "100",
                ]
            )["body_slice"]
            self.assertEqual(past_end["text"], "")
            self.assertEqual(past_end["returned_chars"], 0)
            self.assertIsNone(past_end["next_offset"])
            self.assertTrue(past_end["offset_exceeds_total"])

    def test_audit_body_pagination_cursor_is_per_file(self):
        with tempfile.TemporaryDirectory() as d:
            root = Path(d)
            first = root / "first.docx"
            second = root / "second.docx"
            self._build_long_docx(first, "甲" * 9000)
            self._build_long_docx(second, "乙" * 7000)
            code, output = self._run_cli(
                [str(first), str(second), "--json", "--body", "--limit", "6000"]
            )
            self.assertEqual(code, 0, output)
            reports = json.loads(output)
            self.assertEqual([r["body_slice"]["offset"] for r in reports], [0, 0])
            self.assertEqual(
                [r["body_slice"]["total_chars"] for r in reports], [9000, 7000]
            )
            self.assertEqual(
                [r["body_slice"]["returned_chars"] for r in reports], [6000, 6000]
            )
            self.assertEqual(
                [r["body_slice"]["next_offset"] for r in reports], [6000, 6000]
            )

    def test_audit_body_text_mode_paginates_without_truncation(self):
        body = "需求" * 4500
        with tempfile.TemporaryDirectory() as d:
            docx = Path(d) / "long.docx"
            self._build_long_docx(docx, body)
            code, page1, stderr1 = self._run_text(
                [str(docx), "--body", "--offset", "0", "--limit", "6000"]
            )
            self.assertEqual(code, 0, stderr1)
            self.assertNotIn("字节被截断", page1)
            self.assertIn("returned_chars=6000, next_offset=6000", page1)
            self.assertIn(body[:6000], page1)
            code, page2, stderr2 = self._run_text(
                [str(docx), "--body", "--offset", "6000", "--limit", "6000"]
            )
            self.assertEqual(code, 0, stderr2)
            self.assertNotIn("字节被截断", page2)
            self.assertIn("returned_chars=3000, next_offset=已读完", page2)
            self.assertIn(body[6000:], page2)

    def test_audit_body_text_mode_marks_offset_past_total(self):
        body = "边界" * 50
        with tempfile.TemporaryDirectory() as d:
            docx = Path(d) / "boundary.docx"
            self._build_long_docx(docx, body)
            code, output, stderr = self._run_text(
                [str(docx), "--body", "--offset", "101", "--limit", "100"]
            )
            self.assertEqual(code, 0, stderr)
            self.assertIn("offset 超过正文总长", output)
            code, raw, stderr = self._run_text(
                [str(docx), "--json", "--body", "--offset", "101", "--limit", "100"]
            )
            self.assertEqual(code, 0, stderr)
            self.assertIn('"offset_exceeds_total": true', raw)

    def test_audit_text_report_truncation_hint_suggests_max_output_bytes(self):
        with tempfile.TemporaryDirectory() as d:
            docx = Path(d) / "large.docx"
            self._build_docx(
                docx,
                include_extended=False,
                include_notes=False,
                include_media=False,
                extra_comment_count=60,
            )
            code, output, stderr = self._run_text(
                [str(docx), "--max-output-bytes", "600"]
            )
            self.assertEqual(code, 0, stderr)
            self.assertIn("字节被截断", output)
            self.assertIn("可传 --full 或调大 --max-output-bytes 查看", output)
            self.assertNotIn("--body --offset/--limit", output)

    def test_audit_api_rejects_invalid_body_window(self):
        with tempfile.TemporaryDirectory() as d:
            docx = Path(d) / "case.docx"
            self._build_docx(docx)
            with self.assertRaises(ValueError) as negative:
                audit_office_inputs.audit_files(
                    [docx], include_body=True, offset=-1
                )
            self.assertIn("--offset", str(negative.exception))
            with self.assertRaises(ValueError) as zero_limit:
                audit_office_inputs.audit_files([docx], include_body=True, limit=0)
            self.assertIn("--limit", str(zero_limit.exception))
            xml_entries, binary_headers, errors = (
                audit_office_inputs._read_ooxml_entries_safe(docx)
            )
            self.assertEqual(errors, [])
            with self.assertRaises(ValueError):
                audit_office_inputs._audit_docx(
                    docx,
                    xml_entries,
                    binary_headers,
                    include_body=True,
                    offset=-1,
                )
            with self.assertRaises(ValueError):
                audit_office_inputs._audit_docx(
                    docx,
                    xml_entries,
                    binary_headers,
                    include_body=True,
                    limit=0,
                )

    def test_audit_rejects_max_output_bytes_with_body_or_json(self):
        cases = (
            ["--body", "--max-output-bytes", "600"],
            ["--body", "--max-output-bytes", "600", "--full"],
            ["--json", "--max-output-bytes", "600"],
            ["--json", "--max-output-bytes", "600", "--full"],
        )
        for extra in cases:
            with self.subTest(extra=extra):
                code, stderr = self._run_cli_error(["dummy.docx", *extra])
                self.assertEqual(code, 2)
                self.assertIn("--max-output-bytes", stderr)

    def test_audit_full_does_not_cancel_body_limit_window(self):
        with tempfile.TemporaryDirectory() as d:
            docx = Path(d) / "long.docx"
            self._build_long_docx(docx, "全" * 9000)
            data = self._audit_json(
                [str(docx), "--json", "--body", "--full", "--limit", "100"]
            )
            body_slice = data["body_slice"]
            self.assertEqual(body_slice["returned_chars"], 100)
            self.assertEqual(body_slice["next_offset"], 100)
            self.assertEqual(body_slice["total_chars"], 9000)

    def test_audit_rejects_orphan_pagination_args_and_invalid_numbers(self):
        cases = (
            (["--offset", "0"], "--offset / --limit"),
            (["--limit", "10"], "--offset / --limit"),
            (["--body", "--offset", "-1"], "--offset"),
            (["--body", "--limit", "0"], "--limit"),
            (["--max-items", "-1"], "--max-items"),
            (["--max-chars", "0"], "--max-chars"),
            (["--max-output-bytes", "0"], "--max-output-bytes"),
        )
        for extra, needle in cases:
            with self.subTest(extra=extra):
                code, stderr = self._run_cli_error(["dummy.docx", *extra])
                self.assertEqual(code, 2)
                self.assertIn(needle, stderr)

    def test_audit_notices_separate_media_and_embeddings(self):
        with tempfile.TemporaryDirectory() as d:
            docx = Path(d) / "mixed.docx"
            self._build_docx(docx, include_embeddings=True)
            data = self._audit_json([str(docx), "--json"])
            self.assertEqual([m["name"] for m in data["media"]], ["word/media/image1.png"])
            self.assertEqual(
                [e["name"] for e in data["embeddings"]],
                ["word/embeddings/oleObject1.bin"],
            )
            notices = data["notices"]
            self.assertEqual(len(notices), 2)
            self.assertTrue(any("嵌入图片/媒体" in n for n in notices))
            self.assertTrue(any("OLE/内嵌附件" in n for n in notices))

            code, text_output = self._run_cli([str(docx), "--full"])
            self.assertEqual(code, 0)
            self.assertIn("嵌入媒体（共 1 项，未解压）:", text_output)
            self.assertIn("嵌入附件（共 1 项，未解压）:", text_output)

    def test_xlsx_body_notice_marks_offset_and_limit_ineffective(self):
        with tempfile.TemporaryDirectory() as d:
            xlsx = Path(d) / "rules.xlsx"
            self._build_xlsx(xlsx)
            data = self._audit_json(
                [str(xlsx), "--json", "--body", "--offset", "0", "--limit", "10"]
            )
            self.assertTrue(
                any(
                    "--body 仅适用于 .docx" in n and "对 .xlsx 无效" in n
                    for n in data["notices"]
                )
            )

    def test_normalize_zip_path_preserves_relative_markers(self):
        normalize = audit_office_inputs._normalize_zip_path
        self.assertEqual(
            normalize("./word/media/image1.png"), "word/media/image1.png"
        )
        self.assertEqual(normalize(".rels"), ".rels")
        self.assertEqual(normalize("../evil"), "../evil")
        self.assertEqual(normalize("word\\media\\image1.png"), "word/media/image1.png")
        resolve = audit_office_inputs._resolve_rels_target
        self.assertEqual(
            resolve("xl/workbook.xml", "/xl/worksheets/sheet1.xml"),
            "xl/worksheets/sheet1.xml",
        )
        self.assertEqual(
            resolve("word/document.xml", "media/image1.png"),
            "word/media/image1.png",
        )


class CliHelpCompletenessTests(unittest.TestCase):
    COMMANDS = [
        ["scripts/render_cases.py", "--help"],
        ["scripts/audit_office_inputs.py", "--help"],
        ["scripts/sync_artifacts.py", "--help"],
        ["scripts/validate_markdown_lists.py", "--help"],
        ["scripts/validate_excel_cases.py", "--help"],
        ["scripts/validate_xmind_cases.py", "--help"],
        ["scripts/validate_traceability_bundle.py", "--help"],
        ["scripts/render_excel_cases.py", "--help"],
        ["scripts/render_markdown_cases.py", "--help"],
        ["scripts/render_xmind_cases.py", "--help"],
        ["scripts/case_baseline.py", "--help"],
        ["scripts/case_baseline.py", "check", "--help"],
        ["scripts/case_baseline.py", "export", "--help"],
        ["scripts/case_baseline.py", "assign-ids", "--help"],
        ["scripts/case_baseline.py", "renumber", "--help"],
        ["scripts/case_baseline.py", "inspect", "--help"],
        ["scripts/case_baseline.py", "cleanup", "--help"],
    ]

    def test_all_script_cli_options_have_non_empty_help(self):
        commands = self.COMMANDS
        for cmd in commands:
            with self.subTest(cmd=" ".join(cmd)):
                proc = subprocess.run(
                    [sys.executable, *cmd],
                    cwd=str(ROOT),
                    capture_output=True,
                    text=True,
                    encoding="utf-8",
                )
                self.assertEqual(proc.returncode, 0, proc.stderr)
                lines = proc.stdout.splitlines()
                in_options = False
                for idx, line in enumerate(lines):
                    if line.strip() == "options:":
                        in_options = True
                        continue
                    if in_options and line.startswith("  --"):
                        # Help text may be on the same line (>= 24 chars) or next indented line.
                        has_inline = len(line.strip().split("  ", 1)) == 2 and bool(
                            line.strip().split("  ", 1)[1].strip()
                        )
                        has_next = (
                            idx + 1 < len(lines)
                            and lines[idx + 1].startswith("                        ")
                            and bool(lines[idx + 1].strip())
                        )
                        self.assertTrue(
                            has_inline or has_next,
                            f"{' '.join(cmd)} missing help for line: {line!r}",
                        )

    def test_all_script_cli_descriptions_contain_chinese(self):
        chinese = re.compile(r"[\u4e00-\u9fff]")
        for cmd in self.COMMANDS:
            with self.subTest(cmd=" ".join(cmd)):
                proc = subprocess.run(
                    [sys.executable, *cmd],
                    cwd=str(ROOT),
                    capture_output=True,
                    text=True,
                    encoding="utf-8",
                )
                self.assertEqual(proc.returncode, 0, proc.stderr)
                lines = proc.stdout.splitlines()
                usage_index = next(
                    index
                    for index, line in enumerate(lines)
                    if line.startswith("usage:")
                )
                index = usage_index + 1
                # Skip the remaining (indented) usage lines up to the first blank.
                while index < len(lines) and lines[index].strip():
                    index += 1
                while index < len(lines) and not lines[index].strip():
                    index += 1
                description: list[str] = []
                while index < len(lines):
                    if lines[index].strip() in (
                        "positional arguments:",
                        "options:",
                    ):
                        break
                    description.append(lines[index])
                    index += 1
                text = "\n".join(description)
                self.assertTrue(
                    chinese.search(text),
                    f"{' '.join(cmd)} missing Chinese description: {text!r}",
                )


class DocumentationIntegrityTests(unittest.TestCase):
    @staticmethod
    def _slugify_heading(text: str) -> str:
        out = []
        for ch in text.strip().lower():
            if ch.isalnum() or ch in (" ", "-", "_"):
                out.append("-" if ch == " " else ch)
        return "".join(out)

    def test_markdown_links_and_anchors_resolve(self):
        docs = [
            ROOT / "SKILL.md",
            ROOT / "README.md",
            *sorted((ROOT / "references").glob("*.md")),
        ]
        headings: dict[Path, set[str]] = {}
        for doc in docs:
            hs: set[str] = set()
            in_fence = False
            for line in doc.read_text(encoding="utf-8").splitlines():
                if line.strip().startswith("```"):
                    in_fence = not in_fence
                    continue
                if not in_fence:
                    m = re.match(r"^#{1,6}\s+(.*)$", line)
                    if m:
                        hs.add(self._slugify_heading(m.group(1)))
            headings[doc.resolve()] = hs

        for doc in docs:
            in_fence = False
            for line_no, line in enumerate(doc.read_text(encoding="utf-8").splitlines(), 1):
                if line.strip().startswith("```"):
                    in_fence = not in_fence
                    continue
                if in_fence:
                    continue
                for m in re.finditer(r"\[[^\]]+\]\(([^)]+)\)", line):
                    target_raw = m.group(1)
                    if target_raw.startswith(("http://", "https://")):
                        continue
                    path_part, _, frag = target_raw.partition("#")
                    target = (doc.parent / path_part).resolve() if path_part else doc.resolve()
                    self.assertTrue(
                        target.exists(),
                        f"{doc.relative_to(ROOT)}:{line_no} broken file link: {target_raw}",
                    )
                    if frag:
                        self.assertIn(
                            frag,
                            headings.get(target, set()),
                            f"{doc.relative_to(ROOT)}:{line_no} broken anchor: {target_raw}",
                        )

    def test_skill_docs_contain_no_legacy_or_dangling_plan_refs(self):
        forbidden = (
            "旧版",
            "旧格式",
            "历史任务树",
            "任务树",
            "content.xml",
            "XMind 8",
            "实施计划",
            "新渲染",
            "迁移期",
            "历史兼容",
            "兼容旧",
        )
        targets = [
            ROOT / "SKILL.md",
            ROOT / "README.md",
            *sorted((ROOT / "references").glob("*.md")),
            *sorted((ROOT / "scripts").glob("*.py")),
            ROOT / "assets" / "example-cases-baseline.json",
            ROOT / "assets" / "md-test-case-template.md",
        ]
        for path in targets:
            text = path.read_text(encoding="utf-8")
            for term in forbidden:
                self.assertNotIn(
                    term,
                    text,
                    f"{path.relative_to(ROOT)} still mentions forbidden term {term!r}",
                )
            self.assertNotIn(
                "legacy",
                text.casefold(),
                f"{path.relative_to(ROOT)} still mentions forbidden term 'legacy'",
            )


class MarkdownCardFormatTests(unittest.TestCase):
    """Comprehensive tests for the card-style Markdown format."""

    def test_card_round_trip_edge_cases_and_idempotence(self):
        ir = valid_ir()
        ir["meta"]["coverage"] = "覆盖范围第一段\n\n- 要点一\n- =1+1"
        ir["meta"]["notes"] = "补充说明第一段\n\n+1+1 行首测试"
        ir["traceability"] = [
            {
                "id": "TRACE-EDGE-001",
                "source": "需求文档.md",
                "location": "1.1 | 核心流程",
                "rule": "支持管道符 | 与反斜杠 \\ 的原文",
                "status": "已覆盖",
                "case_ids": [],
            },
            {
                "id": "TRACE-EDGE-Q01",
                "source": "需求文档.md",
                "location": "1.2 边界",
                "status": "待确认",
                "issue": "阈值未明",
                "assumption": "暂按 100",
                "question": "最大值是多少？",
            },
        ]
        base_case = deepcopy(ir["cases"][0])
        ir["cases"] = [
            {
                **deepcopy(base_case),
                "id": "TC-EDGE-001",
                "module": "网关 | 路由",
                "group": "限流 / 策略",
                "type": "功能测试",
                "polarity": "正向",
                "priority": "P0",
                "design_method": "边界值分析",
                "title": "包含 | 管道符与 <占位符> 的分组用例",
                "pre_operations": ["[ ] 已启用协议检查"],
                "test_data": ["-1+1", "1.5 秒", "+1+1"],
                "steps": ["第一步：发送请求 | 携带令牌", "第二步：校验响应"],
                "expected_results": ["返回 200 | 成功"],
                "post_operations": ["清理测试数据"],
                "traceability_refs": ["TRACE-EDGE-001"],
            },
            {
                **deepcopy(base_case),
                "id": "TC-EDGE-002",
                "module": "网关 | 路由",
                "group": "",
                "type": "安全测试",
                "polarity": "反向",
                "priority": "P1",
                "design_method": "错误推测法",
                "title": "无分组用例置于具名子模块之后",
                "pre_operations": ["未携带鉴权信息"],
                "test_data": [],
                "steps": ["直接调用接口"],
                "expected_results": ["返回 401 拒绝访问"],
                "post_operations": [],
                "traceability_refs": ["TRACE-EDGE-001"],
            },
        ]
        prepared, errors, _warnings = prepare_render_ir(ir)
        self.assertEqual(errors, [])

        md1 = render_markdown(prepared)
        self.assertEqual(validate(md1), [])
        self.assertIn("## 待确认项", md1)
        self.assertIn("## 用例目录", md1)
        self.assertLess(md1.index("## 待确认项"), md1.index("## 用例目录"))
        self.assertLess(md1.index("## 用例目录"), md1.index("## 网关 | 路由"))
        self.assertLess(md1.index("### 限流 / 策略"), md1.index("#### TC-EDGE-001"))
        self.assertLess(md1.index("#### TC-EDGE-001"), md1.index("### TC-EDGE-002"))
        self.assertLess(md1.index("### TC-EDGE-002"), md1.index("## 需求追溯"))

        parsed, parse_errors, _warnings = case_baseline.parse_markdown_text(md1)
        self.assertEqual(parse_errors, [])
        self.assertEqual(validate_baseline(parsed), [])
        self.assertEqual(parsed["meta"]["coverage"], prepared["meta"]["coverage"])
        self.assertEqual(parsed["meta"]["notes"], prepared["meta"]["notes"])
        self.assertEqual(parsed["cases"], prepared["cases"])

        md2 = render_markdown(parsed)
        self.assertEqual(md1, md2)

    def test_card_rejects_structural_and_syntax_violations(self):
        ir = valid_ir()
        ir["cases"][0]["group"] = "分组A"
        grouped_md = render_markdown(normalize_baseline(ir))
        ungrouped_md = render_markdown(normalize_baseline(valid_ir()))

        cases = [
            (
                ungrouped_md.replace("## 注册模块", "## 用例目录"),
                "多个 ## 用例目录",
            ),
            (
                ungrouped_md.replace("P0 · 功能测试 · 正向 · 等价类划分", "正向 · 等价类划分 · P0 · 功能测试"),
                None,
            ),
            (
                ungrouped_md.replace("P0 · 功能测试 · 正向 · 等价类划分", "p0 · 功能测试 · 正向 · 等价类划分"),
                "必须为大写 P0..P4",
            ),
            (
                ungrouped_md.replace("P0 · 功能测试 · 正向 · 等价类划分", "P0 · 功能测试 · 正向 · 等价类划分 · 未知标记"),
                "无法识别的标记",
            ),
            (
                ungrouped_md.replace("P0 · 功能测试 · 正向 · 等价类划分", "功能测试 · 正向 · 等价类划分"),
                "缺少优先级",
            ),
            (
                ungrouped_md.replace("P0 · 功能测试 · 正向 · 等价类划分", "P0 · 正向 · 等价类划分"),
                "缺少用例类型",
            ),
            (
                ungrouped_md.replace("P0 · 功能测试 · 正向 · 等价类划分", "P0 · 功能测试 · 等价类划分"),
                "缺少用例性质",
            ),
            (
                ungrouped_md.replace("P0 · 功能测试 · 正向 · 等价类划分", "P0 · 功能测试 · 正向"),
                "缺少设计方法",
            ),
            (
                ungrouped_md.replace(" · 追溯: TRACE-REG-001", ""),
                "缺少“追溯: TRACE-ID”",
            ),
            (
                ungrouped_md.replace("### TC-ZC-001 ", "#### TC-ZC-001 "),
                "缺少三级子模块标题",
            ),
            (
                ungrouped_md.replace("### TC-ZC-001 ", "### [TC-ZC-001] "),
                "不得使用方括号",
            ),
            (
                ungrouped_md.replace("### TC-ZC-001 ", "##### TC-ZC-001 "),
                "不得使用五级及更深标题",
            ),
            (
                ungrouped_md.replace("**测试步骤**\n\n- 提交合法手机号。", "**测试步骤**：提交合法手机号。"),
                "正文须从下一行列表开始",
            ),
            (
                ungrouped_md.replace("> 共 1 条用例（1 个模块） ｜ P0 1 ｜ 正向 1", "> 共 2 条用例（1 个模块）"),
                "用例统计概览与实际不符",
            ),
            (
                ungrouped_md.replace("| TC-ZC-001 | 注册模块 | 合法手机号注册成功 |", "| TC-ZC-001 | 注册模块 | 被改名目录 |"),
                "用例目录与正文用例不一致",
            ),
            (
                ungrouped_md.replace("## 需求追溯", "## 额外模块\n\n### TC-ZC-002 额外用例\n\n> P1 · 功能测试 · 正向 · 等价类划分 · 追溯: TRACE-REG-001\n\n**前置操作**\n\n- 无\n\n**测试步骤**\n\n- 执行\n\n**预期结果**\n\n- 成功\n\n## 需求追溯")
                + "\n## 尾部多余章节\n",
                "必须位于文档末尾",
            ),
            (
                grouped_md.replace("### 分组A", "### TC-ZC-002 无分组先出现\n\n> P1 · 功能测试 · 正向 · 等价类划分 · 追溯: TRACE-REG-001\n\n**前置操作**\n\n- 预置\n\n**测试步骤**\n\n- 执行\n\n**预期结果**\n\n- 成功\n\n### 分组A"),
                "无子模块用例必须排在具名子模块之后",
            ),
        ]
        for text, expected in cases:
            with self.subTest(expected=expected):
                errors = validate(text)
                if expected is None:
                    self.assertEqual(errors, [])
                else:
                    self.assertTrue(
                        any(expected in err for err in errors),
                        (expected, errors),
                    )

        reserved_ir = valid_ir()
        reserved_ir["cases"][0]["module"] = "用例目录"
        self.assertTrue(
            any("保留小节名" in err for err in validate_baseline(reserved_ir))
        )

    def test_card_metadata_sync_conflict_update_and_pure_md_preservation(self):
        ir = valid_ir()
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            markdown = root / "cases.md"
            excel = root / "cases.xlsx"
            xmind = root / "cases.xmind"
            baseline = root / "ir.json"
            baseline.write_text(json.dumps(ir, ensure_ascii=False), encoding="utf-8")
            self.assertEqual(
                render_cases_main(
                    [
                        "--baseline", str(baseline),
                        "--markdown", str(markdown),
                        "--excel", str(excel),
                        "--xmind", str(xmind),
                    ]
                ),
                0,
            )

            # Mutating design_method or coverage/notes in card MD must fail bundle validation.
            tampered_dm = root / "tampered_dm.md"
            tampered_dm.write_text(
                markdown.read_text(encoding="utf-8").replace("等价类划分", "判定表法", 1),
                encoding="utf-8",
            )
            bundle_errs = validate_bundle(
                markdown_path=tampered_dm, excel_path=excel, xmind_path=xmind
            )
            self.assertTrue(any("design_method 不一致" in err for err in bundle_errs), bundle_errs)

            tampered_cov = root / "tampered_cov.md"
            tampered_cov.write_text(
                markdown.read_text(encoding="utf-8").replace("覆盖注册主流程", "被篡改覆盖范围"),
                encoding="utf-8",
            )
            cov_errs = validate_bundle(
                markdown_path=tampered_cov, excel_path=excel, xmind_path=xmind
            )
            self.assertTrue(any("根备注覆盖范围不一致" in err for err in cov_errs), cov_errs)

            # sync_artifacts blocks coverage conflict unless --update-meta is passed.
            markdown.write_text(
                markdown.read_text(encoding="utf-8").replace("覆盖注册主流程", "新覆盖范围"),
                encoding="utf-8",
            )
            self.assertEqual(
                sync_artifacts_main(["--from-markdown", str(markdown), "--excel", str(excel)]),
                1,
            )
            stderr = io.StringIO()
            with redirect_stderr(stderr), redirect_stdout(io.StringIO()):
                code = sync_artifacts_main(
                    [
                        "--from-markdown", str(markdown),
                        "--excel", str(excel),
                        "--xmind", str(xmind),
                        "--update-meta",
                    ]
                )
            self.assertEqual(code, 0, stderr.getvalue())
            self.assertIn("覆盖范围以主源为准", stderr.getvalue())
            self.assertEqual(validate_bundle(markdown_path=markdown, excel_path=excel, xmind_path=xmind), [])

            # Pure-Markdown sync keeps coverage/notes intact.
            self.assertEqual(
                sync_artifacts_main(["--from-markdown", str(markdown)]), 0
            )
            parsed, errors, _ = parse_markdown_to_ir(markdown)
            self.assertEqual(errors, [])
            self.assertEqual(parsed["meta"]["coverage"], "新覆盖范围")
            self.assertEqual(parsed["meta"]["notes"], "基于需求文档生成")

    def test_non_card_task_list_format_is_rejected(self):
        task_list_md = (
            "# 测试用例 - 2026-11-24 - [注册]\n\n"
            "> 用例数量: 用例 1 条\n\n"
            "- [ ] 注册模块\n\n"
            "  - [ ] [功能测试] 正向-提交合法注册-P0\n\n"
            "    > [TC-ZC-001] 追溯: TRACE-REG-001\n\n"
            "    - 前置操作\n\n"
            "      - 用户未注册。\n\n"
            "    - 测试步骤\n\n"
            "      - 提交注册。\n\n"
            "    - 预期结果\n\n"
            "      - 注册成功。\n\n"
            "## 需求追溯\n\n"
            "### 需求追溯表\n\n"
            "| 追溯 ID | 来源 | 定位 | 规则 | 关联用例 |\n"
            "| :--- | :--- | :--- | :--- | :--- |\n"
            "| TRACE-REG-001 | 注册需求.md | 1.1 手机号 | 手机号必须为11位数字 | TC-ZC-001 |\n"
        )
        errors = validate(task_list_md)
        self.assertTrue(errors)

    def test_card_edge_guards_for_attr_heading_catalog_and_preamble_lists(self):
        base = render_markdown(normalize_baseline(valid_ir()))

        # Multi-space pipe separator in attribute line works; empty trace reports clear single error.
        pipe_attr = base.replace(
            "P0 · 功能测试 · 正向 · 等价类划分 · 追溯: TRACE-REG-001",
            "P0  |  功能测试  |  正向  |  等价类划分  |  追溯: TRACE-REG-001",
        )
        self.assertEqual(validate(pipe_attr), [])

        empty_trace = base.replace("追溯: TRACE-REG-001", "追溯: ")
        empty_trace_errors = validate(empty_trace)
        self.assertTrue(
            any("追溯 ID 不能为空" in err for err in empty_trace_errors),
            empty_trace_errors,
        )
        self.assertFalse(
            any("无法识别的标记" in err for err in empty_trace_errors),
            empty_trace_errors,
        )

        # Level-5 heading skips its card block without cascading field/content errors.
        h5_doc = base.replace("### TC-ZC-001 ", "##### TC-ZC-001 ")
        h5_errors = validate(h5_doc)
        self.assertTrue(any("不得使用五级及更深标题" in err for err in h5_errors), h5_errors)
        self.assertFalse(any("卡片之外出现无效内容" in err for err in h5_errors), h5_errors)

        # Malformed catalog header does not trigger redundant "catalog mismatch" cascade.
        bad_catalog = base.replace("| 用例性质 |", "| 极性 |")
        bad_cat_errors = validate(bad_catalog)
        self.assertTrue(any("表头必须为" in err for err in bad_cat_errors), bad_cat_errors)
        self.assertFalse(
            any("用例目录与正文用例不一致" in err for err in bad_cat_errors),
            bad_cat_errors,
        )

        # Multiline preamble notes containing bold field-like headings and lists stay intact.
        ir_notes = valid_ir()
        ir_notes["meta"]["notes"] = "说明总览\n\n**测试步骤**\n\n- 补充项一\n- 补充项二"
        notes_md = render_markdown(normalize_baseline(ir_notes))
        self.assertEqual(validate(notes_md), [])

    def test_card_colon_field_header_dup_stats_and_indented_headings(self):
        base = render_markdown(normalize_baseline(valid_ir()))

        # Trailing colon on a field header must be rejected even if its list item is malformed.
        colon_doc = base.replace("**前置操作**", "**前置操作**：", 1).replace(
            "**测试步骤**\n\n- 提交合法手机号。",
            "**测试步骤**:\n\n1. 提交合法手机号。",
            1,
        )
        colon_errors = validate(colon_doc)
        self.assertTrue(
            any("前置操作" in err and "不得带冒号" in err for err in colon_errors),
            colon_errors,
        )
        self.assertTrue(
            any("测试步骤" in err and "不得带冒号" in err for err in colon_errors),
            colon_errors,
        )

        # Canonical sync refreshes duplicate or missing stats lines via sync_artifacts.py.
        dup_stats = base.replace(
            "> 共 1 条用例（1 个模块） ｜ P0 1 ｜ 正向 1",
            "> 共 9 条用例（1 个模块）\n\n> 共 8 条用例（1 个模块）",
            1,
        )
        with tempfile.TemporaryDirectory() as directory:
            dup_path = Path(directory) / "dup.md"
            dup_path.write_text(dup_stats, encoding="utf-8")
            self.assertEqual(sync_artifacts_main(["--from-markdown", str(dup_path)]), 0)
            fixed_dup = dup_path.read_text(encoding="utf-8")
            self.assertEqual(validate(fixed_dup), [])
            self.assertEqual(fixed_dup.count("> 共 1 条用例"), 1)

            missing_stats = base.replace(
                "\n> 共 1 条用例（1 个模块） ｜ P0 1 ｜ 正向 1\n", "", 1
            )
            missing_path = Path(directory) / "missing.md"
            missing_path.write_text(missing_stats, encoding="utf-8")
            self.assertEqual(sync_artifacts_main(["--from-markdown", str(missing_path)]), 0)
            fixed_missing = missing_path.read_text(encoding="utf-8")
            self.assertEqual(validate(fixed_missing), [])
            self.assertIn("> 共 1 条用例（1 个模块） ｜ P0 1 ｜ 正向 1\n\n**覆盖范围**", fixed_missing)

        # Indented headings in multiline notes and indented continuation lines must not split sections or cards.
        ir_indented = valid_ir()
        ir_indented["meta"]["notes"] = "说明第一行\n\n  ## 附注子标题"
        indented_md = render_markdown(normalize_baseline(ir_indented))
        self.assertEqual(validate(indented_md), [])
        parsed_notes, parsed_errors, _ = case_baseline.parse_markdown_text(indented_md)
        self.assertEqual(parsed_errors, [])
        self.assertEqual(parsed_notes["meta"]["notes"], "说明第一行\n\n  ## 附注子标题")

        indented_card = base.replace(
            "- 提交合法手机号。",
            "- 提交合法手机号。\n  # 备注：缩进井号不截断卡片",
            1,
        )
        parsed_card, card_errors, _ = case_baseline.parse_markdown_text(indented_card)
        self.assertEqual(card_errors, [])
        self.assertEqual(validate(indented_card), [])
        self.assertIn("备注：缩进井号不截断卡片", parsed_card["cases"][0]["steps"][0])


class UnifiedThreeFormatTests(unittest.TestCase):
    """Unified lossless isomorphism across Markdown, Excel and XMind."""

    def _multi_ref_ir(self) -> dict:
        ir = valid_ir_two_cases()
        ir["cases"][0]["traceability_refs"] = ["TRACE-REG-001", "TRACE-REG-002"]
        ir["cases"][1]["traceability_refs"] = ["TRACE-REG-001", "TRACE-REG-002"]
        ir["traceability"] = [
            {
                "id": "TRACE-REG-001",
                "source": "注册需求.md",
                "location": "1.1 手机号",
                "rule": "手机号必须为11位数字",
                "status": "已覆盖",
                "case_ids": ["TC-ZC-001", "TC-ZC-002"],
            },
            {
                "id": "TRACE-REG-002",
                "source": "注册需求.md",
                "location": "1.2 密码",
                "rule": "密码长度需满足要求",
                "status": "已覆盖",
                "case_ids": ["TC-ZC-001", "TC-ZC-002"],
            },
        ]
        return ir

    def _render_three(self, directory: Path, ir: dict) -> tuple[Path, Path, Path, Path]:
        baseline = directory / "ir.json"
        baseline.write_text(json.dumps(ir, ensure_ascii=False), encoding="utf-8")
        markdown = directory / "cases.md"
        excel = directory / "cases.xlsx"
        xmind = directory / "cases.xmind"
        with redirect_stdout(io.StringIO()), redirect_stderr(io.StringIO()):
            code = render_cases_main(
                [
                    "--baseline", str(baseline),
                    "--markdown", str(markdown),
                    "--excel", str(excel),
                    "--xmind", str(xmind),
                    "--force",
                ]
            )
        self.assertEqual(code, 0)
        return baseline, markdown, excel, xmind

    def test_strict_dunhao_delimiter_across_all_three_formats(self):
        ir = self._multi_ref_ir()
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            baseline, markdown, excel, xmind = self._render_three(root, ir)
            self.assertEqual(
                validate_bundle(
                    markdown_path=markdown,
                    excel_path=excel,
                    xmind_path=xmind,
                    baseline_path=baseline,
                ),
                [],
            )

            md_text = markdown.read_text(encoding="utf-8")
            self.assertIn("TRACE-REG-001、TRACE-REG-002", md_text)
            self.assertIn("TC-ZC-001、TC-ZC-002", md_text)

            wb = load_workbook(excel)
            try:
                self.assertEqual(wb["测试用例"]["A3"].value, "TRACE-REG-001、TRACE-REG-002")
                self.assertEqual(wb["需求追溯"]["E3"].value, "TC-ZC-001、TC-ZC-002")
                self.assertEqual(wb["需求追溯"]["E2"].value, "关联用例")
            finally:
                wb.close()

            with zipfile.ZipFile(xmind) as archive:
                content = json.loads(archive.read("content.json").decode("utf-8"))
            case_node = content[0]["rootTopic"]["children"]["attached"][0]["children"]["attached"][0]
            self.assertEqual(case_node["labels"][-1], "追溯: TRACE-REG-001、TRACE-REG-002")
            trace_children = content[1]["rootTopic"]["children"]["attached"][0]["children"]["attached"]
            self.assertEqual(trace_children[-1]["title"], "关联用例: TC-ZC-001、TC-ZC-002")

            for sep in (", ", "，"):
                with self.subTest(sep=sep):
                    bad_md = md_text.replace("TRACE-REG-001、TRACE-REG-002", f"TRACE-REG-001{sep}TRACE-REG-002")
                    bad_md_path = root / "bad.md"
                    bad_md_path.write_text(bad_md, encoding="utf-8")
                    _p, md_errs, _w = parse_markdown_to_ir(bad_md_path)
                    self.assertTrue(any("不得使用逗号" in e for e in md_errs), md_errs)

                    bad_xlsx = root / "bad.xlsx"
                    bad_xlsx.write_bytes(excel.read_bytes())
                    bad_wb = load_workbook(bad_xlsx)
                    bad_wb["测试用例"]["A3"] = f"TRACE-REG-001{sep}TRACE-REG-002"
                    bad_wb["需求追溯"]["E3"] = f"TC-ZC-001{sep}TC-ZC-002"
                    bad_wb.save(bad_xlsx)
                    bad_wb.close()
                    _p, xl_errs, _w = parse_excel_to_ir(bad_xlsx)
                    self.assertTrue(any("不得使用逗号" in e for e in xl_errs), xl_errs)

                    bad_xmind = root / "bad.xmind"
                    bad_content = deepcopy(content)
                    bad_content[0]["rootTopic"]["children"]["attached"][0]["children"]["attached"][0]["labels"][-1] = (
                        f"追溯: TRACE-REG-001{sep}TRACE-REG-002"
                    )
                    bad_content[1]["rootTopic"]["children"]["attached"][0]["children"]["attached"][-1]["title"] = (
                        f"关联用例: TC-ZC-001{sep}TC-ZC-002"
                    )
                    with zipfile.ZipFile(xmind) as src, zipfile.ZipFile(bad_xmind, "w") as dst:
                        for name in src.namelist():
                            data = (
                                json.dumps(bad_content, ensure_ascii=False).encode("utf-8")
                                if name == "content.json"
                                else src.read(name)
                            )
                            dst.writestr(name, data)
                    _ir_x, xm_errs = validate_xmind_cases.validate_xmind_file_with_ir(bad_xmind)
                    self.assertTrue(any("不得使用逗号" in e for e in xm_errs), xm_errs)

    def test_sync_from_excel_and_xmind_in_place_and_trilateral(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            _base, markdown, excel, xmind = self._render_three(root, valid_ir_two_cases())

            # 1) --from-excel single-source in-place normalization + assign-ids
            wb = load_workbook(excel)
            ws = wb["测试用例"]
            ws["B3"] = "NEW"
            ws["L3"] = "第一步输入\n第二步提交"
            wb["生成说明"]["B4"] = "99 条"
            wb.save(excel)
            wb.close()

            with redirect_stdout(io.StringIO()), redirect_stderr(io.StringIO()):
                code = sync_artifacts_main(
                    [
                        "--from-excel", str(excel),
                        "--markdown", str(markdown),
                        "--xmind", str(xmind),
                        "--assign-ids",
                        "--id-prefix", "TC-ZC",
                    ]
                )
            self.assertEqual(code, 0)
            self.assertEqual(validate_excel_file(excel), [])
            self.assertEqual(
                validate_bundle(markdown_path=markdown, excel_path=excel, xmind_path=xmind),
                [],
            )
            wb2 = load_workbook(excel)
            try:
                self.assertEqual(wb2["生成说明"]["B4"].value, "2")
                self.assertEqual(wb2["测试用例"]["L3"].value, "1. 第一步输入\n2. 第二步提交")
                self.assertRegex(wb2["测试用例"]["B3"].value, r"^TC-ZC-\d{3}$")
            finally:
                wb2.close()

            # 2) --from-xmind single-source strips thumbnail & stale root stats, then propagates
            files: dict[str, bytes] = {}
            with zipfile.ZipFile(xmind) as src:
                for name in src.namelist():
                    files[name] = src.read(name)
            content = json.loads(files["content.json"].decode("utf-8"))
            content[0]["rootTopic"]["labels"] = ["用例数量: 99 条", "过期标签"]
            files["content.json"] = json.dumps(content, ensure_ascii=False).encode("utf-8")
            files["Thumbnails/thumbnail.png"] = b"fake-png"
            with zipfile.ZipFile(xmind, "w") as dst:
                for name, data in files.items():
                    dst.writestr(name, data)

            with redirect_stdout(io.StringIO()), redirect_stderr(io.StringIO()):
                code = sync_artifacts_main(
                    [
                        "--from-xmind", str(xmind),
                        "--renumber",
                        "--id-prefix", "TC-NEW",
                    ]
                )
            self.assertEqual(code, 0)
            with zipfile.ZipFile(xmind) as cleaned:
                self.assertNotIn("Thumbnails/thumbnail.png", cleaned.namelist())
                refreshed = json.loads(cleaned.read("content.json").decode("utf-8"))
            self.assertEqual(
                refreshed[0]["rootTopic"]["labels"],
                case_baseline.format_xmind_root_labels(
                    case_baseline.parse_xmind_to_ir(xmind)[0]["cases"], 0
                ),
            )
            with redirect_stdout(io.StringIO()), redirect_stderr(io.StringIO()):
                self.assertEqual(
                    sync_artifacts_main(
                        [
                            "--from-xmind", str(xmind),
                            "--markdown", str(markdown),
                            "--excel", str(excel),
                        ]
                    ),
                    0,
                )
            self.assertEqual(
                validate_bundle(markdown_path=markdown, excel_path=excel, xmind_path=xmind),
                [],
            )

            # 3) --update-meta and invalid CLI flag combos
            ir_meta = valid_ir_two_cases()
            ir_meta["meta"]["coverage"] = "覆盖更新范围"
            markdown.write_text(render_markdown(normalize_baseline(ir_meta)), encoding="utf-8")
            with redirect_stdout(io.StringIO()), redirect_stderr(io.StringIO()):
                self.assertEqual(
                    sync_artifacts_main(
                        [
                            "--from-markdown", str(markdown),
                            "--excel", str(excel),
                            "--xmind", str(xmind),
                            "--update-meta",
                        ]
                    ),
                    0,
                )
            self.assertEqual(
                validate_bundle(markdown_path=markdown, excel_path=excel, xmind_path=xmind),
                [],
            )

            for bad_argv in (
                ["--from-markdown", str(markdown), "--from-excel", str(excel)],
                ["--from-excel", str(excel), "--excel", str(excel)],
                ["--from-xmind", str(xmind), "--xmind", str(xmind)],
            ):
                with self.subTest(bad_argv=bad_argv):
                    with redirect_stderr(io.StringIO()), self.assertRaises(SystemExit) as ctx:
                        sync_artifacts_main(bad_argv)
                    self.assertEqual(ctx.exception.code, 2)

    def test_sync_from_markdown_in_place_and_validator_read_only(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            md_path = root / "cases.md"
            raw = render_markdown(normalize_baseline(valid_ir_two_cases()))
            broken = raw.replace(
                "> 共 2 条用例（1 个模块） ｜ P0 1 · P1 1 ｜ 正向 1 · 反向 1",
                "> 共 99 条用例（1 个模块）",
            ).replace("- 提交合法手机号。", "1. 第一步\n3. 第二步")
            md_path.write_text(broken, encoding="utf-8")

            with redirect_stdout(io.StringIO()), redirect_stderr(io.StringIO()):
                self.assertEqual(sync_artifacts_main(["--from-markdown", str(md_path)]), 0)
            stdout = io.StringIO()
            with redirect_stdout(stdout), redirect_stderr(io.StringIO()):
                self.assertEqual(validate_markdown_main([str(md_path)]), 0)
            self.assertIn("2 条用例", stdout.getvalue())

            with redirect_stderr(io.StringIO()), self.assertRaises(SystemExit) as ctx:
                validate_markdown_main([str(md_path), "--fix"])
            self.assertEqual(ctx.exception.code, 2)

    def test_excel_zip_safety_preflight(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            base_xlsx = root / "valid.xlsx"
            save_workbook_atomic(build_workbook_from_ir(valid_ir()), base_xlsx)
            with zipfile.ZipFile(base_xlsx) as archive:
                base_entries = [(name, archive.read(name)) for name in archive.namelist()]

            dup_xlsx = root / "dup.xlsx"
            with zipfile.ZipFile(dup_xlsx, "w") as zf:
                for name, data in base_entries:
                    zf.writestr(name, data)
                zf.writestr(base_entries[0][0], base_entries[0][1])
            _, dup_errs, _ = parse_excel_to_ir(dup_xlsx)
            self.assertTrue(any("重复条目" in e for e in dup_errs), dup_errs)

            trav_xlsx = root / "trav.xlsx"
            with zipfile.ZipFile(trav_xlsx, "w") as zf:
                for name, data in base_entries:
                    zf.writestr(name, data)
                zf.writestr("../evil.xml", b"<x/>")
            _, trav_errs, _ = parse_excel_to_ir(trav_xlsx)
            self.assertTrue(any("非法归档路径" in e for e in trav_errs), trav_errs)

            enc_xlsx = root / "enc.xlsx"
            enc_data = bytearray(base_xlsx.read_bytes())
            local = enc_data.find(b"PK\x03\x04")
            central = enc_data.find(b"PK\x01\x02")
            enc_data[local + 6] |= 0x01
            enc_data[central + 8] |= 0x01
            enc_xlsx.write_bytes(bytes(enc_data))
            _, enc_errs, _ = parse_excel_to_ir(enc_xlsx)
            self.assertTrue(any("加密" in e for e in enc_errs), enc_errs)

            bomb_xlsx = root / "bomb.xlsx"
            with zipfile.ZipFile(bomb_xlsx, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=9) as zf:
                for name, data in base_entries:
                    zf.writestr(name, data)
                zf.writestr("xl/bomb.bin", b"\x00" * (3 * 1024 * 1024))
            _, bomb_errs, _ = parse_excel_to_ir(bomb_xlsx)
            self.assertTrue(any("压缩比" in e for e in bomb_errs), bomb_errs)

    def test_three_format_multidimensional_stats_consistency(self):
        for label, ir_factory, expected_pending in (
            ("zero_pending", valid_ir_two_cases, 0),
            ("with_pending", pending_ir, 1),
        ):
            with self.subTest(label=label):
                ir = ir_factory()
                stats = case_baseline.compute_case_stats(ir["cases"], expected_pending)
                self.assertEqual(stats["pending_count"], expected_pending)
                with tempfile.TemporaryDirectory() as directory:
                    _b, markdown, excel, xmind = self._render_three(Path(directory), ir)
                    md_text = markdown.read_text(encoding="utf-8")
                    self.assertIn(
                        case_baseline.format_markdown_stats_line(ir["cases"], expected_pending),
                        md_text,
                    )
                    wb = load_workbook(excel)
                    try:
                        info = wb["生成说明"]
                        info_map = {
                            info.cell(r, 1).value: (info.cell(r, 2).value, info.cell(r, 2).data_type)
                            for r in range(2, 11)
                        }
                        self.assertEqual(info_map["用例数量"], (str(stats["case_count"]), "s"))
                        self.assertEqual(info_map["模块数量"], (str(stats["module_count"]), "s"))
                        self.assertEqual(info_map["优先级分布"], (stats["priority_summary"], "s"))
                        self.assertEqual(info_map["用例性质分布"], (stats["polarity_summary"], "s"))
                        self.assertEqual(info_map["待确认项数"], (f"{expected_pending}", "s"))
                    finally:
                        wb.close()

                    with zipfile.ZipFile(xmind) as archive:
                        content = json.loads(archive.read("content.json").decode("utf-8"))
                    root_labels = content[0]["rootTopic"].get("labels", [])
                    self.assertEqual(
                        root_labels,
                        case_baseline.format_xmind_root_labels(ir["cases"], expected_pending),
                    )
                    self.assertFalse(any("," in item or "，" in item for item in root_labels))

    def test_inspect_merged_priority_search_polarity_and_dunhao_ids(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            baseline, markdown, excel, xmind = self._render_three(root, valid_ir_two_cases())
            lines_all, err_all = inspect_artifacts(
                markdown_path=markdown,
                excel_path=excel,
                xmind_path=xmind,
                baseline_path=baseline,
                merged=True,
                search="反向",
            )
            self.assertEqual(err_all, [])
            self.assertEqual(
                lines_all[0],
                "=== 合并摘要（Markdown + XMind + Excel + Baseline IR） ===",
            )
            self.assertTrue(
                any("TC-ZC-002 | 命中字段：用例性质" in line for line in lines_all),
                lines_all,
            )

            lines_no_md, err_no_md = inspect_artifacts(
                excel_path=excel,
                xmind_path=xmind,
                baseline_path=baseline,
                merged=True,
            )
            self.assertEqual(err_no_md, [])
            self.assertEqual(
                lines_no_md[0],
                "=== 合并摘要（XMind + Excel + Baseline IR） ===",
            )

            stdout = io.StringIO()
            with redirect_stdout(stdout), redirect_stderr(io.StringIO()):
                code = case_baseline.main(
                    [
                        "inspect",
                        "--xmind", str(xmind),
                        "--ids", "TC-ZC-001、TC-ZC-002",
                    ]
                )
            self.assertEqual(code, 0)
            self.assertIn("--- TC-ZC-001 ---", stdout.getvalue())
            self.assertIn("--- TC-ZC-002 ---", stdout.getvalue())

    def test_all_three_validators_print_warnings_and_case_count(self):
        import validate_excel_cases

        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            _b, markdown, excel, xmind = self._render_three(root, valid_ir())

            warn_md = root / "warn.md"
            warn_md.write_text(
                markdown.read_text(encoding="utf-8").replace(
                    "- 提交合法手机号。", "- 提交合法手机号。\n  续行说明。"
                ),
                encoding="utf-8",
            )
            md_out, md_err = io.StringIO(), io.StringIO()
            with redirect_stdout(md_out), redirect_stderr(md_err):
                self.assertEqual(validate_markdown_main([str(warn_md)]), 0)
            self.assertIn("（1 条用例）", md_out.getvalue())
            self.assertIn("提示：", md_err.getvalue())

            xl_out, xl_err = io.StringIO(), io.StringIO()
            with mock.patch.object(
                validate_excel_cases,
                "validate_excel_file_with_details",
                return_value=([], ["Excel 模拟提示"], 1),
            ), redirect_stdout(xl_out), redirect_stderr(xl_err):
                self.assertEqual(validate_excel_main([str(excel)]), 0)
            self.assertIn("（1 条用例）", xl_out.getvalue())
            self.assertIn("提示：Excel 模拟提示", xl_err.getvalue())

            xm_out, xm_err = io.StringIO(), io.StringIO()
            with mock.patch.object(
                validate_xmind_cases,
                "validate_xmind_file_with_details",
                return_value=({"cases": [{"id": "TC-ZC-001"}]}, [], ["XMind 模拟提示"]),
            ), redirect_stdout(xm_out), redirect_stderr(xm_err):
                self.assertEqual(validate_xmind_cases.main([str(xmind)]), 0)
            self.assertIn("（1 条用例）", xm_out.getvalue())
            self.assertIn("提示：XMind 模拟提示", xm_err.getvalue())

    def test_render_markdown_cases_uses_commit_files_atomic(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            baseline = root / "ir.json"
            baseline.write_text(json.dumps(valid_ir(), ensure_ascii=False), encoding="utf-8")
            output = root / "cases.md"
            stderr = io.StringIO()
            with mock.patch.object(
                render_markdown_cases,
                "commit_files_atomic",
                return_value=["目标文件被占用。"],
            ) as mocked_commit, redirect_stderr(stderr), redirect_stdout(io.StringIO()):
                code = render_markdown_main(
                    ["--baseline", str(baseline), "--output", str(output)]
                )
            self.assertEqual(code, 1)
            self.assertEqual(mocked_commit.call_count, 1)
            self.assertFalse(output.exists())
            self.assertEqual([p.name for p in root.iterdir() if p.name.startswith(".")], [])
            self.assertIn("目标文件被占用", stderr.getvalue())


class XMindTaskCheckboxTests(unittest.TestCase):
    """Regression tests for native XMind org.xmind.ui.task checkboxes and sync preservation."""

    @staticmethod
    def _pack(entries: dict[str, bytes]) -> bytes:
        buffer = io.BytesIO()
        with zipfile.ZipFile(buffer, "w") as archive:
            for name, data in entries.items():
                archive.writestr(name, data)
        return buffer.getvalue()

    @staticmethod
    def _task_status(topic: dict) -> str | None:
        extensions = topic.get("extensions")
        if not isinstance(extensions, list):
            return None
        for entry in extensions:
            if (
                isinstance(entry, dict)
                and entry.get("provider") == case_baseline.XMIND_TASK_EXTENSION_PROVIDER
                and isinstance(entry.get("content"), dict)
            ):
                return entry["content"].get("status")
        return None

    @staticmethod
    def _attached(topic: dict) -> list[dict]:
        children = topic.get("children")
        if not isinstance(children, dict):
            return []
        attached = children.get("attached")
        return list(attached) if isinstance(attached, list) else []

    @classmethod
    def _find_topic(cls, topic: dict, title: str) -> dict | None:
        if topic.get("title") == title:
            return topic
        for child in cls._attached(topic):
            found = cls._find_topic(child, title)
            if found is not None:
                return found
        return None

    @staticmethod
    def _multi_branch_ir() -> dict:
        ir = valid_ir_two_cases()
        base = deepcopy(ir["cases"][0])
        ir["cases"] = [
            {
                **deepcopy(base),
                "id": "TC-ZC-001",
                "module": "账号模块",
                "group": "注册分组",
                "title": "分组用例一",
            },
            {
                **deepcopy(base),
                "id": "TC-ZC-002",
                "module": "账号模块",
                "group": "注册分组",
                "title": "分组用例二",
            },
            {
                **deepcopy(base),
                "id": "TC-ZC-003",
                "module": "账号模块",
                "group": "",
                "title": "无分组用例三",
            },
            {
                **deepcopy(base),
                "id": "TC-ZC-004",
                "module": "风控模块",
                "group": "",
                "title": "风控用例四",
            },
        ]
        ir["traceability"] = [
            {
                "id": "TRACE-REG-001",
                "source": "注册PRD.md",
                "location": "2.1",
                "rule": "覆盖全部四个用例",
                "status": "已覆盖",
                "case_ids": ["TC-ZC-001", "TC-ZC-002", "TC-ZC-003", "TC-ZC-004"],
            },
            {
                "id": "TRACE-REG-Q01",
                "source": "注册PRD.md",
                "location": "2.2",
                "status": "待确认",
                "issue": "风控阈值未明确",
                "assumption": "暂按 5 次",
                "question": "风控阈值具体是多少？",
            },
        ]
        return ir

    def _validate_entries(self, entries: dict[str, bytes]) -> list[str]:
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "cases.xmind"
            path.write_bytes(self._pack(entries))
            return validate_xmind_cases.validate_xmind_file(path)

    def test_default_render_emits_task_extensions_on_main_tree_only(self):
        ir = self._multi_branch_ir()
        files = build_xmind_files(ir)
        self.assertEqual(self._validate_entries(files), [])

        sheets = json.loads(files["content.json"].decode("utf-8"))
        main_root = sheets[0]["rootTopic"]
        expected_todo = [
            {
                "provider": "org.xmind.ui.task",
                "content": {"status": "todo"},
            }
        ]
        self.assertEqual(main_root.get("extensions"), expected_todo)

        for title in (
            "账号模块",
            "注册分组",
            "TC-ZC-001 分组用例一",
            "TC-ZC-002 分组用例二",
            "TC-ZC-003 无分组用例三",
            "风控模块",
            "TC-ZC-004 风控用例四",
        ):
            node = self._find_topic(main_root, title)
            self.assertIsNotNone(node, title)
            self.assertEqual(node.get("extensions"), expected_todo, title)

        # Field nodes and their item children must NOT carry extensions.
        case1 = self._find_topic(main_root, "TC-ZC-001 分组用例一")
        assert case1 is not None
        for field_topic in self._attached(case1):
            self.assertNotIn("extensions", field_topic)
            for item_topic in self._attached(field_topic):
                self.assertNotIn("extensions", item_topic)

        # Non-main sheets must NOT carry task extensions anywhere.
        for sheet in sheets[1:]:
            def assert_no_ext(topic: dict) -> None:
                self.assertNotIn("extensions", topic)
                for child in self._attached(topic):
                    assert_no_ext(child)

            assert_no_ext(sheet["rootTopic"])

    def test_partial_and_full_task_status_rollup_and_invalid_status_guard(self):
        ir = self._multi_branch_ir()
        scenarios = [
            (
                "单个勾选不触发父级 done",
                {"TC-ZC-001": "done"},
                {
                    "root": "todo",
                    "账号模块": "todo",
                    "注册分组": "todo",
                    "风控模块": "todo",
                    "TC-ZC-001 分组用例一": "done",
                    "TC-ZC-002 分组用例二": "todo",
                    "TC-ZC-003 无分组用例三": "todo",
                    "TC-ZC-004 风控用例四": "todo",
                },
            ),
            (
                "子模块内全勾选仅子模块 done",
                {"TC-ZC-001": "done", "TC-ZC-002": "done"},
                {
                    "root": "todo",
                    "账号模块": "todo",
                    "注册分组": "done",
                    "风控模块": "todo",
                },
            ),
            (
                "模块内全部子项勾选仅该模块 done",
                {"TC-ZC-001": "done", "TC-ZC-002": "done", "TC-ZC-003": "done"},
                {
                    "root": "todo",
                    "账号模块": "done",
                    "注册分组": "done",
                    "风控模块": "todo",
                },
            ),
            (
                "全量勾选触发根主题 done",
                {
                    "TC-ZC-001": "done",
                    "TC-ZC-002": "done",
                    "TC-ZC-003": "done",
                    "TC-ZC-004": "done",
                },
                {
                    "root": "done",
                    "账号模块": "done",
                    "注册分组": "done",
                    "风控模块": "done",
                },
            ),
        ]
        for label, statuses, expected in scenarios:
            with self.subTest(label=label):
                files = build_xmind_files(ir, case_task_statuses=statuses)
                self.assertEqual(self._validate_entries(files), [])
                sheets = json.loads(files["content.json"].decode("utf-8"))
                main_root = sheets[0]["rootTopic"]
                for key, exp_status in expected.items():
                    node = main_root if key == "root" else self._find_topic(main_root, key)
                    self.assertIsNotNone(node, key)
                    self.assertEqual(self._task_status(node), exp_status, key)

        with self.assertRaises(ValueError):
            build_xmind_files(ir, case_task_statuses={"TC-ZC-001": "wip"})

    def test_validator_rejects_missing_malformed_mismatched_and_forbidden_task_extensions(self):
        ir = self._multi_branch_ir()

        def mutate_and_validate(mutate, statuses=None) -> list[str]:
            files = build_xmind_files(ir, case_task_statuses=statuses)
            content = json.loads(files["content.json"].decode("utf-8"))
            mutate(content)
            mutated = {
                **files,
                "content.json": json.dumps(content, ensure_ascii=False).encode("utf-8"),
            }
            return self._validate_entries(mutated)

        def set_ext(node: dict, ext) -> None:
            if ext is None:
                node.pop("extensions", None)
            else:
                node["extensions"] = ext

        task_done = [{"provider": "org.xmind.ui.task", "content": {"status": "done"}}]
        task_todo = [{"provider": "org.xmind.ui.task", "content": {"status": "todo"}}]

        variants = [
            (
                "根主题缺任务扩展",
                lambda c: set_ext(c[0]["rootTopic"], None),
                None,
                "缺少原生待办复选框扩展",
            ),
            (
                "模块缺任务扩展",
                lambda c: set_ext(self._find_topic(c[0]["rootTopic"], "账号模块"), None),
                None,
                "缺少原生待办复选框扩展",
            ),
            (
                "子模块缺任务扩展",
                lambda c: set_ext(self._find_topic(c[0]["rootTopic"], "注册分组"), None),
                None,
                "缺少原生待办复选框扩展",
            ),
            (
                "用例缺任务扩展",
                lambda c: set_ext(self._find_topic(c[0]["rootTopic"], "TC-ZC-001 分组用例一"), None),
                None,
                "缺少原生待办复选框扩展",
            ),
            (
                "extensions 非数组",
                lambda c: set_ext(self._find_topic(c[0]["rootTopic"], "TC-ZC-001 分组用例一"), "bad"),
                None,
                "extensions 必须为数组",
            ),
            (
                "extensions 含非对象项",
                lambda c: set_ext(self._find_topic(c[0]["rootTopic"], "TC-ZC-001 分组用例一"), ["bad"]),
                None,
                "extensions 项必须为对象",
            ),
            (
                "重复 task 扩展",
                lambda c: set_ext(
                    self._find_topic(c[0]["rootTopic"], "TC-ZC-001 分组用例一"),
                    task_todo + task_done,
                ),
                None,
                "包含重复的 org.xmind.ui.task 扩展",
            ),
            (
                "扩展对象含多余键",
                lambda c: set_ext(
                    self._find_topic(c[0]["rootTopic"], "TC-ZC-001 分组用例一"),
                    [{"provider": "org.xmind.ui.task", "content": {"status": "todo"}, "extra": 1}],
                ),
                None,
                "仅允许 provider 与 content",
            ),
            (
                "content 含多余键",
                lambda c: set_ext(
                    self._find_topic(c[0]["rootTopic"], "TC-ZC-001 分组用例一"),
                    [{"provider": "org.xmind.ui.task", "content": {"status": "todo", "progress": 1}}],
                ),
                None,
                "仅允许 status",
            ),
            (
                "非法 status 值",
                lambda c: set_ext(
                    self._find_topic(c[0]["rootTopic"], "TC-ZC-001 分组用例一"),
                    [{"provider": "org.xmind.ui.task", "content": {"status": "checked"}}],
                ),
                None,
                '任务状态必须为 "todo" 或 "done"',
            ),
            (
                "子模块汇总状态不一致（应 done 实 todo）",
                lambda c: set_ext(self._find_topic(c[0]["rootTopic"], "注册分组"), task_todo),
                {"TC-ZC-001": "done", "TC-ZC-002": "done"},
                '任务汇总状态应为 "done"',
            ),
            (
                "模块汇总状态不一致（应 todo 实 done）",
                lambda c: set_ext(self._find_topic(c[0]["rootTopic"], "账号模块"), task_done),
                {"TC-ZC-001": "done"},
                '任务汇总状态应为 "todo"',
            ),
            (
                "根主题汇总状态不一致（应 done 实 todo）",
                lambda c: set_ext(c[0]["rootTopic"], task_todo),
                {"TC-ZC-001": "done", "TC-ZC-002": "done", "TC-ZC-003": "done", "TC-ZC-004": "done"},
                '任务汇总状态应为 "done"',
            ),
            (
                "字段节点禁止携带任务扩展",
                lambda c: set_ext(
                    self._attached(self._find_topic(c[0]["rootTopic"], "TC-ZC-001 分组用例一"))[0],
                    task_todo,
                ),
                None,
                "不得包含原生待办复选框扩展",
            ),
            (
                "字段明细子节点禁止携带任务扩展",
                lambda c: set_ext(
                    self._attached(
                        self._attached(self._find_topic(c[0]["rootTopic"], "TC-ZC-001 分组用例一"))[0]
                    )[0],
                    task_todo,
                ),
                None,
                "不得包含原生待办复选框扩展",
            ),
            (
                "需求追溯画布禁止携带任务扩展",
                lambda c: set_ext(c[1]["rootTopic"], task_todo),
                None,
                "不得包含原生待办复选框扩展",
            ),
            (
                "待确认项画布禁止携带任务扩展",
                lambda c: set_ext(self._attached(c[2]["rootTopic"])[0], task_todo),
                None,
                "不得包含原生待办复选框扩展",
            ),
        ]
        for label, mutate, statuses, expected_fragment in variants:
            with self.subTest(label=label):
                errors = mutate_and_validate(mutate, statuses=statuses)
                self.assertTrue(
                    any(expected_fragment in error for error in errors),
                    f"{label}: {errors}",
                )
                self.assertTrue(
                    any("sync_artifacts.py --from-xmind" in error for error in errors),
                    f"{label}: missing fix hint in {errors}",
                )

    def test_sync_from_xmind_preserves_checkboxes_and_upgrades_missing_extensions(self):
        example_ir = json.loads(
            (ROOT / "assets" / "example-cases-baseline.json").read_text(encoding="utf-8")
        )
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            xmind = root / "cases.xmind"
            markdown = root / "cases.md"
            excel = root / "cases.xlsx"

            # 1) Simulate a client-saved XMind file (extra entries + TC-SLXQ-001 done)
            files = build_xmind_files(example_ir, case_task_statuses={"TC-SLXQ-001": "done"})
            content = json.loads(files["content.json"].decode("utf-8"))
            content[0]["revisionId"] = "client-rev-id"
            content[0]["zones"] = []
            content[0]["rootTopic"]["labels"] = ["用例数量: 99 条"]
            files["content.json"] = json.dumps(content, ensure_ascii=False).encode("utf-8")
            files["Thumbnails/thumbnail.png"] = b"png-bytes"
            xmind.write_bytes(self._pack(files))

            with redirect_stdout(io.StringIO()), redirect_stderr(io.StringIO()):
                code = sync_artifacts_main(
                    [
                        "--from-xmind", str(xmind),
                        "--markdown", str(markdown),
                        "--excel", str(excel),
                    ]
                )
            self.assertEqual(code, 0)
            self.assertEqual(validate_xmind_cases.validate_xmind_file(xmind), [])
            self.assertEqual(
                validate_bundle(markdown_path=markdown, excel_path=excel, xmind_path=xmind),
                [],
            )

            with zipfile.ZipFile(xmind) as archive:
                self.assertEqual(
                    archive.namelist(),
                    ["content.json", "metadata.json", "manifest.json"],
                )
                synced = json.loads(archive.read("content.json").decode("utf-8"))
            main_root = synced[0]["rootTopic"]
            self.assertEqual(self._task_status(main_root), "todo")
            self.assertEqual(
                self._task_status(self._find_topic(main_root, "示例功能")),
                "todo",
            )
            self.assertEqual(
                self._task_status(
                    self._find_topic(main_root, "TC-SLXQ-001 填写全部有效参数后创建成功")
                ),
                "done",
            )
            self.assertEqual(
                self._task_status(
                    self._find_topic(main_root, "TC-SLXQ-002 必填字段为空时保存被拦截")
                ),
                "todo",
            )

            # 2) Tick the remaining case in XMind and re-sync -> parents roll up to done
            case2 = self._find_topic(main_root, "TC-SLXQ-002 必填字段为空时保存被拦截")
            assert case2 is not None
            case2["extensions"][0]["content"]["status"] = "done"
            with zipfile.ZipFile(xmind) as src:
                entries = {name: src.read(name) for name in src.namelist()}
            entries["content.json"] = json.dumps(synced, ensure_ascii=False).encode("utf-8")
            xmind.write_bytes(self._pack(entries))

            with redirect_stdout(io.StringIO()), redirect_stderr(io.StringIO()):
                self.assertEqual(sync_artifacts_main(["--from-xmind", str(xmind)]), 0)
            self.assertEqual(validate_xmind_cases.validate_xmind_file(xmind), [])
            with zipfile.ZipFile(xmind) as archive:
                all_done = json.loads(archive.read("content.json").decode("utf-8"))
            all_done_root = all_done[0]["rootTopic"]
            self.assertEqual(self._task_status(all_done_root), "done")
            self.assertEqual(
                self._task_status(self._find_topic(all_done_root, "示例模块")),
                "done",
            )
            self.assertEqual(
                self._task_status(self._find_topic(all_done_root, "示例功能")),
                "done",
            )

            # 3) Archive without any task extensions upgrades cleanly via --from-xmind
            def strip_extensions(topic: dict) -> None:
                topic.pop("extensions", None)
                for child in self._attached(topic):
                    strip_extensions(child)

            strip_extensions(all_done_root)
            entries["content.json"] = json.dumps(all_done, ensure_ascii=False).encode("utf-8")
            xmind.write_bytes(self._pack(entries))
            self.assertTrue(validate_xmind_cases.validate_xmind_file(xmind))

            with redirect_stdout(io.StringIO()), redirect_stderr(io.StringIO()):
                self.assertEqual(sync_artifacts_main(["--from-xmind", str(xmind)]), 0)
            self.assertEqual(validate_xmind_cases.validate_xmind_file(xmind), [])

    def test_sync_preserves_checkboxes_across_renumber_assign_ids_and_cross_format_sync(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            xmind = root / "cases.xmind"
            markdown = root / "cases.md"
            excel = root / "cases.xlsx"

            ir = valid_ir_two_cases()
            xmind.write_bytes(
                build_xmind_bytes(ir, case_task_statuses={"TC-ZC-002": "done"})
            )

            # 1) --from-xmind --renumber preserves done status on the renumbered ID
            with redirect_stdout(io.StringIO()), redirect_stderr(io.StringIO()):
                code = sync_artifacts_main(
                    [
                        "--from-xmind", str(xmind),
                        "--markdown", str(markdown),
                        "--excel", str(excel),
                        "--renumber",
                        "--id-prefix", "TC-RN",
                    ]
                )
            self.assertEqual(code, 0)
            self.assertEqual(validate_xmind_cases.validate_xmind_file(xmind), [])
            by_id, _ = case_baseline.extract_xmind_case_task_statuses(xmind)
            self.assertEqual(by_id, {"TC-RN-001": "todo", "TC-RN-002": "done"})

            # 2) --from-xmind --assign-ids preserves checked state on new unassigned case
            #    and adds default todo checkbox on a new case missing extensions
            with zipfile.ZipFile(xmind) as src:
                entries = {name: src.read(name) for name in src.namelist()}
            content = json.loads(entries["content.json"].decode("utf-8"))
            module_children = content[0]["rootTopic"]["children"]["attached"][0]["children"]["attached"]
            template_case = deepcopy(module_children[0])
            new_done_case = deepcopy(template_case)
            new_done_case["id"] = "manual-new-done-id"
            new_done_case["title"] = "TC-NEW 新增已勾选用例"
            new_done_case["extensions"] = [
                {"provider": "org.xmind.ui.task", "content": {"status": "done"}}
            ]
            new_plain_case = deepcopy(template_case)
            new_plain_case["id"] = "manual-new-plain-id"
            new_plain_case["title"] = "新增未带扩展用例"
            new_plain_case.pop("extensions", None)
            module_children.extend([new_done_case, new_plain_case])
            entries["content.json"] = json.dumps(content, ensure_ascii=False).encode("utf-8")
            xmind.write_bytes(self._pack(entries))

            with redirect_stdout(io.StringIO()), redirect_stderr(io.StringIO()):
                code = sync_artifacts_main(
                    [
                        "--from-xmind", str(xmind),
                        "--markdown", str(markdown),
                        "--excel", str(excel),
                        "--assign-ids",
                        "--id-prefix", "TC-RN",
                    ]
                )
            self.assertEqual(code, 0)
            self.assertEqual(validate_xmind_cases.validate_xmind_file(xmind), [])
            by_id, _ = case_baseline.extract_xmind_case_task_statuses(xmind)
            self.assertEqual(
                by_id,
                {
                    "TC-RN-001": "todo",
                    "TC-RN-002": "done",
                    "TC-RN-003": "done",
                    "TC-RN-004": "todo",
                },
            )

            # 3) --from-markdown syncing to existing --xmind preserves checked states
            md_text = markdown.read_text(encoding="utf-8").replace(
                "TC-RN-002 ", "TC-RN-002 已微调-"
            )
            markdown.write_text(md_text, encoding="utf-8")
            with redirect_stdout(io.StringIO()), redirect_stderr(io.StringIO()):
                code = sync_artifacts_main(
                    ["--from-markdown", str(markdown), "--xmind", str(xmind)]
                )
            self.assertEqual(code, 0)
            self.assertEqual(validate_xmind_cases.validate_xmind_file(xmind), [])
            by_id, _ = case_baseline.extract_xmind_case_task_statuses(xmind)
            self.assertEqual(
                by_id,
                {
                    "TC-RN-001": "todo",
                    "TC-RN-002": "done",
                    "TC-RN-003": "done",
                    "TC-RN-004": "todo",
                },
            )

            # 4) --from-excel syncing to existing --xmind also preserves checked states
            with redirect_stdout(io.StringIO()), redirect_stderr(io.StringIO()):
                code = sync_artifacts_main(
                    ["--from-excel", str(excel), "--xmind", str(xmind)]
                )
            self.assertEqual(code, 0)
            self.assertEqual(validate_xmind_cases.validate_xmind_file(xmind), [])
            by_id, _ = case_baseline.extract_xmind_case_task_statuses(xmind)
            self.assertEqual(
                by_id,
                {
                    "TC-RN-001": "todo",
                    "TC-RN-002": "done",
                    "TC-RN-003": "done",
                    "TC-RN-004": "todo",
                },
            )

            # 5) Deleting a checked case in Markdown + --renumber must not leak its old status
            #    onto a surviving case that inherits the deleted ID.
            del_ir = valid_ir_two_cases()
            del_ir["cases"][0]["module"] = "模块乙"
            del_ir["cases"][1]["module"] = "模块甲"
            del_md = root / "delete_renumber.md"
            del_xm = root / "delete_renumber.xmind"
            del_xm.write_bytes(
                build_xmind_bytes(
                    del_ir,
                    case_task_statuses={"TC-ZC-001": "done", "TC-ZC-002": "todo"},
                )
            )
            survivor_ir = deepcopy(del_ir)
            survivor_ir["cases"] = [survivor_ir["cases"][1]]
            survivor_ir["traceability"][0]["case_ids"] = ["TC-ZC-002"]
            del_md.write_text(
                render_markdown(normalize_baseline(survivor_ir)), encoding="utf-8"
            )
            with redirect_stdout(io.StringIO()), redirect_stderr(io.StringIO()):
                code = sync_artifacts_main(
                    [
                        "--from-markdown", str(del_md),
                        "--xmind", str(del_xm),
                        "--renumber",
                    ]
                )
            self.assertEqual(code, 0)
            self.assertEqual(validate_xmind_cases.validate_xmind_file(del_xm), [])
            by_id, _ = case_baseline.extract_xmind_case_task_statuses(del_xm)
            self.assertEqual(by_id, {"TC-ZC-001": "todo"})


class XMindFoldStateTests(unittest.TestCase):
    """Regression tests for default case folding, strict validation, and sync preservation."""

    @staticmethod
    def _pack(entries: dict[str, bytes]) -> bytes:
        buffer = io.BytesIO()
        with zipfile.ZipFile(buffer, "w") as archive:
            for name, data in entries.items():
                archive.writestr(name, data)
        return buffer.getvalue()

    @staticmethod
    def _attached(topic: dict) -> list[dict]:
        children = topic.get("children")
        if not isinstance(children, dict):
            return []
        attached = children.get("attached")
        return list(attached) if isinstance(attached, list) else []

    @classmethod
    def _find_topic(cls, topic: dict, title: str) -> dict | None:
        if topic.get("title") == title:
            return topic
        for child in cls._attached(topic):
            found = cls._find_topic(child, title)
            if found is not None:
                return found
        return None

    def _validate_entries(self, entries: dict[str, bytes]) -> list[str]:
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "cases.xmind"
            path.write_bytes(self._pack(entries))
            return validate_xmind_cases.validate_xmind_file(path)

    def test_default_render_folds_case_nodes_only_and_supports_explicit_folded_keys(self):
        ir = XMindTaskCheckboxTests._multi_branch_ir()
        files = build_xmind_files(ir)
        self.assertEqual(self._validate_entries(files), [])
        self.assertEqual(build_xmind_bytes(ir), build_xmind_bytes(ir))

        sheets = json.loads(files["content.json"].decode("utf-8"))
        main_root = sheets[0]["rootTopic"]
        self.assertNotIn("branch", main_root)
        for expanded_title in ("账号模块", "注册分组", "风控模块"):
            node = self._find_topic(main_root, expanded_title)
            self.assertIsNotNone(node, expanded_title)
            self.assertNotIn("branch", node, expanded_title)

        for case_title in (
            "TC-ZC-001 分组用例一",
            "TC-ZC-002 分组用例二",
            "TC-ZC-003 无分组用例三",
            "TC-ZC-004 风控用例四",
        ):
            case_node = self._find_topic(main_root, case_title)
            self.assertIsNotNone(case_node, case_title)
            self.assertEqual(case_node.get("branch"), "folded", case_title)
            for field_node in self._attached(case_node):
                self.assertNotIn("branch", field_node)
                for item_node in self._attached(field_node):
                    self.assertNotIn("branch", item_node)

        # Traceability & pending sheets default to expanded everywhere.
        for sheet in sheets[1:]:
            def assert_expanded(topic: dict) -> None:
                self.assertNotIn("branch", topic)
                for child in self._attached(topic):
                    assert_expanded(child)

            assert_expanded(sheet["rootTopic"])

        # Explicit empty set -> completely expanded archive.
        expanded_files = build_xmind_files(ir, folded_keys=set())
        self.assertEqual(self._validate_entries(expanded_files), [])
        expanded_sheets = json.loads(expanded_files["content.json"].decode("utf-8"))
        for case_title in (
            "TC-ZC-001 分组用例一",
            "TC-ZC-004 风控用例四",
        ):
            self.assertNotIn(
                "branch",
                self._find_topic(expanded_sheets[0]["rootTopic"], case_title),
            )

        # Explicit folded keys across all sheets & levels.
        custom_folded = {
            ("main", "root"),
            ("main", "module", "风控模块"),
            ("main", "group", "账号模块", "注册分组"),
            ("main", "case", "TC-ZC-002"),
            ("main", "field", "TC-ZC-001", "测试步骤"),
            ("trace", "root"),
            ("trace", "entry", "TRACE-REG-001"),
            ("pending", "root"),
            ("pending", "entry", "TRACE-REG-Q01"),
        }
        custom_files = build_xmind_files(ir, folded_keys=custom_folded)
        self.assertEqual(self._validate_entries(custom_files), [])
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "custom.xmind"
            path.write_bytes(self._pack(custom_files))
            extracted = case_baseline.extract_xmind_folded_state(path)
        self.assertEqual(extracted.folded_keys, custom_folded)
        self.assertEqual(
            extracted.known_case_ids,
            {"TC-ZC-001", "TC-ZC-002", "TC-ZC-003", "TC-ZC-004"},
        )

        # Invalid folded_keys inputs raise ValueError.
        with self.assertRaises(ValueError):
            build_xmind_files(ir, folded_keys="bad")  # type: ignore[arg-type]
        with self.assertRaises(ValueError):
            build_xmind_files(ir, folded_keys={("main", 123)})  # type: ignore[arg-type]

    def test_validator_rejects_invalid_branch_values_and_leaf_folds(self):
        ir = XMindTaskCheckboxTests._multi_branch_ir()

        def mutate_and_validate(mutate) -> list[str]:
            files = build_xmind_files(ir)
            content = json.loads(files["content.json"].decode("utf-8"))
            mutate(content)
            mutated = {
                **files,
                "content.json": json.dumps(content, ensure_ascii=False).encode("utf-8"),
            }
            return self._validate_entries(mutated)

        def set_branch(node: dict, value) -> None:
            node["branch"] = value

        variants = [
            (
                "非法 branch 字符串 unfolded",
                lambda c: set_branch(
                    self._find_topic(c[0]["rootTopic"], "TC-ZC-001 分组用例一"),
                    "unfolded",
                ),
                'branch 字段仅允许 "folded"',
            ),
            (
                "非法 branch 布尔值",
                lambda c: set_branch(
                    self._find_topic(c[0]["rootTopic"], "账号模块"),
                    True,
                ),
                'branch 字段仅允许 "folded"',
            ),
            (
                "主画布叶子条目不得折叠",
                lambda c: set_branch(
                    self._attached(
                        self._attached(
                            self._find_topic(c[0]["rootTopic"], "TC-ZC-001 分组用例一")
                        )[0]
                    )[0],
                    "folded",
                ),
                "没有子主题，不得设置折叠状态",
            ),
            (
                "需求追溯叶子条目不得折叠",
                lambda c: set_branch(
                    self._attached(self._attached(c[1]["rootTopic"])[0])[0],
                    "folded",
                ),
                "没有子主题，不得设置折叠状态",
            ),
            (
                "待确认项叶子条目不得折叠",
                lambda c: set_branch(
                    self._attached(self._attached(c[2]["rootTopic"])[0])[0],
                    "folded",
                ),
                "没有子主题，不得设置折叠状态",
            ),
        ]
        for label, mutate, expected_fragment in variants:
            with self.subTest(label=label):
                errors = mutate_and_validate(mutate)
                self.assertTrue(
                    any(expected_fragment in error for error in errors),
                    f"{label}: {errors}",
                )
                self.assertTrue(
                    any("sync_artifacts.py --from-xmind" in error for error in errors),
                    f"{label}: {errors}",
                )

        # Malformed children on a folded topic must report the children error without a
        # spurious cascading "没有子主题，不得设置折叠状态" message.
        malformed_children_errors = mutate_and_validate(
            lambda c: self._find_topic(
                c[0]["rootTopic"], "TC-ZC-001 分组用例一"
            ).__setitem__("children", "bad")
        )
        self.assertTrue(
            any("children 必须为对象" in error for error in malformed_children_errors),
            malformed_children_errors,
        )
        self.assertFalse(
            any("没有子主题，不得设置折叠状态" in error for error in malformed_children_errors),
            malformed_children_errors,
        )

    def test_sync_preserves_mixed_folded_and_expanded_states_and_handles_edge_cases(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            xmind = root / "cases.xmind"
            markdown = root / "cases.md"
            excel = root / "cases.xlsx"

            ir = XMindTaskCheckboxTests._multi_branch_ir()
            # Start with mixed state: TC-ZC-001 expanded + field folded, TC-ZC-002 folded,
            # TC-ZC-003 expanded, TC-ZC-004 folded + module/group/trace/pending folded.
            initial_folded = {
                ("main", "module", "风控模块"),
                ("main", "group", "账号模块", "注册分组"),
                ("main", "case", "TC-ZC-002"),
                ("main", "case", "TC-ZC-004"),
                ("main", "field", "TC-ZC-001", "测试步骤"),
                ("trace", "entry", "TRACE-REG-001"),
                ("pending", "entry", "TRACE-REG-Q01"),
            }
            files = build_xmind_files(
                ir,
                case_task_statuses={"TC-ZC-001": "done"},
                folded_keys=initial_folded,
            )
            # Also inject client noise + an invalid leaf fold flag to verify sync cleans it up.
            content = json.loads(files["content.json"].decode("utf-8"))
            case1 = self._find_topic(content[0]["rootTopic"], "TC-ZC-001 分组用例一")
            assert case1 is not None
            self._attached(self._attached(case1)[0])[0]["branch"] = "folded"
            files["content.json"] = json.dumps(content, ensure_ascii=False).encode("utf-8")
            files["Thumbnails/thumbnail.png"] = b"png-bytes"
            xmind.write_bytes(self._pack(files))

            # 1) --from-xmind preserves mixed expanded/folded + checkboxes and cleans leaf fold
            with redirect_stdout(io.StringIO()), redirect_stderr(io.StringIO()):
                code = sync_artifacts_main(
                    [
                        "--from-xmind", str(xmind),
                        "--markdown", str(markdown),
                        "--excel", str(excel),
                    ]
                )
            self.assertEqual(code, 0)
            self.assertEqual(validate_xmind_cases.validate_xmind_file(xmind), [])
            state = case_baseline.extract_xmind_folded_state(xmind)
            self.assertEqual(state.folded_keys, initial_folded)
            by_id, _ = case_baseline.extract_xmind_case_task_statuses(xmind)
            self.assertEqual(by_id["TC-ZC-001"], "done")

            # 2) --from-xmind --renumber remaps case & field fold keys without losing expanded cases
            with redirect_stdout(io.StringIO()), redirect_stderr(io.StringIO()):
                code = sync_artifacts_main(
                    [
                        "--from-xmind", str(xmind),
                        "--markdown", str(markdown),
                        "--excel", str(excel),
                        "--renumber",
                        "--id-prefix", "TC-FD",
                    ]
                )
            self.assertEqual(code, 0)
            self.assertEqual(validate_xmind_cases.validate_xmind_file(xmind), [])
            expected_after_renumber = {
                ("main", "module", "风控模块"),
                ("main", "group", "账号模块", "注册分组"),
                ("main", "case", "TC-FD-002"),
                ("main", "case", "TC-FD-004"),
                ("main", "field", "TC-FD-001", "测试步骤"),
                ("trace", "entry", "TRACE-REG-001"),
                ("pending", "entry", "TRACE-REG-Q01"),
            }
            self.assertEqual(
                case_baseline.extract_xmind_folded_state(xmind).folded_keys,
                expected_after_renumber,
            )

            # 3) --from-xmind --assign-ids preserves folded/expanded + field fold on new cases
            with zipfile.ZipFile(xmind) as src:
                entries = {name: src.read(name) for name in src.namelist()}
            content = json.loads(entries["content.json"].decode("utf-8"))
            module_children = content[0]["rootTopic"]["children"]["attached"][0]["children"]["attached"]
            template_case = deepcopy(module_children[-1])

            new_folded_case = deepcopy(template_case)
            new_folded_case["id"] = "manual-folded-case"
            new_folded_case["title"] = "TC-NEW 新增折叠用例"
            new_folded_case["branch"] = "folded"

            new_expanded_case = deepcopy(template_case)
            new_expanded_case["id"] = "manual-expanded-case"
            new_expanded_case["title"] = "新增展开用例"
            new_expanded_case.pop("branch", None)
            self._find_topic(new_expanded_case, "预期结果")["branch"] = "folded"

            module_children.extend([new_folded_case, new_expanded_case])
            entries["content.json"] = json.dumps(content, ensure_ascii=False).encode("utf-8")
            xmind.write_bytes(self._pack(entries))

            with redirect_stdout(io.StringIO()), redirect_stderr(io.StringIO()):
                code = sync_artifacts_main(
                    [
                        "--from-xmind", str(xmind),
                        "--markdown", str(markdown),
                        "--excel", str(excel),
                        "--assign-ids",
                        "--id-prefix", "TC-FD",
                    ]
                )
            self.assertEqual(code, 0)
            self.assertEqual(validate_xmind_cases.validate_xmind_file(xmind), [])
            after_assign = case_baseline.extract_xmind_folded_state(xmind).folded_keys
            self.assertEqual(
                after_assign,
                expected_after_renumber
                | {
                    ("main", "case", "TC-FD-005"),
                    ("main", "field", "TC-FD-006", "预期结果"),
                },
            )
            self.assertNotIn(("main", "case", "TC-FD-006"), after_assign)

            # 4) Cross-format sync (--from-markdown -> existing --xmind):
            #    existing cases keep their expanded/folded state, while a brand-new case
            #    added in Markdown defaults to folded.
            exported_ir, export_errors, _ = case_baseline.parse_markdown_text(
                markdown.read_text(encoding="utf-8")
            )
            self.assertEqual(export_errors, [])
            brand_new_case = deepcopy(exported_ir["cases"][0])
            brand_new_case["id"] = "TC-FD-007"
            brand_new_case["title"] = "来自Markdown的新增用例"
            exported_ir["cases"].append(brand_new_case)
            exported_ir["traceability"][0]["case_ids"].append("TC-FD-007")
            markdown.write_text(
                render_markdown(normalize_baseline(exported_ir)), encoding="utf-8"
            )
            with redirect_stdout(io.StringIO()), redirect_stderr(io.StringIO()):
                code = sync_artifacts_main(
                    ["--from-markdown", str(markdown), "--xmind", str(xmind)]
                )
            self.assertEqual(code, 0)
            self.assertEqual(validate_xmind_cases.validate_xmind_file(xmind), [])
            after_md_sync = case_baseline.extract_xmind_folded_state(xmind).folded_keys
            self.assertEqual(
                after_md_sync,
                after_assign | {("main", "case", "TC-FD-007")},
            )
            self.assertNotIn(("main", "case", "TC-FD-001"), after_md_sync)

            # 4b) Cross-format sync (--from-excel -> existing --xmind) also preserves
            #     existing expanded/folded states and folds brand-new Excel cases.
            excel_ir = deepcopy(exported_ir)
            excel_new_case = deepcopy(excel_ir["cases"][0])
            excel_new_case["id"] = "TC-FD-008"
            excel_new_case["title"] = "来自Excel的新增用例"
            excel_ir["cases"].append(excel_new_case)
            excel_ir["traceability"][0]["case_ids"].append("TC-FD-008")
            save_workbook_atomic(build_workbook_from_ir(normalize_baseline(excel_ir)), excel)
            with redirect_stdout(io.StringIO()), redirect_stderr(io.StringIO()):
                code = sync_artifacts_main(
                    ["--from-excel", str(excel), "--xmind", str(xmind)]
                )
            self.assertEqual(code, 0)
            self.assertEqual(validate_xmind_cases.validate_xmind_file(xmind), [])
            after_excel_sync = case_baseline.extract_xmind_folded_state(xmind).folded_keys
            self.assertEqual(
                after_excel_sync,
                after_md_sync | {("main", "case", "TC-FD-008")},
            )
            self.assertNotIn(("main", "case", "TC-FD-001"), after_excel_sync)

            # 5) --from-markdown -> brand-new non-existent --xmind folds all cases by default
            fresh_xmind = root / "brand_new.xmind"
            with redirect_stdout(io.StringIO()), redirect_stderr(io.StringIO()):
                code = sync_artifacts_main(
                    ["--from-markdown", str(markdown), "--xmind", str(fresh_xmind)]
                )
            self.assertEqual(code, 0)
            self.assertEqual(validate_xmind_cases.validate_xmind_file(fresh_xmind), [])
            self.assertEqual(
                case_baseline.extract_xmind_folded_state(fresh_xmind).folded_keys,
                {("main", "case", case["id"]) for case in exported_ir["cases"]},
            )

            # 6) Deleting an expanded case (with folded field) + --renumber must NOT leak
            #    its state onto a surviving folded case inheriting the deleted ID.
            del_ir = valid_ir_two_cases()
            del_ir["cases"][0]["module"] = "模块乙"
            del_ir["cases"][1]["module"] = "模块甲"
            del_md = root / "delete_fold_renumber.md"
            del_xm = root / "delete_fold_renumber.xmind"
            del_xm.write_bytes(
                build_xmind_bytes(
                    del_ir,
                    folded_keys={
                        ("main", "field", "TC-ZC-001", "测试步骤"),
                        ("main", "case", "TC-ZC-002"),
                    },
                )
            )
            survivor_ir = deepcopy(del_ir)
            survivor_ir["cases"] = [survivor_ir["cases"][1]]
            survivor_ir["traceability"][0]["case_ids"] = ["TC-ZC-002"]
            del_md.write_text(
                render_markdown(normalize_baseline(survivor_ir)), encoding="utf-8"
            )
            with redirect_stdout(io.StringIO()), redirect_stderr(io.StringIO()):
                code = sync_artifacts_main(
                    [
                        "--from-markdown", str(del_md),
                        "--xmind", str(del_xm),
                        "--renumber",
                    ]
                )
            self.assertEqual(code, 0)
            self.assertEqual(validate_xmind_cases.validate_xmind_file(del_xm), [])
            self.assertEqual(
                case_baseline.extract_xmind_folded_state(del_xm).folded_keys,
                {("main", "case", "TC-ZC-001")},
            )

    def test_render_cases_force_preserves_xmind_view_state_and_supports_reset(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            baseline = root / "ir.json"
            markdown = root / "cases.md"
            excel = root / "cases.xlsx"
            xmind = root / "cases.xmind"

            ir = XMindTaskCheckboxTests._multi_branch_ir()
            initial_folded = {
                ("main", "module", "风控模块"),
                ("main", "group", "账号模块", "注册分组"),
                ("main", "case", "TC-ZC-002"),
                ("main", "case", "TC-ZC-004"),
                ("main", "field", "TC-ZC-001", "测试步骤"),
                ("trace", "entry", "TRACE-REG-001"),
                ("pending", "entry", "TRACE-REG-Q01"),
            }
            initial_statuses = {"TC-ZC-001": "done", "TC-ZC-002": "done"}
            baseline.write_text(
                json.dumps(ir, ensure_ascii=False), encoding="utf-8"
            )
            with redirect_stdout(io.StringIO()), redirect_stderr(io.StringIO()):
                self.assertEqual(
                    render_cases_main(
                        [
                            "--baseline", str(baseline),
                            "--markdown", str(markdown),
                            "--excel", str(excel),
                            "--xmind", str(xmind),
                        ]
                    ),
                    0,
                )

            # Simulate user checking cases, expanding/folding topics, and saving in XMind client.
            client_files = build_xmind_files(
                ir,
                case_task_statuses=initial_statuses,
                folded_keys=initial_folded,
            )
            client_files["Thumbnails/thumbnail.png"] = b"png-bytes"
            xmind.write_bytes(self._pack(client_files))

            # Export -> edit IR (update TC-ZC-001, delete TC-ZC-003, add TC-ZC-005) -> render_cases --force.
            exported_path = root / "exported.json"
            with redirect_stdout(io.StringIO()), redirect_stderr(io.StringIO()):
                self.assertEqual(
                    case_baseline.main(
                        [
                            "export",
                            "--markdown", str(markdown),
                            "--excel", str(excel),
                            "--xmind", str(xmind),
                            "--output", str(exported_path),
                            "--force",
                        ]
                    ),
                    0,
                )
            edited_ir = json.loads(exported_path.read_text(encoding="utf-8"))
            edited_ir["cases"] = [
                case for case in edited_ir["cases"] if case["id"] != "TC-ZC-003"
            ]
            edited_ir["cases"][0]["title"] = "分组用例一修订版"
            edited_ir["cases"][0]["expected_results"] = ["修订后的页面展示空白"]
            new_case = deepcopy(edited_ir["cases"][-1])
            new_case["id"] = "TC-ZC-005"
            new_case["title"] = "风控新增用例五"
            edited_ir["cases"].append(new_case)
            edited_ir["traceability"][0]["case_ids"] = [
                "TC-ZC-001",
                "TC-ZC-002",
                "TC-ZC-004",
                "TC-ZC-005",
            ]
            exported_path.write_text(
                json.dumps(edited_ir, ensure_ascii=False), encoding="utf-8"
            )

            with redirect_stdout(io.StringIO()), redirect_stderr(io.StringIO()):
                code = render_cases_main(
                    [
                        "--baseline", str(exported_path),
                        "--markdown", str(markdown),
                        "--excel", str(excel),
                        "--xmind", str(xmind),
                        "--force",
                    ]
                )
            self.assertEqual(code, 0)
            self.assertEqual(validate_xmind_cases.validate_xmind_file(xmind), [])
            self.assertEqual(
                validate_bundle(
                    markdown_path=markdown, excel_path=excel, xmind_path=xmind
                ),
                [],
            )

            # Archive is cleaned back to the 3 deterministic entries.
            with zipfile.ZipFile(xmind) as archive:
                self.assertEqual(
                    archive.namelist(),
                    ["content.json", "metadata.json", "manifest.json"],
                )
                content = json.loads(archive.read("content.json").decode("utf-8"))

            # Task statuses preserved + parent rollup recomputed after deleting TC-ZC-003.
            by_id, _ = case_baseline.extract_xmind_case_task_statuses(xmind)
            self.assertEqual(
                by_id,
                {
                    "TC-ZC-001": "done",
                    "TC-ZC-002": "done",
                    "TC-ZC-004": "todo",
                    "TC-ZC-005": "todo",
                },
            )
            main_root = content[0]["rootTopic"]
            self.assertEqual(XMindTaskCheckboxTests._task_status(main_root), "todo")
            self.assertEqual(
                XMindTaskCheckboxTests._task_status(
                    self._find_topic(main_root, "账号模块")
                ),
                "done",
            )
            self.assertEqual(
                XMindTaskCheckboxTests._task_status(
                    self._find_topic(main_root, "注册分组")
                ),
                "done",
            )
            self.assertEqual(
                XMindTaskCheckboxTests._task_status(
                    self._find_topic(main_root, "风控模块")
                ),
                "todo",
            )

            # Folded/expanded states preserved for existing nodes, while TC-ZC-005 defaults to folded.
            self.assertEqual(
                case_baseline.extract_xmind_folded_state(xmind).folded_keys,
                initial_folded | {("main", "case", "TC-ZC-005")},
            )
            self.assertIn("分组用例一修订版", markdown.read_text(encoding="utf-8"))
            self.assertIn("TC-ZC-005", markdown.read_text(encoding="utf-8"))

            # Explicit --reset-xmind-state clears progress and restores default case folding.
            with redirect_stdout(io.StringIO()), redirect_stderr(io.StringIO()):
                code = render_cases_main(
                    [
                        "--baseline", str(exported_path),
                        "--xmind", str(xmind),
                        "--force",
                        "--reset-xmind-state",
                    ]
                )
            self.assertEqual(code, 0)
            self.assertEqual(validate_xmind_cases.validate_xmind_file(xmind), [])
            reset_by_id, _ = case_baseline.extract_xmind_case_task_statuses(xmind)
            self.assertEqual(
                reset_by_id,
                {
                    "TC-ZC-001": "todo",
                    "TC-ZC-002": "todo",
                    "TC-ZC-004": "todo",
                    "TC-ZC-005": "todo",
                },
            )
            self.assertEqual(
                case_baseline.extract_xmind_folded_state(xmind).folded_keys,
                {
                    ("main", "case", "TC-ZC-001"),
                    ("main", "case", "TC-ZC-002"),
                    ("main", "case", "TC-ZC-004"),
                    ("main", "case", "TC-ZC-005"),
                },
            )

            # --reset-xmind-state without --xmind is rejected by CLI parser.
            with redirect_stderr(io.StringIO()), self.assertRaises(SystemExit) as ctx:
                render_cases_main(
                    [
                        "--baseline", str(exported_path),
                        "--markdown", str(markdown),
                        "--force",
                        "--reset-xmind-state",
                    ]
                )
            self.assertEqual(ctx.exception.code, 2)

            # Overwriting a corrupted .xmind falls back cleanly with a stderr warning.
            xmind.write_bytes(b"not-a-zip")
            stderr = io.StringIO()
            with redirect_stdout(io.StringIO()), redirect_stderr(stderr):
                code = render_cases_main(
                    [
                        "--baseline", str(exported_path),
                        "--xmind", str(xmind),
                        "--force",
                    ]
                )
            self.assertEqual(code, 0)
            self.assertIn("无法读取视图状态", stderr.getvalue())
            self.assertEqual(validate_xmind_cases.validate_xmind_file(xmind), [])
            self.assertEqual(
                case_baseline.extract_xmind_folded_state(xmind).folded_keys,
                {
                    ("main", "case", "TC-ZC-001"),
                    ("main", "case", "TC-ZC-002"),
                    ("main", "case", "TC-ZC-004"),
                    ("main", "case", "TC-ZC-005"),
                },
            )

    def test_render_xmind_cases_cli_force_preserves_view_state_and_supports_reset(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            baseline = root / "ir.json"
            xmind = root / "custom.xmind"

            ir = XMindTaskCheckboxTests._multi_branch_ir()
            custom_folded = {
                ("main", "module", "风控模块"),
                ("main", "case", "TC-ZC-002"),
                ("main", "field", "TC-ZC-001", "预期结果"),
            }
            xmind.write_bytes(
                build_xmind_bytes(
                    ir,
                    sheet_name="自定义画布",
                    case_task_statuses={"TC-ZC-001": "done"},
                    folded_keys=custom_folded,
                )
            )

            updated_ir = deepcopy(ir)
            updated_ir["cases"][0]["title"] = "更新后的标题"
            extra = deepcopy(updated_ir["cases"][-1])
            extra["id"] = "TC-ZC-005"
            extra["title"] = "新增用例"
            updated_ir["cases"].append(extra)
            updated_ir["traceability"][0]["case_ids"].append("TC-ZC-005")
            baseline.write_text(
                json.dumps(updated_ir, ensure_ascii=False), encoding="utf-8"
            )

            with redirect_stdout(io.StringIO()), redirect_stderr(io.StringIO()):
                code = render_xmind_cases.main(
                    [
                        "--baseline", str(baseline),
                        "--output", str(xmind),
                        "--sheet-name", "自定义画布",
                        "--force",
                    ]
                )
            self.assertEqual(code, 0)
            self.assertEqual(
                validate_xmind_cases.validate_xmind_file(xmind, sheet_name="自定义画布"),
                [],
            )
            by_id, _ = case_baseline.extract_xmind_case_task_statuses(
                xmind, sheet_name="自定义画布"
            )
            self.assertEqual(by_id["TC-ZC-001"], "done")
            self.assertEqual(by_id["TC-ZC-005"], "todo")
            self.assertEqual(
                case_baseline.extract_xmind_folded_state(
                    xmind, sheet_name="自定义画布"
                ).folded_keys,
                custom_folded | {("main", "case", "TC-ZC-005")},
            )

            # --reset-xmind-state resets both statuses and folds on custom sheet.
            with redirect_stdout(io.StringIO()), redirect_stderr(io.StringIO()):
                code = render_xmind_cases.main(
                    [
                        "--baseline", str(baseline),
                        "--output", str(xmind),
                        "--sheet-name", "自定义画布",
                        "--force",
                        "--reset-xmind-state",
                    ]
                )
            self.assertEqual(code, 0)
            reset_by_id, _ = case_baseline.extract_xmind_case_task_statuses(
                xmind, sheet_name="自定义画布"
            )
            self.assertTrue(all(status == "todo" for status in reset_by_id.values()))
            self.assertEqual(
                case_baseline.extract_xmind_folded_state(
                    xmind, sheet_name="自定义画布"
                ).folded_keys,
                {("main", "case", case["id"]) for case in updated_ir["cases"]},
            )

            # Corrupted existing file degrades gracefully with a stderr warning.
            xmind.write_bytes(b"corrupted")
            stderr = io.StringIO()
            with redirect_stdout(io.StringIO()), redirect_stderr(stderr):
                code = render_xmind_cases.main(
                    [
                        "--baseline", str(baseline),
                        "--output", str(xmind),
                        "--sheet-name", "自定义画布",
                        "--force",
                    ]
                )
            self.assertEqual(code, 0)
            self.assertIn("无法读取视图状态", stderr.getvalue())


if __name__ == "__main__":
    unittest.main()
