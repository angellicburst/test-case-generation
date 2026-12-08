#!/usr/bin/env python3
"""Load, validate, and round-trip the merged test case IR."""

from __future__ import annotations

import argparse
import json
import re
import stat
import sys
import zipfile
import zlib
from collections import Counter
from pathlib import Path
from typing import Any

try:  # ``lzma`` is standard but may be unavailable on stripped builds.
    import lzma as _lzma
except ImportError:  # pragma: no cover - platform dependent
    _lzma = None

from traceability_matrix import (
    describe_traceability_mismatch,
    parse_trace_id_list,
    sync_traceability_from_cases,
    validate_traceability_entries,
)
from validation_utils import (
    ALLOWED_CASE_TYPES,
    ALLOWED_DESIGN_METHODS,
    ALLOWED_POLARITIES,
    ALLOWED_PRIORITIES,
    FileLockedError,
    configure_utf8_stdio,
    is_valid_date_or_placeholder,
    normalize_list_items,
    split_md_table_row,
    write_text_atomic,
)

SCHEMA_VERSION = "2.0"
REQUIREMENTS_FILE = Path(__file__).resolve().parents[1] / "requirements.txt"
DEFAULT_SHEET_NAME = "测试用例"
RESERVED_SHEET_NAMES = ("生成说明", "需求追溯", "待确认项")
SHEET_NAME_INVALID_PATTERN = re.compile(r"[:\\/?*\[\]\r\n]")
PLACEHOLDER_IDS = {"", "TC-NEW", "NEW"}
ID_INVALID_PATTERN = re.compile(r"[\s,\[\]，]")
CASE_ID_PREFIX_PATTERN = re.compile(r"^TC-[A-Z0-9]{2,8}\Z", re.ASCII)
CASE_ID_PATTERN = re.compile(r"^(TC-[A-Z0-9]{2,8})-(\d{3,})\Z", re.ASCII)
TITLE_PATTERN = re.compile(r"^测试用例\s*-\s*(.+?)\s*-\s*\[(.+)\]\s*$")
EXCEL_TITLE_MODULE_PATTERN = re.compile(r"^\[([^\]\r\n]+)\] ([^\r\n]+)$")
COUNT_PATTERN = re.compile(r"^>\s*用例数量[:：]\s*用例\s*(\d+)\s*条\s*$")
CASE_LINE_PATTERN = re.compile(r"^(\s*)- \[ \] \[([^\]\r\n]+)\] (正向|反向)-(.+)-(P[0-4])\s*$")
UNPREFIXED_CASE_LINE_PATTERN = re.compile(r"^(\s*)- \[ \] (正向|反向)-(.+)-(P[0-4])\s*$")
CASE_TYPE_ORDER = {name: index for index, name in enumerate(ALLOWED_CASE_TYPES)}
CASE_ID_IN_TITLE_PATTERN = re.compile(
    r"(?<![A-Za-z0-9])TC(?:-[A-Za-z0-9]+)*-\d+(?![A-Za-z0-9])",
    re.IGNORECASE | re.ASCII,
)
TITLE_LEADING_BRACKET_PATTERN = re.compile(r"^\[[^\]\r\n]+\]")
REF_LINE_PATTERN = re.compile(r"^\s*> (?:\[([^\[\]]+)\])?\s*追溯[:：]\s*(.+?)\s*$")
FIELD_PATTERN = re.compile(r"^- (前置操作|测试数据|测试步骤|预期结果|后置操作)$")
ITEM_PATTERN = re.compile(r"^(?:[-*+]|\d+\.)\s+(.*)$")
NODE_PATTERN = re.compile(r"^- \[ \] (.+)$")
TOKEN_PATTERN = re.compile(r"^:?-{3,}:?$")

FIELD_ORDER = ("前置操作", "测试数据", "测试步骤", "预期结果", "后置操作")
FIELD_KEY_MAP = {
    "前置操作": "pre_operations",
    "测试数据": "test_data",
    "测试步骤": "steps",
    "预期结果": "expected_results",
    "后置操作": "post_operations",
}
REQUIRED_FIELDS = ("前置操作", "测试步骤", "预期结果")
UNSUPPORTED_FIELDS = ("备注", "前置条件", "后置清理")

V2_HEADERS = (
    "追溯 ID",
    "用例 ID",
    "用例标题",
    "用例类型",
    "设计方法",
    "优先级",
    "前置操作",
    "测试数据",
    "测试步骤",
    "预期结果",
    "后置操作",
)
COVERED_HEADERS = ("追溯 ID", "来源", "定位", "规则", "关联用例")
COVERED_HEADERS_ID = ("追溯 ID", "来源", "定位", "规则", "关联用例 ID")
PENDING_HEADERS = ("追溯 ID", "来源", "定位", "未明确项", "当前测试假设", "确认问题")
INFO_LABELS = ("需求名称", "上线日期", "用例数量", "覆盖范围", "补充说明")

XMIND_CASE_TITLE_PATTERN = re.compile(r"^\[([^\]\r\n]+)\]\s+(正向|反向)-(.+)$")
XMIND_COUNT_LABEL_PATTERN = re.compile(r"^用例数量[:：]\s*(\d+)\s*条$")
XMIND_TRACE_LABEL_PATTERN = re.compile(r"^追溯[:：]\s*(.+?)\s*$")
XMIND_COVERED_COUNT_PATTERN = re.compile(r"^已覆盖[:：]\s*(\d+)\s*条$")
XMIND_PENDING_COUNT_PATTERN = re.compile(r"^待确认[:：]\s*(\d+)\s*条$")
XMIND_COVERED_FIELD_PREFIXES = ("来源: ", "定位: ", "规则: ", "关联用例: ")
XMIND_PENDING_FIELD_PREFIXES = ("来源: ", "定位: ", "未明确项: ", "当前测试假设: ", "确认问题: ")
XMIND_ALLOWED_ENTRIES = frozenset({"content.json", "metadata.json", "manifest.json"})
XMIND_MAX_ENTRIES = 64
XMIND_MAX_ENTRY_BYTES = 16 * 1024 * 1024
XMIND_MAX_TOTAL_BYTES = 32 * 1024 * 1024
XMIND_RATIO_MIN_UNCOMPRESSED = 2 * 1024 * 1024
XMIND_MAX_COMPRESSION_RATIO = 200
XMIND_MAX_TOPIC_DEPTH = 6
XMIND_STRUCTURE_RIGHT = "org.xmind.ui.logic.right"
# Corrupt or unsupported compressed streams must become Chinese errors, not
# Python tracebacks (A2 / section 4 CLI contract).
XMIND_DECOMPRESS_ERRORS: tuple[type[BaseException], ...] = (
    zipfile.BadZipFile,
    RuntimeError,
    OSError,
    EOFError,
    NotImplementedError,
    zlib.error,
)
if _lzma is not None:
    XMIND_DECOMPRESS_ERRORS += (_lzma.LZMAError,)


def _text(value: Any) -> str:
    return str(value).strip() if value is not None else ""


def _multiline(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, (list, tuple)):
        return "\n".join(str(item) for item in value if item is not None).strip()
    return str(value).strip()


def _has_newline(value: str) -> bool:
    return "\r" in value or "\n" in value


def _contains_marker(value: Any) -> bool:
    if isinstance(value, (list, tuple)):
        return any(_contains_marker(item) for item in value)
    return "[待确认]" in str(value)


def normalize_meta(raw: Any) -> dict[str, Any]:
    meta = dict(raw) if isinstance(raw, dict) else {}
    requirement_name = _text(meta.get("requirement_name"))
    release_date = _text(meta.get("release_date"))
    title = _text(meta.get("title"))
    if not title and requirement_name and release_date:
        title = f"测试用例 - {release_date} - [{requirement_name}]"
    return {
        "title": title,
        "requirement_name": requirement_name,
        "release_date": release_date,
        "coverage": _multiline(meta.get("coverage")),
        "notes": _multiline(meta.get("notes")),
        "sheet_name": _text(meta.get("sheet_name")) or DEFAULT_SHEET_NAME,
    }


def validate_sheet_name(name: str, label: str = "工作表名") -> list[str]:
    if not isinstance(name, str) or not name.strip():
        return [f"{label}不能为空。"]
    errors: list[str] = []
    if name in RESERVED_SHEET_NAMES:
        errors.append(f"{label}不得使用保留名: {'、'.join(RESERVED_SHEET_NAMES)}。")
    if len(name) > 31:
        errors.append(f"{label}长度不得超过 31 个字符。")
    if SHEET_NAME_INVALID_PATTERN.search(name):
        errors.append(f"{label}不得包含非法字符 : \\ / ? * [ ] 或换行。")
    if name.startswith("'") or name.endswith("'"):
        errors.append(f"{label}不得以单引号开头或结尾。")
    return errors


CASE_ID_FORMAT_HINT = "TC-{需求简写}-{三位及以上流水号}"


def validate_case_id(case_id: Any) -> str | None:
    """Return an error message when ``case_id`` breaks the ID contract."""
    if case_id is None:
        raw = ""
    elif isinstance(case_id, str):
        raw = case_id
    else:
        raw = str(case_id)
    text = raw.strip()
    if not text:
        return "用例 ID 不能为空。"
    if raw != text:
        return f"用例 ID '{text}' 含首尾空白或换行。"
    if CASE_ID_PATTERN.match(text):
        return None
    if ID_INVALID_PATTERN.search(text):
        return f"用例 ID '{text}' 含非法字符（空白、逗号或方括号）。"
    return (
        f"用例 ID '{text}' 不符合格式 {CASE_ID_FORMAT_HINT}"
        "（需求简写为 2~8 位大写字母或数字）。"
    )


def validate_id_prefix(prefix: Any) -> str | None:
    """Return an error message when a non-empty ``--id-prefix`` is malformed."""
    text = _text(prefix)
    if not text:
        return None
    if CASE_ID_PREFIX_PATTERN.match(text):
        return None
    return (
        f"id-prefix '{text}' 不符合格式 TC-{{需求简写}}"
        "（2~8 位大写字母或数字，例如 TC-SLXQ）。"
    )


def normalize_case(raw: Any) -> dict[str, Any]:
    case = raw if isinstance(raw, dict) else {}
    refs = case.get("traceability_refs")
    if isinstance(refs, (list, tuple)):
        normalized_refs: Any = [value for value in (_text(item) for item in refs) if value]
    elif refs is None:
        normalized_refs = []
    else:
        normalized_refs = refs
    return {
        "id": _text(case.get("id")),
        "module": _text(case.get("module")),
        "type": _text(case.get("type")),
        "group": _text(case.get("group")),
        "polarity": _text(case.get("polarity")),
        "title": _text(case.get("title")),
        "design_method": _text(case.get("design_method")),
        "priority": _text(case.get("priority")),
        "pre_operations": normalize_list_items(case.get("pre_operations")),
        "test_data": normalize_list_items(case.get("test_data")),
        "steps": normalize_list_items(case.get("steps")),
        "expected_results": normalize_list_items(case.get("expected_results")),
        "post_operations": normalize_list_items(case.get("post_operations")),
        "traceability_refs": normalized_refs,
    }


def normalize_baseline(payload: Any) -> dict[str, Any]:
    if not isinstance(payload, dict):
        raise ValueError("IR 根节点必须是对象。")
    raw_entries = payload.get("traceability")
    if isinstance(raw_entries, (list, tuple)):
        entries = [dict(entry) if isinstance(entry, dict) else entry for entry in raw_entries]
    else:
        entries = []
    raw_cases = payload.get("cases")
    cases = [normalize_case(case) for case in raw_cases] if isinstance(raw_cases, (list, tuple)) else []
    raw_version = payload.get("schema_version")
    return {
        "schema_version": raw_version if isinstance(raw_version, str) else "",
        "meta": normalize_meta(payload.get("meta")),
        "traceability": entries,
        "cases": cases,
    }


def _read_json(path: str | Path) -> Any:
    source = Path(path)
    try:
        text = source.read_text(encoding="utf-8-sig")
    except (OSError, UnicodeDecodeError) as exc:
        raise ValueError(f"无法读取 IR 文件: {source}（{exc}）") from None
    try:
        return json.loads(text)
    except json.JSONDecodeError as exc:
        raise ValueError(f"IR 文件 JSON 格式错误: {source}（{exc}）") from None


def _sort_case_ids_by_rank(case_ids: list[str], rank: dict[str, int]) -> list[str]:
    fallback = len(rank)
    return sorted(case_ids, key=lambda cid: (rank.get(cid, fallback), cid))


def load_baseline(path: str | Path) -> dict[str, Any]:
    return normalize_baseline(_read_json(path))


def load_baseline_raw(path: str | Path) -> Any:
    """Read the IR JSON without normalizing, so validation can still see rejected fields."""
    return _read_json(path)


def validate_baseline(
    payload: Any,
    require_design_method: bool = False,
    allow_unassigned_ids: bool = False,
    require_finalized_traceability: bool = True,
    require_tree_fields: bool = True,
    check_traceability_links: bool = True,
    allow_unsettled_coverage: bool = False,
) -> list[str]:
    errors: list[str] = []
    if not isinstance(payload, dict):
        return ["IR 根节点必须是对象。"]

    if "schema_version" not in payload:
        errors.append(f"schema_version 缺失，必须为字符串 \"{SCHEMA_VERSION}\"。")
    elif (
        not isinstance(payload["schema_version"], str)
        or payload["schema_version"] != SCHEMA_VERSION
    ):
        errors.append(
            f"schema_version 必须为字符串 \"{SCHEMA_VERSION}\"，"
            f"实际为 {payload['schema_version']!r}。"
        )

    raw_meta = payload.get("meta")
    if isinstance(raw_meta, dict) and "case_count" in raw_meta:
        errors.append("meta.case_count 不得填写，用例数量按 cases 长度自动计算。")

    ir = normalize_baseline(payload)
    meta = ir["meta"]

    if not meta["requirement_name"]:
        errors.append("meta.requirement_name 不能为空。")
    if _has_newline(meta["requirement_name"]):
        errors.append("meta.requirement_name 不得包含换行。")
    if not is_valid_date_or_placeholder(meta["release_date"]):
        errors.append("meta.release_date 必须为有效 YYYY-MM-DD 或 未指定日期。")
    if not meta["title"]:
        errors.append("meta.title 不能为空。")
    elif _has_newline(meta["title"]):
        errors.append("meta.title 不得包含换行。")
    elif (
        meta["requirement_name"]
        and not _has_newline(meta["requirement_name"])
        and is_valid_date_or_placeholder(meta["release_date"])
        and meta["title"]
        != f"测试用例 - {meta['release_date']} - [{meta['requirement_name']}]"
    ):
        errors.append(
            "meta.title 与 meta.release_date/meta.requirement_name 不一致，"
            f"标准标题为「测试用例 - {meta['release_date']} - [{meta['requirement_name']}]」；"
            "可同步更新或删除 meta.title 由脚本自动拼接。"
        )
    errors.extend(validate_sheet_name(meta["sheet_name"], label="meta.sheet_name"))
    if _contains_marker(payload.get("meta")):
        errors.append("meta 不得保留 [待确认] 标记，请改为待确认条目。")
    if _contains_marker(payload.get("traceability")):
        errors.append("traceability 不得保留 [待确认] 标记，请使用 status=待确认 条目。")

    raw_traceability = payload.get("traceability")
    trace_input = (
        raw_traceability
        if "traceability" in payload and not isinstance(raw_traceability, (list, tuple))
        else ir["traceability"]
    )
    entries, entry_errors = validate_traceability_entries(
        trace_input,
        allow_unassigned_ids=allow_unassigned_ids,
        allow_unsettled_links=allow_unsettled_coverage,
    )
    errors.extend(entry_errors)
    # IDs that were declared but rejected for other reasons: used only to avoid
    # cascading "引用不存在的追溯 ID" errors, never to satisfy link checks.
    declared_statuses: dict[str, str] = {}
    for raw_entry in ir["traceability"]:
        if not isinstance(raw_entry, dict):
            continue
        raw_id = _text(raw_entry.get("id"))
        if raw_id and raw_id not in declared_statuses:
            declared_statuses[raw_id] = _text(raw_entry.get("status"))
    if require_finalized_traceability:
        draft = [entry["id"] for entry in entries.values() if entry["status"] == "待覆盖"]
        if draft:
            errors.append(
                "以下追溯条目仍为待覆盖，请补齐用例或移除条目后再渲染: "
                + "、".join(draft)
                + "。"
            )

    cases = ir["cases"]
    if not cases:
        errors.append("cases 必须为非空数组。")

    raw_cases = payload.get("cases")
    if isinstance(raw_cases, (list, tuple)):
        for index, raw_case in enumerate(raw_cases, start=1):
            if not isinstance(raw_case, dict):
                continue
            raw_title = raw_case.get("title")
            if isinstance(raw_title, str) and raw_title != raw_title.strip():
                errors.append(
                    f"第 {index} 条用例（{_text(raw_case.get('id'))}）的 title 不得包含首尾空白。"
                )
            for field, hint in (
                ("requirement_id", "请改用 traceability_refs"),
                ("notes", "用例不支持备注字段，请删除"),
                ("preconditions", "请改用 pre_operations"),
                ("post_cleanup", "请改用 post_operations"),
            ):
                if field in raw_case:
                    errors.append(
                        f"第 {index} 条用例包含不支持字段 {field}（{hint}）。"
                    )
            raw_refs = raw_case.get("traceability_refs")
            if isinstance(raw_refs, (list, tuple)) and any(
                item is None or not str(item).strip() for item in raw_refs
            ):
                errors.append(f"第 {index} 条用例的 traceability_refs 存在空项。")

    seen_ids: set[str] = set()
    seen_titles: set[str] = set()
    trace_order = [
        trace_id for trace_id, entry in entries.items() if entry["status"] != "待确认"
    ]
    for index, case in enumerate(cases, start=1):
        label = f"第 {index} 条用例"
        case_id = case["id"]
        if case_id in PLACEHOLDER_IDS:
            if not allow_unassigned_ids:
                errors.append(
                    f"{label}缺少用例 ID，请先执行 --assign-ids 或在 IR 中填写 TC-{{需求简写}}-流水号。"
                )
        else:
            case_id_error = validate_case_id(case_id)
            if case_id_error:
                errors.append(f"{label}的{case_id_error}")
            elif case_id in seen_ids:
                errors.append(f"用例 ID 重复: '{case_id}'。")
            seen_ids.add(case_id)

        if require_tree_fields and not case["module"]:
            errors.append(f"{label}（{case_id or '无 ID'}）的 module 不能为空。")
        if case["module"]:
            if _has_newline(case["module"]):
                errors.append(f"{label}（{case_id}）的 module 不得包含换行。")
            if "]" in case["module"]:
                errors.append(f"{label}（{case_id}）的 module 不得包含“]”。")
            if case["module"] in ALLOWED_CASE_TYPES:
                errors.append(
                    f"{label}（{case_id or '无 ID'}）的 module 不能使用测试类型名"
                    f"“{case['module']}”，请填写具体业务功能模块名"
                    f"（若业务本身涉及该类型管理，请写全称如“{case['module']}管理”）。"
                )
        if case["type"] not in ALLOWED_CASE_TYPES:
            errors.append(
                f"{label}（{case_id}）的 type 必须为 {'、'.join(ALLOWED_CASE_TYPES)} 之一。"
            )
        if require_tree_fields and case["polarity"] not in ALLOWED_POLARITIES:
            errors.append(
                f"{label}（{case_id}）的 polarity 必须为 {' / '.join(ALLOWED_POLARITIES)}。"
            )
        if case["priority"] not in ALLOWED_PRIORITIES:
            errors.append(
                f"{label}（{case_id}）的 priority 必须为 {'、'.join(ALLOWED_PRIORITIES)} 之一。"
            )
        if case["group"]:
            if _has_newline(case["group"]):
                errors.append(f"{label}（{case_id}）的 group 不得包含换行。")
            if case["group"].startswith("["):
                errors.append(
                    f"{label}（{case_id or '无 ID'}）的 group 不得以“[”开头（保留为用例前置类型标签前缀）。"
                )
            if case["module"] and case["group"] == case["module"]:
                errors.append(
                    f"{label}（{case_id or '无 ID'}）的 group 不得与 module（{case['module']}）同名，"
                    "无子模块时请将 group 留空 \"\"。"
                )
            if case["group"] in ALLOWED_CASE_TYPES:
                errors.append(
                    f"{label}（{case_id or '无 ID'}）的 group 不能使用测试类型名"
                    f"“{case['group']}”，请填写具体业务子模块名"
                    f"（无子模块时留空，测试类型请写在用例的 type / [测试类型] 标签中；"
                    f"若业务本身涉及该类型管理，请写全称如“{case['group']}管理”）。"
                )

        title = case["title"]
        if not title:
            errors.append(f"{label}（{case_id}）的 title 不能为空。")
        else:
            if case["module"] and title.startswith(f"[{case['module']}]"):
                errors.append(f"{label}（{case_id}）的 title 不得包含模块前缀“[{case['module']}]”。")
            bracket_hit = TITLE_LEADING_BRACKET_PATTERN.match(title)
            if bracket_hit and not (
                case["module"] and title.startswith(f"[{case['module']}]")
            ):
                errors.append(
                    f"{label}（{case_id}）的 title 不得以方括号标记"
                    f"“{bracket_hit.group(0)}”开头。"
                )
            if _has_newline(title):
                errors.append(f"{label}（{case_id}）的 title 不得包含换行。")
            elif title.startswith(("正向-", "反向-")):
                errors.append(f"{label}（{case_id}）的 title 不得以“正向-”或“反向-”开头。")
            elif re.search(r"-P[0-4]$", title):
                errors.append(f"{label}（{case_id}）的 title 不得以“-P0..P4”结尾。")
            elif title in seen_titles:
                errors.append(f"用例标题重复: '{title}'。")
            seen_titles.add(title)
            title_hit = CASE_ID_IN_TITLE_PATTERN.search(title)
            if title_hit:
                errors.append(
                    f"{label}（{case_id}）的 title 不得包含用例 ID "
                    f"'{title_hit.group(0)}'。"
                )

        for field in REQUIRED_FIELDS:
            if not case[FIELD_KEY_MAP[field]]:
                errors.append(f"{label}（{case_id}）缺少必填字段“{field}”的内容。")
        for field in ("test_data", "post_operations"):
            items = case[field]
            if len(items) == 1 and items[0].strip().lower() in PLACEHOLDER_ITEM_WORDS:
                if field == "post_operations":
                    errors.append(
                        f"{label}（{case_id or '无 ID'}）的 post_operations 不得仅填占位词“{items[0]}”，无后置操作请写 []。"
                    )
                else:
                    errors.append(
                        f"{label}（{case_id or '无 ID'}）的 test_data 不得仅填占位词“{items[0]}”，"
                        f"无测试数据请写 []；若确为业务枚举取值请注明字段名（如 [\"类型：{items[0]}\"]）。"
                    )

        if require_design_method:
            if not case["design_method"]:
                errors.append(
                    f"{label}（{case_id}）缺少 design_method，生成 Excel/XMind 时必须填写。"
                )
            elif case["design_method"] not in ALLOWED_DESIGN_METHODS:
                errors.append(
                    f"{label}（{case_id}）的 design_method 必须为 "
                    f"{'、'.join(ALLOWED_DESIGN_METHODS)} 之一。"
                )
        elif case["design_method"] and case["design_method"] not in ALLOWED_DESIGN_METHODS:
            errors.append(
                f"{label}（{case_id}）的 design_method 必须为 "
                f"{'、'.join(ALLOWED_DESIGN_METHODS)} 之一。"
            )

        refs = case["traceability_refs"]
        if not isinstance(refs, list):
            errors.append(f"{label}（{case_id}）的 traceability_refs 必须为数组。")
            refs = []
        if not refs:
            errors.append(f"{label}（{case_id}）的 traceability_refs 不能为空。")
        elif len(set(refs)) != len(refs):
            errors.append(f"{label}（{case_id}）的 traceability_refs 存在重复项。")
        for ref in refs:
            entry = entries.get(ref)
            if entry is not None:
                if entry["status"] == "待确认":
                    errors.append(f"{label}（{case_id}）不得引用待确认条目 '{ref}'。")
            elif ref in declared_statuses:
                # The entry exists but was rejected (missing rule/source, bad
                # case_ids, duplicate ID...). Its own error is already reported,
                # so do not add a misleading "missing trace ID" cascade.
                if declared_statuses[ref] == "待确认":
                    errors.append(f"{label}（{case_id}）不得引用待确认条目 '{ref}'。")
            else:
                errors.append(f"{label}（{case_id}）引用了不存在的追溯 ID '{ref}'。")
        if (
            check_traceability_links
            and refs
            and all(ref in entries for ref in refs)
        ):
            expected_refs = [trace_id for trace_id in trace_order if trace_id in refs]
            diff = describe_traceability_mismatch(expected_refs, refs)
            if diff:
                errors.append(
                    f"{label}（{case_id}）的追溯引用顺序与追溯表不一致：{diff}"
                )

        for field, value in case.items():
            if _contains_marker(value):
                errors.append(f"{label}（{case_id}）的 {field} 不得保留 [待确认] 标记。")

    if not check_traceability_links:
        return errors

    ordered_cases = canonical_tree_order(cases) if require_tree_fields else cases
    expected_links: dict[str, list[str]] = {trace_id: [] for trace_id in entries}
    for case in ordered_cases:
        refs = case["traceability_refs"]
        if not isinstance(refs, list):
            continue
        if allow_unassigned_ids and case["id"] in PLACEHOLDER_IDS:
            continue
        for ref in refs:
            if ref in expected_links and case["id"] and case["id"] not in expected_links[ref]:
                expected_links[ref].append(case["id"])
    rank = {
        case["id"]: index for index, case in enumerate(ordered_cases) if case["id"]
    }
    for trace_id, entry in entries.items():
        if entry["status"] == "待确认":
            continue
        if not require_finalized_traceability and entry["status"] == "待覆盖":
            continue
        declared_ids = _sort_case_ids_by_rank(entry["case_ids"], rank)
        expected_ids = _sort_case_ids_by_rank(expected_links[trace_id], rank)
        diff = describe_traceability_mismatch(declared_ids, expected_ids)
        if diff:
            errors.append(f"追溯条目 '{trace_id}' 的关联用例与正文引用不一致：{diff}")

    return errors


CASE_COMPARE_FIELDS = (
    "id",
    "module",
    "title",
    "type",
    "priority",
    "design_method",
    "pre_operations",
    "test_data",
    "steps",
    "expected_results",
    "post_operations",
    "traceability_refs",
)
TREE_COMPARE_FIELDS = ("group", "polarity")
TRACE_COMPARE_FIELDS = ("source", "location", "rule", "issue", "assumption", "question")


def _short(value: Any, limit: int = 40) -> str:
    text = value if isinstance(value, str) else json.dumps(value, ensure_ascii=False)
    return text if len(text) <= limit else text[:limit] + "…"


META_NOTE_FIELDS = (("coverage", "覆盖范围"), ("notes", "补充说明"))


def describe_meta_notes_differences(
    base: Any,
    other: Any,
    base_label: str = "Markdown",
    other_label: str = "Excel",
) -> list[str]:
    """Compare root notes (coverage/notes), which ``describe_ir_differences`` skips."""
    if not isinstance(base, dict) or not isinstance(other, dict):
        return []
    base_meta = normalize_meta(base.get("meta"))
    other_meta = normalize_meta(other.get("meta"))
    errors: list[str] = []
    for field, label in META_NOTE_FIELDS:
        base_value = base_meta[field]
        other_value = other_meta[field]
        if base_value != other_value:
            errors.append(
                f"根备注{label}不一致：{base_label}={_short(base_value)}，"
                f"{other_label}={_short(other_value)}。"
            )
    return errors


def _trace_signature(
    entry: dict[str, Any], case_id_rank: dict[str, int] | None = None
) -> tuple[str, ...]:
    signature = [_text(entry.get(field)) for field in TRACE_COMPARE_FIELDS]
    signature.append("status=" + _text(entry.get("status")))
    case_ids = [
        _text(item) for item in entry.get("case_ids") or [] if _text(item)
    ]
    if case_id_rank is None:
        case_ids = sorted(case_ids)
    else:
        case_ids = _sort_case_ids_by_rank(case_ids, case_id_rank)
    signature.append("case_ids=" + ",".join(case_ids))
    return tuple(signature)


def describe_ir_differences(
    base: Any,
    other: Any,
    base_label: str = "Markdown",
    other_label: str = "Excel",
    include_tree_fields: bool = True,
    include_design_method: bool = True,
    compare_case_order: bool = True,
) -> list[str]:
    """Compare requirement name/release date metadata, cases (including module),
    and traceability entries.

    ``include_design_method=False`` is used when one side is Markdown, which
    carries no design method, so the absence is not a real difference.
    """
    base_ir = normalize_baseline(base)
    other_ir = normalize_baseline(other)
    errors: list[str] = []

    for field, label in (
        ("requirement_name", "需求名称"),
        ("release_date", "上线日期"),
    ):
        base_value = base_ir["meta"][field]
        other_value = other_ir["meta"][field]
        if base_value != other_value:
            errors.append(
                f"{label}不一致：{base_label}={_short(base_value)}，"
                f"{other_label}={_short(other_value)}。"
            )

    base_ids = [case["id"] for case in base_ir["cases"]]
    other_ids = [case["id"] for case in other_ir["cases"]]
    if set(base_ids) != set(other_ids):
        missing = [case_id for case_id in base_ids if case_id not in other_ids]
        extra = [case_id for case_id in other_ids if case_id not in base_ids]
        if missing:
            errors.append(f"{other_label} 缺少用例: {', '.join(missing)}。")
        if extra:
            errors.append(f"{other_label} 多出用例: {', '.join(extra)}。")
    elif compare_case_order and base_ids != other_ids:
        errors.append(
            f"用例顺序不一致：{base_label}=[{', '.join(base_ids)}]，"
            f"{other_label}=[{', '.join(other_ids)}]。"
        )

    fields = CASE_COMPARE_FIELDS + (TREE_COMPARE_FIELDS if include_tree_fields else ())
    if not include_design_method:
        fields = tuple(field for field in fields if field != "design_method")
    other_cases = {case["id"]: case for case in other_ir["cases"]}
    for case in base_ir["cases"]:
        counterpart = other_cases.get(case["id"])
        if counterpart is None:
            continue
        for field in fields:
            if case[field] != counterpart[field]:
                errors.append(
                    f"用例 {case['id']} 的 {field} 不一致："
                    f"{base_label}={_short(case[field])}，{other_label}={_short(counterpart[field])}。"
                )

    base_entries = {
        _text(entry.get("id")): entry
        for entry in base_ir["traceability"]
        if isinstance(entry, dict) and _text(entry.get("id"))
    }
    other_entries = {
        _text(entry.get("id")): entry
        for entry in other_ir["traceability"]
        if isinstance(entry, dict) and _text(entry.get("id"))
    }
    for trace_id in base_entries:
        if trace_id not in other_entries:
            errors.append(f"{other_label} 缺少追溯条目: {trace_id}。")
    for trace_id in other_entries:
        if trace_id not in base_entries:
            errors.append(f"{other_label} 多出追溯条目: {trace_id}。")
    base_has_tree_fields = any(
        case.get("polarity") or case.get("group") for case in base_ir["cases"]
    )
    other_has_tree_fields = any(
        case.get("polarity") or case.get("group") for case in other_ir["cases"]
    )
    rank_cases = (
        canonical_tree_order(base_ir["cases"])
        if base_has_tree_fields
        else canonical_tree_order(other_ir["cases"])
        if other_has_tree_fields
        else base_ir["cases"]
    )
    case_id_rank = {
        case["id"]: index for index, case in enumerate(rank_cases) if case["id"]
    }
    for trace_id, entry in base_entries.items():
        counterpart = other_entries.get(trace_id)
        if counterpart is None:
            continue
        expected = _trace_signature(entry, case_id_rank)
        actual = _trace_signature(counterpart, case_id_rank)
        if expected != actual:
            differences = [
                f"{label}（{base_label}={_short(left)}，{other_label}={_short(right)}）"
                for label, left, right in zip(
                    (*TRACE_COMPARE_FIELDS, "status", "case_ids"), expected, actual
                )
                if left != right
            ]
            errors.append(f"追溯条目 {trace_id} 不一致：{'；'.join(differences)}。")

    def _split_order(order: list[str], entries: dict[str, dict[str, Any]]) -> tuple[list[str], list[str]]:
        covered = [trace_id for trace_id in order if _text(entries[trace_id].get("status")) != "待确认"]
        pending = [trace_id for trace_id in order if _text(entries[trace_id].get("status")) == "待确认"]
        return covered, pending

    base_order = [entry for entry in base_entries]
    other_order = [entry for entry in other_entries]
    if set(base_order) == set(other_order) and base_order != other_order:
        base_covered, base_pending = _split_order(base_order, base_entries)
        other_covered, other_pending = _split_order(other_order, other_entries)
        if base_covered != other_covered or base_pending != other_pending:
            errors.append(
                f"追溯条目顺序不一致：{base_label}=[{', '.join(base_order)}]，"
                f"{other_label}=[{', '.join(other_order)}]。"
            )
    return errors


def _most_common_prefix(cases: list[dict[str, Any]]) -> str:
    counts: Counter[str] = Counter()
    order: list[str] = []
    for case in cases:
        match = CASE_ID_PATTERN.match(case["id"])
        if not match:
            continue
        prefix = match.group(1)
        if prefix not in counts:
            order.append(prefix)
        counts[prefix] += 1
    if not counts:
        return ""
    return max(order, key=lambda prefix: (counts[prefix], -order.index(prefix)))


def assign_missing_ids(cases: list[dict[str, Any]], id_prefix: str | None = None) -> list[str]:
    explicit_prefix = _text(id_prefix)
    if explicit_prefix:
        prefix_error = validate_id_prefix(explicit_prefix)
        if prefix_error:
            raise ValueError(prefix_error)

    used = {case["id"] for case in cases if case["id"] not in PLACEHOLDER_IDS}
    prefix_max: dict[str, int] = {}
    for case_id in used:
        match = CASE_ID_PATTERN.match(case_id)
        if match:
            prefix = match.group(1)
            prefix_max[prefix] = max(prefix_max.get(prefix, 0), int(match.group(2)))

    prefix = explicit_prefix or _most_common_prefix(cases) or "TC-CASE"
    number = prefix_max.get(prefix, 0)
    assigned: list[str] = []
    for case in cases:
        if case["id"] not in PLACEHOLDER_IDS:
            continue
        number += 1
        candidate = f"{prefix}-{number:03d}"
        while candidate in used:
            number += 1
            candidate = f"{prefix}-{number:03d}"
        case["id"] = candidate
        used.add(candidate)
        assigned.append(candidate)
    return assigned


def canonical_tree_order(cases: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Order by module, named groups, ungrouped last, then stable type order."""
    tree: dict[str, dict[str, list[dict[str, Any]]]] = {}
    for case in cases:
        module_key = str(case.get("module") or "").strip()
        group_key = str(case.get("group") or "").strip()
        tree.setdefault(module_key, {}).setdefault(group_key, []).append(case)

    unknown_type_rank = len(ALLOWED_CASE_TYPES)
    ordered: list[dict[str, Any]] = []
    for groups in tree.values():
        named_groups = [name for name in groups if name]
        group_order = named_groups + ([""] if "" in groups else [])
        for group_name in group_order:
            ordered.extend(
                sorted(
                    groups[group_name],
                    key=lambda item: CASE_TYPE_ORDER.get(
                        item.get("type", ""), unknown_type_rank
                    ),
                )
            )
    return ordered


def canonical_traceability_order(
    entries: list[dict[str, Any]],
) -> list[dict[str, Any]]:
    """Put non-pending entries first, then pending ones, preserving group order."""
    covered = [entry for entry in entries if _text(entry.get("status")) != "待确认"]
    pending = [entry for entry in entries if _text(entry.get("status")) == "待确认"]
    return covered + pending


def canonicalize_case_traceability_refs(
    cases: list[dict[str, Any]],
    traceability: Any,
) -> None:
    """Sort every case's ``traceability_refs`` into traceability-table order.

    Unknown references sort last and duplicates are kept verbatim: both are
    validator errors, so the settler must not hide them by deduplicating.
    """
    entries = traceability if isinstance(traceability, (list, tuple)) else []
    rank: dict[str, int] = {}
    for index, entry in enumerate(entries):
        if not isinstance(entry, dict):
            continue
        trace_id = _text(entry.get("id"))
        if trace_id and trace_id not in rank:
            rank[trace_id] = index
    unknown_rank = len(rank)
    for case in cases:
        if not isinstance(case, dict):
            continue
        refs = case.get("traceability_refs")
        if not isinstance(refs, (list, tuple)):
            continue
        case["traceability_refs"] = sorted(
            list(refs),
            key=lambda ref: rank.get(_text(ref), unknown_rank),
        )


PLACEHOLDER_ITEM_WORDS = {"无", "无。", "暂无", "n/a", "none"}


def prepare_render_ir(
    raw: Any,
    assign_ids: bool = False,
    id_prefix: str | None = None,
    require_design_method: bool = False,
) -> tuple[dict[str, Any], list[str], list[str]]:
    """Validate the draft IR, settle IDs and traceability, then validate again.

    This is the single owner of the render pipeline: draft pre-check →
    normalization/settlement → final full validation.
    """
    prefix_error = validate_id_prefix(id_prefix) if assign_ids else None
    if prefix_error:
        return {}, [prefix_error], []
    errors = validate_baseline(
        raw,
        allow_unassigned_ids=assign_ids,
        require_finalized_traceability=False,
        check_traceability_links=False,
        allow_unsettled_coverage=True,
    )
    if errors:
        return {}, errors, []

    ir = normalize_baseline(raw)
    canonicalize_case_traceability_refs(ir["cases"], ir["traceability"])
    if assign_ids:
        assign_missing_ids(ir["cases"], id_prefix)
    ir["cases"] = canonical_tree_order(ir["cases"])

    entries, sync_errors, warnings = sync_traceability_from_cases(
        ir["traceability"], ir["cases"]
    )
    if sync_errors:
        return {}, sync_errors, warnings
    ir["traceability"] = canonical_traceability_order(list(entries.values()))

    errors = validate_baseline(ir, require_design_method=require_design_method)
    if errors:
        return {}, errors, warnings
    return ir, [], warnings


def _iter_raw_traceability_entries(raw: dict[str, Any]) -> list[dict[str, Any]]:
    raw_entries = raw.get("traceability")
    if isinstance(raw_entries, (list, tuple)):
        entries = raw_entries
    else:
        return []
    return [entry for entry in entries if isinstance(entry, dict)]


def prepare_baseline_for_comparison(
    raw: Any, require_design_method: bool = False
) -> tuple[dict[str, Any], list[str]]:
    """Validate and canonicalize a final or draft IR for artifact comparison."""
    if not isinstance(raw, dict):
        return {}, ["IR 根节点必须是对象。"]

    raw_entries = _iter_raw_traceability_entries(raw)
    is_draft = any(
        _text(entry.get("status")) != "待确认"
        and (
            _text(entry.get("status")) == "待覆盖"
            or not entry.get("case_ids")
        )
        for entry in raw_entries
    )
    if not is_draft:
        errors = validate_baseline(raw, require_design_method=require_design_method)
        if errors:
            return {}, errors
        ir = normalize_baseline(raw)
        ir["cases"] = canonical_tree_order(ir["cases"])
        ir["traceability"] = canonical_traceability_order(ir["traceability"])
        return ir, []

    ir, errors, _warnings = prepare_render_ir(
        raw, assign_ids=False, require_design_method=require_design_method
    )
    if errors:
        return {}, errors

    settled_entries = {
        _text(entry.get("id")): entry
        for entry in ir["traceability"]
        if isinstance(entry, dict) and _text(entry.get("id"))
    }
    rank = {
        case["id"]: index for index, case in enumerate(ir["cases"]) if case["id"]
    }
    mismatch_errors: list[str] = []
    for entry in raw_entries:
        if _text(entry.get("status")) != "已覆盖":
            continue
        raw_case_ids = entry.get("case_ids")
        if not isinstance(raw_case_ids, (list, tuple)):
            continue
        declared_ids = [_text(case_id) for case_id in raw_case_ids if _text(case_id)]
        if not declared_ids:
            continue
        trace_id = _text(entry.get("id"))
        settled = settled_entries.get(trace_id)
        if settled is None:
            continue
        settled_ids = settled.get("case_ids") or []
        diff = describe_traceability_mismatch(
            _sort_case_ids_by_rank(declared_ids, rank),
            _sort_case_ids_by_rank(settled_ids, rank),
        )
        if diff:
            mismatch_errors.append(
                f"追溯条目 '{trace_id}' 的关联用例与正文引用不一致：{diff}"
            )
    if mismatch_errors:
        return {}, mismatch_errors
    return ir, []


def renumber_cases(
    cases: list[dict[str, Any]],
    traceability: Any,
    id_prefix: str | None = None,
) -> dict[str, str]:
    explicit = _text(id_prefix)
    if explicit:
        prefix_error = validate_id_prefix(explicit)
        if prefix_error:
            raise ValueError(prefix_error)
    invalid = [
        case["id"] or "空 ID"
        for case in cases
        if not CASE_ID_PATTERN.match(case["id"])
    ]
    if invalid:
        raise ValueError(
            f"以下用例 ID 不符合格式 {CASE_ID_FORMAT_HINT}，无法重排："
            + "、".join(invalid)
            + "。请先修正为合规 ID 或使用 assign-ids 补号。"
        )

    ordered = canonical_tree_order(cases)
    cases[:] = ordered
    counters: dict[str, int] = {}
    mapping: dict[str, str] = {}
    for case in cases:
        old_id = case["id"]
        prefix = explicit or CASE_ID_PATTERN.match(old_id).group(1)
        counters[prefix] = counters.get(prefix, 0) + 1
        new_id = f"{prefix}-{counters[prefix]:03d}"
        mapping[old_id] = new_id
        case["id"] = new_id

    order = {case["id"]: index for index, case in enumerate(cases)}
    if traceability is not None and not isinstance(traceability, (list, tuple)):
        raise ValueError("追溯条目必须为数组。")
    entries = traceability or []
    for entry in entries:
        if not isinstance(entry, dict) or entry.get("status") == "待确认":
            continue
        mapped = [mapping.get(case_id, case_id) for case_id in entry.get("case_ids") or []]
        entry["case_ids"] = sorted(
            dict.fromkeys(mapped), key=lambda case_id: order.get(case_id, len(order))
        )
    return mapping


# ---------------------------------------------------------------------------
# Markdown parsing
# ---------------------------------------------------------------------------


def _indent_of(line: str) -> int:
    return len(line) - len(line.lstrip(" "))


def _parse_fields(
    lines: list[str],
    start_line_no: int,
    case_indent: int,
    errors: list[str],
    warnings: list[str],
) -> dict[str, list[str]]:
    fields: dict[str, list[str]] = {}
    order: list[str] = []
    current: str | None = None
    field_indent = case_indent + 2

    for offset, raw_line in enumerate(lines):
        if not raw_line.strip():
            continue
        line_no = start_line_no + offset
        indent = _indent_of(raw_line)
        stripped = raw_line.strip()

        if indent == field_indent:
            match = FIELD_PATTERN.match(stripped)
            if match:
                name = match.group(1)
                if name in fields:
                    errors.append(f"第 {line_no} 行：字段“{name}”重复出现。")
                    current = None
                    continue
                index = FIELD_ORDER.index(name)
                if order and index <= FIELD_ORDER.index(order[-1]):
                    errors.append(
                        f"第 {line_no} 行：字段“{name}”顺序错误，"
                        f"必须依次为 {' → '.join(FIELD_ORDER)}。"
                    )
                fields[name] = []
                order.append(name)
                current = name
                continue
            if stripped.startswith("- "):
                name = stripped[2:].strip()
                if name in UNSUPPORTED_FIELDS:
                    errors.append(
                        f"第 {line_no} 行：不支持字段“{name}”，"
                        "请改用 前置操作/测试步骤/预期结果/后置操作。"
                    )
                else:
                    errors.append(f"第 {line_no} 行：未知的直接子字段“{name}”。")
                current = None
                continue
            errors.append(f"第 {line_no} 行：用例字段必须使用“- 字段名”格式。")
            current = None
            continue

        if indent < field_indent:
            errors.append(f"第 {line_no} 行：用例字段缩进不足（应为 {field_indent} 个空格）。")
            continue

        if current is None:
            errors.append(f"第 {line_no} 行：列表项之前缺少字段标题。")
            continue

        item = ITEM_PATTERN.match(stripped)
        if item and indent == field_indent + 2:
            fields[current].append(item.group(1).strip())
            continue
        if field_indent < indent < field_indent + 2:
            errors.append(
                f"第 {line_no} 行：字段“{current}”下的内容缩进不足（列表项应为 "
                f"{field_indent + 2} 个空格，续行至少为 {field_indent + 4} 个空格）。"
            )
            continue
        if indent == field_indent + 3 and item:
            errors.append(
                f"第 {line_no} 行：字段“{current}”下的列表项缩进错误（直接列表项应为 "
                f"{field_indent + 2} 个空格，嵌套子项至少为 {field_indent + 4} 个空格）。"
            )
            continue

        continuation = re.sub(r"^[>\-*]\s*", "", stripped).strip()
        if not continuation:
            continue
        if fields[current]:
            fields[current][-1] = fields[current][-1] + "；" + continuation
            warnings.append(
                f"第 {line_no} 行：缩进续行已合并到上一条列表项：{continuation}"
            )
        else:
            errors.append(
                f"第 {line_no} 行：字段“{current}”的首个列表项之前出现续行，无法合并：{continuation}"
            )

    return fields


def _parse_covered_table(
    rows: list[list[str]], errors: list[str]
) -> list[dict[str, Any]]:
    entries: list[dict[str, Any]] = []
    for row_index, row in enumerate(rows):
        if not any(cell.strip() for cell in row):
            continue
        if len(row) < len(COVERED_HEADERS):
            errors.append(f"需求追溯表第 {row_index + 1} 行列数不足，应为 5 列。")
            continue
        if len(row) > len(COVERED_HEADERS):
            errors.append(
                f"需求追溯表第 {row_index + 1} 行列数过多（共 {len(row)} 列），"
                "应为 5 列（单元格含字面量 `|` 时须转义为 `\\|`）。"
            )
            continue
        trace_id, source, location, rule, case_text = row[:5]
        case_ids, case_errors = parse_trace_id_list(case_text) if case_text.strip() else ([], [])
        errors.extend(f"需求追溯表“{trace_id}”：{message}" for message in case_errors)
        entries.append(
            {
                "id": trace_id.strip(),
                "source": source.strip(),
                "location": location.strip(),
                "rule": rule.strip(),
                "status": "已覆盖",
                "case_ids": case_ids,
            }
        )
    return entries


def _parse_pending_table(rows: list[list[str]], errors: list[str]) -> list[dict[str, Any]]:
    entries: list[dict[str, Any]] = []
    for row_index, row in enumerate(rows):
        if not any(cell.strip() for cell in row):
            continue
        if len(row) < len(PENDING_HEADERS):
            errors.append(f"待确认项第 {row_index + 1} 行列数不足，应为 6 列。")
            continue
        if len(row) > len(PENDING_HEADERS):
            errors.append(
                f"待确认项第 {row_index + 1} 行列数过多（共 {len(row)} 列），"
                "应为 6 列（单元格含字面量 `|` 时须转义为 `\\|`）。"
            )
            continue
        trace_id, source, location, issue, assumption, question = row[:6]
        entries.append(
            {
                "id": trace_id.strip(),
                "source": source.strip(),
                "location": location.strip(),
                "status": "待确认",
                "issue": issue.strip(),
                "assumption": assumption.strip(),
                "question": question.strip(),
            }
        )
    return entries


def _parse_traceability_section(
    lines: list[str], errors: list[str], require_covered_table: bool = True
) -> list[dict[str, Any]]:
    entries: list[dict[str, Any]] = []
    section: str | None = None
    awaiting_table: str | None = None
    saw_covered_table = False
    index = 0
    while index < len(lines):
        raw = lines[index]
        if not raw.strip():
            index += 1
            continue
        if raw.startswith("### "):
            name = raw[4:].strip()
            if awaiting_table is not None:
                errors.append(f"“### {awaiting_table}”标题后缺少表格。")
                awaiting_table = None
            if name == "需求追溯表":
                section = "covered"
                awaiting_table = name
            elif name == "待确认项":
                section = "pending"
                awaiting_table = name
            else:
                errors.append(f"需求追溯小节出现未知三级标题“{name}”。")
                section = None
            index += 1
            continue
        if raw.startswith("#"):
            errors.append("需求追溯小节不得出现二级及以上标题。")
            index += 1
            continue
        if not raw.strip().startswith("|"):
            errors.append(f"需求追溯小节存在表外内容：{raw.strip()[:30]}")
            index += 1
            continue

        table_lines: list[str] = []
        while index < len(lines) and lines[index].strip().startswith("|"):
            table_lines.append(lines[index])
            index += 1
        awaiting_table = None
        if section is None:
            errors.append("需求追溯表格之前缺少 ### 需求追溯表 或 ### 待确认项 标题。")
            continue
        if section == "covered":
            saw_covered_table = True

        rows = [split_md_table_row(line) for line in table_lines]
        expected = COVERED_HEADERS if section == "covered" else PENDING_HEADERS
        if len(rows) < 2:
            errors.append("需求追溯表格必须包含表头与分隔行。")
            continue
        if tuple(rows[0]) != expected:
            errors.append(f"需求追溯表头必须为：{' | '.join(expected)}。")
            continue
        if len(rows[1]) != len(expected) or not all(
            TOKEN_PATTERN.match(cell) for cell in rows[1]
        ):
            errors.append("需求追溯表格缺少标准分隔行。")
            continue
        before = len(entries)
        errors_before = len(errors)
        if section == "covered":
            entries.extend(_parse_covered_table(rows[2:], errors))
        else:
            entries.extend(_parse_pending_table(rows[2:], errors))
        if len(entries) == before and len(errors) == errors_before:
            label = "需求追溯表" if section == "covered" else "待确认项"
            errors.append(f"{label}表格不得为空。")
    if awaiting_table is not None:
        errors.append(f"“### {awaiting_table}”标题后缺少表格。")
    if require_covered_table and not saw_covered_table:
        errors.append("需求追溯小节缺少 ### 需求追溯表 表格。")
    return entries


def _skip_indented_block(
    tree_lines: list[str], start_index: int, parent_indent: int
) -> int:
    end = start_index + 1
    while end < len(tree_lines):
        candidate = tree_lines[end]
        if not candidate.strip():
            end += 1
            continue
        if _indent_of(candidate) > parent_indent:
            end += 1
            continue
        break
    return end


def parse_markdown_text(
    text: str,
    allow_unassigned_ids: bool = False,
    strict_count: bool = True,
    *,
    require_non_empty_cases: bool = False,
) -> tuple[dict[str, Any], list[str], list[str]]:
    """Parse Markdown document text into the merged IR."""
    lines = text.splitlines()
    separators = [i for i, line in enumerate(lines) if re.match(r"^##\s+需求追溯\s*$", line)]
    errors: list[str] = []
    warnings: list[str] = []
    if not separators:
        errors.append("缺少唯一的 ## 需求追溯 小节。")
        tree_lines = lines
        trace_lines: list[str] = []
    elif len(separators) > 1:
        errors.append("文档中出现多个 ## 需求追溯 小节，必须唯一。")
        tree_lines = lines[: separators[0]]
        trace_lines = lines[separators[0] + 1 :]
    else:
        tree_lines = lines[: separators[0]]
        trace_lines = lines[separators[0] + 1 :]

    first_non_empty_idx = next(
        (index for index, line in enumerate(tree_lines) if line.strip()), None
    )
    title_idx = next(
        (
            index
            for index, line in enumerate(tree_lines)
            if (title_match := re.match(r"^#\s+(.+?)\s*$", line))
            and title_match.group(1).strip()
        ),
        None,
    )
    first_body_idx = next(
        (
            index
            for index, line in enumerate(tree_lines)
            if re.match(r"^- \[ \] .+", line)
            and _indent_of(line) == 0
        ),
        None,
    )
    declared_count_indices = [
        index for index, line in enumerate(tree_lines) if COUNT_PATTERN.match(line.strip())
    ]
    if (
        title_idx is not None
        and first_non_empty_idx is not None
        and title_idx != first_non_empty_idx
    ):
        errors.append(
            f"第 {title_idx + 1} 行：一级标题必须位于文档首行（首个非空行）。"
        )
    for count_idx in declared_count_indices:
        if (title_idx is not None and count_idx < title_idx) or (
            first_body_idx is not None and count_idx > first_body_idx
        ):
            errors.append(
                f"第 {count_idx + 1} 行：用例数量声明必须位于一级标题之后、首个模块节点之前。"
            )

    title = ""
    for raw in tree_lines:
        match = re.match(r"^#\s+(.+?)\s*$", raw)
        if match:
            title = match.group(1)
            break
    if not title:
        errors.append("文档首行必须为一级标题“# 测试用例 - {日期} - [{需求名称}]”。")
    meta = normalize_meta({})
    title_match = TITLE_PATTERN.match(title) if title else None
    if title_match:
        meta["release_date"] = title_match.group(1).strip()
        meta["requirement_name"] = title_match.group(2).strip()
        meta["title"] = title
    elif title:
        errors.append("一级标题必须为“测试用例 - {日期} - [{需求名称}]”格式。")
        meta["title"] = title
        meta["requirement_name"] = title

    declared_counts = [
        int(COUNT_PATTERN.match(tree_lines[index].strip()).group(1))
        for index in declared_count_indices
    ]

    cases: list[dict[str, Any]] = []
    module = ""
    group = ""
    module_nodes: list[tuple[str, int]] = []
    group_nodes: list[tuple[str, int]] = []
    used_module_lines: set[int] = set()
    used_group_lines: set[int] = set()
    malformed_occupied_modules: set[int] = set()
    malformed_occupied_groups: set[int] = set()
    malformed_case_detected = False
    seen_ungrouped_in_module = False
    current_module_line: int | None = None
    current_group_line: int | None = None
    title_line_no: int | None = None
    index = 0
    while index < len(tree_lines):
        raw = tree_lines[index]
        if not raw.strip():
            index += 1
            continue
        stripped = raw.strip()
        line_no = index + 1
        if stripped.startswith("#"):
            is_title = stripped.startswith("# ") and stripped[2:].strip() == title
            if stripped.startswith("####"):
                errors.append(f"第 {line_no} 行：不得使用四级及更深标题。")
            elif is_title and title_line_no is None:
                title_line_no = line_no
            else:
                errors.append(
                    f"第 {line_no} 行：任务树中不得出现标题“{stripped[:30]}”。"
                )
            index += 1
            continue
        if COUNT_PATTERN.match(stripped):
            index += 1
            continue
        if re.match(r"^- \[x\]", stripped, re.IGNORECASE):
            errors.append(f"第 {line_no} 行：不得使用已完成标记 - [x]。")
            index += 1
            continue

        node = NODE_PATTERN.match(stripped)
        if not node:
            errors.append(f"第 {line_no} 行：无法识别的任务树内容：{stripped[:30]}")
            index += 1
            continue

        node_text = node.group(1)
        indent = _indent_of(raw)
        case_match = CASE_LINE_PATTERN.match(raw)
        case_group = ""
        if indent == 0:
            if case_match:
                errors.append(f"第 {line_no} 行：用例缩进必须为 2 或 4 个空格。")
                index = _skip_indented_block(tree_lines, index, indent)
                continue
            module = node_text.strip()
            group = ""
            seen_ungrouped_in_module = False
            module_nodes.append((module, line_no))
            current_module_line = line_no
            current_group_line = None
            index += 1
            continue
        if indent == 2 and not node_text.startswith("["):
            if not module:
                errors.append(f"第 {line_no} 行：分组之前缺少功能模块节点。")
            elif seen_ungrouped_in_module:
                errors.append(
                    f"第 {line_no} 行：模块“{module}”下的无分组用例必须排在具名子模块之后。"
                )
            group = node_text.strip()
            group_nodes.append((group, line_no))
            current_group_line = line_no
            index += 1
            continue
        if indent == 2 and node_text.startswith("[") and not case_match:
            errors.append(
                f"第 {line_no} 行：用例行格式错误（前置 `[测试类型]` 后须恰好一个空格，优先级须为大写 P0..P4）。"
            )
            index = _skip_indented_block(tree_lines, index, indent)
            continue
        if indent == 4 and not case_match:
            if node_text.startswith("["):
                errors.append(
                    f"第 {line_no} 行：用例行格式错误（前置 `[测试类型]` 后须恰好一个空格，优先级须为大写 P0..P4）。"
                )
                index = _skip_indented_block(tree_lines, index, indent)
                continue
            if UNPREFIXED_CASE_LINE_PATTERN.match(raw):
                errors.append(
                    f"第 {line_no} 行：用例行缺少前置 [测试类型] 标签，格式应为“模块 → 子模块（可空）→ [测试类型] 正向/反向-标题-P0..P4”，请按规范修正或重新生成。"
                )
                malformed_case_detected = True
                if current_module_line is not None:
                    malformed_occupied_modules.add(current_module_line)
                if current_group_line is not None:
                    malformed_occupied_groups.add(current_group_line)
                index = _skip_indented_block(tree_lines, index, indent)
                continue
            errors.append(
                f"第 {line_no} 行：任务树目录层级仅支持 0（模块）或 2（子模块）个空格，请按“模块 → 子模块（可空）→ 用例”结构修正或重新生成。"
            )
            malformed_case_detected = True
            if current_module_line is not None:
                malformed_occupied_modules.add(current_module_line)
            if current_group_line is not None:
                malformed_occupied_groups.add(current_group_line)
            index += 1
            continue
        if case_match is None:
            if UNPREFIXED_CASE_LINE_PATTERN.match(raw):
                errors.append(
                    f"第 {line_no} 行：用例行缺少前置 [测试类型] 标签，格式应为“模块 → 子模块（可空）→ [测试类型] 正向/反向-标题-P0..P4”，请按规范修正或重新生成。"
                )
                malformed_case_detected = True
                if current_module_line is not None:
                    malformed_occupied_modules.add(current_module_line)
                if current_group_line is not None:
                    malformed_occupied_groups.add(current_group_line)
                index = _skip_indented_block(tree_lines, index, indent)
                continue
            errors.append(
                f"第 {line_no} 行：任务树目录层级仅支持 0（模块）或 2（子模块）个空格，请按“模块 → 子模块（可空）→ 用例”结构修正或重新生成。"
            )
            malformed_case_detected = True
            if current_module_line is not None:
                malformed_occupied_modules.add(current_module_line)
            if current_group_line is not None:
                malformed_occupied_groups.add(current_group_line)
            index += 1
            continue
        if indent not in (2, 4):
            errors.append(f"第 {line_no} 行：用例缩进必须为 2 或 4 个空格。")
            index = _skip_indented_block(tree_lines, index, indent)
            continue

        case_type = case_match.group(2)
        polarity = case_match.group(3)
        case_title = case_match.group(4)
        priority = case_match.group(5)
        if not module:
            errors.append(f"第 {line_no} 行：用例之前缺少功能模块节点。")
        if indent == 2:
            group = ""
            current_group_line = None
        elif not group:
            errors.append(
                f"第 {line_no} 行：用例缩进为 4 个空格但之前缺少分组节点（无分组时应缩进 2 个空格）。"
            )
        case_group = group if indent == 4 else ""
        if indent == 2 and module:
            seen_ungrouped_in_module = True
        if case_title != case_title.strip():
            errors.append(f"第 {line_no} 行：用例标题不得包含首尾空白。")
        title_hit = CASE_ID_IN_TITLE_PATTERN.search(case_title)
        if title_hit:
            errors.append(
                f"第 {line_no} 行：用例标题不得包含用例 ID '{title_hit.group(0)}'，"
                "请移至下方引用行。"
            )

        case_indent = indent
        end = _skip_indented_block(tree_lines, index, case_indent)
        block = tree_lines[index + 1 : end]
        first_offset = 0
        while first_offset < len(block) and not block[first_offset].strip():
            first_offset += 1
        ref_match = (
            REF_LINE_PATTERN.match(block[first_offset])
            if first_offset < len(block)
            else None
        )
        case_id = ""
        refs: list[str] = []
        if ref_match is None:
            errors.append(
                f"第 {line_no} 行：用例标题下首个非空行必须是引用行“> [TC-ID] 追溯: TRACE-ID”。"
            )
        else:
            if _indent_of(block[first_offset]) != case_indent + 2:
                errors.append(
                    f"第 {line_no + first_offset + 1} 行：引用行缩进必须为 "
                    f"{case_indent + 2} 个空格。"
                )
            case_id = (ref_match.group(1) or "").strip()
            refs, ref_errors = parse_trace_id_list(ref_match.group(2))
            errors.extend(f"第 {line_no} 行：{message}" for message in ref_errors)
            if not case_id:
                if not allow_unassigned_ids:
                    errors.append(
                        f"第 {line_no} 行：引用行缺少用例 ID（如需先补号请使用 --assign-ids）。"
                    )
            elif case_id in ("TC-NEW", "NEW") and not allow_unassigned_ids:
                errors.append(
                    f"第 {line_no} 行：引用行存在占位用例 ID '{case_id}'，请先执行 --assign-ids。"
                )

        body_start = first_offset + 1 if ref_match is not None else first_offset
        fields = _parse_fields(
            block[body_start:],
            line_no + 1 + body_start,
            case_indent,
            errors,
            warnings,
        )
        for name in REQUIRED_FIELDS:
            if name not in fields:
                errors.append(f"第 {line_no} 行：用例缺少必填字段“{name}”。")
            elif not fields[name]:
                errors.append(f"第 {line_no} 行：字段“{name}”下缺少列表项。")
        for name in ("测试数据", "后置操作"):
            if name in fields and not fields[name]:
                errors.append(f"第 {line_no} 行：字段“{name}”下缺少列表项。")

        cases.append(
            {
                "id": case_id,
                "module": module,
                "type": case_type,
                "group": case_group,
                "polarity": polarity,
                "title": case_title.strip(),
                "design_method": "",
                "priority": priority,
                "pre_operations": fields.get("前置操作", []),
                "test_data": fields.get("测试数据", []),
                "steps": fields.get("测试步骤", []),
                "expected_results": fields.get("预期结果", []),
                "post_operations": fields.get("后置操作", []),
                "traceability_refs": refs,
            }
        )
        if current_module_line is not None:
            used_module_lines.add(current_module_line)
        if case_group and current_group_line is not None:
            used_group_lines.add(current_group_line)
        index = end
        continue

    for _name, node_line in module_nodes:
        if node_line not in used_module_lines and node_line not in malformed_occupied_modules:
            errors.append(f"第 {node_line} 行：功能模块“{_name}”下没有任何用例。")
    for group_name, node_line in group_nodes:
        if node_line not in used_group_lines and node_line not in malformed_occupied_groups:
            errors.append(f"第 {node_line} 行：分组“{group_name}”下没有任何用例。")

    if not declared_counts:
        message = "缺少“> 用例数量: 用例 N 条”声明。"
        (errors if strict_count else warnings).append(message)
    elif len(declared_counts) > 1:
        message = f"用例数量声明重复出现 {len(declared_counts)} 次。"
        (errors if strict_count else warnings).append(message)
    elif declared_counts[0] != len(cases) and not (malformed_case_detected and not cases):
        message = f"用例数量声明为 {declared_counts[0]} 条，实际解析到 {len(cases)} 条。"
        (errors if strict_count else warnings).append(message)
    if require_non_empty_cases and not cases and not malformed_case_detected:
        errors.append("文档未包含任何有效用例任务项（cases 必须为非空数组）。")

    entries = _parse_traceability_section(
        trace_lines, errors, require_covered_table=len(separators) == 1
    )
    if any(not case["design_method"] for case in cases):
        warnings.append(
            "Markdown 不包含设计方法，导出 IR 后需从 Excel 合并或手工补充 design_method。"
        )

    ir = {
        "schema_version": SCHEMA_VERSION,
        "meta": meta,
        "traceability": entries,
        "cases": cases,
    }
    return ir, errors, warnings


def parse_markdown_to_ir(
    md_path: str | Path,
    allow_unassigned_ids: bool = False,
    strict_count: bool = True,
    *,
    require_non_empty_cases: bool = False,
) -> tuple[dict[str, Any], list[str], list[str]]:
    path = Path(md_path)
    try:
        text = path.read_text(encoding="utf-8-sig")
    except (OSError, UnicodeDecodeError) as exc:
        return {}, [f"无法读取 Markdown 文件: {path}（{exc}）"], []
    return parse_markdown_text(
        text,
        allow_unassigned_ids,
        strict_count,
        require_non_empty_cases=require_non_empty_cases,
    )


# ---------------------------------------------------------------------------
# Excel parsing
# ---------------------------------------------------------------------------


def _cell_text(value: Any) -> str:
    return "" if value is None else str(value).strip()


def _require_openpyxl() -> Any:
    try:
        import openpyxl
    except ImportError:
        return None
    return openpyxl


def _sheet_headers(ws: Any, row: int, count: int) -> tuple[str, ...]:
    return tuple(_cell_text(ws.cell(row=row, column=column).value) for column in range(1, count + 1))


def format_excel_case_title(module: str, title: str) -> str:
    return f"[{module}] {title}"


def split_excel_case_title(raw_title: str) -> tuple[str, str]:
    match = EXCEL_TITLE_MODULE_PATTERN.match(raw_title)
    if not match:
        return "", raw_title
    module, title = (part.strip() for part in match.groups())
    if not module or not title:
        return "", raw_title
    return module, title


def _parse_info_sheet(workbook: Any, errors: list[str]) -> dict[str, Any]:
    if "生成说明" not in workbook.sheetnames:
        errors.append("工作簿缺少“生成说明”工作表。")
        return {}
    ws = workbook["生成说明"]
    data: dict[str, str] = {}
    for row in range(2, ws.max_row + 1):
        label = _cell_text(ws.cell(row=row, column=1).value)
        if not label:
            continue
        value_cell = ws.cell(row=row, column=2)
        if value_cell.data_type == "f":
            errors.append(f"生成说明第 {row} 行包含公式，必须为纯文本。")
            continue
        value = value_cell.value
        data[label] = "" if value is None else str(value)
    return {
        "requirement_name": data.get("需求名称", ""),
        "release_date": data.get("上线日期", ""),
        "coverage": data.get("覆盖范围", ""),
        "notes": data.get("补充说明", ""),
    }


def _parse_v2_case_sheet(
    ws: Any, errors: list[str], warnings: list[str]
) -> list[dict[str, Any]]:
    headers = _sheet_headers(ws, 2, len(V2_HEADERS))
    if headers != V2_HEADERS:
        errors.append(f"主工作表第 2 行表头必须为：{' | '.join(V2_HEADERS)}。")
        return []

    cases: list[dict[str, Any]] = []
    for row in range(3, ws.max_row + 1):
        cells = [
            ws.cell(row=row, column=column) for column in range(1, len(V2_HEADERS) + 1)
        ]
        values = [cell.value for cell in cells]
        if all(value is None or str(value).strip() == "" for value in values):
            continue
        for column, cell in enumerate(cells, start=1):
            if cell.data_type == "f":
                errors.append(f"主工作表第 {row} 行第 {column} 列包含公式，必须为纯文本。")
        trace_ids, trace_errors = (
            parse_trace_id_list(_cell_text(values[0])) if _cell_text(values[0]) else ([], [])
        )
        errors.extend(f"主工作表第 {row} 行：{message}" for message in trace_errors)
        raw_title = _cell_text(values[2])
        module, title = split_excel_case_title(raw_title) if raw_title else ("", "")
        if raw_title and not module:
            errors.append(
                f"主工作表第 {row} 行：用例标题必须为“[模块] 用例标题”格式。"
            )
            title = raw_title
        cases.append(
            {
                "id": _cell_text(values[1]),
                "module": module,
                "type": _cell_text(values[3]),
                "group": "",
                "polarity": "",
                "title": title,
                "design_method": _cell_text(values[4]),
                "priority": _cell_text(values[5]),
                "pre_operations": normalize_list_items(values[6]),
                "test_data": normalize_list_items(values[7]),
                "steps": normalize_list_items(values[8]),
                "expected_results": normalize_list_items(values[9]),
                "post_operations": normalize_list_items(values[10]),
                "traceability_refs": trace_ids,
            }
        )
    if any(not case["polarity"] for case in cases):
        warnings.append("Excel 不包含正向/反向信息，请在导出的 IR 中补充 polarity。")
    return cases


def _parse_traceability_sheet(
    ws: Any, status: str, errors: list[str]
) -> list[dict[str, Any]]:
    expected = COVERED_HEADERS_ID if status == "已覆盖" else PENDING_HEADERS
    headers = _sheet_headers(ws, 2, len(expected))
    if headers != expected:
        errors.append(f"“{ws.title}”第 2 行表头必须为：{' | '.join(expected)}。")
        return []
    entries: list[dict[str, Any]] = []
    for row in range(3, ws.max_row + 1):
        cells = [
            ws.cell(row=row, column=column) for column in range(1, len(expected) + 1)
        ]
        values = [cell.value for cell in cells]
        if all(value is None or str(value).strip() == "" for value in values):
            continue
        for column, cell in enumerate(cells, start=1):
            if cell.data_type == "f":
                errors.append(f"“{ws.title}”第 {row} 行第 {column} 列包含公式，必须为纯文本。")
        if status == "已覆盖":
            trace_ids, case_errors = (
                parse_trace_id_list(_cell_text(values[4])) if _cell_text(values[4]) else ([], [])
            )
            errors.extend(f"“{ws.title}”第 {row} 行：{message}" for message in case_errors)
            entries.append(
                {
                    "id": _cell_text(values[0]),
                    "source": _cell_text(values[1]),
                    "location": _cell_text(values[2]),
                    "rule": _cell_text(values[3]),
                    "status": "已覆盖",
                    "case_ids": trace_ids,
                }
            )
        else:
            entries.append(
                {
                    "id": _cell_text(values[0]),
                    "source": _cell_text(values[1]),
                    "location": _cell_text(values[2]),
                    "status": "待确认",
                    "issue": _cell_text(values[3]),
                    "assumption": _cell_text(values[4]),
                    "question": _cell_text(values[5]),
                }
            )
    return entries


def _duplicate_trace_id_errors(
    entries: list[Any], source_label: str
) -> list[str]:
    seen: set[str] = set()
    errors: list[str] = []
    for entry in entries:
        if not isinstance(entry, dict):
            continue
        trace_id = _text(entry.get("id"))
        if not trace_id:
            continue
        if trace_id in seen:
            errors.append(
                f"{source_label} 存在重复追溯 ID: '{trace_id}'。"
            )
        else:
            seen.add(trace_id)
    return errors


def parse_excel_to_ir(
    excel_path: str | Path,
    sheet_name: str = "测试用例",
) -> tuple[dict[str, Any], list[str], list[str]]:
    ir, errors, warnings, _sheetnames = _parse_excel_with_sheets(
        excel_path, sheet_name=sheet_name
    )
    return ir, errors, warnings


def _parse_excel_with_sheets(
    excel_path: str | Path,
    sheet_name: str = "测试用例",
) -> tuple[dict[str, Any], list[str], list[str], list[str]]:
    path = Path(excel_path)
    openpyxl = _require_openpyxl()
    if openpyxl is None:
        return {}, [
            f'解析 xlsx 需要 openpyxl，请先安装: pip install -r "{REQUIREMENTS_FILE}"'
        ], [], []
    try:
        workbook = openpyxl.load_workbook(path)
    except Exception as exc:  # corrupted zip, bad XML and permission errors alike
        return {}, [f"无法读取 Excel 文件: {path}（{exc}）"], [], []

    try:
        sheetnames = list(workbook.sheetnames)
        errors: list[str] = []
        warnings: list[str] = []
        if sheet_name not in sheetnames:
            return {}, [f"工作簿缺少主工作表“{sheet_name}”。"], [], sheetnames
        ws = workbook[sheet_name]
        headers = _sheet_headers(ws, 2, len(V2_HEADERS))

        meta = {
            "title": _cell_text(ws["A1"].value),
            "sheet_name": ws.title,
            **_parse_info_sheet(workbook, errors),
        }
        meta.setdefault("title", "")

        if headers == V2_HEADERS:
            cases = _parse_v2_case_sheet(ws, errors, warnings)
        else:
            return {}, [
                f"无法识别的工作表表头：{' | '.join(headers)}。"
            ], [], sheetnames

        entries: list[dict[str, Any]] = []
        if "需求追溯" in sheetnames:
            entries.extend(_parse_traceability_sheet(workbook["需求追溯"], "已覆盖", errors))
        else:
            errors.append("工作簿缺少“需求追溯”工作表。")
        if "待确认项" in sheetnames:
            entries.extend(_parse_traceability_sheet(workbook["待确认项"], "待确认", errors))

        ir = {
            "schema_version": SCHEMA_VERSION,
            "meta": normalize_meta(meta),
            "traceability": entries,
            "cases": cases,
        }
        return ir, errors, warnings, sheetnames
    finally:
        workbook.close()


# ---------------------------------------------------------------------------
# XMind parsing
# ---------------------------------------------------------------------------


def _bad_xmind_entry_path(name: str) -> bool:
    if not name or "\x00" in name:
        return True
    if name.startswith(("/", "\\")):
        return True
    normalized = name.replace("\\", "/")
    if ":" in normalized:
        return True
    return ".." in normalized.split("/")


def read_xmind_archive_safe(path: str | Path) -> tuple[dict[str, bytes], list[str]]:
    """Read a ``.xmind`` archive under security limits.

    This only enforces ZIP safety limits and malicious-path/encryption/duplicate
    rejection. It deliberately does *not* enforce the 3-file whitelist: files
    re-saved by a real XMind client may carry thumbnails or resource entries and
    must still be readable by ``export`` / ``inspect`` (REV-01). The strict
    whitelist lives in ``validate_xmind_cases``.
    """
    source = Path(path)
    errors: list[str] = []
    if not source.is_file():
        return {}, [f"文件不存在: {source}"]
    entries: dict[str, bytes] = {}
    try:
        archive = zipfile.ZipFile(source)
    except (ValueError, *XMIND_DECOMPRESS_ERRORS) as exc:
        return {}, [f"无法读取 XMind 文件: {source}（{exc}）"]
    with archive:
        infos = archive.infolist()
        if len(infos) > XMIND_MAX_ENTRIES:
            return {}, [
                f"超出安全大小或压缩比限制：条目数 {len(infos)} 超过 {XMIND_MAX_ENTRIES}。"
            ]
        names = [info.filename for info in infos]
        if len(names) != len(set(names)):
            return {}, ["归档中存在重复条目，拒绝解析。"]
        for info in infos:
            if info.flag_bits & 0x1:
                return {}, ["归档包含加密条目，拒绝解析。"]
            if _bad_xmind_entry_path(info.filename):
                return {}, [f"归档包含非法归档路径: {info.filename}"]
            if stat.S_ISLNK(info.external_attr >> 16):
                return {}, [f"归档包含非法归档路径: {info.filename}"]

        total = 0
        for info in infos:
            if info.is_dir():
                continue
            size = 0
            chunks: list[bytes] = []
            try:
                with archive.open(info) as handle:
                    while True:
                        chunk = handle.read(1024 * 1024)
                        if not chunk:
                            break
                        size += len(chunk)
                        total += len(chunk)
                        if size > XMIND_MAX_ENTRY_BYTES:
                            return {}, [
                                "超出安全大小或压缩比限制："
                                f"{info.filename} 解压后超过单条上限。"
                            ]
                        if total > XMIND_MAX_TOTAL_BYTES:
                            return {}, [
                                "超出安全大小或压缩比限制：归档解压总量超过上限。"
                            ]
                        chunks.append(chunk)
            except XMIND_DECOMPRESS_ERRORS as exc:
                return {}, [f"无法读取 XMind 文件: {source}（{exc}）"]
            if (
                info.compress_type != zipfile.ZIP_STORED
                and size > XMIND_RATIO_MIN_UNCOMPRESSED
                and info.compress_size > 0
                and size / info.compress_size > XMIND_MAX_COMPRESSION_RATIO
            ):
                return {}, [
                    "超出安全大小或压缩比限制："
                    f"{info.filename} 压缩比 {size / info.compress_size:.1f} 超过 "
                    f"{XMIND_MAX_COMPRESSION_RATIO}。"
                ]
            entries[info.filename] = b"".join(chunks)
    return entries, errors


def _expect_dict(value: Any, context: str, errors: list[str]) -> dict[str, Any] | None:
    if isinstance(value, dict):
        return value
    errors.append(f"{context}必须为对象。")
    return None


def _expect_list(value: Any, context: str, errors: list[str]) -> list[Any] | None:
    if isinstance(value, list):
        return value
    errors.append(f"{context}必须为数组。")
    return None


def _expect_str(value: Any, context: str, errors: list[str]) -> str | None:
    if isinstance(value, str):
        return value
    errors.append(f"{context}必须为字符串。")
    return None


def _topic_attached_children(
    topic: dict[str, Any], context: str, errors: list[str]
) -> list[dict[str, Any]]:
    children = topic.get("children")
    if children is None:
        return []
    children_dict = _expect_dict(children, f"{context}的 children ", errors)
    if children_dict is None:
        return []
    attached = children_dict.get("attached")
    if attached is None:
        return []
    attached_list = _expect_list(attached, f"{context}的 children.attached ", errors)
    if attached_list is None:
        return []
    valid: list[dict[str, Any]] = []
    for index, item in enumerate(attached_list, start=1):
        if isinstance(item, dict):
            valid.append(item)
        else:
            errors.append(f"{context}的 children.attached 第 {index} 项必须为对象。")
    return valid


def _trim_note_lines(lines: list[str]) -> str:
    start = 0
    end = len(lines)
    while start < end and not lines[start].strip():
        start += 1
    while end > start and not lines[end - 1].strip():
        end -= 1
    return "\n".join(lines[start:end])


def _split_xmind_notes_content(content: str) -> tuple[str, str, list[str]]:
    """Split root notes by section header; headers must occupy a whole line.

    Returns ``(coverage, notes, errors)``. A line such as ``【覆盖范围】正文``
    is rejected instead of being silently misread: the renderer always emits
    the header on its own line, so keeping content on the header line is
    ambiguous and would otherwise drop the payload.
    """
    coverage_lines: list[str] = []
    notes_lines: list[str] = []
    errors: list[str] = []
    current: list[str] | None = None
    normalized = content.replace("\r\n", "\n").replace("\r", "\n")
    for line in normalized.split("\n"):
        header = line.strip()
        if header == "【覆盖范围】":
            current = coverage_lines
            continue
        if header == "【补充说明】":
            current = notes_lines
            continue
        for section in ("【覆盖范围】", "【补充说明】"):
            if header.startswith(section):
                errors.append(
                    f"根主题 notes 的节头“{section}”必须独占一行，其后不得紧跟正文。"
                )
                break
        else:
            if current is not None:
                current.append(line)
    return _trim_note_lines(coverage_lines), _trim_note_lines(notes_lines), errors


def _parse_xmind_root_notes(
    root_topic: dict[str, Any], errors: list[str]
) -> tuple[str, str]:
    notes = root_topic.get("notes")
    if notes is None:
        return "", ""
    notes_dict = _expect_dict(notes, "根主题的 notes ", errors)
    if notes_dict is None:
        return "", ""
    plain = notes_dict.get("plain")
    if plain is None:
        return "", ""
    plain_dict = _expect_dict(plain, "根主题的 notes.plain ", errors)
    if plain_dict is None:
        return "", ""
    content = plain_dict.get("content")
    if content is None:
        return "", ""
    if not isinstance(content, str):
        errors.append("根主题的 notes.plain.content 必须为字符串。")
        return "", ""
    coverage, notes, note_errors = _split_xmind_notes_content(content)
    errors.extend(note_errors)
    return coverage, notes


def _parse_xmind_case_labels(
    labels: Any, context: str, errors: list[str]
) -> tuple[str, str, str, list[str]]:
    empty = ("", "", "", [])
    label_list = _expect_list(labels, f"{context}的 labels ", errors)
    if label_list is None:
        return empty
    if len(label_list) != 4:
        errors.append(
            f"{context}的 labels 长度必须为 4，实际为 {len(label_list)}。"
        )
        return empty
    if any(not isinstance(item, str) for item in label_list):
        errors.append(f"{context}的 labels 必须全部为字符串。")
        return empty

    case_type, priority = label_list[0], label_list[1]
    design_method = label_list[2]
    trace_label = label_list[3]
    if case_type not in ALLOWED_CASE_TYPES:
        errors.append(
            f"{context}的 labels 第 1 项必须为 {'、'.join(ALLOWED_CASE_TYPES)} 之一。"
        )
    if priority not in ALLOWED_PRIORITIES:
        errors.append(
            f"{context}的 labels 第 2 项必须为 {'、'.join(ALLOWED_PRIORITIES)} 之一。"
        )
    if design_method not in ALLOWED_DESIGN_METHODS:
        errors.append(
            f"{context}的 labels 第 3 项必须为 {'、'.join(ALLOWED_DESIGN_METHODS)} 之一。"
        )
    match = XMIND_TRACE_LABEL_PATTERN.match(trace_label)
    if not match:
        errors.append(f"{context}的 labels 末项必须为“追溯: ...”。")
        return case_type, priority, design_method, []
    refs, ref_errors = parse_trace_id_list(match.group(1))
    errors.extend(f"{context}：{error}" for error in ref_errors)
    return case_type, priority, design_method, refs


def _parse_xmind_case_fields(
    children: list[dict[str, Any]], context: str, errors: list[str]
) -> dict[str, list[str]]:
    fields: dict[str, list[str]] = {}
    order: list[str] = []
    for child in children:
        title = child.get("title")
        if not isinstance(title, str) or not title.strip():
            errors.append(f"{context}的字段节点标题必须为非空字符串。")
            continue
        label = title.strip()
        if label in UNSUPPORTED_FIELDS:
            errors.append(f"{context}包含不支持字段“{label}”。")
            continue
        if label not in FIELD_ORDER:
            errors.append(f"{context}包含未知字段“{label}”。")
            continue
        if label in fields:
            errors.append(f"{context}的字段“{label}”重复出现。")
            continue
        order.append(label)

        items: list[str] = []
        field_context = f"{context}的字段“{label}”"
        for index, item_topic in enumerate(
            _topic_attached_children(child, field_context, errors), start=1
        ):
            item_title = item_topic.get("title")
            if not isinstance(item_title, str) or not item_title.strip():
                errors.append(f"{field_context}第 {index} 项标题必须为非空字符串。")
                continue
            if _topic_attached_children(
                item_topic, f"{field_context}第 {index} 项", errors
            ):
                errors.append(f"{field_context}的列表项不得包含子节点。")
            items.append(item_title.strip())

        if not items:
            errors.append(f"{field_context}至少需要 1 条内容。")
            fields[label] = []
            continue
        if len(items) == 1:
            if re.match(r"^\d+\.\s", items[0]) or items[0].startswith("- "):
                errors.append(f"{field_context}仅 1 项时不得带编号前缀。")
        else:
            for index, raw in enumerate(items, start=1):
                prefix = f"{index}. "
                if not raw.startswith(prefix):
                    errors.append(
                        f"{field_context}第 {index} 项必须以“{prefix}”编号开头。"
                    )
                    continue
                body = raw[len(prefix):]
                if not body.strip():
                    errors.append(f"{field_context}第 {index} 项正文不能为空。")
                    continue
                items[index - 1] = body
        fields[label] = items

    expected_order = [name for name in FIELD_ORDER if name in fields]
    if order != expected_order:
        errors.append(
            f"{context}的字段顺序必须为 {' → '.join(FIELD_ORDER)}。"
        )
    for name in REQUIRED_FIELDS:
        if name not in fields:
            errors.append(f"{context}缺少必填字段“{name}”。")
    return fields


def _parse_xmind_case_topic(
    topic: dict[str, Any], context: str, errors: list[str]
) -> dict[str, Any] | None:
    title = topic.get("title")
    if not isinstance(title, str) or not title.strip():
        errors.append(f"{context}的用例标题必须为非空字符串。")
        return None
    match = XMIND_CASE_TITLE_PATTERN.match(title.strip())
    if not match:
        errors.append(
            f"{context}的用例标题必须为“[用例ID] 正向/反向-标题”格式，"
            f"实际为“{title.strip()}”。"
        )
        return None
    case_id, polarity, case_title = match.group(1).strip(), match.group(2), match.group(3)
    case_type, priority, design_method, refs = _parse_xmind_case_labels(
        topic.get("labels"), context, errors
    )
    fields = _parse_xmind_case_fields(
        _topic_attached_children(topic, context, errors), context, errors
    )
    return {
        "id": case_id,
        "type": case_type,
        "polarity": polarity,
        "title": case_title.strip(),
        "design_method": design_method,
        "priority": priority,
        "pre_operations": fields.get("前置操作", []),
        "test_data": fields.get("测试数据", []),
        "steps": fields.get("测试步骤", []),
        "expected_results": fields.get("预期结果", []),
        "post_operations": fields.get("后置操作", []),
        "traceability_refs": refs,
    }


def _topic_child_titles(topic: dict[str, Any]) -> list[str]:
    children = topic.get("children")
    if not isinstance(children, dict):
        return []
    attached = children.get("attached")
    if not isinstance(attached, list):
        return []
    return [
        item["title"].strip()
        for item in attached
        if isinstance(item, dict) and isinstance(item.get("title"), str)
    ]


def _looks_like_case_node(topic: dict[str, Any]) -> bool:
    return any(
        title in FIELD_ORDER or title in UNSUPPORTED_FIELDS
        for title in _topic_child_titles(topic)
    )


def _parse_count_label(
    labels: Any,
    pattern: re.Pattern[str],
    context: str,
    errors: list[str],
) -> int | None:
    label_list = _expect_list(labels, f"{context}的 labels ", errors)
    if label_list is None:
        return None
    matches = [
        match.group(1)
        for item in label_list
        if isinstance(item, str)
        for match in (pattern.match(item.strip()),)
        if match
    ]
    if len(matches) != 1:
        errors.append(f"{context}的 labels 必须恰好包含 1 条数量标签。")
        return None
    return int(matches[0])


def _parse_xmind_cases_sheet(
    sheet: dict[str, Any],
    errors: list[str],
    strict_count: bool = True,
) -> tuple[dict[str, Any], list[dict[str, Any]]]:
    sheet_title = str(sheet.get("title") or "").strip()
    root_topic = _expect_dict(sheet.get("rootTopic"), "主画布的 rootTopic ", errors)
    if root_topic is None:
        return normalize_meta({}), []

    if root_topic.get("structureClass") != XMIND_STRUCTURE_RIGHT:
        errors.append(
            f"主画布根主题的 structureClass 必须为 {XMIND_STRUCTURE_RIGHT}。"
        )

    root_title = root_topic.get("title")
    if not isinstance(root_title, str) or not root_title.strip():
        errors.append("主画布根主题的 title 不能为空。")
        root_title = ""
    else:
        root_title = root_title.strip()
    release_date = ""
    requirement_name = ""
    title_match = TITLE_PATTERN.match(root_title)
    if title_match:
        release_date = title_match.group(1).strip()
        requirement_name = title_match.group(2).strip()
    else:
        errors.append("主画布根主题标题必须为“测试用例 - {日期} - [{需求名称}]”格式。")

    coverage, notes = _parse_xmind_root_notes(root_topic, errors)
    meta = normalize_meta(
        {
            "title": root_title,
            "requirement_name": requirement_name,
            "release_date": release_date,
            "coverage": coverage,
            "notes": notes,
            "sheet_name": sheet_title,
        }
    )

    declared_count = _parse_count_label(
        root_topic.get("labels"), XMIND_COUNT_LABEL_PATTERN, "主画布根主题", errors
    )

    cases: list[dict[str, Any]] = []
    modules = _topic_attached_children(root_topic, "主画布根主题", errors)
    if not modules:
        errors.append("主画布至少需要 1 个模块节点。")
    for module_topic in modules:
        module_title = module_topic.get("title")
        if not isinstance(module_title, str) or not module_title.strip():
            errors.append("模块节点的 title 必须为非空字符串。")
            continue
        module = module_title.strip()
        if module_topic.get("labels"):
            errors.append(f"模块“{module}”不得携带 labels。")
        level2 = _topic_attached_children(module_topic, f"模块“{module}”", errors)
        if not level2:
            errors.append(f"模块“{module}”下至少需要 1 个用例或子模块。")
            continue

        kinds: list[str] = []
        for node in level2:
            labels = node.get("labels")
            if isinstance(labels, list) and labels:
                kinds.append("case")
            elif _looks_like_case_node(node):
                kinds.append("malformed")
            else:
                kinds.append("group")
        if "case" in kinds and "group" in kinds:
            last_group = max(index for index, kind in enumerate(kinds) if kind == "group")
            first_case = min(index for index, kind in enumerate(kinds) if kind == "case")
            if first_case < last_group:
                errors.append(
                    f"模块“{module}”下的无分组用例必须排在具名子模块之后。"
                )

        for node, kind in zip(level2, kinds):
            if kind == "case":
                case = _parse_xmind_case_topic(
                    node, f"模块“{module}”下的用例", errors
                )
                if case is not None:
                    case["module"] = module
                    case["group"] = ""
                    cases.append(case)
            elif kind == "malformed":
                errors.append(
                    f"模块“{module}”下的节点缺少 labels，"
                    "无法区分无分组用例与子模块。"
                )
            else:
                group_title = node.get("title")
                group = group_title.strip() if isinstance(group_title, str) else ""
                if not group:
                    errors.append(f"模块“{module}”下存在标题为空的子模块节点。")
                    continue
                labels = node.get("labels")
                if labels is not None:
                    errors.append(f"子模块“{group}”不得携带 labels。")
                group_children = _topic_attached_children(
                    node, f"子模块“{group}”", errors
                )
                if not group_children:
                    errors.append(f"子模块“{group}”下至少需要 1 个用例。")
                    continue
                for case_topic in group_children:
                    case_labels = case_topic.get("labels")
                    if not (isinstance(case_labels, list) and case_labels):
                        errors.append(
                            f"子模块“{group}”下只能包含用例节点，禁止嵌套分组。"
                        )
                        continue
                    case = _parse_xmind_case_topic(
                        case_topic, f"子模块“{group}”下的用例", errors
                    )
                    if case is not None:
                        case["module"] = module
                        case["group"] = group
                        cases.append(case)

    if strict_count and declared_count is not None and declared_count != len(cases):
        errors.append(
            f"主画布根主题的用例数量标签为 {declared_count}，"
            f"与实际用例条数 {len(cases)} 不一致。"
        )
    return meta, cases


def _parse_xmind_traceability_sheet(
    sheet: dict[str, Any], status: str, errors: list[str]
) -> list[dict[str, Any]]:
    entries: list[dict[str, Any]] = []
    expected_title = "需求追溯表" if status == "已覆盖" else "待确认项清单"
    count_pattern = (
        XMIND_COVERED_COUNT_PATTERN
        if status == "已覆盖"
        else XMIND_PENDING_COUNT_PATTERN
    )
    prefixes = (
        XMIND_COVERED_FIELD_PREFIXES
        if status == "已覆盖"
        else XMIND_PENDING_FIELD_PREFIXES
    )
    keys = (
        ("source", "location", "rule", "case_ids")
        if status == "已覆盖"
        else ("source", "location", "issue", "assumption", "question")
    )
    sheet_title = str(sheet.get("title") or "").strip()
    root_topic = _expect_dict(
        sheet.get("rootTopic"), f"“{sheet_title}”画布的 rootTopic ", errors
    )
    if root_topic is None:
        return entries

    if root_topic.get("structureClass") != XMIND_STRUCTURE_RIGHT:
        errors.append(
            f"“{sheet_title}”画布根主题的 structureClass 必须为 {XMIND_STRUCTURE_RIGHT}。"
        )
    root_title = root_topic.get("title")
    if not isinstance(root_title, str) or root_title.strip() != expected_title:
        errors.append(f"“{sheet_title}”画布根主题标题必须为“{expected_title}”。")

    declared_count = _parse_count_label(
        root_topic.get("labels"), count_pattern, f"“{sheet_title}”画布根主题", errors
    )

    entry_topics = _topic_attached_children(
        root_topic, f"“{sheet_title}”画布根主题", errors
    )
    if not entry_topics:
        errors.append(f"“{sheet_title}”画布至少需要 1 条记录。")
    for entry_topic in entry_topics:
        trace_id = entry_topic.get("title")
        if not isinstance(trace_id, str) or not trace_id.strip():
            errors.append(f"“{sheet_title}”画布中的追溯条目 ID 必须为非空字符串。")
            continue
        trace_id = trace_id.strip()
        labels = entry_topic.get("labels")
        if not (isinstance(labels, list) and labels == [status]):
            errors.append(f"追溯条目“{trace_id}”的 labels 必须为 [\"{status}\"]。")

        children = _topic_attached_children(
            entry_topic, f"追溯条目“{trace_id}”", errors
        )
        if len(children) != len(prefixes):
            errors.append(
                f"追溯条目“{trace_id}”必须恰好包含 {len(prefixes)} 个子节点，"
                f"实际为 {len(children)} 个。"
            )
        entry: dict[str, Any] = {"id": trace_id}
        for index, (prefix, key) in enumerate(zip(prefixes, keys)):
            if index >= len(children):
                entry[key] = [] if key == "case_ids" else ""
                continue
            child = children[index]
            child_title = child.get("title")
            text = child_title.strip() if isinstance(child_title, str) else ""
            if not text.startswith(prefix):
                errors.append(f"追溯条目“{trace_id}”的第 {index + 1} 个子节点必须以“{prefix}”开头。")
                entry[key] = [] if key == "case_ids" else ""
                continue
            value = text[len(prefix):].strip()
            if not value:
                errors.append(f"追溯条目“{trace_id}”的“{prefix.strip()}”不能为空。")
            if key == "case_ids":
                if not value:
                    entry[key] = []
                    continue
                case_ids, case_id_errors = parse_trace_id_list(value)
                errors.extend(
                    f"追溯条目“{trace_id}”的“{prefix.strip()}”：{message}"
                    for message in case_id_errors
                )
                entry[key] = case_ids
            else:
                entry[key] = value
        entry["status"] = status
        entries.append(entry)

    if declared_count is not None and declared_count != len(entry_topics):
        errors.append(
            f"“{sheet_title}”画布根主题的数量标签为 {declared_count}，"
            f"与实际记录条数 {len(entry_topics)} 不一致。"
        )
    return entries


def _parse_xmind_from_content(
    content_sheets: list[Any],
    sheet_name: str = "测试用例",
    strict_count: bool = True,
) -> tuple[dict[str, Any], list[str], list[str], list[str]]:
    """Parse decoded ``content.json`` sheets into IR without re-reading the ZIP."""
    errors: list[str] = []
    warnings: list[str] = []
    sheet_titles: list[str] = []
    if not isinstance(content_sheets, list):
        return {}, ["content.json 根节点必须为数组。"], [], []

    sheets: list[dict[str, Any]] = []
    for index, sheet in enumerate(content_sheets, start=1):
        if not isinstance(sheet, dict):
            errors.append(f"content.json 第 {index} 个画布必须为对象。")
            continue
        sheets.append(sheet)
        title = sheet.get("title")
        if isinstance(title, str) and title.strip():
            sheet_titles.append(title.strip())

    main_sheet = next(
        (sheet for sheet in sheets if _text(sheet.get("title")) == sheet_name), None
    )
    if main_sheet is None:
        errors.append(f"缺少名为“{sheet_name}”的主画布。")
        meta = normalize_meta({})
        cases: list[dict[str, Any]] = []
    else:
        meta, cases = _parse_xmind_cases_sheet(
            main_sheet, errors, strict_count=strict_count
        )

    traceability: list[dict[str, Any]] = []
    covered_sheet = next(
        (sheet for sheet in sheets if _text(sheet.get("title")) == "需求追溯"), None
    )
    if covered_sheet is None:
        errors.append("缺少“需求追溯”画布。")
    else:
        traceability.extend(
            _parse_xmind_traceability_sheet(covered_sheet, "已覆盖", errors)
        )
    pending_sheet = next(
        (sheet for sheet in sheets if _text(sheet.get("title")) == "待确认项"), None
    )
    if pending_sheet is not None:
        traceability.extend(
            _parse_xmind_traceability_sheet(pending_sheet, "待确认", errors)
        )

    ir = {
        "schema_version": SCHEMA_VERSION,
        "meta": meta,
        "traceability": traceability,
        "cases": cases,
    }
    if main_sheet is None:
        return {}, errors, warnings, sheet_titles
    return ir, errors, warnings, sheet_titles


def _parse_xmind_with_sheets(
    xmind_path: str | Path,
    sheet_name: str = "测试用例",
    strict_count: bool = True,
) -> tuple[dict[str, Any], list[str], list[str], list[str]]:
    entries, errors = read_xmind_archive_safe(xmind_path)
    if errors:
        return {}, errors, [], []
    raw = entries.get("content.json")
    if raw is None:
        return {}, ["归档缺少 content.json。"], [], []
    try:
        content_sheets = json.loads(raw.decode("utf-8"))
    except (UnicodeDecodeError, json.JSONDecodeError) as exc:
        return {}, [f"content.json 无法解析（{exc}）。"], [], []
    except RecursionError:
        return {}, ["content.json 嵌套层级过深，无法解析。"], [], []
    return _parse_xmind_from_content(
        content_sheets, sheet_name=sheet_name, strict_count=strict_count
    )


def parse_xmind_to_ir(
    xmind_path: str | Path,
    sheet_name: str = "测试用例",
    strict_count: bool = True,
) -> tuple[dict[str, Any], list[str], list[str]]:
    """Parse one ``.xmind`` archive back into the merged IR."""
    ir, errors, warnings, _sheet_titles = _parse_xmind_with_sheets(
        xmind_path, sheet_name=sheet_name, strict_count=strict_count
    )
    return ir, errors, warnings


# ---------------------------------------------------------------------------
# Merging artifacts
# ---------------------------------------------------------------------------


CASE_LIST_FIELDS = (
    "pre_operations",
    "test_data",
    "steps",
    "expected_results",
    "post_operations",
)
META_CONFLICT_FIELDS = (
    ("requirement_name", "需求名称"),
    ("release_date", "上线日期"),
)
META_NOTE_CONFLICT_FIELDS = (
    ("coverage", "覆盖范围"),
    ("notes", "补充说明"),
)


def _case_index(ir: dict[str, Any]) -> dict[str, dict[str, Any]]:
    return {
        case["id"]: case
        for case in ir.get("cases") or []
        if isinstance(case, dict) and case.get("id")
    }


def _supplement_cases(
    base_case: dict[str, Any], supplements: list[tuple[str, dict[str, Any]]]
) -> list[dict[str, Any]]:
    """Return the same case (by ID) from each supplement, primary order kept."""
    case_id = base_case.get("id")
    if not case_id:
        return []
    found: list[dict[str, Any]] = []
    for _name, ir in supplements:
        counterpart = _case_index(ir).get(case_id)
        if counterpart is not None:
            found.append(counterpart)
    return found


def _fill_case_field(
    target: dict[str, Any], field: str, counterparts: list[dict[str, Any]]
) -> None:
    """Fill one empty case field from the first non-empty supplement value."""
    if target.get(field):
        return
    for counterpart in counterparts:
        value = counterpart.get(field)
        if value:
            target[field] = list(value) if isinstance(value, list) else value
            return


def _fill_meta_field(
    base_meta: dict[str, Any], field: str, sources: list[dict[str, Any]]
) -> None:
    """Fill one empty meta field from the first non-empty supplement value."""
    if base_meta.get(field):
        return
    for ir in sources:
        value = (ir.get("meta") or {}).get(field)
        if value:
            base_meta[field] = value
            return


def _supplement_sheet_name(supplements: list[tuple[str, dict[str, Any]]]) -> str | None:
    for _name, ir in supplements:
        candidate = _text((ir.get("meta") or {}).get("sheet_name"))
        if candidate and candidate != DEFAULT_SHEET_NAME:
            return candidate
    return None


def _resolve_sheet_name(
    base: dict[str, Any],
    supplements: list[tuple[str, dict[str, Any]]],
    explicit: str | None,
) -> None:
    """Apply the C3 precedence: explicit > primary non-default > supplement > default."""
    meta = base["meta"]
    if explicit and explicit != DEFAULT_SHEET_NAME:
        meta["sheet_name"] = explicit
        return
    base_name = _text(meta.get("sheet_name")) or DEFAULT_SHEET_NAME
    if base_name != DEFAULT_SHEET_NAME:
        meta["sheet_name"] = base_name
        return
    meta["sheet_name"] = _supplement_sheet_name(supplements) or DEFAULT_SHEET_NAME


def _metadata_conflict_errors(sources: list[tuple[str, dict[str, Any]]]) -> list[str]:
    """List every source's concrete value for metadata that cannot be merged."""
    fields = list(META_CONFLICT_FIELDS)
    # Markdown carries neither coverage nor notes, so those fields only conflict
    # when no Markdown source is present.
    if all(name != "Markdown" for name, _ir in sources):
        fields.extend(META_NOTE_CONFLICT_FIELDS)
    errors: list[str] = []
    for field, label in fields:
        values = [(name, ir["meta"].get(field)) for name, ir in sources]
        # An empty value is a missing value, not a conflicting one; it is handled
        # by the backfill whitelist below.
        non_empty = {value for _name, value in values if value}
        if len(non_empty) <= 1:
            continue
        errors.append(
            f"{label}不一致："
            + "，".join(
                f"{name}={_short(value)}" for name, value in values
            )
            + "。"
        )
    return errors


def _metadata_update_warnings(
    base_name: str,
    base: dict[str, Any],
    supplements: list[tuple[str, dict[str, Any]]],
) -> list[str]:
    """Report ``old -> new`` for every metadata value the primary source wins."""
    warnings: list[str] = []
    base_meta = base["meta"]
    fields = list(META_CONFLICT_FIELDS)
    # Coverage/notes are only authoritative when the primary is not Markdown,
    # which never carries them.
    if base_name != "Markdown" and all(
        name != "Markdown" for name, _ir in supplements
    ):
        fields.extend(META_NOTE_CONFLICT_FIELDS)
    for field, label in fields:
        new_value = base_meta.get(field)
        for name, ir in supplements:
            old_value = (ir.get("meta") or {}).get(field)
            if old_value == new_value or not old_value or not new_value:
                continue
            warnings.append(
                f"{label}以主源为准：旧值“{_short(old_value)}”（{name}）"
                f" -> 新值“{_short(new_value)}”（{base_name}，主源）。"
            )
    return warnings


def _backfill_from_supplements(
    base: dict[str, Any],
    primary: str,
    supplements: list[tuple[str, dict[str, Any]]],
) -> None:
    """Backfill only the fields each primary source is allowed to receive.

    A supplement never overwrites a value the primary already has, so a field
    the primary explicitly deleted stays deleted.
    """
    meta = base["meta"]
    if primary == "markdown":
        for case in base["cases"]:
            counterparts = _supplement_cases(case, supplements)
            _fill_case_field(case, "design_method", counterparts)
        for field, _label in META_NOTE_CONFLICT_FIELDS:
            _fill_meta_field(meta, field, [ir for _name, ir in supplements])
        return

    if primary == "xmind":
        for case in base["cases"]:
            counterparts = _supplement_cases(case, supplements)
            _fill_case_field(case, "design_method", counterparts)
        excel_sources = [ir for name, ir in supplements if name == "Excel"]
        for field in ("title", "requirement_name", "release_date", "coverage", "notes"):
            _fill_meta_field(meta, field, excel_sources)
        return

    # primary == "excel"
    for case in base["cases"]:
        counterparts = _supplement_cases(case, supplements)
        for field in ("group", "polarity", *CASE_LIST_FIELDS):
            _fill_case_field(case, field, counterparts)
    for field in ("title", "requirement_name", "release_date"):
        _fill_meta_field(meta, field, [ir for _name, ir in supplements])


def merge_artifacts_to_ir(
    md_path: str | Path | None = None,
    excel_path: str | Path | None = None,
    primary: str = "markdown",
    sheet_name: str = "测试用例",
    allow_unassigned_ids: bool = False,
    strict_count: bool = True,
    require_consistency: bool = False,
    xmind_path: str | Path | None = None,
    allow_metadata_update: bool = False,
) -> tuple[dict[str, Any], list[str], list[str]]:
    errors: list[str] = []
    warnings: list[str] = []

    if not md_path and not excel_path and not xmind_path:
        return {}, ["必须提供 Markdown、Excel 或 XMind 至少一个输入文件。"], []
    if primary not in ("markdown", "excel", "xmind"):
        return {}, ["primary 只能为 markdown、excel 或 xmind。"], []

    md_ir: dict[str, Any] | None = None
    excel_ir: dict[str, Any] | None = None
    xmind_ir: dict[str, Any] | None = None
    if md_path:
        md_ir, md_errors, md_warnings = parse_markdown_to_ir(
            md_path,
            allow_unassigned_ids=allow_unassigned_ids,
            strict_count=strict_count,
        )
        errors.extend(md_errors)
        warnings.extend(md_warnings)
    if excel_path:
        excel_ir, excel_errors, excel_warnings = parse_excel_to_ir(
            excel_path,
            sheet_name=sheet_name or DEFAULT_SHEET_NAME,
        )
        errors.extend(excel_errors)
        warnings.extend(excel_warnings)
    if xmind_path:
        xmind_ir, xmind_errors, xmind_warnings, _ = _parse_xmind_with_sheets(
            xmind_path,
            sheet_name=sheet_name or DEFAULT_SHEET_NAME,
            strict_count=strict_count,
        )
        errors.extend(xmind_errors)
        warnings.extend(xmind_warnings)

    if not errors and md_ir is not None and not md_ir:
        errors.append(f"Markdown 解析失败: {md_path}")
    if not errors and excel_ir is not None and not excel_ir:
        errors.append(f"Excel 解析失败: {excel_path}")
    if not errors and xmind_ir is not None and not xmind_ir:
        errors.append(f"XMind 解析失败: {xmind_path}")
    if errors:
        return {}, errors, warnings

    if md_ir is not None:
        errors.extend(_duplicate_trace_id_errors(md_ir["traceability"], "Markdown"))
    if excel_ir is not None:
        errors.extend(_duplicate_trace_id_errors(excel_ir["traceability"], "Excel"))
    if xmind_ir is not None:
        errors.extend(_duplicate_trace_id_errors(xmind_ir["traceability"], "XMind"))
    if errors:
        return {}, errors, warnings

    sources = [("Markdown", md_ir), ("Excel", excel_ir), ("XMind", xmind_ir)]
    sources = [(name, ir) for name, ir in sources if ir is not None]
    by_name = {"markdown": md_ir, "excel": excel_ir, "xmind": xmind_ir}
    base = by_name.get(primary) or md_ir or xmind_ir or excel_ir
    if base is None:
        return {}, ["无法确定合并输入源。"], warnings
    base_name = next(name for name, ir in sources if ir is base)
    effective_primary = base_name.lower()
    supplements = [(name, ir) for name, ir in sources if ir is not base]

    if require_consistency:
        for index, (left_name, left) in enumerate(sources):
            for right_name, right in sources[index + 1:]:
                errors.extend(describe_ir_differences(
                    left, right, left_name, right_name,
                    include_tree_fields="Excel" not in (left_name, right_name),
                    include_design_method="Markdown" not in (left_name, right_name),
                ))
                # Markdown carries neither root note field, so a missing value
                # there is expected rather than a drift.
                if "Markdown" not in (left_name, right_name):
                    errors.extend(describe_meta_notes_differences(
                        left, right, left_name, right_name
                    ))
        if errors:
            return {}, errors, warnings
    elif not allow_metadata_update:
        errors.extend(_metadata_conflict_errors(sources))
        if errors:
            errors.append(
                "多源元数据不一致，已拒绝合并。请先统一各源，或在同步流程中"
                "显式传入 --update-meta 允许以主源覆盖。"
            )
            return {}, errors, warnings
    else:
        warnings.extend(_metadata_update_warnings(base_name, base, supplements))

    _backfill_from_supplements(base, effective_primary, supplements)
    _resolve_sheet_name(
        base,
        supplements,
        sheet_name if sheet_name and sheet_name != DEFAULT_SHEET_NAME else None,
    )

    # 单源解析时的通用提示在合并后可能已不成立，按合并结果重算。
    stale = (
        "Markdown 不包含设计方法，导出 IR 后需从 Excel 合并或手工补充 design_method。",
        "Excel 不包含正向/反向信息，请在导出的 IR 中补充 polarity。",
    )
    warnings[:] = [warning for warning in warnings if warning not in stale]
    missing_design = [
        case["id"] or "无 ID 用例" for case in base["cases"] if not case["design_method"]
    ]
    if missing_design:
        warnings.append(
            "以下用例缺少 design_method，需补充后才能生成 Excel/XMind: "
            + "、".join(missing_design)
        )
    if effective_primary == "excel":
        missing_polarity = [
            case["id"] or "无 ID 用例" for case in base["cases"] if not case["polarity"]
        ]
        if missing_polarity:
            warnings.append(
                "以下用例缺少 polarity（Excel 不承载该字段），需补充后才能渲染 Markdown: "
                + "、".join(missing_polarity)
            )

    return base, errors, warnings


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------


def _write_ir(path: Path, ir: dict[str, Any], force: bool) -> None:
    if path.exists() and not force:
        raise SystemExit(f"输出文件已存在: {path}。确认覆盖后请追加 --force。")
    path.parent.mkdir(parents=True, exist_ok=True)
    write_text_atomic(path, json.dumps(ir, ensure_ascii=False, indent=2) + "\n")


def _format_id_list(case_ids: list[str]) -> str:
    if len(case_ids) <= 30:
        return "、".join(case_ids) if case_ids else "（无）"
    head = "、".join(case_ids[:5])
    tail = "、".join(case_ids[-5:])
    return f"{head} … {tail}（共 {len(case_ids)} 条）"


def _pending_summary_line(entry: dict[str, Any]) -> str:
    return (
        f"待确认 {entry.get('id', '')}"
        f"（{entry.get('source', '')}｜{entry.get('location', '')}）："
        f"未明确={entry.get('issue', '')}｜"
        f"假设={entry.get('assumption', '')}｜"
        f"问题={entry.get('question', '')}"
    )


def _case_detail_lines(
    case: dict[str, Any],
    case_id: str,
    design_method: str,
    design_method_hint: str,
    group_hint: str = "（无）",
    polarity_hint: str = "（空）",
) -> list[str]:
    lines = [f"--- {case_id} ---"]
    lines.append(f"标题：{case.get('title', '')}")
    lines.append(
        f"模块：{_text(case.get('module')) or '（空）'}；"
        f"分组：{_text(case.get('group')) or group_hint or '（无）'}；"
        f"极性：{_text(case.get('polarity')) or polarity_hint or '（空）'}"
    )
    lines.append(
        f"类型：{case.get('type', '')}；设计方法：{design_method or design_method_hint}"
    )
    lines.append(f"优先级：{case.get('priority', '')}")
    raw_refs = case.get("traceability_refs")
    refs = (
        [str(ref) for ref in raw_refs if ref is not None]
        if isinstance(raw_refs, (list, tuple))
        else []
    )
    lines.append("追溯引用：" + ("、".join(refs) or "（无）"))
    for label, key in (
        ("前置操作", "pre_operations"),
        ("测试数据", "test_data"),
        ("测试步骤", "steps"),
        ("预期结果", "expected_results"),
        ("后置操作", "post_operations"),
    ):
        items = case.get(key) or []
        lines.append(f"{label}：" + ("；".join(items) if items else "（空）"))
    return lines


def _trace_detail_lines(entry: dict[str, Any], trace_id: str) -> list[str]:
    lines = [f"--- {trace_id} ---"]
    lines.append(f"状态：{entry.get('status', '')}")
    lines.append(f"来源：{entry.get('source', '')}")
    lines.append(f"定位：{entry.get('location', '')}")
    if entry.get("status") == "待确认":
        lines.append(f"未明确项：{entry.get('issue', '')}")
        lines.append(f"当前测试假设：{entry.get('assumption', '')}")
        lines.append(f"确认问题：{entry.get('question', '')}")
    else:
        lines.append(f"规则：{entry.get('rule', '')}")
        raw_case_ids = entry.get("case_ids")
        case_ids = (
            [_text(item) for item in raw_case_ids if _text(item)]
            if isinstance(raw_case_ids, (list, tuple))
            else []
        )
        lines.append("关联用例：" + ("、".join(case_ids) if case_ids else "（无）"))
    return lines


def _catalog_case_lines(
    cases: list[dict[str, Any]],
    sort_tree: bool = False,
) -> list[str]:
    ordered = canonical_tree_order(cases) if sort_tree else cases
    lines = ["=== 用例目录 ==="]
    for case in ordered:
        cells = [
            _text(case.get("id")),
            _text(case.get("module")),
            _text(case.get("type")),
            _text(case.get("priority")),
            _text(case.get("title")),
        ]
        lines.append(" | ".join(cells))
    return lines


def _derived_case_ids(
    cases: list[dict[str, Any]], sort_tree: bool = True
) -> dict[str, list[str]]:
    derived: dict[str, list[str]] = {}
    ordered = canonical_tree_order(cases) if sort_tree else cases
    for case in ordered:
        case_id = _text(case.get("id"))
        refs = case.get("traceability_refs")
        if not case_id or not isinstance(refs, (list, tuple)):
            continue
        for ref in refs:
            trace_id = _text(ref)
            if not trace_id:
                continue
            bucket = derived.setdefault(trace_id, [])
            if case_id not in bucket:
                bucket.append(case_id)
    return derived


def _catalog_trace_lines(
    entries: list[dict[str, Any]],
    cases: list[dict[str, Any]],
    derive_case_ids: bool = False,
    sort_tree: bool = True,
) -> list[str]:
    derived = _derived_case_ids(cases, sort_tree) if derive_case_ids else {}
    lines = ["=== 追溯目录 ==="]
    for entry in entries:
        trace_id = _text(entry.get("id"))
        status = _text(entry.get("status"))
        if status == "待确认":
            lines.append(f"{trace_id} | 待确认 | （无）")
            continue
        raw_case_ids = entry.get("case_ids")
        case_ids = (
            [_text(item) for item in raw_case_ids if _text(item)]
            if isinstance(raw_case_ids, (list, tuple))
            else []
        )
        if not case_ids:
            case_ids = derived.get(trace_id, [])
        lines.append(f"{trace_id} | {status} | {'、'.join(case_ids) or '（无）'}")
    return lines


def _inspect_summary(
    ir: dict[str, Any],
    source: str,
    ids: list[str],
    trace_ids: list[str] | None = None,
    list_catalog: bool = False,
) -> list[str]:
    meta = ir.get("meta") or {}
    cases = [case for case in ir.get("cases") or [] if isinstance(case, dict)]
    entries = [entry for entry in ir.get("traceability") or [] if isinstance(entry, dict)]
    covered = [entry for entry in entries if _text(entry.get("status")) == "已覆盖"]
    draft = [entry for entry in entries if _text(entry.get("status")) == "待覆盖"]
    pending = [entry for entry in entries if _text(entry.get("status")) == "待确认"]

    lines = [f"=== {source} ==="]
    lines.append(f"需求名称：{meta.get('requirement_name') or '（空）'}")
    lines.append(f"上线日期：{meta.get('release_date') or '（空）'}")
    if source == "Markdown" and not meta.get("coverage"):
        lines.append("覆盖范围：Markdown 不含覆盖范围字段（以 Excel 生成说明为准）")
    else:
        lines.append(f"覆盖范围：{meta.get('coverage') or '（空）'}")
    if source == "Markdown" and not meta.get("notes"):
        lines.append("补充说明：Markdown 不含补充说明字段（以 Excel 生成说明为准）")
    else:
        lines.append(f"补充说明：{meta.get('notes') or '（空）'}")
    lines.append(f"用例总数：{len(cases)}")
    lines.append(f"用例 ID：{_format_id_list([case.get('id', '') for case in cases])}")

    modules = Counter(case.get("module", "") for case in cases)
    types = Counter(case.get("type", "") for case in cases)
    lines.append(
        "按模块："
        + (
            "、".join(f"{name or '（未标注）'}({count})" for name, count in modules.items())
            or "（无）"
        )
    )
    lines.append(
        "按类型："
        + ("、".join(f"{name or '（未标注）'}({count})" for name, count in types.items()) or "（无）")
    )
    if draft:
        lines.append(
            f"已覆盖追溯：{len(covered)} 条；待覆盖（起草态）：{len(draft)} 条；"
            f"待确认：{len(pending)} 条"
        )
    else:
        lines.append(f"已覆盖追溯：{len(covered)} 条；待确认：{len(pending)} 条")
    if pending:
        for entry in pending:
            lines.append(_pending_summary_line(entry))
    if list_catalog:
        lines.append("")
        lines.extend(
            _catalog_case_lines(cases, sort_tree=source == "Baseline IR")
        )
        lines.extend(
            _catalog_trace_lines(
                entries,
                cases,
                derive_case_ids=source == "Baseline IR",
                sort_tree=source == "Baseline IR",
            )
        )

    hint = (
        "Markdown 不含设计方法（以 Excel 为准）"
        if source == "Markdown"
        else "（空）"
    )
    if ids:
        by_id = {case.get("id", ""): case for case in cases}
        for wanted in ids:
            case = by_id.get(wanted)
            if case is None:
                lines.append(f"未找到用例: {wanted}")
                continue
            lines.extend(
                _case_detail_lines(
                    case,
                    wanted,
                    case.get("design_method") or "",
                    hint,
                    group_hint=(
                        "Excel 不含分组（以 Markdown/IR 为准）"
                        if source == "Excel"
                        else "（无）"
                    ),
                    polarity_hint=(
                        "Excel 不含极性（以 Markdown/IR 为准）"
                        if source == "Excel"
                        else "（空）"
                    ),
                )
            )

    if trace_ids:
        entries_by_id = {_text(entry.get("id")): entry for entry in entries}
        for wanted in trace_ids:
            entry = entries_by_id.get(wanted)
            if entry is None:
                lines.append(f"未找到追溯条目: {wanted}")
                continue
            lines.extend(_trace_detail_lines(entry, wanted))
    return lines


def _merged_sources(
    artifacts: list[tuple[str, dict[str, Any]]],
    sheetnames: list[str] | None,
    ids: list[str],
    trace_ids: list[str] | None,
    list_catalog: bool = False,
    xmind_sheetnames: list[str] | None = None,
) -> list[str]:
    """Merge sources by priority: Markdown > Excel > XMind > Baseline IR."""
    priority = {"Markdown": 0, "Excel": 1, "XMind": 2, "Baseline IR": 3}
    sources = sorted(artifacts, key=lambda item: priority.get(item[0], 99))
    lines = ["=== 合并摘要（" + " + ".join(name for name, _ in sources) + "） ==="]
    if sheetnames:
        lines.append("工作表：" + "、".join(sheetnames))
    if xmind_sheetnames:
        lines.append("画布：" + "、".join(xmind_sheetnames))

    def first_meta(key: str) -> str:
        for _name, ir in sources:
            value = (ir.get("meta") or {}).get(key)
            if value:
                return str(value)
        return ""

    lines.append(f"需求名称：{first_meta('requirement_name') or '（空）'}")
    lines.append(f"上线日期：{first_meta('release_date') or '（空）'}")
    lines.append(f"覆盖范围：{first_meta('coverage') or '（空）'}")
    lines.append(f"补充说明：{first_meta('notes') or '（空）'}")

    case_sources = [
        (name, ir)
        for name, ir in sources
        if any(isinstance(case, dict) for case in ir.get("cases") or [])
    ]
    primary_name, primary_ir = case_sources[0] if case_sources else ("", {})
    cases = [case for case in primary_ir.get("cases") or [] if isinstance(case, dict)]
    lines.append(f"用例总数：{len(cases)}")
    lines.append(f"用例 ID：{_format_id_list([case.get('id', '') for case in cases])}")

    modules = Counter(case.get("module", "") for case in cases)
    lines.append(
        "按模块："
        + (
            "、".join(
                f"{name or '（未标注）'}({count})" for name, count in modules.items()
            )
            or "（无）"
        )
    )
    types = Counter(case.get("type", "") for case in cases)
    lines.append(
        "按类型："
        + ("、".join(f"{name or '（未标注）'}({count})" for name, count in types.items()) or "（无）")
    )

    entry_source: tuple[str, list[dict[str, Any]]] | None = None
    for name, ir in sources:
        entries = [
            entry
            for entry in ir.get("traceability") or []
            if isinstance(entry, dict)
        ]
        if entries:
            entry_source = (name, entries)
            break
    if entry_source is None:
        entry_source = (primary_name, [])
    entries = entry_source[1]
    covered = [entry for entry in entries if _text(entry.get("status")) == "已覆盖"]
    draft = [entry for entry in entries if _text(entry.get("status")) == "待覆盖"]
    pending = [entry for entry in entries if _text(entry.get("status")) == "待确认"]
    if entry_source[0] == "Baseline IR" and draft:
        lines.append(
            f"已覆盖追溯：{len(covered)} 条；待覆盖（起草态）：{len(draft)} 条；"
            f"待确认：{len(pending)} 条"
        )
    else:
        lines.append(f"已覆盖追溯：{len(covered)} 条；待确认：{len(pending)} 条")
    for entry in pending:
        lines.append(_pending_summary_line(entry))

    def signatures(name: str, ir: dict[str, Any]) -> dict[str, Any]:
        ir_cases = [
            case for case in ir.get("cases") or [] if isinstance(case, dict)
        ]
        ir_entries = [
            entry
            for entry in ir.get("traceability") or []
            if isinstance(entry, dict)
        ]
        meta = ir.get("meta") or {}
        referenced_trace_ids: set[str] = set()
        for case in ir_cases:
            refs = case.get("traceability_refs")
            if isinstance(refs, (list, tuple)):
                referenced_trace_ids.update(_text(ref) for ref in refs if _text(ref))
        covered_count = sum(
            1
            for entry in ir_entries
            if _text(entry.get("status")) == "已覆盖"
            or (
                name == "Baseline IR"
                and _text(entry.get("status")) == "待覆盖"
                and _text(entry.get("id")) in referenced_trace_ids
            )
        )
        return {
            "需求名称": meta.get("requirement_name") or "",
            "上线日期": meta.get("release_date") or "",
            "用例总数": len(ir_cases),
            "用例 ID": sorted(str(case.get("id", "")) for case in ir_cases),
            "已覆盖追溯数": covered_count,
            "待确认数": len(
                [entry for entry in ir_entries if _text(entry.get("status")) == "待确认"]
            ),
        }

    per_source = [signatures(name, ir) for name, ir in sources]
    base = per_source[0]
    differing = [
        field
        for field in base
        if any(other[field] != base[field] for other in per_source[1:])
    ]
    if differing:
        lines.append("警告：跨源摘要不一致（" + "、".join(differing) + "）。")

    if list_catalog:
        lines.append("")
        lines.extend(
            _catalog_case_lines(
                cases,
                sort_tree=primary_name == "Baseline IR",
            )
        )
        lines.extend(
            _catalog_trace_lines(
                entries,
                cases,
                derive_case_ids=entry_source[0] == "Baseline IR",
                sort_tree=primary_name == "Baseline IR",
            )
        )

    design_methods: dict[str, str] = {}
    for _name, ir in sources:
        for case in ir.get("cases") or []:
            if not isinstance(case, dict):
                continue
            case_id = _text(case.get("id"))
            if case_id and not design_methods.get(case_id):
                design_methods[case_id] = _text(case.get("design_method"))

    if ids:
        for wanted in ids:
            case: dict[str, Any] | None = None
            for _name, ir in sources:
                for candidate in ir.get("cases") or []:
                    if isinstance(candidate, dict) and candidate.get("id") == wanted:
                        case = candidate
                        break
                if case is not None:
                    break
            if case is None:
                lines.append(f"未找到用例: {wanted}")
                continue
            resolved_group = _text(case.get("group"))
            resolved_polarity = _text(case.get("polarity"))
            found_in_non_excel_source = False
            for _name, ir in sources:
                match = next(
                    (
                        candidate
                        for candidate in ir.get("cases") or []
                        if isinstance(candidate, dict) and _text(candidate.get("id")) == wanted
                    ),
                    None,
                )
                if match is None:
                    continue
                if _name != "Excel":
                    found_in_non_excel_source = True
                resolved_group = resolved_group or _text(match.get("group"))
                resolved_polarity = resolved_polarity or _text(match.get("polarity"))
            excel_only = primary_name == "Excel" and not found_in_non_excel_source
            lines.extend(
                _case_detail_lines(
                    {
                        **case,
                        "group": resolved_group,
                        "polarity": resolved_polarity,
                    },
                    wanted,
                    design_methods.get(wanted, ""),
                    "（空）",
                    group_hint=(
                        "Excel 不含分组（其他源无此用例）"
                        if excel_only and not resolved_group
                        else "（无）"
                    ),
                    polarity_hint=(
                        "Excel 不含极性（其他源无此用例）"
                        if excel_only and not resolved_polarity
                        else "（空）"
                    ),
                )
            )

    if trace_ids:
        for wanted in trace_ids:
            entry: dict[str, Any] | None = None
            for _name, ir in sources:
                for candidate in ir.get("traceability") or []:
                    if isinstance(candidate, dict) and _text(candidate.get("id")) == wanted:
                        entry = candidate
                        break
                if entry is not None:
                    break
            if entry is None:
                lines.append(f"未找到追溯条目: {wanted}")
                continue
            lines.extend(_trace_detail_lines(entry, wanted))
    return lines


INSPECT_CASE_FIELDS = (
    ("title", "标题"),
    ("module", "模块"),
    ("group", "分组"),
    ("design_method", "设计方法"),
    ("type", "类型"),
    ("priority", "优先级"),
    ("pre_operations", "前置操作"),
    ("test_data", "测试数据"),
    ("steps", "测试步骤"),
    ("expected_results", "预期结果"),
    ("post_operations", "后置操作"),
)
PLACEHOLDER_TOKENS = ("[待确认]", "待补充", "TODO", "TBD")
MAX_RECOMMENDED_STEPS = 7


def _inspect_sort_key(name: str) -> int:
    return {"Markdown": 0, "Excel": 1, "XMind": 2, "Baseline IR": 3}.get(name, 99)


def _case_field_texts(case: dict[str, Any], field: str) -> list[str]:
    value = case.get(field)
    if isinstance(value, (list, tuple)):
        return [_text(item) for item in value if _text(item)]
    text = _text(value)
    return [text] if text else []


def _contains_placeholder_token(text: str) -> bool:
    upper = text.upper()
    return any(token.upper() in upper for token in PLACEHOLDER_TOKENS)


def _merged_case_view(
    artifacts: list[tuple[str, dict[str, Any]]]
) -> list[dict[str, Any]]:
    """Fill each case field from lower-priority sources, keeping higher priority."""
    merged: dict[str, dict[str, Any]] = {}
    order: list[str] = []
    for _name, ir in sorted(artifacts, key=lambda item: _inspect_sort_key(item[0])):
        for case in ir.get("cases") or []:
            if not isinstance(case, dict):
                continue
            case_id = _text(case.get("id"))
            if not case_id:
                continue
            if case_id not in merged:
                merged[case_id] = dict(case)
                order.append(case_id)
                continue
            target = merged[case_id]
            for field, value in case.items():
                if target.get(field) or not value:
                    continue
                target[field] = list(value) if isinstance(value, list) else value
    return [merged[case_id] for case_id in order]


def _search_case_lines(
    cases: list[dict[str, Any]], query: str, prefix: str = ""
) -> list[str]:
    needle = query.casefold()
    lines: list[str] = []
    for case in cases:
        hits = [
            label
            for field, label in INSPECT_CASE_FIELDS
            if any(
                needle in text.casefold()
                for text in _case_field_texts(case, field)
            )
        ]
        if not hits:
            continue
        case_id = _text(case.get("id")) or "（无 ID）"
        lines.append(f"{prefix}{case_id} | 命中字段：{'、'.join(hits)}")
    return lines


def _placeholder_case_lines(
    cases: list[dict[str, Any]], prefix: str = ""
) -> list[str]:
    lines: list[str] = []
    for case in cases:
        case_id = _text(case.get("id")) or "（无 ID）"
        if _text(case.get("id")) in PLACEHOLDER_IDS:
            lines.append(f"{prefix}{case_id} | 用例 ID：占位值（{case_id}）")
        for field, label in INSPECT_CASE_FIELDS:
            texts = _case_field_texts(case, field)
            for index, text in enumerate(texts, start=1):
                if not _contains_placeholder_token(text):
                    continue
                location = (
                    f"{label} 第 {index} 条"
                    if isinstance(case.get(field), (list, tuple))
                    else label
                )
                lines.append(f"{prefix}{case_id} | {location}：{text}")
    return lines


def _health_lines(cases: list[dict[str, Any]], prefix: str = "") -> list[str]:
    """Return non-blocking structure/balance hints, only for present problems."""
    warnings: list[str] = []
    seen: set[str] = set()

    def add(message: str) -> None:
        if message not in seen:
            seen.add(message)
            warnings.append(f"提示：{prefix}{message}")

    for case in cases:
        case_id = _text(case.get("id")) or "（无 ID）"
        module = _text(case.get("module"))
        group = _text(case.get("group"))
        if group and group == module:
            add(
                f"模块“{module}”下存在同名分组“{group}”，"
                "无子分组时必须留空 group。"
            )
        for field, label in INSPECT_CASE_FIELDS:
            texts = _case_field_texts(case, field)
            for text in texts:
                token = next(
                    (
                        token
                        for token in PLACEHOLDER_TOKENS
                        if token.upper() in text.upper()
                    ),
                    None,
                )
                if token:
                    add(f"用例 {case_id} 的 {label} 含占位词“{token}”：{text}")
        step_count = len(_case_field_texts(case, "steps"))
        if step_count > MAX_RECOMMENDED_STEPS:
            add(
                f"用例 {case_id} 的测试步骤 {step_count} 条，"
                f"超过建议上限 {MAX_RECOMMENDED_STEPS} 条。"
            )

    total = len(cases)
    if total >= 10:
        for priority in ("P0", "P4"):
            count = sum(
                1 for case in cases if _text(case.get("priority")) == priority
            )
            if count * 100 >= total * 60:
                add(
                    f"优先级分布失衡：{priority} 占比 {count}/{total}"
                    f"（{count * 100 // total}%），请复核优先级是否合理。"
                )
    return warnings


def _inspect_extras(
    artifacts: list[tuple[str, dict[str, Any]]],
    merged: bool,
    search: str | None,
    placeholders: bool,
) -> list[str]:
    """Return search/placeholder hits plus health hints for the inspected data.

    Health hints are always computed and printed only when present. Search and
    placeholder listings appear only when explicitly requested. Without
    ``--merged`` each source is evaluated on its own so per-source case counts
    are never concatenated into a fake total.
    """
    if not artifacts:
        return []
    lines: list[str] = []
    if merged:
        groups = [("", _merged_case_view(artifacts))]
    else:
        groups = [
            (f"[{name}] ", [case for case in ir.get("cases") or [] if isinstance(case, dict)])
            for name, ir in artifacts
        ]

    if search:
        hits: list[str] = []
        for prefix, cases in groups:
            hits.extend(_search_case_lines(cases, search, prefix))
        if hits:
            lines.extend(hits)
        else:
            lines.append(f"未找到包含“{search}”的用例。")

    if placeholders:
        found: list[str] = []
        for prefix, cases in groups:
            found.extend(_placeholder_case_lines(cases, prefix))
        if found:
            lines.extend(found)
        else:
            lines.append("未发现占位项。")

    for prefix, cases in groups:
        lines.extend(_health_lines(cases, prefix))
    return lines


def inspect_artifacts(
    markdown_path: str | Path | None = None,
    excel_path: str | Path | None = None,
    baseline_path: str | Path | None = None,
    sheet_name: str = "测试用例",
    ids: list[str] | None = None,
    trace_ids: list[str] | None = None,
    merged: bool = False,
    list_catalog: bool = False,
    xmind_path: str | Path | None = None,
    search: str | None = None,
    placeholders: bool = False,
) -> tuple[list[str], list[str]]:
    """Build a read-only summary of Markdown / XMind / Baseline IR (plus Excel)."""
    if markdown_path is None and excel_path is None and baseline_path is None and xmind_path is None:
        return [], ["必须提供 --markdown、--excel、--xmind 或 --baseline 至少一个。"]

    lines: list[str] = []
    errors: list[str] = []
    wanted = [value for value in (ids or []) if value]
    wanted_traces = [value for value in (trace_ids or []) if value]
    artifacts: list[tuple[str, dict[str, Any]]] = []
    sheetnames: list[str] | None = None
    xmind_sheetnames: list[str] | None = None

    if baseline_path is not None:
        try:
            ir = load_baseline(baseline_path)
        except ValueError as exc:
            errors.append(str(exc))
        else:
            artifacts.append(("Baseline IR", ir))
            if not merged:
                lines.extend(
                    _inspect_summary(
                        ir, "Baseline IR", wanted, wanted_traces, list_catalog
                    )
                )
                lines.append("")

    if markdown_path is not None:
        ir, md_errors, _ = parse_markdown_to_ir(markdown_path, strict_count=False)
        if md_errors:
            errors.extend(f"Markdown: {message}" for message in md_errors)
        else:
            artifacts.append(("Markdown", ir))
            if not merged:
                lines.extend(
                    _inspect_summary(ir, "Markdown", wanted, wanted_traces, list_catalog)
                )
                lines.append("")

    if excel_path is not None:
        ir, excel_errors, _warnings, parsed_sheetnames = _parse_excel_with_sheets(
            excel_path, sheet_name=sheet_name
        )
        if excel_errors:
            errors.extend(f"Excel: {message}" for message in excel_errors)
        else:
            sheetnames = parsed_sheetnames
            artifacts.append(("Excel", ir))
            if not merged:
                sheet_lines = _inspect_summary(
                    ir, "Excel", wanted, wanted_traces, list_catalog
                )
                sheet_lines.insert(1, "工作表：" + "、".join(sheetnames))
                lines.extend(sheet_lines)
                lines.append("")

    if xmind_path is not None:
        ir, xmind_errors, _warnings, parsed_sheetnames = _parse_xmind_with_sheets(
            xmind_path, sheet_name=sheet_name, strict_count=False
        )
        if xmind_errors:
            errors.extend(f"XMind: {message}" for message in xmind_errors)
        else:
            xmind_sheetnames = parsed_sheetnames
            artifacts.append(("XMind", ir))
            if not merged:
                sheet_lines = _inspect_summary(ir, "XMind", wanted, wanted_traces, list_catalog)
                sheet_lines.insert(1, "画布：" + "、".join(parsed_sheetnames))
                lines.extend(sheet_lines)
                lines.append("")

    if merged:
        if len(artifacts) >= 2:
            lines.extend(
                _merged_sources(
                    artifacts, sheetnames, wanted, wanted_traces, list_catalog,
                    xmind_sheetnames=xmind_sheetnames,
                )
            )
        elif artifacts:
            name, ir = artifacts[0]
            merged_lines = _inspect_summary(
                ir, name, wanted, wanted_traces, list_catalog
            )
            if sheetnames:
                merged_lines.insert(1, "工作表：" + "、".join(sheetnames))
            elif xmind_sheetnames:
                merged_lines.insert(1, "画布：" + "、".join(xmind_sheetnames))
            lines.extend(merged_lines)

    extras = _inspect_extras(artifacts, merged, search, placeholders)
    if extras and artifacts:
        if lines and lines[-1]:
            lines.append("")
        lines.extend(extras)

    while lines and not lines[-1]:
        lines.pop()
    return lines, errors


def _cleanup_baseline(baseline: str) -> int:
    """Delete a temporary IR only after proving it is a test-case IR file."""
    path = Path(baseline).expanduser()
    if path.is_dir() or path.suffix.lower() != ".json":
        print(f"拒绝清理非 JSON 文件：{path}", file=sys.stderr)
        return 1
    if not path.exists():
        print(f"临时 IR 不存在，无需清理：{path}")
        return 0
    try:
        payload = json.loads(path.read_text(encoding="utf-8-sig"))
    except (OSError, UnicodeDecodeError, ValueError) as exc:
        print(f"拒绝清理非测试 IR 文件：{path}（{exc}）", file=sys.stderr)
        return 1
    is_ir = isinstance(payload, dict) and (
        "schema_version" in payload
        or ("cases" in payload and "traceability" in payload)
    )
    if not is_ir:
        print(f"拒绝清理非测试 IR 文件：{path}", file=sys.stderr)
        return 1
    try:
        path.unlink(missing_ok=True)
    except OSError as exc:
        print(f"清理失败：{path}（{exc}）", file=sys.stderr)
        return 1
    print(f"已清理临时 IR：{path}")
    return 0


def _cli_id_errors(ir: dict[str, Any], require_all: bool) -> list[str]:
    """Minimal pre-write guard for the assign-ids and renumber CLIs.

    Deliberately skips full ``validate_baseline`` so draft IRs without
    derived ``case_ids`` remain usable.
    """
    errors: list[str] = []
    seen: set[str] = set()
    for index, case in enumerate(ir["cases"], start=1):
        case_id = case["id"]
        label = f"第 {index} 条用例"
        if case_id in PLACEHOLDER_IDS:
            if require_all:
                errors.append(
                    f"{label}缺少用例 ID，无法重排；请先用 assign-ids 补号。"
                )
            continue
        case_id_error = validate_case_id(case_id)
        if case_id_error:
            errors.append(f"{label}的{case_id_error}")
            continue
        if case_id in seen:
            errors.append(f"用例 ID 重复: '{case_id}'。")
            continue
        seen.add(case_id)
    return errors


def _cli_raw_guard(raw: Any, require_all: bool) -> list[str]:
    """Reject malformed or unsupported raw IR before ID-only write-back."""
    if not isinstance(raw, dict):
        return ["IR 根节点必须是对象。"]
    errors: list[str] = []
    meta = raw.get("meta")
    if meta is not None and not isinstance(meta, dict):
        errors.append("meta 必须是对象。")
    elif isinstance(meta, dict) and "case_count" in meta:
        errors.append("meta 不得包含派生字段 case_count。")
    if "schema_version" not in raw:
        errors.append(f"schema_version 缺失，必须为字符串 \"{SCHEMA_VERSION}\"。")
    elif raw["schema_version"] != SCHEMA_VERSION:
        errors.append(f"schema_version 仅支持字符串 \"{SCHEMA_VERSION}\"。")

    raw_cases = raw.get("cases")
    if not isinstance(raw_cases, (list, tuple)) or not raw_cases:
        errors.append("cases 必须是非空数组。")
        raw_cases = []
    unsupported_case_fields = {"requirement_id", "notes", "preconditions", "post_cleanup"}
    for index, case in enumerate(raw_cases, start=1):
        if not isinstance(case, dict):
            errors.append(f"第 {index} 条用例必须是对象。")
            continue
        unsupported = sorted(unsupported_case_fields.intersection(case))
        if unsupported:
            errors.append(
                f"第 {index} 条用例包含不支持字段：{'、'.join(unsupported)}。"
            )

    entries = raw.get("traceability")
    if "traceability" in raw and entries is not None:
        if isinstance(entries, (list, tuple)):
            raw_entries = list(entries)
        else:
            errors.append("traceability 必须是数组。")
            raw_entries = []
        for index, entry in enumerate(raw_entries, start=1):
            if not isinstance(entry, dict):
                errors.append(f"追溯条目第 {index} 项必须是对象。")
                continue
            if "case_titles" in entry:
                errors.append(
                    f"追溯条目第 {index} 项包含不支持字段 case_titles，请改用 case_ids 或用例正文的引用行。"
                )
            if "case_ids" in entry and entry["case_ids"] is not None and not isinstance(
                entry["case_ids"], (list, tuple)
            ):
                errors.append(f"追溯条目第 {index} 项的 case_ids 必须为数组。")

    if not errors:
        errors.extend(_cli_id_errors(normalize_baseline(raw), require_all=require_all))
    return errors


def main(argv: list[str] | None = None) -> int:
    configure_utf8_stdio()
    parser = argparse.ArgumentParser(description="校验、导出与维护合并 IR。")
    subparsers = parser.add_subparsers(dest="command", required=True)

    check = subparsers.add_parser("check", help="校验 IR 文件")
    check.add_argument("--baseline", required=True, help="待校验的合并 IR JSON 文件路径")
    check.add_argument(
        "--require-excel-fields",
        action="store_true",
        help="强制要求全部用例包含合法的 design_method（用于 Excel/XMind 校验）",
    )
    check.add_argument(
        "--draft",
        action="store_true",
        help="起草态只读预检结算（仅证明可渲染，不替代默认终态校验）",
    )
    check.add_argument(
        "--assign-ids",
        action="store_true",
        help="与 --draft 连用，按起草态结算并仅打印模拟补号结果",
    )
    check.add_argument("--id-prefix", help="与 --draft --assign-ids 连用的用例 ID 前缀")

    export = subparsers.add_parser("export", help="从现有交付物导出 IR")
    export.add_argument("--markdown", help="输入的 Markdown 用例文件路径")
    export.add_argument("--excel", help="输入的 Excel (.xlsx) 用例文件路径")
    export.add_argument("--xmind", help="输入的 XMind (.xmind) 用例文件路径")
    export.add_argument(
        "--sheet-name",
        default="测试用例",
        help="主工作表/主画布名称（默认“测试用例”）",
    )
    export.add_argument(
        "--output",
        required=True,
        help="导出的合并 IR JSON 输出路径（保留派生字段 meta.title 与 case_ids）",
    )
    export.add_argument(
        "--force",
        action="store_true",
        help="输出 IR 文件已存在且确认覆盖时使用",
    )

    assign = subparsers.add_parser("assign-ids", help="为 IR 中缺失的用例补号")
    assign.add_argument("--baseline", required=True, help="待补号并原地写回的临时 IR JSON 路径")
    assign.add_argument("--id-prefix", help="补号使用的需求简写前缀（格式 TC-{2..8位大写字母数字}）")

    renumber = subparsers.add_parser("renumber", help="首轮对外汇报前或用户明确要求定稿/重排时重排全部用例 ID")
    renumber.add_argument("--baseline", required=True, help="待重排并原地写回的临时 IR JSON 路径")
    renumber.add_argument(
        "--id-prefix",
        help="统一重排使用的需求简写前缀；不传时按各自已有前缀独立计数",
    )

    inspect = subparsers.add_parser(
        "inspect", help="只读打印产物摘要（Markdown / XMind / Baseline IR，可选 Excel）"
    )
    inspect.add_argument("--markdown", help="Markdown 用例文件路径")
    inspect.add_argument("--excel", help="Excel (.xlsx) 用例文件路径")
    inspect.add_argument("--xmind", help="XMind (.xmind) 用例文件路径")
    inspect.add_argument("--baseline", help="合并 IR JSON 文件路径")
    inspect.add_argument(
        "--sheet-name",
        default="测试用例",
        help="Excel/XMind 主工作表或主画布名称（默认“测试用例”）",
    )
    inspect.add_argument("--ids", help="逗号分隔的用例 ID，打印明细")
    inspect.add_argument("--trace-ids", help="逗号分隔的追溯 ID，打印条目明细")
    inspect.add_argument(
        "--list",
        action="store_true",
        help="在摘要后追加全量用例目录与追溯目录（只读）",
    )
    inspect.add_argument(
        "--merged",
        action="store_true",
        help="多源合并为单一摘要（Markdown > Excel > XMind > Baseline IR）",
    )
    inspect.add_argument(
        "--search",
        help="在所选源（含 --merged 的合并结果）中搜索用例字段并打印命中 ID 与字段",
    )
    inspect.add_argument(
        "--placeholders",
        action="store_true",
        help="列出占位项（占位 ID 或含 [待确认]/待补充/TODO/TBD 的字段）",
    )

    cleanup = subparsers.add_parser("cleanup", help="安全清理临时 IR 文件")
    cleanup.add_argument("--baseline", required=True, help="待清理的临时 IR JSON 路径")

    args = parser.parse_args(argv)
    if args.command == "check" and args.assign_ids and not args.draft:
        parser.error("--assign-ids 仅可与 --draft 一起使用。")
    if args.command == "check" and args.id_prefix and not args.assign_ids:
        parser.error("--id-prefix 仅可与 --draft --assign-ids 一起使用。")

    try:
        if args.command == "inspect":
            ids = [value.strip() for value in (args.ids or "").split(",")]
            trace_ids = [value.strip() for value in (args.trace_ids or "").split(",")]
            lines, errors = inspect_artifacts(
                markdown_path=args.markdown,
                excel_path=args.excel,
                baseline_path=args.baseline,
                xmind_path=args.xmind,
                sheet_name=args.sheet_name,
                ids=[value for value in ids if value],
                trace_ids=[value for value in trace_ids if value],
                merged=args.merged,
                list_catalog=args.list,
                search=args.search,
                placeholders=args.placeholders,
            )
            for line in lines:
                print(line)
            if errors:
                for error in errors:
                    print(error, file=sys.stderr)
                return 1
            return 0

        if args.command == "check":
            raw = _read_json(args.baseline)
            if args.draft:
                original_ids: set[str] = set()
                if isinstance(raw, dict) and isinstance(raw.get("cases"), (list, tuple)):
                    for raw_case in raw["cases"]:
                        if not isinstance(raw_case, dict):
                            continue
                        case_id = _text(raw_case.get("id"))
                        if case_id and case_id not in PLACEHOLDER_IDS:
                            original_ids.add(case_id)
                ir, errors, warnings = prepare_render_ir(
                    raw,
                    assign_ids=args.assign_ids,
                    id_prefix=args.id_prefix,
                    require_design_method=args.require_excel_fields,
                )
                if errors:
                    print("\n".join(errors), file=sys.stderr)
                    return 1
                for warning in warnings:
                    print(f"提示：{warning}", file=sys.stderr)
                covered = sum(
                    1 for entry in ir["traceability"] if entry.get("status") == "已覆盖"
                )
                pending = sum(
                    1 for entry in ir["traceability"] if entry.get("status") == "待确认"
                )
                print(
                    f"校验通过（起草态预检）：共 {len(ir['cases'])} 条用例，"
                    f"已覆盖追溯 {covered} 条，待确认 {pending} 条。"
                )
                if args.assign_ids:
                    simulated = [
                        case["id"]
                        for case in ir["cases"]
                        if case["id"] not in original_ids
                    ]
                    if simulated:
                        print(
                            f"模拟补号 {len(simulated)} 条：{', '.join(simulated)}"
                            "（只读预检，未写回 IR）。"
                        )
                return 0
            errors = validate_baseline(
                raw,
                require_design_method=args.require_excel_fields,
            )
            if errors:
                print("\n".join(errors), file=sys.stderr)
                return 1
            ir = load_baseline(args.baseline)
            covered = sum(1 for entry in ir["traceability"] if entry.get("status") == "已覆盖")
            pending = sum(1 for entry in ir["traceability"] if entry.get("status") == "待确认")
            print(
                f"校验通过：共 {len(ir['cases'])} 条用例，"
                f"已覆盖追溯 {covered} 条，待确认 {pending} 条。"
            )
            return 0

        if args.command == "export":
            ir, errors, warnings = merge_artifacts_to_ir(
                md_path=args.markdown,
                excel_path=args.excel,
                xmind_path=args.xmind,
                sheet_name=args.sheet_name,
                require_consistency=True,
            )
            if errors:
                print("\n".join(errors), file=sys.stderr)
                return 1
            _write_ir(Path(args.output).expanduser().resolve(), ir, args.force)
            for warning in warnings:
                print(f"提示：{warning}", file=sys.stderr)
            print(f"已导出 IR：{args.output}")
            return 0

        if args.command == "assign-ids":
            raw = load_baseline_raw(args.baseline)
            errors = _cli_raw_guard(raw, require_all=False)
            if errors:
                print("\n".join(errors), file=sys.stderr)
                return 1
            ir = normalize_baseline(raw)
            old_ids = [case["id"] for case in ir["cases"]]
            assigned = assign_missing_ids(ir["cases"], args.id_prefix)
            for index, (old_id, case) in enumerate(zip(old_ids, ir["cases"])):
                if old_id != case["id"]:
                    raw["cases"][index]["id"] = case["id"]
            _write_ir(Path(args.baseline).expanduser().resolve(), raw, force=True)
            if assigned:
                print(f"已补号 {len(assigned)} 条：{', '.join(assigned)}")
            else:
                print("没有需要补号的用例。")
            return 0

        if args.command == "renumber":
            raw = load_baseline_raw(args.baseline)
            errors = _cli_raw_guard(raw, require_all=True)
            if errors:
                print("\n".join(errors), file=sys.stderr)
                return 1
            pairs = [(case, normalize_case(case)) for case in raw["cases"]]
            ordered_norms = canonical_tree_order([normalized for _raw, normalized in pairs])
            raw_by_norm = {id(normalized): case for case, normalized in pairs}
            raw["cases"] = [raw_by_norm[id(normalized)] for normalized in ordered_norms]
            mapping = renumber_cases(ordered_norms, [], args.id_prefix)
            for raw_case, normalized in zip(raw["cases"], ordered_norms):
                raw_case["id"] = normalized["id"]

            entries = raw.get("traceability")
            if isinstance(entries, dict):
                raw_entries = entries.values()
            elif isinstance(entries, (list, tuple)):
                raw_entries = entries
            else:
                raw_entries = []
            order = {case["id"]: index for index, case in enumerate(ordered_norms)}
            for entry in raw_entries:
                if (
                    not isinstance(entry, dict)
                    or _text(entry.get("status")) == "待确认"
                    or "case_ids" not in entry
                    or entry["case_ids"] is None
                ):
                    continue
                values = entry["case_ids"]
                if not isinstance(values, (list, tuple)):
                    continue
                mapped = [mapping.get(cid, cid) for cid in (_text(item) for item in values) if cid]
                entry["case_ids"] = sorted(
                    dict.fromkeys(mapped), key=lambda cid: order.get(cid, len(order))
                )
            _write_ir(Path(args.baseline).expanduser().resolve(), raw, force=True)
            changes = {old: new for old, new in mapping.items() if old != new}
            print(f"已重排 {len(mapping)} 条用例 ID，变更 {len(changes)} 条。")
            for old, new in changes.items():
                print(f"{old} -> {new}")
            return 0

        if args.command == "cleanup":
            return _cleanup_baseline(args.baseline)
    except (ValueError, FileLockedError) as exc:
        print(str(exc), file=sys.stderr)
        return 1

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
