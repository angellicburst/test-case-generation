#!/usr/bin/env python3
"""Validate a self-contained Markdown test-case document."""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path
from typing import Any

from case_baseline import (
    MD_CATALOG_HEADERS,
    MD_STATS_PATTERN,
    RESERVED_MODULE_NAMES,
    build_markdown_catalog_rows,
    describe_ir_differences,
    describe_meta_notes_differences,
    format_markdown_stats_line,
    load_baseline_raw,
    parse_markdown_text,
    prepare_baseline_for_comparison,
    validate_baseline,
)
from validation_utils import (
    FileLockedError,
    configure_utf8_stdio,
    escape_md_table_cell,
    write_text_atomic,
)

CARD_FIELD_HEADER_PATTERN = re.compile(
    r"^\*\*(前置操作|测试数据|测试步骤|预期结果|后置操作)\*\*\s*$"
)
ITEM_PATTERN = re.compile(
    r"^(?P<indent> *)(?:(?P<dash>-)|(?P<alt>[*+])|(?P<num>\d+)\.)[ \t]+(?P<content>.*)$"
)
CARD_H2_PATTERN = re.compile(r"^##(?!#)[ \t]+(.+?)\s*$")
CARD_STOP_PATTERN = re.compile(
    r"^(?:#|>|\*\*(?:前置操作|测试数据|测试步骤|预期结果|后置操作)\*\*\s*$)"
)


def _list_format_errors(text: str) -> list[str]:
    """Check card-format field list markers inside module sections."""
    lines = text.splitlines()
    errors: list[str] = []
    in_reserved_section = any(re.match(r"^#(?!#)[ \t]+", line) for line in lines)
    index = 0
    while index < len(lines):
        raw = lines[index]
        h2 = CARD_H2_PATTERN.match(raw.rstrip("\r\n"))
        if h2:
            in_reserved_section = h2.group(1).strip() in RESERVED_MODULE_NAMES
            index += 1
            continue
        if in_reserved_section:
            index += 1
            continue
        header = CARD_FIELD_HEADER_PATTERN.match(raw.strip())
        if not header or (len(raw) - len(raw.lstrip(" "))) != 0:
            index += 1
            continue

        header_index = index
        field = header.group(1)
        items: list[tuple[int, str, int | None]] = []
        cursor = index + 1
        while cursor < len(lines):
            line = lines[cursor]
            stripped = line.strip()
            if not stripped:
                cursor += 1
                continue
            indent = len(line) - len(line.lstrip(" "))
            if indent == 0 and CARD_STOP_PATTERN.match(stripped):
                break
            item = ITEM_PATTERN.match(line)
            if indent == 0 and item:
                kind = (
                    "dash"
                    if item.group("dash")
                    else "alt"
                    if item.group("alt")
                    else "num"
                )
                number = int(item.group("num")) if item.group("num") else None
                items.append((cursor, kind, number))
            cursor += 1
        index = cursor

        if len(items) <= 1:
            if items and items[0][1] != "dash":
                errors.append(
                    f"第 {items[0][0] + 1} 行：“{field}”仅有一项时必须使用无序列表 `- `（可使用 --fix 自动修复）。"
                )
            continue
        if any(kind != "num" for _, kind, _ in items):
            errors.append(
                f"第 {header_index + 1} 行：“{field}”有 {len(items)} 项，必须全部使用有序列表 `1.`（可使用 --fix 自动修复）。"
            )
            continue
        numbers = [number for _, _, number in items]
        if numbers != list(range(1, len(items) + 1)):
            errors.append(
                f"第 {header_index + 1} 行：“{field}”的有序列表必须从 1 开始连续编号，"
                f"实际为 {numbers}（可使用 --fix 自动修复）。"
            )
    return errors


def validate_with_warnings(
    text: str, baseline: dict[str, Any] | None = None
) -> tuple[list[str], list[str]]:
    """Validate one Markdown document, returning ``(errors, warnings)``.

    Warnings never fail the document; the CLI prints them with the ``提示：``
    prefix and still exits 0.
    """
    ir, parse_errors, warnings = parse_markdown_text(text, require_non_empty_cases=True)
    warnings = list(warnings)
    errors = list(parse_errors)
    if errors:
        return list(dict.fromkeys(errors)), list(dict.fromkeys(warnings))

    errors.extend(validate_baseline(ir))
    errors.extend(_list_format_errors(text))
    if baseline is not None:
        prepared_baseline, baseline_errors = prepare_baseline_for_comparison(
            baseline, require_design_method=False
        )
        errors.extend(baseline_errors)
        if not baseline_errors:
            errors.extend(
                describe_ir_differences(
                    prepared_baseline,
                    ir,
                    "基线 IR",
                    "Markdown",
                    include_design_method=True,
                    skip_empty_markdown_design_method=True,
                    compare_case_order=False,
                )
            )
            errors.extend(
                describe_meta_notes_differences(
                    prepared_baseline,
                    ir,
                    "基线 IR",
                    "Markdown",
                    skip_empty_markdown=True,
                )
            )
    return list(dict.fromkeys(errors)), list(dict.fromkeys(warnings))


def validate(text: str, baseline: dict[str, Any] | None = None) -> list[str]:
    """Validate one Markdown document without any external traceability matrix."""
    return validate_with_warnings(text, baseline)[0]


def _fix_card_lists(text: str) -> str:
    lines = text.splitlines(keepends=True)
    in_reserved_section = any(re.match(r"^#(?!#)[ \t]+", line) for line in lines)
    index = 0
    while index < len(lines):
        raw = lines[index].rstrip("\r\n")
        h2 = CARD_H2_PATTERN.match(raw.rstrip("\r\n"))
        if h2:
            in_reserved_section = h2.group(1).strip() in RESERVED_MODULE_NAMES
            index += 1
            continue
        if in_reserved_section:
            index += 1
            continue
        header = CARD_FIELD_HEADER_PATTERN.match(raw.strip())
        if not header or (len(raw) - len(raw.lstrip(" "))) != 0:
            index += 1
            continue

        item_indexes: list[int] = []
        cursor = index + 1
        while cursor < len(lines):
            current = lines[cursor].rstrip("\r\n")
            stripped = current.strip()
            if not stripped:
                cursor += 1
                continue
            indent = len(current) - len(current.lstrip(" "))
            if indent == 0 and CARD_STOP_PATTERN.match(stripped):
                break
            item = ITEM_PATTERN.match(current)
            if indent == 0 and item:
                item_indexes.append(cursor)
            cursor += 1

        if len(item_indexes) == 1:
            idx = item_indexes[0]
            newline = "\r\n" if lines[idx].endswith("\r\n") else "\n"
            match = ITEM_PATTERN.match(lines[idx].rstrip("\r\n"))
            if match and not match.group("dash"):
                lines[idx] = f"- {match.group('content')}{newline}"
        elif len(item_indexes) > 1:
            for number, item_index in enumerate(item_indexes, start=1):
                newline = "\r\n" if lines[item_index].endswith("\r\n") else "\n"
                match = ITEM_PATTERN.match(lines[item_index].rstrip("\r\n"))
                if match:
                    lines[item_index] = f"{number}. {match.group('content')}{newline}"
        index = cursor

    return "".join(lines)


def _refresh_card_stats_and_catalog(text: str, ir: dict[str, Any]) -> str:
    newline = "\r\n" if "\r\n" in text else "\n"
    trailing_eol = text.endswith("\n") or text.endswith("\r")
    lines = text.splitlines()

    cases = ir["cases"]
    pending_count = sum(
        1 for entry in ir.get("traceability") or [] if entry.get("status") == "待确认"
    )
    expected_stats = format_markdown_stats_line(cases, pending_count)

    first_h2_idx = next(
        (i for i, line in enumerate(lines) if CARD_H2_PATTERN.match(line.rstrip("\r\n"))),
        len(lines),
    )
    stats_indices = [
        idx
        for idx in range(first_h2_idx)
        if MD_STATS_PATTERN.match(lines[idx].strip())
    ]
    if stats_indices:
        lines[stats_indices[0]] = expected_stats
        for dup_idx in reversed(stats_indices[1:]):
            del lines[dup_idx]
            if (
                dup_idx < len(lines)
                and not lines[dup_idx].strip()
                and dup_idx > 0
                and not lines[dup_idx - 1].strip()
            ):
                del lines[dup_idx]
    else:
        title_idx = next(
            (i for i, line in enumerate(lines) if re.match(r"^#(?!#)[ \t]+", line)),
            None,
        )
        if title_idx is not None:
            if title_idx + 1 < len(lines) and lines[title_idx + 1].strip():
                lines[title_idx + 1 : title_idx + 1] = ["", expected_stats, ""]
            else:
                lines[title_idx + 1 : title_idx + 1] = ["", expected_stats]

    catalog_table = [
        "| " + " | ".join(MD_CATALOG_HEADERS) + " |",
        "| " + " | ".join(":---" for _ in MD_CATALOG_HEADERS) + " |",
        *[
            "| " + " | ".join(escape_md_table_cell(cell) for cell in row) + " |"
            for row in build_markdown_catalog_rows(cases)
        ],
    ]
    cat_start = next(
        (i for i, line in enumerate(lines) if line.rstrip("\r\n").rstrip() == "## 用例目录"),
        None,
    )
    if cat_start is not None:
        cat_end = next(
            (
                i
                for i in range(cat_start + 1, len(lines))
                if CARD_H2_PATTERN.match(lines[i].rstrip("\r\n"))
            ),
            len(lines),
        )
        lines[cat_start + 1 : cat_end] = ["", *catalog_table, ""]
    else:
        insert_at = next(
            (
                i
                for i, line in enumerate(lines)
                if (m := CARD_H2_PATTERN.match(line.rstrip("\r\n")))
                and m.group(1).strip() != "待确认项"
            ),
            len(lines),
        )
        lines[insert_at:insert_at] = ["## 用例目录", "", *catalog_table, ""]

    rebuilt = newline.join(lines)
    if trailing_eol:
        rebuilt += newline
    return rebuilt


def fix(text: str) -> str:
    """Fix field list markers, and refresh stats/catalog for valid card documents."""
    fixed = _fix_card_lists(text)
    ir, parse_errors, _warnings = parse_markdown_text(
        fixed, allow_unassigned_ids=True, strict_count=False
    )
    if not parse_errors and ir.get("cases"):
        fixed = _refresh_card_stats_and_catalog(fixed, ir)
    return fixed


def main(argv: list[str] | None = None) -> int:
    configure_utf8_stdio()
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("path", nargs="?", type=Path, help="Markdown 测试用例文件路径")
    parser.add_argument(
        "--path", dest="opt_path", type=Path, help="Markdown 测试用例文件路径"
    )
    parser.add_argument(
        "--fix",
        action="store_true",
        help="规范化字段列表编号并刷新卡片格式的统计行与用例目录（不改动需求追溯表）",
    )
    parser.add_argument("--baseline", type=Path, help="可选的合并 IR，用于比对差异")
    args = parser.parse_args(argv)

    if args.path is not None and args.opt_path is not None:
        parser.error("位置参数 path 与 --path 不得同时提供，请只保留一个。")
    target = args.opt_path or args.path
    if target is None:
        parser.error("必须提供 Markdown 文件路径")

    if not target.is_file():
        print(f"文件不存在: {target}", file=sys.stderr)
        return 1

    try:
        with target.open(encoding="utf-8-sig", newline="") as handle:
            text = handle.read()
    except (OSError, UnicodeDecodeError) as exc:
        print(f"无法读取 Markdown 文件: {target}（{exc}）", file=sys.stderr)
        return 1

    baseline = None
    if args.baseline is not None:
        try:
            baseline = load_baseline_raw(args.baseline)
        except ValueError as exc:
            print(str(exc), file=sys.stderr)
            return 1
        if not isinstance(baseline, dict):
            print("IR 根节点必须是对象。", file=sys.stderr)
            return 1

    if args.fix:
        fixed = fix(text)
        if fixed != text:
            try:
                write_text_atomic(target, fixed)
            except (OSError, FileLockedError) as exc:
                print(str(exc), file=sys.stderr)
                return 1
            text = fixed

    errors, warnings = validate_with_warnings(text, baseline)
    for warning in warnings:
        print(f"提示：{warning}", file=sys.stderr)
    if errors:
        print(f"Markdown 校验失败: 发现 {len(errors)} 处错误:", file=sys.stderr)
        for index, error in enumerate(errors, start=1):
            print(f"{index}. {error}", file=sys.stderr)
        return 1

    ir, _, _ = parse_markdown_text(text)
    cases = len(ir.get("cases") or [])
    print(f"Markdown 校验通过: {target}（{cases} 条用例）")
    return 0


if __name__ == "__main__":
    sys.exit(main())
