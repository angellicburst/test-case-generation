#!/usr/bin/env python3
"""Validate a self-contained Markdown test-case document."""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path
from typing import Any

from case_baseline import (
    collect_structure_warnings,
    describe_ir_differences,
    load_baseline_raw,
    parse_markdown_text,
    prepare_baseline_for_comparison,
    validate_baseline,
)
from validation_utils import FileLockedError, configure_utf8_stdio, write_text_atomic

FIELD_HEADER_PATTERN = re.compile(
    r"^( *)- (前置操作|测试数据|测试步骤|预期结果|后置操作)$"
)
ITEM_PATTERN = re.compile(
    r"^(?P<indent> *)(?:(?P<dash>-)|(?P<alt>[*+])|(?P<num>\d+)\.)[ \t]+(?P<content>.*)$"
)
HEADING_PATTERN = re.compile(r"^##\s")


def _list_format_errors(lines: list[str]) -> list[str]:
    """Check list markers: one item unordered, several items ordered from 1."""
    errors: list[str] = []
    index = 0
    while index < len(lines):
        if HEADING_PATTERN.match(lines[index]):
            break
        header = FIELD_HEADER_PATTERN.match(lines[index])
        if not header:
            index += 1
            continue
        header_index = index
        field_indent = len(header.group(1))
        field = header.group(2)
        items: list[tuple[int, str, int | None]] = []
        cursor = index + 1
        while cursor < len(lines):
            line = lines[cursor]
            if not line.strip():
                cursor += 1
                continue
            indent = len(line) - len(line.lstrip(" "))
            if indent <= field_indent:
                break
            item = ITEM_PATTERN.match(line)
            if indent == field_indent + 2 and item:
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
                    f"第 {items[0][0] + 1} 行：“{field}”仅有一项时必须使用无序列表 `- `。"
                )
            continue
        if any(kind != "num" for _, kind, _ in items):
            errors.append(
                f"第 {header_index + 1} 行：“{field}”有 {len(items)} 项，必须全部使用有序列表 `1.`。"
            )
            continue
        numbers = [number for _, _, number in items]
        if numbers != list(range(1, len(items) + 1)):
            errors.append(
                f"第 {header_index + 1} 行：“{field}”的有序列表必须从 1 开始连续编号，"
                f"实际为 {numbers}。"
            )
    return errors


def validate_with_warnings(
    text: str, baseline: dict[str, Any] | None = None
) -> tuple[list[str], list[str]]:
    """Validate one Markdown document, returning ``(errors, warnings)``.

    Warnings never fail the document; the CLI prints them with the ``提示：``
    prefix and still exits 0.
    """
    ir, parse_errors, warnings = parse_markdown_text(text)
    warnings = list(warnings)
    errors = list(parse_errors)
    if errors:
        return list(dict.fromkeys(errors)), list(dict.fromkeys(warnings))

    warnings.extend(collect_structure_warnings(ir.get("cases")))
    errors.extend(validate_baseline(ir))
    errors.extend(_list_format_errors(text.splitlines()))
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
                    include_design_method=False,
                    compare_case_order=False,
                )
            )
    return list(dict.fromkeys(errors)), list(dict.fromkeys(warnings))


def validate(text: str, baseline: dict[str, Any] | None = None) -> list[str]:
    """Validate one Markdown document without any external traceability matrix."""
    return validate_with_warnings(text, baseline)[0]


def fix(text: str) -> str:
    """Renumber multi-item field lists as ordered lists; leave the trace section alone."""
    lines = text.splitlines(keepends=True)
    index = 0
    while index < len(lines):
        raw = lines[index].rstrip("\r\n")
        if HEADING_PATTERN.match(raw):
            break
        header = FIELD_HEADER_PATTERN.match(raw)
        if not header:
            index += 1
            continue

        field_indent = len(header.group(1))
        item_indexes: list[int] = []
        cursor = index + 1
        while cursor < len(lines):
            current = lines[cursor].rstrip("\r\n")
            if not current.strip():
                cursor += 1
                continue
            indent = len(current) - len(current.lstrip(" "))
            if indent <= field_indent:
                break
            item = ITEM_PATTERN.match(current)
            if indent == field_indent + 2 and item:
                item_indexes.append(cursor)
            cursor += 1

        if len(item_indexes) > 1:
            for number, item_index in enumerate(item_indexes, start=1):
                newline = "\r\n" if lines[item_index].endswith("\r\n") else "\n"
                item = lines[item_index].rstrip("\r\n")
                match = ITEM_PATTERN.match(item)
                indent = match.group("indent")
                content = match.group("content")
                lines[item_index] = f"{indent}{number}. {content}{newline}"
        index = cursor

    return "".join(lines)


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
        help="把多项字段列表改写为有序列表（不改动需求追溯表）",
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
