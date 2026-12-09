#!/usr/bin/env python3
"""Render the merged IR into the card-style Markdown test-case document."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path
from typing import Any

from case_baseline import (
    MD_CATALOG_HEADERS,
    build_markdown_catalog_rows,
    canonical_tree_order,
    format_markdown_stats_line,
    load_baseline_raw,
    prepare_render_ir,
)
from validation_utils import (
    commit_files_atomic,
    configure_utf8_stdio,
    escape_md_table_cell,
    normalize_list_items,
    sibling_temp_path,
    write_text_atomic,
)
from validate_markdown_lists import validate as validate_markdown

COVERED_HEADERS = ("追溯 ID", "来源", "定位", "规则", "关联用例")
PENDING_HEADERS = ("追溯 ID", "来源", "定位", "未明确项", "当前测试假设", "确认问题")
FIELDS = (
    ("前置操作", "pre_operations", True),
    ("测试数据", "test_data", False),
    ("测试步骤", "steps", True),
    ("预期结果", "expected_results", True),
    ("后置操作", "post_operations", False),
)


def _render_items(items: list[str]) -> list[str]:
    if len(items) == 1:
        return [f"- {items[0]}"]
    return [f"{index}. {item}" for index, item in enumerate(items, start=1)]


def _render_table(headers: tuple[str, ...], rows: list[list[str]]) -> list[str]:
    lines = [
        "| " + " | ".join(headers) + " |",
        "| " + " | ".join(":---" for _ in headers) + " |",
    ]
    for row in rows:
        lines.append("| " + " | ".join(escape_md_table_cell(cell) for cell in row) + " |")
    return lines


def _render_preamble_note(label: str, value: str) -> list[str]:
    normalized = value.replace("\r\n", "\n").replace("\r", "\n").strip("\n")
    if not normalized.strip():
        return []
    if "\n" in normalized:
        return [f"**{label}**：", "", *normalized.split("\n"), ""]
    return [f"**{label}**：{normalized.strip()}", ""]


def _render_case_card(
    case: dict[str, Any],
    heading_prefix: str,
    trace_order: dict[str, int],
    default_order: int,
) -> list[str]:
    lines: list[str] = []
    case_id = str(case.get("id") or "").strip()
    title = str(case.get("title") or "").strip()
    heading = f"{heading_prefix} {case_id} {title}" if case_id else f"{heading_prefix} {title}"
    lines.extend([heading, ""])

    refs = sorted(
        case["traceability_refs"],
        key=lambda ref: trace_order.get(ref, default_order),
    )
    attrs = [
        str(case.get("priority") or "").strip(),
        str(case.get("type") or "").strip(),
        str(case.get("polarity") or "").strip(),
        str(case.get("design_method") or "").strip(),
        f"追溯: {'、'.join(refs)}",
    ]
    lines.extend(["> " + " · ".join(part for part in attrs if part), ""])

    for label, key, required in FIELDS:
        items = normalize_list_items(case.get(key))
        if not items:
            if required:
                lines.extend([f"**{label}**", ""])
            continue
        lines.extend([f"**{label}**", ""])
        lines.extend(_render_items(items))
        lines.append("")
    return lines


def render_markdown(ir: dict[str, Any]) -> str:
    meta = ir["meta"]
    ordered_cases = canonical_tree_order(ir["cases"])
    traceability = ir["traceability"]
    trace_order = {entry["id"]: index for index, entry in enumerate(traceability)}
    default_order = len(trace_order)
    pending = [entry for entry in traceability if entry.get("status") == "待确认"]
    covered = [entry for entry in traceability if entry.get("status") != "待确认"]

    lines: list[str] = [
        f"# {meta['title']}",
        "",
        format_markdown_stats_line(ordered_cases, len(pending)),
        "",
    ]
    lines.extend(_render_preamble_note("覆盖范围", str(meta.get("coverage") or "")))
    lines.extend(_render_preamble_note("补充说明", str(meta.get("notes") or "")))

    if pending:
        lines.extend(["## 待确认项", ""])
        pending_rows = [
            [
                entry["id"],
                entry["source"],
                entry["location"],
                entry.get("issue", ""),
                entry.get("assumption", ""),
                entry.get("question", ""),
            ]
            for entry in pending
        ]
        lines.extend(_render_table(PENDING_HEADERS, pending_rows))
        lines.append("")

    lines.extend(["## 用例目录", ""])
    lines.extend(_render_table(MD_CATALOG_HEADERS, build_markdown_catalog_rows(ordered_cases)))
    lines.append("")

    tree: dict[str, dict[str, list[dict[str, Any]]]] = {}
    for case in ordered_cases:
        module_key = str(case.get("module") or "").strip()
        group_key = str(case.get("group") or "").strip()
        tree.setdefault(module_key, {}).setdefault(group_key, []).append(case)

    for module, groups in tree.items():
        lines.extend([f"## {module}", ""])
        for group, group_cases in groups.items():
            if group:
                lines.extend([f"### {group}", ""])
                heading_prefix = "####"
            else:
                heading_prefix = "###"
            for case in group_cases:
                lines.extend(
                    _render_case_card(case, heading_prefix, trace_order, default_order)
                )

    lines.extend(["## 需求追溯", ""])
    covered_rows = [
        [
            entry["id"],
            entry["source"],
            entry["location"],
            entry["rule"],
            "、".join(entry.get("case_ids", [])),
        ]
        for entry in covered
    ]
    lines.extend(_render_table(COVERED_HEADERS, covered_rows))
    lines.append("")

    while lines and not lines[-1]:
        lines.pop()
    return "\n".join(lines) + "\n"


def main(argv: list[str] | None = None) -> int:
    configure_utf8_stdio()
    parser = argparse.ArgumentParser(description="将合并 IR 渲染为 Markdown 测试用例。")
    parser.add_argument("--baseline", required=True, help="合并 IR JSON 路径")
    parser.add_argument("--output", required=True, help="输出 Markdown 文件路径")
    parser.add_argument("--force", action="store_true", help="输出文件已存在时确认覆盖")
    args = parser.parse_args(argv)

    try:
        raw = load_baseline_raw(args.baseline)
    except ValueError as exc:
        print(str(exc), file=sys.stderr)
        return 1

    ir, errors, warnings = prepare_render_ir(raw)
    if errors:
        print("\n".join(errors), file=sys.stderr)
        return 1

    output = Path(args.output).expanduser().resolve()
    if output.exists() and output.is_dir():
        print("输出路径必须是文件路径，不能是目录。", file=sys.stderr)
        return 1
    if output.exists() and not args.force:
        print(f"输出文件已存在: {output}。确认覆盖后请追加 --force。", file=sys.stderr)
        return 1

    for warning in warnings:
        print(f"提示：{warning}", file=sys.stderr)

    rendered = render_markdown(ir)
    md_errors = validate_markdown(rendered)
    if md_errors:
        print("\n".join(md_errors), file=sys.stderr)
        return 1

    temp: Path | None = None
    committed = False
    try:
        output.parent.mkdir(parents=True, exist_ok=True)
        temp = sibling_temp_path(output)
        write_text_atomic(temp, rendered)
        commit_errors = commit_files_atomic([(output, temp)])
        if commit_errors:
            print("\n".join(commit_errors), file=sys.stderr)
            return 1
        committed = True
    except (OSError, RuntimeError) as exc:
        print(str(exc), file=sys.stderr)
        return 1
    finally:
        if temp is not None and not committed:
            try:
                temp.unlink(missing_ok=True)
            except OSError:
                pass
    print(f"成功生成 Markdown 测试用例: {output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
