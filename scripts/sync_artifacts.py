#!/usr/bin/env python3
"""Sync an edited Markdown, Excel or XMind artifact in place and across formats atomically."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path
from typing import Any

from case_baseline import (
    DEFAULT_SHEET_NAME,
    assign_missing_ids,
    canonical_tree_order,
    canonicalize_case_traceability_refs,
    merge_artifacts_to_ir,
    renumber_cases,
    validate_baseline,
)
from render_excel_cases import build_workbook_from_ir, save_workbook_atomic
from render_markdown_cases import render_markdown
from render_xmind_cases import (
    build_xmind_bytes,
    resolve_preserved_xmind_view_state,
    save_xmind_atomic,
)
from traceability_matrix import sync_traceability_from_cases
from validate_traceability_bundle import summarize, validate_bundle
from validation_utils import (
    commit_files_atomic,
    configure_utf8_stdio,
    sibling_temp_path,
    write_text_atomic,
)


def prepare_sync_ir(
    primary: str,
    *,
    markdown_path: Path | None = None,
    excel_path: Path | None = None,
    xmind_path: Path | None = None,
    assign_ids: bool = False,
    renumber: bool = False,
    id_prefix: str | None = None,
    sheet_name: str | None = None,
    allow_meta_change: bool = False,
) -> tuple[dict[str, Any], list[str], list[str], dict[str, str]]:
    """Merge the artifacts from ``primary`` and settle IDs and traceability links."""
    if primary not in ("markdown", "excel", "xmind"):
        return {}, [f"不支持的主源格式: {primary}"], [], {}

    md_input = (
        markdown_path
        if primary == "markdown" or (markdown_path is not None and markdown_path.is_file())
        else None
    )
    excel_input = (
        excel_path
        if primary == "excel" or (excel_path is not None and excel_path.is_file())
        else None
    )
    xmind_input = (
        xmind_path
        if primary == "xmind" or (xmind_path is not None and xmind_path.is_file())
        else None
    )

    ir, errors, warnings = merge_artifacts_to_ir(
        md_path=md_input,
        excel_path=excel_input,
        xmind_path=xmind_input,
        primary=primary,
        sheet_name=sheet_name or DEFAULT_SHEET_NAME,
        allow_unassigned_ids=assign_ids,
        strict_count=False,
        allow_metadata_update=allow_meta_change,
    )
    if errors:
        return {}, errors, warnings, {}

    renumber_mapping: dict[str, str] = {}
    try:
        if assign_ids:
            assign_missing_ids(ir["cases"], id_prefix)
        ir["cases"] = canonical_tree_order(ir["cases"])
        if renumber:
            renumber_mapping = renumber_cases(ir["cases"], ir["traceability"], id_prefix)
    except ValueError as exc:
        return {}, [str(exc)], warnings, {}

    canonicalize_case_traceability_refs(ir["cases"], ir["traceability"])
    entries, sync_errors, sync_warnings = sync_traceability_from_cases(
        ir["traceability"], ir["cases"]
    )
    warnings.extend(sync_warnings)
    if sync_errors:
        return {}, sync_errors, warnings, {}
    ir["traceability"] = list(entries.values())

    lost = [entry["id"] for entry in ir["traceability"] if entry.get("status") == "待覆盖"]
    if lost:
        return {}, [
            "以下追溯条目失去全部关联用例，已阻断同步: "
            + "、".join(lost)
            + "。请补充用例或删除该条目。"
        ], warnings, {}

    errors = validate_baseline(ir)
    if errors:
        return {}, errors, warnings, {}
    return ir, [], warnings, renumber_mapping


def main(argv: list[str] | None = None) -> int:
    configure_utf8_stdio()
    parser = argparse.ArgumentParser(
        description="同步已编辑的 Markdown、Excel 或 XMind 产物，并以原子写入方式跨格式更新。"
    )
    primary_group = parser.add_mutually_exclusive_group(required=True)
    primary_group.add_argument("--from-markdown", help="人工编辑后的 Markdown 主源文件")
    primary_group.add_argument("--from-excel", help="人工编辑后的 Excel (.xlsx) 主源文件")
    primary_group.add_argument("--from-xmind", help="人工编辑后的 XMind (.xmind) 主源文件")
    parser.add_argument("--markdown", help="既有或待生成的 Markdown 目标文件")
    parser.add_argument("--excel", help="既有或待生成的 Excel 目标文件")
    parser.add_argument("--xmind", help="既有或待生成的 XMind (.xmind) 目标文件")
    parser.add_argument("--assign-ids", action="store_true", help="为新增用例补号")
    parser.add_argument(
        "--renumber",
        action="store_true",
        help="首轮对外汇报前或用户明确要求定稿/重排时重排全部用例 ID",
    )
    parser.add_argument("--id-prefix", help="补号或重排使用的需求简写前缀")
    parser.add_argument(
        "--sheet-name", default=None, help="主工作表/主画布名称（涉及 Excel 或 XMind 时使用）"
    )
    parser.add_argument(
        "--update-meta",
        action="store_true",
        help="允许以主源的元数据覆盖既有目标产物（打印 旧值 -> 新值）",
    )
    args = parser.parse_args(argv)

    if args.from_markdown and args.markdown:
        parser.error("--from-markdown 与 --markdown 不得同时指定。")
    if args.from_excel and args.excel:
        parser.error("--from-excel 与 --excel 不得同时指定。")
    if args.from_xmind and args.xmind:
        parser.error("--from-xmind 与 --xmind 不得同时指定。")

    if args.from_markdown:
        primary = "markdown"
        raw_md, raw_excel, raw_xmind = args.from_markdown, args.excel, args.xmind
    elif args.from_excel:
        primary = "excel"
        raw_md, raw_excel, raw_xmind = args.markdown, args.from_excel, args.xmind
    else:
        primary = "xmind"
        raw_md, raw_excel, raw_xmind = args.markdown, args.excel, args.from_xmind

    markdown_path = Path(raw_md).expanduser().resolve() if raw_md else None
    excel_path = Path(raw_excel).expanduser().resolve() if raw_excel else None
    xmind_path = Path(raw_xmind).expanduser().resolve() if raw_xmind else None

    needs_sheet_name = excel_path is not None or xmind_path is not None
    involved_count = sum(
        path is not None for path in (markdown_path, excel_path, xmind_path)
    )
    if args.id_prefix is not None and not (args.assign_ids or args.renumber):
        parser.error("--id-prefix 仅可与 --assign-ids 或 --renumber 一起使用。")
    if args.sheet_name is not None and not needs_sheet_name:
        parser.error("--sheet-name 仅在涉及 Excel 或 XMind 时使用。")
    if args.update_meta and involved_count < 2:
        parser.error("--update-meta 仅在涉及至少两种格式时使用。")

    primary_path = {"markdown": markdown_path, "excel": excel_path, "xmind": xmind_path}[
        primary
    ]
    assert primary_path is not None
    primary_label = {"markdown": "Markdown", "excel": "Excel", "xmind": "XMind"}[primary]
    if not primary_path.is_file():
        print(f"{primary_label} 文件不存在: {primary_path}", file=sys.stderr)
        return 1
    if markdown_path is not None and markdown_path.exists() and markdown_path.is_dir():
        print(f"Markdown 路径必须是文件路径: {markdown_path}", file=sys.stderr)
        return 1
    if excel_path is not None and excel_path.exists() and excel_path.is_dir():
        print(f"Excel 路径必须是文件路径: {excel_path}", file=sys.stderr)
        return 1
    if xmind_path is not None and xmind_path.exists() and xmind_path.is_dir():
        print(f"XMind 路径必须是文件路径: {xmind_path}", file=sys.stderr)
        return 1

    ir, errors, warnings, renumber_mapping = prepare_sync_ir(
        primary,
        markdown_path=markdown_path,
        excel_path=excel_path,
        xmind_path=xmind_path,
        assign_ids=args.assign_ids,
        renumber=args.renumber,
        id_prefix=args.id_prefix,
        sheet_name=args.sheet_name,
        allow_meta_change=args.update_meta,
    )
    if errors:
        print("同步失败，未写出任何文件:", file=sys.stderr)
        for error in errors:
            print(f"- {error}", file=sys.stderr)
        return 1

    staged: list[tuple[Path, Path]] = []
    staged_markdown: Path | None = None
    staged_excel: Path | None = None
    staged_xmind: Path | None = None
    sheet_name = ir["meta"]["sheet_name"]
    try:
        if markdown_path is not None:
            markdown_path.parent.mkdir(parents=True, exist_ok=True)
            temp = sibling_temp_path(markdown_path)
            write_text_atomic(temp, render_markdown(ir))
            staged.append((markdown_path, temp))
            staged_markdown = temp

        if excel_path is not None:
            excel_path.parent.mkdir(parents=True, exist_ok=True)
            temp = sibling_temp_path(excel_path)
            save_workbook_atomic(build_workbook_from_ir(ir, sheet_name=sheet_name), temp)
            staged.append((excel_path, temp))
            staged_excel = temp
        if xmind_path is not None:
            preserved_task_statuses, preserved_folded_keys, view_warning = (
                resolve_preserved_xmind_view_state(
                    xmind_path,
                    ir,
                    sheet_name=args.sheet_name or sheet_name,
                    allow_unassigned_title_match=(primary == "xmind" and args.assign_ids),
                    renumber_mapping=renumber_mapping,
                )
            )
            if view_warning:
                warnings.append(view_warning)
            xmind_path.parent.mkdir(parents=True, exist_ok=True)
            temp = sibling_temp_path(xmind_path)
            save_xmind_atomic(
                build_xmind_bytes(
                    ir,
                    sheet_name=sheet_name,
                    case_task_statuses=preserved_task_statuses,
                    folded_keys=preserved_folded_keys,
                ),
                temp,
            )
            staged.append((xmind_path, temp))
            staged_xmind = temp
    except (OSError, RuntimeError, ValueError) as exc:
        for _target, temp in staged:
            try:
                temp.unlink(missing_ok=True)
            except OSError:
                pass
        print(f"同步失败，未写出任何文件: {exc}", file=sys.stderr)
        return 1

    bundle_errors = validate_bundle(
        markdown_path=staged_markdown,
        excel_path=staged_excel,
        xmind_path=staged_xmind,
        sheet_name=sheet_name,
    )
    if bundle_errors:
        for _target, temp in staged:
            try:
                temp.unlink(missing_ok=True)
            except OSError:
                pass
        print("同步结果未通过校验，未写出任何文件:", file=sys.stderr)
        for error in bundle_errors:
            print(f"- {error}", file=sys.stderr)
        return 1

    commit_errors = commit_files_atomic(staged)
    if commit_errors:
        print("写出文件失败:", file=sys.stderr)
        for error in commit_errors:
            print(f"- {error}", file=sys.stderr)
        rollback_failed = any("回滚" in error and "失败" in error for error in commit_errors)
        if rollback_failed:
            print(
                "提示：部分文件回滚失败，请先按上方备份路径手工恢复。",
                file=sys.stderr,
            )
        else:
            print(
                "提示：其余目标文件均未变更（已保持原样或已回滚）；"
                "请关闭占用程序或修复权限后原样重跑本命令。",
                file=sys.stderr,
            )
        return 1

    for old_id, new_id in renumber_mapping.items():
        if old_id != new_id:
            print(f"{old_id} -> {new_id}")

    for warning in warnings:
        print(f"提示：{warning}", file=sys.stderr)
    cases, covered, pending = summarize(ir)
    outputs = "、".join(
        str(path) for path in (markdown_path, excel_path, xmind_path) if path
    )
    print(
        f"同步完成 {outputs}：共 {cases} 条用例，"
        f"已覆盖追溯 {covered} 条，待确认 {pending} 条。"
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())
