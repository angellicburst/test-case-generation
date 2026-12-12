#!/usr/bin/env python3
"""Render the merged IR into a self-contained .xlsx test-case workbook."""

from __future__ import annotations

import argparse
import os
import sys
import tempfile
from pathlib import Path
from typing import Any

from case_baseline import (
    COVERED_HEADERS,
    INFO_LABELS,
    PENDING_HEADERS,
    CASE_HEADERS,
    canonical_tree_order,
    compute_case_stats,
    load_baseline_raw,
    normalize_baseline,
    prepare_render_ir,
    validate_baseline,
    validate_sheet_name,
)
from validate_excel_cases import validate_excel_file
from validation_utils import (
    commit_files_atomic,
    configure_utf8_stdio,
    estimate_row_height as estimate_text_row_height,
    format_excel_multiline,
    is_file_locked_error,
    locked_write_error,
    readonly_write_error,
    sibling_temp_path,
)

REQUIREMENTS_FILE = Path(__file__).resolve().parents[1] / "requirements.txt"

CASE_COLUMN_WIDTHS = [22, 18, 18, 18, 38, 12, 10, 10, 16, 32, 26, 44, 44, 32]
TRACE_COLUMN_WIDTHS = [20, 28, 28, 64, 28]
PENDING_COLUMN_WIDTHS = [20, 26, 26, 32, 32, 36]


def as_excel_text(value: Any) -> str:
    return str(value) if value is not None else ""


def normalize_multiline(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, list):
        return "\n".join(str(item) for item in value if item is not None)
    return str(value)


def build_info_sheet(
    workbook: Any, meta: dict[str, Any], stats: dict[str, Any]
) -> None:
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    sheet = workbook.create_sheet("生成说明")
    sheet["A1"] = "测试用例生成说明"
    sheet.merge_cells("A1:B1")
    sheet["A1"].font = Font(name="Microsoft YaHei", bold=True, size=14)
    sheet["A1"].alignment = Alignment(horizontal="center", vertical="center")
    sheet.row_dimensions[1].height = 26

    row_map = {
        "需求名称": meta.get("requirement_name", ""),
        "上线日期": meta.get("release_date", ""),
        "用例数量": str(stats["case_count"]),
        "模块数量": str(stats["module_count"]),
        "优先级分布": stats["priority_summary"],
        "用例性质分布": stats["polarity_summary"],
        "待确认项数": str(stats["pending_count"]),
        "覆盖范围": normalize_multiline(meta.get("coverage", "")),
        "补充说明": normalize_multiline(meta.get("notes", "")),
    }
    rows = [(label, row_map[label]) for label in INFO_LABELS]

    thin = Side(style="thin", color="B7C3D0")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    label_fill = PatternFill(fill_type="solid", fgColor="D9EAF7")

    for row_index, (label, value) in enumerate(rows, start=2):
        label_cell = sheet.cell(row=row_index, column=1, value=label)
        value_text = as_excel_text(value)
        value_cell = sheet.cell(row=row_index, column=2, value=value_text)
        value_cell.data_type = "s"
        label_cell.font = Font(name="Microsoft YaHei", bold=True, size=10)
        value_cell.font = Font(name="Microsoft YaHei", size=10)
        label_cell.fill = label_fill
        label_cell.border = border
        value_cell.border = border
        label_cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        value_cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        sheet.row_dimensions[row_index].height = estimate_text_row_height(
            [label, value_text], [22, 80]
        )

    sheet.column_dimensions["A"].width = 22
    sheet.column_dimensions["B"].width = 80


def save_workbook_atomic(workbook: Any, path: Path) -> None:
    fd, temp_name = tempfile.mkstemp(
        prefix=f".{path.stem}.",
        suffix=path.suffix or ".xlsx",
        dir=str(path.parent),
    )
    os.close(fd)
    try:
        workbook.save(temp_name)
        os.replace(temp_name, path)
    except OSError as exc:
        try:
            os.unlink(temp_name)
        except OSError:
            pass
        readonly_error = readonly_write_error(exc, path)
        if readonly_error is not None:
            raise readonly_error from exc
        if is_file_locked_error(exc) or getattr(exc, "winerror", None) == 5:
            raise locked_write_error(exc, path) from exc
        raise
    except BaseException:
        try:
            os.unlink(temp_name)
        except OSError:
            pass
        raise


def build_case_sheet(
    workbook: Any,
    title: str,
    cases: list[dict[str, Any]],
    traceability: list[dict[str, Any]],
    sheet_name: str,
) -> None:
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    ws = workbook.active
    ws.title = sheet_name

    ws["A1"] = as_excel_text(title)
    ws["A1"].data_type = "s"
    ws.merge_cells("A1:N1")
    ws["A1"].font = Font(name="Microsoft YaHei", bold=True, size=16)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30

    thin = Side(style="thin", color="B7C3D0")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill(fill_type="solid", fgColor="D9EAF7")

    for index, header in enumerate(CASE_HEADERS, start=1):
        cell = ws.cell(row=2, column=index, value=header)
        cell.font = Font(name="Microsoft YaHei", bold=True, size=11)
        cell.fill = header_fill
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[2].height = 24

    trace_order = {entry["id"]: index for index, entry in enumerate(traceability)}
    default_order = len(trace_order)
    ordered_cases = canonical_tree_order(cases)
    for row_index, case in enumerate(ordered_cases, start=3):
        refs = sorted(
            case["traceability_refs"], key=lambda ref: trace_order.get(ref, default_order)
        )
        values = [
            "、".join(refs),
            case["id"],
            case["module"],
            case.get("group", ""),
            case["title"],
            case["type"],
            case["polarity"],
            case["priority"],
            case["design_method"],
            format_excel_multiline(case["pre_operations"]),
            format_excel_multiline(case["test_data"]),
            format_excel_multiline(case["steps"]),
            format_excel_multiline(case["expected_results"]),
            format_excel_multiline(case["post_operations"]),
        ]
        for column, value in enumerate(values, start=1):
            cell = ws.cell(row=row_index, column=column, value=as_excel_text(value))
            cell.font = Font(name="Microsoft YaHei", size=10)
            cell.data_type = "s"
            cell.border = border
            horizontal = "center" if column in (6, 7, 8, 9) else "left"
            cell.alignment = Alignment(horizontal=horizontal, vertical="top", wrap_text=True)
        ws.row_dimensions[row_index].height = estimate_text_row_height(
            values, CASE_COLUMN_WIDTHS
        )

    for index, width in enumerate(CASE_COLUMN_WIDTHS, start=1):
        ws.column_dimensions[chr(64 + index)].width = width

    ws.freeze_panes = "A3"
    ws.auto_filter.ref = f"A2:N{max(len(ordered_cases) + 2, 2)}"


def build_traceability_sheet(workbook: Any, entries: list[dict[str, Any]]) -> None:
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    sheet = workbook.create_sheet("需求追溯")
    sheet["A1"] = "需求追溯表"
    sheet.merge_cells("A1:E1")
    sheet["A1"].font = Font(name="Microsoft YaHei", bold=True, size=14)
    sheet["A1"].alignment = Alignment(horizontal="center", vertical="center")
    sheet.row_dimensions[1].height = 26

    thin = Side(style="thin", color="B7C3D0")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill(fill_type="solid", fgColor="D9EAF7")
    for index, header in enumerate(COVERED_HEADERS, start=1):
        cell = sheet.cell(row=2, column=index, value=header)
        cell.font = Font(name="Microsoft YaHei", bold=True, size=11)
        cell.fill = header_fill
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    sheet.row_dimensions[2].height = 24

    for row_index, entry in enumerate(entries, start=3):
        values = [
            entry["id"],
            entry["source"],
            entry["location"],
            entry["rule"],
            "、".join(entry.get("case_ids", [])),
        ]
        for column, value in enumerate(values, start=1):
            cell = sheet.cell(row=row_index, column=column, value=as_excel_text(value))
            cell.font = Font(name="Microsoft YaHei", size=10)
            cell.data_type = "s"
            cell.border = border
            cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        sheet.row_dimensions[row_index].height = estimate_text_row_height(
            values, TRACE_COLUMN_WIDTHS
        )

    for index, width in enumerate(TRACE_COLUMN_WIDTHS, start=1):
        sheet.column_dimensions[chr(64 + index)].width = width
    sheet.freeze_panes = "A3"
    sheet.auto_filter.ref = f"A2:E{max(len(entries) + 2, 2)}"


def build_pending_sheet(workbook: Any, entries: list[dict[str, Any]]) -> None:
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    sheet = workbook.create_sheet("待确认项")
    sheet["A1"] = "待确认项清单"
    sheet.merge_cells("A1:F1")
    sheet["A1"].font = Font(name="Microsoft YaHei", bold=True, size=14)
    sheet["A1"].alignment = Alignment(horizontal="center", vertical="center")
    sheet.row_dimensions[1].height = 26

    thin = Side(style="thin", color="B7C3D0")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill(fill_type="solid", fgColor="D9EAF7")
    for index, header in enumerate(PENDING_HEADERS, start=1):
        cell = sheet.cell(row=2, column=index, value=header)
        cell.font = Font(name="Microsoft YaHei", bold=True, size=11)
        cell.fill = header_fill
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    sheet.row_dimensions[2].height = 24

    for row_index, entry in enumerate(entries, start=3):
        values = [
            entry["id"],
            entry["source"],
            entry["location"],
            entry.get("issue", ""),
            entry.get("assumption", ""),
            entry.get("question", ""),
        ]
        for column, value in enumerate(values, start=1):
            cell = sheet.cell(row=row_index, column=column, value=as_excel_text(value))
            cell.font = Font(name="Microsoft YaHei", size=10)
            cell.data_type = "s"
            cell.border = border
            cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        sheet.row_dimensions[row_index].height = estimate_text_row_height(
            values, PENDING_COLUMN_WIDTHS
        )

    for index, width in enumerate(PENDING_COLUMN_WIDTHS, start=1):
        sheet.column_dimensions[chr(64 + index)].width = width
    sheet.freeze_panes = "A3"
    sheet.auto_filter.ref = f"A2:F{max(len(entries) + 2, 2)}"


def build_workbook_from_ir(ir: dict[str, Any], sheet_name: str | None = None) -> Any:
    errors = validate_baseline(ir)
    if errors:
        raise ValueError("\n".join(errors))

    payload = normalize_baseline(ir)
    meta = payload["meta"]
    cases = payload["cases"]
    entries = payload["traceability"]
    resolved_sheet = (
        str(sheet_name).strip() if sheet_name else ""
    ) or meta["sheet_name"]
    sheet_errors = validate_sheet_name(resolved_sheet, label="主工作表名")
    if sheet_errors:
        raise ValueError("；".join(sheet_errors))

    try:
        from openpyxl import Workbook
    except ImportError as exc:
        raise RuntimeError(
            f'生成 xlsx 需要 openpyxl 库，请先安装: pip install -r "{REQUIREMENTS_FILE}"'
        ) from exc

    pending = [entry for entry in entries if entry["status"] == "待确认"]
    stats = compute_case_stats(cases, len(pending))

    workbook = Workbook()
    build_case_sheet(workbook, meta["title"], cases, entries, resolved_sheet)
    build_info_sheet(workbook, meta, stats)
    build_traceability_sheet(
        workbook, [entry for entry in entries if entry["status"] != "待确认"]
    )
    if pending:
        build_pending_sheet(workbook, pending)
    return workbook


def main(argv: list[str] | None = None) -> int:
    configure_utf8_stdio()
    parser = argparse.ArgumentParser(
        description="将合并 IR 渲染为自包含的 Excel (.xlsx) 测试用例工作簿。"
    )
    parser.add_argument("--output", required=True, help="输出 .xlsx 文件路径")
    parser.add_argument("--baseline", required=True, help="合并 IR JSON 文件路径")
    parser.add_argument("--sheet-name", default=None, help="主工作表名称")
    parser.add_argument("--force", action="store_true", help="输出文件已存在时确认覆盖")
    args = parser.parse_args(argv)

    output_path = Path(args.output).expanduser().resolve()
    if output_path.exists() and output_path.is_dir():
        print("输出路径必须是文件路径，不能是目录", file=sys.stderr)
        return 1
    if output_path.exists() and not args.force:
        print(
            f"输出文件已存在: {output_path}。确认覆盖后请追加 --force。", file=sys.stderr
        )
        return 1

    temp: Path | None = None
    committed = False
    try:
        raw = load_baseline_raw(args.baseline)
        ir, errors, warnings = prepare_render_ir(raw)
        if errors:
            print("\n".join(errors), file=sys.stderr)
            return 1
        for warning in warnings:
            print(f"提示：{warning}", file=sys.stderr)
        output_path.parent.mkdir(parents=True, exist_ok=True)
        resolved_sheet = (
            str(args.sheet_name).strip() if args.sheet_name else ""
        ) or ir["meta"]["sheet_name"]
        workbook = build_workbook_from_ir(ir, sheet_name=resolved_sheet)
        temp = sibling_temp_path(output_path)
        save_workbook_atomic(workbook, temp)
        excel_errors = validate_excel_file(temp, sheet_name=resolved_sheet)
        if excel_errors:
            print("\n".join(excel_errors), file=sys.stderr)
            return 1
        commit_errors = commit_files_atomic([(output_path, temp)])
        if commit_errors:
            print("\n".join(commit_errors), file=sys.stderr)
            return 1
        committed = True
    except Exception as exc:
        print(str(exc), file=sys.stderr)
        return 1
    finally:
        if temp is not None and not committed:
            try:
                temp.unlink(missing_ok=True)
            except OSError:
                pass

    print(f"成功生成测试用例工作簿: {output_path}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
