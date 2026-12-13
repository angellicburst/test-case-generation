#!/usr/bin/env python3
"""Validate a self-contained Excel (.xlsx) test-case workbook."""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path
from typing import Any

from case_baseline import (
    INFO_LABELS,
    TITLE_PATTERN,
    CASE_HEADERS,
    compute_case_stats,
    describe_ir_differences,
    describe_meta_notes_differences,
    load_baseline_raw,
    parse_excel_to_ir,
    prepare_baseline_for_comparison,
    validate_baseline,
    validate_sheet_name,
)
from validation_utils import (
    configure_utf8_stdio,
    is_valid_date_or_placeholder,
    validate_excel_multiline_format,
    validate_excel_zip_safe,
)

REQUIRED_INFO_LABELS = (
    "需求名称",
    "上线日期",
    "用例数量",
    "模块数量",
    "优先级分布",
    "用例性质分布",
    "待确认项数",
)
INTEGER_INFO_LABELS = ("用例数量", "模块数量", "待确认项数")
COUNT_PATTERN = re.compile(r"[0-9]+")
DEFAULT_SHEET_NAME = "测试用例"
LIST_FIELD_COLUMNS = tuple(range(10, 15))
REQUIREMENTS_FILE = Path(__file__).resolve().parents[1] / "requirements.txt"


def _cell_text(value: Any) -> str:
    return str(value).strip() if value is not None else ""


def _column_letter(index: int) -> str:
    return chr(64 + index)


def _row_has_content(ws: Any, row: int, width: int) -> bool:
    return any(
        ws.cell(row=row, column=column).value is not None
        and str(ws.cell(row=row, column=column).value).strip()
        for column in range(1, width + 1)
    )


def _last_data_row(ws: Any, width: int) -> int:
    rows = [
        row
        for row in range(3, (ws.max_row or 0) + 1)
        if _row_has_content(ws, row, width)
    ]
    return rows[-1] if rows else 2


def _sheet_layout_errors(
    ws: Any, width: int, merge_range: str, errors: list[str], label: str
) -> None:
    merges = {str(merged) for merged in ws.merged_cells.ranges}
    if merges != {merge_range}:
        errors.append(
            f"{label}必须恰好包含 {merge_range} 合并标题区域，不得存在其他合并区域。"
        )
    if ws.freeze_panes != "A3":
        errors.append(f"{label}必须冻结窗格至 A3。")
    expected_filter = f"A2:{_column_letter(width)}{_last_data_row(ws, width)}"
    if ws.auto_filter.ref != expected_filter:
        errors.append(
            f"{label}筛选范围必须为 {expected_filter}，"
            f"实际为 {ws.auto_filter.ref or '未设置'}。"
        )
    for row in (1, 2):
        for column in range(1, (ws.max_column or width) + 1):
            if ws.cell(row=row, column=column).data_type == "f":
                errors.append(
                    f"{label}第 {row} 行第 {column} 列包含公式，必须为纯文本。"
                )
    max_column = ws.max_column or 0
    if max_column <= width:
        return
    for row in range(1, (ws.max_row or 0) + 1):
        for column in range(width + 1, max_column + 1):
            value = ws.cell(row=row, column=column).value
            if value is not None and str(value).strip():
                errors.append(
                    f"{label}第 {row} 行第 {column} 列存在额外内容，"
                    f"只允许 A–{_column_letter(width)} 共 {width} 列。"
                )
                return


def validate_info_sheet(
    workbook: Any,
    expected_count: int,
    expected_stats: dict[str, Any] | None = None,
) -> list[str]:
    if "生成说明" not in workbook.sheetnames:
        return ["工作簿中缺少名为“生成说明”的工作表。"]

    info = workbook["生成说明"]
    errors: list[str] = []
    if not _cell_text(info["A1"].value):
        errors.append("生成说明 A1 标题不能为空。")
    if {str(merged) for merged in info.merged_cells.ranges} != {"A1:B1"}:
        errors.append("生成说明必须恰好包含 A1:B1 合并标题区域，不得存在其他合并区域。")
    label_rows: dict[str, list[int]] = {label: [] for label in INFO_LABELS}
    for row in range(1, (info.max_row or 0) + 1):
        label = _cell_text(info.cell(row=row, column=1).value)
        if label in label_rows:
            label_rows[label].append(row)

    values: dict[str, str] = {}
    for label in INFO_LABELS:
        rows = label_rows[label]
        if not rows:
            errors.append(f"生成说明缺少字段“{label}”。")
        elif len(rows) > 1:
            errors.append(f"生成说明字段“{label}”重复出现 {len(rows)} 次。")
        else:
            value_cell = info.cell(row=rows[0], column=2)
            values[label] = _cell_text(value_cell.value)
            if "[待确认]" in values[label]:
                errors.append(f"生成说明字段“{label}”不得包含 [待确认] 标记。")
            if value_cell.data_type != "s" and (
                values[label] or label in INTEGER_INFO_LABELS
            ):
                errors.append(
                    f"生成说明字段“{label}”必须为纯文本"
                    f"（单元格类型须为文本），实际单元格类型为 {value_cell.data_type}。"
                )

    if all(len(label_rows[label]) == 1 for label in INFO_LABELS):
        actual_rows = [label_rows[label][0] for label in INFO_LABELS]
        if actual_rows != list(range(2, 2 + len(INFO_LABELS))):
            errors.append(
                "生成说明第 2–10 行必须依次为 " + "、".join(INFO_LABELS) + "。"
            )

    for label in REQUIRED_INFO_LABELS:
        if label in values and not values[label]:
            errors.append(f"生成说明字段“{label}”不能为空。")

    release_date = values.get("上线日期")
    if release_date and not is_valid_date_or_placeholder(release_date):
        errors.append("生成说明字段“上线日期”必须为有效 YYYY-MM-DD 或 未指定日期。")

    for int_label in INTEGER_INFO_LABELS:
        raw_num = values.get(int_label)
        if raw_num is not None and raw_num != "" and not COUNT_PATTERN.fullmatch(raw_num):
            errors.append(f"生成说明字段“{int_label}”必须为非负整数，实际为“{raw_num}”。")

    count_text = values.get("用例数量")
    if count_text and COUNT_PATTERN.fullmatch(count_text) and int(count_text) != expected_count:
        errors.append(
            f"生成说明字段“用例数量”为 {count_text}，"
            f"与实际用例行数 {expected_count} 不一致"
            "（可使用 sync_artifacts.py --from-excel 自动规范化）。"
        )

    if expected_stats is not None:
        stat_checks = (
            ("模块数量", str(expected_stats["module_count"])),
            ("优先级分布", expected_stats["priority_summary"]),
            ("用例性质分布", expected_stats["polarity_summary"]),
            ("待确认项数", str(expected_stats["pending_count"])),
        )
        for stat_label, expected_val in stat_checks:
            actual_val = values.get(stat_label)
            if actual_val is not None and actual_val != expected_val:
                errors.append(
                    f"生成说明字段“{stat_label}”为“{actual_val}”，"
                    f"与实际统计“{expected_val}”不一致"
                    "（可使用 sync_artifacts.py --from-excel 自动规范化）。"
                )

    for row in range(1, (info.max_row or 0) + 1):
        for column in (1, 2):
            if info.cell(row=row, column=column).data_type == "f":
                errors.append(f"生成说明第 {row} 行包含公式，必须使用纯文本。")
    for row in range(2, (info.max_row or 0) + 1):
        label = _cell_text(info.cell(row=row, column=1).value)
        value = _cell_text(info.cell(row=row, column=2).value)
        if not label and not value:
            continue
        if label not in INFO_LABELS:
            errors.append(
                f"生成说明第 {row} 行存在未知字段或多余内容，第 2–10 行只允许固定 {len(INFO_LABELS)} 个说明字段。"
            )
    for row in range(1, (info.max_row or 0) + 1):
        for column in range(3, (info.max_column or 0) + 1):
            value = info.cell(row=row, column=column).value
            if value is not None and str(value).strip():
                errors.append(
                    f"生成说明第 {row} 行第 {column} 列存在额外内容，只允许 A–B 两列。"
                )
                return errors
    return errors


def _info_values(workbook: Any) -> dict[str, str]:
    if "生成说明" not in workbook.sheetnames:
        return {}
    info = workbook["生成说明"]
    values: dict[str, str] = {}
    for row in range(2, (info.max_row or 0) + 1):
        label = _cell_text(info.cell(row=row, column=1).value)
        if label in INFO_LABELS and label not in values:
            values[label] = _cell_text(info.cell(row=row, column=2).value)
    return values


def _title_errors(workbook: Any, sheet: Any) -> list[str]:
    title = _cell_text(sheet["A1"].value)
    if not title:
        return []
    match = TITLE_PATTERN.match(title)
    if not match:
        return ["主工作表 A1 标题必须为“测试用例 - {日期} - [{需求名称}]”格式。"]
    errors: list[str] = []
    date_text, name_text = match.group(1).strip(), match.group(2).strip()
    if not is_valid_date_or_placeholder(date_text):
        errors.append("主工作表 A1 标题中的日期必须为有效 YYYY-MM-DD 或 未指定日期。")
    info = _info_values(workbook)
    if info.get("上线日期") and info["上线日期"] != date_text:
        errors.append(
            f"主工作表 A1 标题中的上线日期“{date_text}”与生成说明“{info['上线日期']}”不一致。"
        )
    if info.get("需求名称") and info["需求名称"] != name_text:
        errors.append(
            f"主工作表 A1 标题中的需求名称“{name_text}”与生成说明“{info['需求名称']}”不一致。"
        )
    return errors


def _validate_case_list_cells(ws: Any, errors: list[str]) -> None:
    """Check J–N list cells: single item unnumbered, several items numbered."""
    for row in range(3, (ws.max_row or 0) + 1):
        if not _row_has_content(ws, row, len(CASE_HEADERS)):
            continue
        for column in LIST_FIELD_COLUMNS:
            cell = ws.cell(row=row, column=column)
            if cell.data_type == "f":
                continue
            for message in validate_excel_multiline_format(cell.value):
                errors.append(
                    f"主工作表第 {row} 行第 {_column_letter(column)} 列"
                    f"（{CASE_HEADERS[column - 1]}）：{message}"
                    "（可使用 sync_artifacts.py --from-excel 自动规范化）"
                )


def validate_excel_file_with_details(
    file_path: Path,
    sheet_name: str | None = None,
    baseline: dict[str, Any] | None = None,
) -> tuple[list[str], list[str], int]:
    """Validate one workbook and return ``(errors, warnings, case_count)``."""
    errors: list[str] = []
    if not file_path.is_file():
        return [f"文件不存在: {file_path}"], [], 0

    zip_errors = validate_excel_zip_safe(file_path)
    if zip_errors:
        return zip_errors, [], 0

    prepared_baseline: dict[str, Any] | None = None
    if baseline is not None:
        prepared_baseline, baseline_errors = prepare_baseline_for_comparison(baseline)
        if baseline_errors:
            return list(dict.fromkeys(baseline_errors)), [], 0

    if sheet_name is None:
        sheet_name = (
            prepared_baseline["meta"]["sheet_name"]
            if prepared_baseline is not None
            else DEFAULT_SHEET_NAME
        )

    sheet_name_errors = validate_sheet_name(sheet_name, label="主工作表名")
    if sheet_name_errors:
        return sheet_name_errors, [], 0

    try:
        from openpyxl import load_workbook
    except ImportError:
        return [
            "缺少 openpyxl 依赖，无法读取和校验 .xlsx 文件，请执行: "
            f'pip install -r "{REQUIREMENTS_FILE}"'
        ], [], 0

    ir, parse_errors, warnings = parse_excel_to_ir(file_path, sheet_name=sheet_name)
    expected_stats: dict[str, Any] | None = None
    if ir:
        pending_count = sum(
            1
            for entry in ir.get("traceability") or []
            if entry.get("status") == "待确认"
        )
        expected_stats = compute_case_stats(ir.get("cases") or [], pending_count)

    try:
        workbook = load_workbook(filename=str(file_path), data_only=False)
    except Exception as exc:
        return [f"无法读取 Excel 文件: {exc}"], list(dict.fromkeys(warnings)), 0

    case_count = 0
    try:
        if sheet_name not in workbook.sheetnames:
            return [
                f"工作簿中缺少名为“{sheet_name}”的工作表，当前包含: {workbook.sheetnames}"
            ], list(dict.fromkeys(warnings)), 0

        sheet = workbook[sheet_name]
        if not _cell_text(sheet["A1"].value):
            errors.append("主工作表 A1 标题不能为空。")
        else:
            errors.extend(_title_errors(workbook, sheet))
        _sheet_layout_errors(sheet, len(CASE_HEADERS), "A1:N1", errors, "主工作表")

        has_pending_sheet = "待确认项" in workbook.sheetnames
        expected_sheets = {sheet_name, "生成说明", "需求追溯", "待确认项"}
        if not has_pending_sheet:
            expected_sheets.discard("待确认项")
        unexpected = set(workbook.sheetnames) - expected_sheets
        if unexpected:
            errors.append(f"工作簿包含多余的工作表: {'、'.join(sorted(unexpected))}。")

        if "需求追溯" in workbook.sheetnames:
            traceability_sheet = workbook["需求追溯"]
            if _cell_text(traceability_sheet["A1"].value) != "需求追溯表":
                errors.append("“需求追溯”工作表 A1 标题必须为“需求追溯表”。")
            _sheet_layout_errors(
                traceability_sheet, 5, "A1:E1", errors, "“需求追溯”工作表"
            )
            if _last_data_row(traceability_sheet, 5) < 3:
                errors.append("“需求追溯”工作表至少需要 1 行有效数据。")
        if has_pending_sheet:
            pending_sheet = workbook["待确认项"]
            if _cell_text(pending_sheet["A1"].value) != "待确认项清单":
                errors.append("“待确认项”工作表 A1 标题必须为“待确认项清单”。")
            _sheet_layout_errors(pending_sheet, 6, "A1:F1", errors, "“待确认项”工作表")
            if _last_data_row(pending_sheet, 6) < 3:
                errors.append("“待确认项”工作表至少需要 1 行有效数据，禁止空壳工作表。")

        case_count = _count_case_rows(sheet)
        errors.extend(validate_info_sheet(workbook, case_count, expected_stats=expected_stats))
        _validate_case_list_cells(sheet, errors)
    finally:
        workbook.close()

    errors.extend(parse_errors)
    if ir:
        case_count = len(ir.get("cases") or [])
        errors.extend(validate_baseline(ir))
        if prepared_baseline is not None:
            errors.extend(
                describe_ir_differences(
                    prepared_baseline,
                    ir,
                    "基线 IR",
                    "Excel",
                )
            )
            errors.extend(
                describe_meta_notes_differences(
                    prepared_baseline, ir, "基线 IR", "Excel"
                )
            )
    return list(dict.fromkeys(errors)), list(dict.fromkeys(warnings)), case_count


def validate_excel_file(
    file_path: Path,
    sheet_name: str | None = None,
    baseline: dict[str, Any] | None = None,
) -> list[str]:
    """Validate one workbook, optionally comparing it with a merged IR baseline."""
    return validate_excel_file_with_details(
        file_path, sheet_name=sheet_name, baseline=baseline
    )[0]


def _count_case_rows(ws: Any) -> int:
    return sum(
        1
        for row in range(3, (ws.max_row or 0) + 1)
        if _row_has_content(ws, row, len(CASE_HEADERS))
    )


def main(argv: list[str] | None = None) -> int:
    configure_utf8_stdio()
    parser = argparse.ArgumentParser(
        description="校验自包含 Excel (.xlsx) 测试用例工作簿。"
    )
    parser.add_argument("path", nargs="?", type=Path, help="要校验的 .xlsx 文件路径")
    parser.add_argument("--path", dest="opt_path", type=Path, help="要校验的 .xlsx 文件路径")
    parser.add_argument(
        "--sheet-name",
        default=None,
        help="主工作表名称（默认取基线 meta.sheet_name，没有基线时为“测试用例”）",
    )
    parser.add_argument("--baseline", type=Path, help="可选的合并 IR，用于比对差异")
    args = parser.parse_args(argv)

    if args.path is not None and args.opt_path is not None:
        parser.error("位置参数 path 与 --path 不得同时提供，请只保留一个。")
    target = args.opt_path or args.path
    if target is None:
        parser.error("必须提供 .xlsx 文件路径")

    baseline: dict[str, Any] | None = None
    if args.baseline is not None:
        try:
            baseline = load_baseline_raw(args.baseline)
        except ValueError as exc:
            print(str(exc), file=sys.stderr)
            return 1
        if not isinstance(baseline, dict):
            print("IR 根节点必须是对象。", file=sys.stderr)
            return 1

    errors, warnings, case_count = validate_excel_file_with_details(
        target, sheet_name=args.sheet_name, baseline=baseline
    )
    for warning in warnings:
        print(f"提示：{warning}", file=sys.stderr)
    if errors:
        print(f"Excel 校验失败: 发现 {len(errors)} 处错误:", file=sys.stderr)
        for index, error in enumerate(errors, start=1):
            print(f"{index}. {error}", file=sys.stderr)
        return 1

    print(f"Excel 校验通过: {target}（{case_count} 条用例）")
    return 0


if __name__ == "__main__":
    sys.exit(main())
