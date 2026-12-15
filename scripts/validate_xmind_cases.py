#!/usr/bin/env python3
"""Validate a self-contained modern XMind (.xmind) test-case archive.

The validator enforces the strict package contract (exactly three archive
entries), canvas/topic integrity, field and enum rules, and then re-parses the
archive into the merged IR for the full business/traceability validation. Only
the standard library is used; this module never imports ``openpyxl``.
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any

from case_baseline import (
    XMIND_ALLOWED_ENTRIES,
    XMIND_BRANCH_FOLDED,
    XMIND_DATA_STRUCTURE_VERSION,
    XMIND_LAYOUT_ENGINE_VERSION,
    XMIND_MAX_TOPIC_DEPTH,
    XMIND_TASK_ALLOWED_STATUSES,
    XMIND_TASK_EXTENSION_PROVIDER,
    XMIND_TASK_STATUS_DONE,
    XMIND_TASK_STATUS_TODO,
    _looks_like_case_node,
    _parse_xmind_from_content,
    _topic_attached_children,
    describe_ir_differences,
    describe_meta_notes_differences,
    load_baseline_raw,
    normalize_meta,
    prepare_baseline_for_comparison,
    read_xmind_archive_safe,
    validate_baseline,
    validate_sheet_name,
)
from validation_utils import configure_utf8_stdio

DEFAULT_SHEET_NAME = "测试用例"


def _dedupe(errors: list[str]) -> list[str]:
    return list(dict.fromkeys(errors))


def _decode_json(
    entries: dict[str, bytes],
    name: str,
    expected_type: type,
    errors: list[str],
) -> Any:
    raw = entries.get(name)
    if raw is None:
        errors.append(f"归档缺少必需文件: {name}。")
        return None
    try:
        text = raw.decode("utf-8")
    except UnicodeDecodeError as exc:
        errors.append(f"{name} 不是合法的 UTF-8 文本（{exc}）。")
        return None
    try:
        payload = json.loads(text)
    except json.JSONDecodeError as exc:
        errors.append(f"{name} JSON 格式错误（{exc}）。")
        return None
    except RecursionError:
        errors.append(f"{name} 嵌套层级过深，无法解析。")
        return None
    if not isinstance(payload, expected_type):
        type_name = "数组" if expected_type is list else "对象"
        errors.append(f"{name} 根节点必须为{type_name}。")
        return None
    return payload


def _validate_xmind_archive_structure(
    entries: dict[str, bytes], errors: list[str]
) -> tuple[list[Any] | None, dict[str, Any] | None, dict[str, Any] | None]:
    """Check the strict 3-file whitelist, JSON shapes and metadata consistency."""
    names = set(entries)
    missing = XMIND_ALLOWED_ENTRIES - names
    extra = names - XMIND_ALLOWED_ENTRIES
    if missing:
        errors.append(f"归档缺少必需文件: {'、'.join(sorted(missing))}。")
    if extra:
        errors.append(
            f"归档包含多余文件: {'、'.join(sorted(extra))}。"
            "（若由 XMind 客户端另存产生，可使用 sync_artifacts.py --from-xmind 规范化）"
        )

    content_sheets = _decode_json(entries, "content.json", list, errors)
    metadata = _decode_json(entries, "metadata.json", dict, errors)
    manifest = _decode_json(entries, "manifest.json", dict, errors)

    if content_sheets is not None and not content_sheets:
        errors.append("content.json 必须包含至少 1 个画布。")
        content_sheets = None

    if manifest is not None:
        extra_top = set(manifest) - {"file-entries"}
        if extra_top:
            errors.append(
                "manifest.json 顶层仅允许 file-entries，发现多余键: "
                f"{'、'.join(sorted(extra_top))}。"
            )
        file_entries = manifest.get("file-entries")
        if not isinstance(file_entries, dict):
            errors.append("manifest.json 的 file-entries 必须为对象。")
        else:
            keys = set(file_entries)
            if keys != {"content.json", "metadata.json"}:
                errors.append(
                    "manifest.json 的 file-entries 键必须恰好为 "
                    "content.json 与 metadata.json。"
                )
            if any(not isinstance(value, dict) for value in file_entries.values()):
                errors.append("manifest.json 的 file-entries 值必须均为对象。")

    if metadata is not None:
        extra_top = set(metadata) - {
            "dataStructureVersion",
            "layoutEngineVersion",
            "creator",
            "activeSheetId",
        }
        if extra_top:
            errors.append(
                "metadata.json 仅允许 dataStructureVersion、layoutEngineVersion、"
                "creator 与 activeSheetId，发现多余键: "
                f"{'、'.join(sorted(extra_top))}。"
            )
        for key, expected in (
            ("dataStructureVersion", XMIND_DATA_STRUCTURE_VERSION),
            ("layoutEngineVersion", XMIND_LAYOUT_ENGINE_VERSION),
        ):
            if metadata.get(key) != expected:
                errors.append(
                    f'metadata.json 的 {key} 必须为 "{expected}"。'
                    "（可使用 sync_artifacts.py --from-xmind 或 render_cases.py 重新生成规范归档）"
                )
        creator = metadata.get("creator")
        if not isinstance(creator, dict):
            errors.append("metadata.json 的 creator 必须为对象。")
        else:
            extra_creator = set(creator) - {"name", "version"}
            if extra_creator:
                errors.append(
                    "metadata.json 的 creator 仅允许 name 与 version，发现多余键: "
                    f"{'、'.join(sorted(extra_creator))}。"
                )
            for key in ("name", "version"):
                value = creator.get(key)
                if not isinstance(value, str) or not value.strip():
                    errors.append(f"metadata.json 的 creator.{key} 必须为非空字符串。")
        active_id = metadata.get("activeSheetId")
        if not isinstance(active_id, str) or not active_id.strip():
            errors.append("metadata.json 的 activeSheetId 必须为非空字符串。")
        elif content_sheets is not None:
            first = content_sheets[0]
            if not isinstance(first, dict) or first.get("id") != active_id:
                errors.append("metadata.json 的 activeSheetId 必须等于主画布的 id。")

    return content_sheets, metadata, manifest


def _validate_sheet_inventory(
    sheets: list[Any], sheet_name: str, errors: list[str]
) -> None:
    titles: list[str] = []
    for index, sheet in enumerate(sheets, start=1):
        if not isinstance(sheet, dict):
            errors.append(f"第 {index} 个画布必须为对象。")
            continue
        if sheet.get("class") != "sheet":
            errors.append(f"第 {index} 个画布必须包含 \"class\": \"sheet\"。")
        title = sheet.get("title")
        if not isinstance(title, str) or not title.strip():
            errors.append(f"第 {index} 个画布的 title 必须为非空字符串。")
            continue
        titles.append(title.strip())

    if sheet_name not in titles:
        errors.append(f"缺少名为“{sheet_name}”的主画布。")
    if "需求追溯" not in titles:
        errors.append("缺少“需求追溯”画布。")

    duplicates = sorted({title for title in titles if titles.count(title) > 1})
    if duplicates:
        errors.append(f"画布名称重复: {'、'.join(duplicates)}。")

    allowed = {sheet_name, "需求追溯", "待确认项"}
    unexpected = [title for title in dict.fromkeys(titles) if title not in allowed]
    if unexpected:
        errors.append(f"包含多余画布: {'、'.join(unexpected)}。")

    if "待确认项" in titles:
        pending_sheet = next(
            (
                sheet
                for sheet in sheets
                if isinstance(sheet, dict)
                and str(sheet.get("title") or "").strip() == "待确认项"
            ),
            None,
        )
        if isinstance(pending_sheet, dict):
            root_topic = pending_sheet.get("rootTopic")
            attached = (
                _topic_attached_children(root_topic, "", [])
                if isinstance(root_topic, dict)
                else []
            )
            if not attached:
                errors.append("“待确认项”画布不得为没有记录的空白画布。")


def _validate_topics_integrity(sheets: list[Any], errors: list[str]) -> None:
    seen_ids: set[str] = set()

    def register(value: Any, context: str) -> str | None:
        if not isinstance(value, str) or not value.strip():
            errors.append(f"{context}的 id 必须为非空字符串。")
            return None
        if value in seen_ids:
            errors.append(f"{context}的 id 重复: {value}。")
            return None
        seen_ids.add(value)
        return value

    def walk(topic: Any, context: str, depth: int) -> None:
        if not isinstance(topic, dict):
            errors.append(f"{context}必须为对象。")
            return
        if depth > XMIND_MAX_TOPIC_DEPTH:
            errors.append(
                f"{context}的主题嵌套深度超过 {XMIND_MAX_TOPIC_DEPTH} 层上限。"
            )
            return
        register(topic.get("id"), context)
        if topic.get("class") != "topic":
            errors.append(f"{context}必须包含 \"class\": \"topic\"。")
        title = topic.get("title")
        if not isinstance(title, str) or not title.strip():
            errors.append(f"{context}的 title 必须为非空字符串。")
        children_error_start = len(errors)
        attached = _topic_attached_children(topic, context, errors)
        if "branch" in topic:
            branch_value = topic.get("branch")
            if branch_value != XMIND_BRANCH_FOLDED:
                errors.append(
                    f'{context}的 branch 字段仅允许 "{XMIND_BRANCH_FOLDED}"，'
                    f"实际为 {branch_value!r}。"
                    "（可使用 sync_artifacts.py --from-xmind 规范化）"
                )
            elif not attached and len(errors) == children_error_start:
                errors.append(
                    f"{context}没有子主题，不得设置折叠状态。"
                    "（可使用 sync_artifacts.py --from-xmind 规范化）"
                )
        for child in attached:
            walk(child, f"{context}的子主题", depth + 1)

    for index, sheet in enumerate(sheets, start=1):
        if not isinstance(sheet, dict):
            continue
        register(sheet.get("id"), f"第 {index} 个画布")
        if "rootTopic" in sheet:
            walk(sheet.get("rootTopic"), f"第 {index} 个画布的根主题", 1)


def _expected_task_rollup(statuses: list[str]) -> str:
    if statuses and all(status == XMIND_TASK_STATUS_DONE for status in statuses):
        return XMIND_TASK_STATUS_DONE
    return XMIND_TASK_STATUS_TODO


def _read_strict_task_extension(
    topic: dict[str, Any],
    context: str,
    errors: list[str],
    *,
    required: bool,
) -> str | None:
    raw_extensions = topic.get("extensions")
    if raw_extensions is None:
        if required:
            errors.append(
                f"{context}缺少原生待办复选框扩展 {XMIND_TASK_EXTENSION_PROVIDER}。"
                "（可使用 sync_artifacts.py --from-xmind 或 render_cases.py 重新生成规范归档）"
            )
        return None
    if not isinstance(raw_extensions, list):
        errors.append(
            f"{context}的 extensions 必须为数组。"
            "（可使用 sync_artifacts.py --from-xmind 规范化）"
        )
        return None

    task_entries: list[dict[str, Any]] = []
    for entry in raw_extensions:
        if not isinstance(entry, dict):
            errors.append(
                f"{context}的 extensions 项必须为对象。"
                "（可使用 sync_artifacts.py --from-xmind 规范化）"
            )
            continue
        if entry.get("provider") == XMIND_TASK_EXTENSION_PROVIDER:
            task_entries.append(entry)

    if not required:
        if task_entries:
            errors.append(
                f"{context}不得包含原生待办复选框扩展 {XMIND_TASK_EXTENSION_PROVIDER}。"
                "（可使用 sync_artifacts.py --from-xmind 规范化）"
            )
        return None

    if not task_entries:
        errors.append(
            f"{context}缺少原生待办复选框扩展 {XMIND_TASK_EXTENSION_PROVIDER}。"
            "（可使用 sync_artifacts.py --from-xmind 或 render_cases.py 重新生成规范归档）"
        )
        return None
    if len(task_entries) > 1:
        errors.append(
            f"{context}包含重复的 {XMIND_TASK_EXTENSION_PROVIDER} 扩展。"
            "（可使用 sync_artifacts.py --from-xmind 规范化）"
        )
        return None

    entry = task_entries[0]
    extra_entry = set(entry) - {"provider", "content"}
    if extra_entry:
        errors.append(
            f"{context}的 {XMIND_TASK_EXTENSION_PROVIDER} 扩展仅允许 provider 与 content，"
            f"发现多余键: {'、'.join(sorted(extra_entry))}。"
            "（可使用 sync_artifacts.py --from-xmind 规范化）"
        )
    content = entry.get("content")
    if not isinstance(content, dict):
        errors.append(
            f"{context}的 {XMIND_TASK_EXTENSION_PROVIDER} 扩展 content 必须为对象。"
            "（可使用 sync_artifacts.py --from-xmind 规范化）"
        )
        return None
    extra_content = set(content) - {"status"}
    if extra_content:
        errors.append(
            f"{context}的 {XMIND_TASK_EXTENSION_PROVIDER} 扩展 content 仅允许 status，"
            f"发现多余键: {'、'.join(sorted(extra_content))}。"
            "（可使用 sync_artifacts.py --from-xmind 规范化）"
        )
    status = content.get("status")
    if not isinstance(status, str) or status not in XMIND_TASK_ALLOWED_STATUSES:
        errors.append(
            f'{context}的 {XMIND_TASK_EXTENSION_PROVIDER} 任务状态必须为 "todo" 或 "done"。'
            "（可使用 sync_artifacts.py --from-xmind 规范化）"
        )
        return None
    return status


def _validate_no_task_extension_subtree(
    topic: Any,
    context: str,
    errors: list[str],
    depth: int = 1,
) -> None:
    if depth > XMIND_MAX_TOPIC_DEPTH or not isinstance(topic, dict):
        return
    _read_strict_task_extension(topic, context, errors, required=False)
    for child in _topic_attached_children(topic, "", []):
        child_label = str(child.get("title") or "").strip() or "未命名子主题"
        _validate_no_task_extension_subtree(
            child, f"{context}的子主题“{child_label}”", errors, depth + 1
        )


def _validate_task_extensions(
    sheets: list[Any], sheet_name: str, errors: list[str]
) -> None:
    for sheet in sheets:
        if not isinstance(sheet, dict):
            continue
        title = str(sheet.get("title") or "").strip()
        root_topic = sheet.get("rootTopic")
        if not isinstance(root_topic, dict):
            continue
        if title != sheet_name:
            sheet_label = title or "未命名画布"
            _validate_no_task_extension_subtree(
                root_topic, f"“{sheet_label}”画布根主题", errors
            )
            continue

        root_status = _read_strict_task_extension(
            root_topic, "主画布根主题", errors, required=True
        )
        module_statuses: list[str] = []
        modules_complete = True
        for module_topic in _topic_attached_children(root_topic, "", []):
            module_label = str(module_topic.get("title") or "").strip() or "未命名模块"
            module_status = _read_strict_task_extension(
                module_topic, f"模块“{module_label}”", errors, required=True
            )
            if module_status is None:
                modules_complete = False
            else:
                module_statuses.append(module_status)

            module_child_statuses: list[str] = []
            module_children_complete = True
            for node in _topic_attached_children(module_topic, "", []):
                node_label = str(node.get("title") or "").strip() or "未命名节点"
                labels = node.get("labels")
                if isinstance(labels, list) and labels:
                    case_status = _read_strict_task_extension(
                        node, f"用例“{node_label}”", errors, required=True
                    )
                    if case_status is None:
                        module_children_complete = False
                    else:
                        module_child_statuses.append(case_status)
                    for field_topic in _topic_attached_children(node, "", []):
                        field_label = (
                            str(field_topic.get("title") or "").strip() or "未命名字段"
                        )
                        _validate_no_task_extension_subtree(
                            field_topic,
                            f"用例“{node_label}”的字段“{field_label}”",
                            errors,
                        )
                elif _looks_like_case_node(node):
                    module_children_complete = False
                else:
                    group_status = _read_strict_task_extension(
                        node, f"子模块“{node_label}”", errors, required=True
                    )
                    if group_status is None:
                        module_children_complete = False
                    else:
                        module_child_statuses.append(group_status)

                    group_case_statuses: list[str] = []
                    group_cases_complete = True
                    for case_topic in _topic_attached_children(node, "", []):
                        case_labels = case_topic.get("labels")
                        if not (isinstance(case_labels, list) and case_labels):
                            group_cases_complete = False
                            continue
                        case_label = (
                            str(case_topic.get("title") or "").strip() or "未命名用例"
                        )
                        case_status = _read_strict_task_extension(
                            case_topic, f"用例“{case_label}”", errors, required=True
                        )
                        if case_status is None:
                            group_cases_complete = False
                        else:
                            group_case_statuses.append(case_status)
                        for field_topic in _topic_attached_children(
                            case_topic, "", []
                        ):
                            field_label = (
                                str(field_topic.get("title") or "").strip()
                                or "未命名字段"
                            )
                            _validate_no_task_extension_subtree(
                                field_topic,
                                f"用例“{case_label}”的字段“{field_label}”",
                                errors,
                            )
                    if (
                        group_status is not None
                        and group_cases_complete
                        and group_case_statuses
                    ):
                        expected_group = _expected_task_rollup(group_case_statuses)
                        if group_status != expected_group:
                            errors.append(
                                f'子模块“{node_label}”的任务汇总状态应为 "{expected_group}"，'
                                f'实际为 "{group_status}"。'
                                "（可使用 sync_artifacts.py --from-xmind 刷新规范归档）"
                            )

            if (
                module_status is not None
                and module_children_complete
                and module_child_statuses
            ):
                expected_module = _expected_task_rollup(module_child_statuses)
                if module_status != expected_module:
                    errors.append(
                        f'模块“{module_label}”的任务汇总状态应为 "{expected_module}"，'
                        f'实际为 "{module_status}"。'
                        "（可使用 sync_artifacts.py --from-xmind 刷新规范归档）"
                    )

        if root_status is not None and modules_complete and module_statuses:
            expected_root = _expected_task_rollup(module_statuses)
            if root_status != expected_root:
                errors.append(
                    f'主画布根主题的任务汇总状态应为 "{expected_root}"，'
                    f'实际为 "{root_status}"。'
                    "（可使用 sync_artifacts.py --from-xmind 刷新规范归档）"
                )


def validate_xmind_file_with_details(
    file_path: Path,
    sheet_name: str = "测试用例",
    baseline: dict[str, Any] | None = None,
) -> tuple[dict[str, Any], list[str], list[str]]:
    """Validate one archive and return ``(parsed_ir, deduped_errors, deduped_warnings)``."""
    file_path = Path(file_path)
    errors: list[str] = []
    warnings: list[str] = []
    if not file_path.is_file():
        return {}, [f"文件不存在: {file_path}"], []
    sheet_errors = validate_sheet_name(sheet_name, label="主画布名")
    if sheet_errors:
        return {}, _dedupe(sheet_errors), []

    entries, errors = read_xmind_archive_safe(file_path)
    if errors:
        # Never continue into parsing after an archive failure.
        return {}, _dedupe(errors), []

    content_sheets, metadata, manifest = _validate_xmind_archive_structure(
        entries, errors
    )
    if content_sheets is None or metadata is None or manifest is None:
        # Short-circuit when any parsed structure is unavailable.
        return {}, _dedupe(errors), []

    _validate_sheet_inventory(content_sheets, sheet_name, errors)
    _validate_topics_integrity(content_sheets, errors)
    _validate_task_extensions(content_sheets, sheet_name, errors)

    ir, parse_errors, parse_warnings, _sheet_titles = _parse_xmind_from_content(
        content_sheets, sheet_name=sheet_name, strict_count=True
    )
    errors.extend(parse_errors)
    warnings.extend(parse_warnings)
    if ir:
        errors.extend(validate_baseline(ir))
        if baseline is not None:
            prepared, preparation_errors = prepare_baseline_for_comparison(baseline)
            errors.extend(preparation_errors)
            if prepared:
                errors.extend(
                    describe_ir_differences(
                        prepared,
                        ir,
                        "基线 IR",
                        "XMind",
                    )
                )
                errors.extend(
                    describe_meta_notes_differences(
                        prepared, ir, "基线 IR", "XMind"
                    )
                )
    return ir, _dedupe(errors), _dedupe(warnings)


def validate_xmind_file_with_ir(
    file_path: Path,
    sheet_name: str = "测试用例",
    baseline: dict[str, Any] | None = None,
) -> tuple[dict[str, Any], list[str]]:
    """Validate one archive and return ``(parsed_ir, deduped_errors)``."""
    ir, errors, _warnings = validate_xmind_file_with_details(
        file_path, sheet_name=sheet_name, baseline=baseline
    )
    return ir, errors


def validate_xmind_file(
    file_path: Path,
    sheet_name: str = "测试用例",
    baseline: dict[str, Any] | None = None,
) -> list[str]:
    """Validate one ``.xmind`` archive without an external baseline."""
    return validate_xmind_file_with_ir(
        file_path, sheet_name=sheet_name, baseline=baseline
    )[1]


def main(argv: list[str] | None = None) -> int:
    configure_utf8_stdio()
    parser = argparse.ArgumentParser(
        description="校验自包含的现代 XMind (.xmind) 测试用例归档。"
    )
    parser.add_argument("path", nargs="?", type=Path, help="要校验的 .xmind 文件路径")
    parser.add_argument(
        "--path", dest="opt_path", type=Path, help="要校验的 .xmind 文件路径"
    )
    parser.add_argument(
        "--sheet-name",
        default=None,
        help="主画布名称（默认取基线 meta.sheet_name，没有基线时为“测试用例”）",
    )
    parser.add_argument("--baseline", help="用于比对的基线 IR JSON 路径")
    args = parser.parse_args(argv)

    if args.path is not None and args.opt_path is not None:
        parser.error("位置参数 path 与 --path 不得同时提供，请只保留一个。")
    target = args.opt_path or args.path
    if target is None:
        parser.error("必须提供 .xmind 文件路径")

    baseline: dict[str, Any] | None = None
    if args.baseline:
        try:
            baseline = load_baseline_raw(args.baseline)
        except ValueError as exc:
            print(str(exc), file=sys.stderr)
            return 1

    sheet_name = args.sheet_name
    if sheet_name is None:
        sheet_name = (
            normalize_meta(baseline.get("meta"))["sheet_name"]
            if isinstance(baseline, dict)
            else DEFAULT_SHEET_NAME
        )

    ir, errors, warnings = validate_xmind_file_with_details(
        target, sheet_name=sheet_name, baseline=baseline
    )
    for warning in warnings:
        print(f"提示：{warning}", file=sys.stderr)
    if errors:
        print(f"XMind 校验失败: 发现 {len(errors)} 处错误:", file=sys.stderr)
        for index, error in enumerate(errors, start=1):
            print(f"{index}. {error}", file=sys.stderr)
        return 1

    print(f"XMind 校验通过: {target}（{len(ir['cases'])} 条用例）")
    return 0


if __name__ == "__main__":
    sys.exit(main())
