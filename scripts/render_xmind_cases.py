#!/usr/bin/env python3
"""Render the merged IR into a deterministic modern XMind (.xmind) archive.

The archive is written with ``ZIP_STORED`` and fixed metadata so that two runs
over the same IR are byte-for-byte identical on every platform. Only the
standard library is used; this module never imports ``openpyxl``.
"""

from __future__ import annotations

import argparse
import hashlib
import io
import json
import os
import sys
import tempfile
import zipfile
from pathlib import Path
from typing import Any

from case_baseline import (
    XMIND_BRANCH_FOLDED,
    XMIND_DATA_STRUCTURE_VERSION,
    XMIND_LAYOUT_ENGINE_VERSION,
    XMIND_TASK_ALLOWED_STATUSES,
    XMIND_TASK_EXTENSION_PROVIDER,
    XMIND_TASK_STATUS_DONE,
    XMIND_TASK_STATUS_TODO,
    canonical_tree_order,
    extract_xmind_view_state,
    format_xmind_root_labels,
    load_baseline_raw,
    normalize_baseline,
    prepare_render_ir,
    validate_baseline,
    validate_sheet_name,
)
from validation_utils import (
    commit_files_atomic,
    configure_utf8_stdio,
    is_file_locked_error,
    locked_write_error,
    normalize_list_items,
    readonly_write_error,
    replace_file_atomic,
    sibling_temp_path,
)
from validate_xmind_cases import validate_xmind_file

XMIND_CREATOR_NAME = "test-case-generation"
XMIND_CREATOR_VERSION = "2.0"
XMIND_STRUCTURE_RIGHT = "org.xmind.ui.logic.right"
XMIND_ZIP_DATETIME = (1980, 1, 1, 0, 0, 0)
XMIND_FIELDS = (
    ("前置操作", "pre_operations", True),
    ("测试数据", "test_data", False),
    ("测试步骤", "steps", True),
    ("预期结果", "expected_results", True),
    ("后置操作", "post_operations", False),
)
XMIND_COVERED_FIELDS = ("来源", "定位", "规则", "关联用例")
XMIND_COVERED_KEYS = ("source", "location", "rule", "case_ids")
XMIND_PENDING_FIELDS = ("来源", "定位", "未明确项", "当前测试假设", "确认问题")
XMIND_PENDING_KEYS = ("source", "location", "issue", "assumption", "question")
XMIND_FILE_ORDER = ("content.json", "metadata.json", "manifest.json")


def _deterministic_id(*parts: str | int) -> str:
    """Return a 26-char hex id from an unambiguous JSON array encoding."""
    canonical = json.dumps(
        ["test-case-generation", "xmind", "v1", *parts],
        ensure_ascii=False,
        separators=(",", ":"),
    )
    return hashlib.sha256(canonical.encode("utf-8")).hexdigest()[:26]


def default_xmind_folded_keys(ir: dict[str, Any]) -> set[tuple[str, ...]]:
    """Return the default folded topic keys (all main-sheet case nodes)."""
    return {
        ("main", "case", str(case["id"]))
        for case in ir.get("cases") or []
        if isinstance(case, dict) and case.get("id")
    }


def resolve_preserved_xmind_view_state(
    xmind_path: Path,
    ir: dict[str, Any],
    *,
    sheet_name: str,
    allow_unassigned_title_match: bool = False,
    renumber_mapping: dict[str, str] | None = None,
) -> tuple[dict[str, str] | None, set[tuple[str, ...]] | None, str | None]:
    """Resolve preserved checkbox and fold states when updating an existing XMind file."""
    if not xmind_path.is_file():
        return None, None, None

    view_state = extract_xmind_view_state(xmind_path, sheet_name=sheet_name)
    if not view_state.readable:
        return (
            None,
            None,
            f"既有 XMind 文件无法读取视图状态，本次将按默认勾选与折叠状态生成: {xmind_path}",
        )

    existing_by_id = view_state.task_statuses_by_id
    existing_by_unassigned_title = view_state.task_statuses_by_unassigned_title
    folded_state = view_state.folded_state
    if renumber_mapping:
        remapped_by_id = {
            new_id: existing_by_id[old_id]
            for old_id, new_id in renumber_mapping.items()
            if old_id in existing_by_id
        }
    else:
        remapped_by_id = dict(existing_by_id)

    preserved_task_statuses: dict[str, str] = {}
    for case in ir["cases"]:
        case_id = case["id"]
        if case_id in remapped_by_id:
            preserved_task_statuses[case_id] = remapped_by_id[case_id]
        elif (
            allow_unassigned_title_match
            and case["title"] in existing_by_unassigned_title
        ):
            preserved_task_statuses[case_id] = existing_by_unassigned_title[
                case["title"]
            ]

    preserved_folded_keys: set[tuple[str, ...]] = {
        key
        for key in folded_state.folded_keys
        if not (len(key) >= 2 and key[0] == "main" and key[1] in ("case", "field"))
    }
    if renumber_mapping:
        remapped_known_ids = {
            new_id
            for old_id, new_id in renumber_mapping.items()
            if old_id in folded_state.known_case_ids
        }
        remapped_folded_case_ids = {
            new_id
            for old_id, new_id in renumber_mapping.items()
            if ("main", "case", old_id) in folded_state.folded_keys
        }
        remapped_folded_fields_by_id: dict[str, set[str]] = {}
        for key in folded_state.folded_keys:
            if len(key) == 4 and key[0] == "main" and key[1] == "field":
                old_id, field_label = key[2], key[3]
                if old_id in renumber_mapping:
                    remapped_folded_fields_by_id.setdefault(
                        renumber_mapping[old_id], set()
                    ).add(field_label)
    else:
        remapped_known_ids = set(folded_state.known_case_ids)
        remapped_folded_case_ids = {
            key[2]
            for key in folded_state.folded_keys
            if len(key) == 3 and key[0] == "main" and key[1] == "case"
        }
        remapped_folded_fields_by_id = {}
        for key in folded_state.folded_keys:
            if len(key) == 4 and key[0] == "main" and key[1] == "field":
                remapped_folded_fields_by_id.setdefault(key[2], set()).add(key[3])

    for case in ir["cases"]:
        case_id = case["id"]
        case_title = case["title"]
        if case_id in remapped_known_ids:
            if case_id in remapped_folded_case_ids:
                preserved_folded_keys.add(("main", "case", case_id))
            for field_label in remapped_folded_fields_by_id.get(case_id, ()):
                preserved_folded_keys.add(("main", "field", case_id, field_label))
        elif (
            allow_unassigned_title_match
            and case_title in folded_state.known_unassigned_titles
        ):
            if case_title in folded_state.folded_unassigned_cases:
                preserved_folded_keys.add(("main", "case", case_id))
            for unassigned_title, field_label in folded_state.folded_unassigned_fields:
                if unassigned_title == case_title:
                    preserved_folded_keys.add(("main", "field", case_id, field_label))
        else:
            # Brand-new case not present in the existing XMind archive defaults to folded.
            preserved_folded_keys.add(("main", "case", case_id))

    return preserved_task_statuses, preserved_folded_keys, None


def _make_topic(
    topic_id: str,
    title: str,
    *,
    structure_class: str | None = None,
    labels: list[str] | None = None,
    notes: str | None = None,
    folded: bool = False,
    task_status: str | None = None,
    children: list[dict[str, Any]] | None = None,
) -> dict[str, Any]:
    """Build a topic node with a fixed key order (root and children alike)."""
    topic: dict[str, Any] = {"id": topic_id, "class": "topic", "title": title}
    if structure_class:
        topic["structureClass"] = structure_class
    if labels:
        topic["labels"] = labels
    if notes:
        topic["notes"] = {"plain": {"content": notes}}
    if folded and children:
        topic["branch"] = XMIND_BRANCH_FOLDED
    if task_status is not None:
        if task_status not in XMIND_TASK_ALLOWED_STATUSES:
            raise ValueError(f"非法 XMind 任务状态: {task_status!r}")
        topic["extensions"] = [
            {
                "provider": XMIND_TASK_EXTENSION_PROVIDER,
                "content": {"status": task_status},
            }
        ]
    if children:
        topic["children"] = {"attached": children}
    return topic


def _resolve_task_status(
    case_id: str, case_task_statuses: dict[str, str] | None
) -> str:
    if not case_task_statuses:
        return XMIND_TASK_STATUS_TODO
    return case_task_statuses.get(case_id, XMIND_TASK_STATUS_TODO)


def _rollup_task_status(child_statuses: list[str]) -> str:
    if child_statuses and all(
        status == XMIND_TASK_STATUS_DONE for status in child_statuses
    ):
        return XMIND_TASK_STATUS_DONE
    return XMIND_TASK_STATUS_TODO


def _format_root_notes(coverage: str, notes: str) -> str:
    coverage = coverage.strip()
    notes = notes.strip()
    if coverage and notes:
        return f"【覆盖范围】\n{coverage}\n\n【补充说明】\n{notes}"
    if coverage:
        return f"【覆盖范围】\n{coverage}"
    if notes:
        return f"【补充说明】\n{notes}"
    return ""


def _render_items(items: list[str]) -> list[str]:
    if len(items) == 1:
        return [items[0]]
    return [f"{index}. {item}" for index, item in enumerate(items, start=1)]


def _build_case_topic(
    case: dict[str, Any],
    trace_order: dict[str, int],
    default_order: int,
    *,
    task_status: str = XMIND_TASK_STATUS_TODO,
    folded_keys: set[tuple[str, ...]] | None = None,
) -> dict[str, Any]:
    folded = folded_keys or set()
    sorted_refs = sorted(
        case["traceability_refs"],
        key=lambda ref: trace_order.get(ref, default_order),
    )
    labels = [
        case["type"],
        case["polarity"],
        case["priority"],
        case["design_method"],
        f"追溯: {'、'.join(sorted_refs)}",
    ]

    field_topics: list[dict[str, Any]] = []
    for label, key, required in XMIND_FIELDS:
        # Reuse the shared normalizer so Markdown/Excel/XMind agree.
        items = normalize_list_items(case.get(key))
        if not items and not required:
            continue
        item_topics = [
            _make_topic(
                _deterministic_id(
                    "cases", "case", case["id"], "field", label, "item", index
                ),
                title,
            )
            for index, title in enumerate(_render_items(items), start=1)
        ]
        field_topics.append(
            _make_topic(
                _deterministic_id("cases", "case", case["id"], "field", label),
                label,
                folded=("main", "field", case["id"], label) in folded,
                children=item_topics,
            )
        )

    return _make_topic(
        _deterministic_id("cases", "case", case["id"]),
        f"{case['id']} {case['title']}",
        labels=labels,
        folded=("main", "case", case["id"]) in folded,
        task_status=task_status,
        children=field_topics,
    )


def _build_cases_sheet(
    meta: dict[str, Any],
    cases: list[dict[str, Any]],
    traceability: list[dict[str, Any]],
    resolved_sheet: str,
    pending_count: int = 0,
    case_task_statuses: dict[str, str] | None = None,
    folded_keys: set[tuple[str, ...]] | None = None,
) -> dict[str, Any]:
    folded = folded_keys or set()
    trace_order = {entry["id"]: index for index, entry in enumerate(traceability)}
    default_order = len(trace_order)

    tree: dict[str, dict[str, list[dict[str, Any]]]] = {}
    for case in canonical_tree_order(cases):
        module_key = str(case.get("module") or "").strip()
        group_key = str(case.get("group") or "").strip()
        tree.setdefault(module_key, {}).setdefault(group_key, []).append(case)

    module_topics: list[dict[str, Any]] = []
    module_statuses: list[str] = []
    for module_index, (module, groups) in enumerate(tree.items(), start=1):
        attached: list[dict[str, Any]] = []
        module_child_statuses: list[str] = []
        for group_index, group_name in enumerate(
            [name for name in groups if name], start=1
        ):
            case_topics: list[dict[str, Any]] = []
            group_case_statuses: list[str] = []
            for case in groups[group_name]:
                status = _resolve_task_status(case["id"], case_task_statuses)
                group_case_statuses.append(status)
                case_topics.append(
                    _build_case_topic(
                        case,
                        trace_order,
                        default_order,
                        task_status=status,
                        folded_keys=folded,
                    )
                )
            group_status = _rollup_task_status(group_case_statuses)
            module_child_statuses.append(group_status)
            attached.append(
                _make_topic(
                    _deterministic_id(
                        "cases",
                        "module",
                        module_index,
                        "group",
                        group_index,
                        group_name,
                    ),
                    group_name,
                    folded=("main", "group", module, group_name) in folded,
                    task_status=group_status,
                    children=case_topics,
                )
            )
        for case in groups.get("", []):
            status = _resolve_task_status(case["id"], case_task_statuses)
            module_child_statuses.append(status)
            attached.append(
                _build_case_topic(
                    case,
                    trace_order,
                    default_order,
                    task_status=status,
                    folded_keys=folded,
                )
            )
        module_status = _rollup_task_status(module_child_statuses)
        module_statuses.append(module_status)
        module_topics.append(
            _make_topic(
                _deterministic_id("cases", "module", module_index, module),
                module,
                folded=("main", "module", module) in folded,
                task_status=module_status,
                children=attached,
            )
        )

    root_title = meta["title"] or (
        f"测试用例 - {meta['release_date']} - [{meta['requirement_name']}]"
    )
    root_topic = _make_topic(
        _deterministic_id("cases", "root"),
        root_title,
        structure_class=XMIND_STRUCTURE_RIGHT,
        labels=format_xmind_root_labels(cases, pending_count),
        notes=_format_root_notes(meta.get("coverage", ""), meta.get("notes", "")),
        folded=("main", "root") in folded,
        task_status=_rollup_task_status(module_statuses),
        children=module_topics,
    )
    return {
        "id": _deterministic_id("sheet", "cases"),
        "class": "sheet",
        "title": resolved_sheet,
        "rootTopic": root_topic,
    }


def _build_traceability_sheet(
    covered_entries: list[dict[str, Any]],
    *,
    folded_keys: set[tuple[str, ...]] | None = None,
) -> dict[str, Any]:
    folded = folded_keys or set()
    if any(entry.get("status") != "已覆盖" for entry in covered_entries):
        raise ValueError("需求追溯画布只能包含状态为“已覆盖”的追溯条目。")
    entry_topics = []
    for entry in covered_entries:
        trace_id = str(entry.get("id") or "")
        fields = []
        for label, key in zip(XMIND_COVERED_FIELDS, XMIND_COVERED_KEYS):
            if key == "case_ids":
                value = "、".join(
                    str(case_id).strip()
                    for case_id in entry.get("case_ids") or []
                    if str(case_id).strip()
                )
            else:
                value = str(entry.get(key) or "")
            fields.append(
                _make_topic(
                    _deterministic_id("trace", "entry", trace_id, "field", key),
                    f"{label}: {value}",
                )
            )
        entry_topics.append(
            _make_topic(
                _deterministic_id("trace", "entry", trace_id),
                trace_id,
                labels=["已覆盖"],
                folded=("trace", "entry", trace_id) in folded,
                children=fields,
            )
        )
    return {
        "id": _deterministic_id("sheet", "traceability"),
        "class": "sheet",
        "title": "需求追溯",
        "rootTopic": _make_topic(
            _deterministic_id("trace", "root"),
            "需求追溯表",
            structure_class=XMIND_STRUCTURE_RIGHT,
            labels=[f"已覆盖: {len(covered_entries)} 条"],
            folded=("trace", "root") in folded,
            children=entry_topics,
        ),
    }


def _build_pending_sheet(
    pending_entries: list[dict[str, Any]],
    *,
    folded_keys: set[tuple[str, ...]] | None = None,
) -> dict[str, Any]:
    folded = folded_keys or set()
    if not pending_entries:
        raise ValueError("待确认项画布不能为空。")
    if any(entry.get("status") != "待确认" for entry in pending_entries):
        raise ValueError("待确认项画布只能包含状态为“待确认”的追溯条目。")
    entry_topics = []
    for entry in pending_entries:
        trace_id = str(entry.get("id") or "")
        fields = [
            _make_topic(
                _deterministic_id("pending", "entry", trace_id, "field", key),
                f"{label}: {str(entry.get(key) or '')}",
            )
            for label, key in zip(XMIND_PENDING_FIELDS, XMIND_PENDING_KEYS)
        ]
        entry_topics.append(
            _make_topic(
                _deterministic_id("pending", "entry", trace_id),
                trace_id,
                labels=["待确认"],
                folded=("pending", "entry", trace_id) in folded,
                children=fields,
            )
        )
    return {
        "id": _deterministic_id("sheet", "pending"),
        "class": "sheet",
        "title": "待确认项",
        "rootTopic": _make_topic(
            _deterministic_id("pending", "root"),
            "待确认项清单",
            structure_class=XMIND_STRUCTURE_RIGHT,
            labels=[f"待确认: {len(pending_entries)} 条"],
            folded=("pending", "root") in folded,
            children=entry_topics,
        ),
    }


def _json_bytes(payload: Any) -> bytes:
    return json.dumps(payload, ensure_ascii=False, separators=(",", ":")).encode("utf-8")


def build_xmind_files(
    ir: dict[str, Any],
    sheet_name: str | None = None,
    *,
    case_task_statuses: dict[str, str] | None = None,
    folded_keys: set[tuple[str, ...]] | frozenset[tuple[str, ...]] | None = None,
) -> dict[str, bytes]:
    """Build the ordered ``.xmind`` archive entries for ``ir``."""
    errors = validate_baseline(ir)
    if errors:
        raise ValueError("IR 校验失败:\n" + "\n".join(errors))
    payload = normalize_baseline(ir)
    resolved_sheet = (str(sheet_name).strip() if sheet_name else "") or payload["meta"][
        "sheet_name"
    ]
    sheet_errors = validate_sheet_name(resolved_sheet, label="主画布名")
    if sheet_errors:
        raise ValueError("\n".join(sheet_errors))

    normalized_task_statuses: dict[str, str] | None = None
    if case_task_statuses is not None:
        if not isinstance(case_task_statuses, dict):
            raise ValueError("case_task_statuses 必须为字典。")
        normalized_task_statuses = {}
        for case_id, status in case_task_statuses.items():
            if not isinstance(status, str) or status not in XMIND_TASK_ALLOWED_STATUSES:
                raise ValueError(
                    f"用例 {case_id} 的 XMind 任务状态非法: {status!r}（仅允许 todo 或 done）。"
                )
            normalized_task_statuses[str(case_id)] = status

    if folded_keys is None:
        effective_folded_keys = default_xmind_folded_keys(payload)
    else:
        if not isinstance(folded_keys, (set, frozenset)):
            raise ValueError("folded_keys 必须为集合（set 或 frozenset）。")
        effective_folded_keys = set()
        for key in folded_keys:
            if (
                not isinstance(key, tuple)
                or not key
                or any(not isinstance(part, str) for part in key)
            ):
                raise ValueError(f"非法 XMind 折叠节点键: {key!r}")
            effective_folded_keys.add(key)

    covered_entries = [
        entry for entry in payload["traceability"] if entry.get("status") == "已覆盖"
    ]
    pending_entries = [
        entry for entry in payload["traceability"] if entry.get("status") == "待确认"
    ]

    content_sheets: list[dict[str, Any]] = [
        _build_cases_sheet(
            payload["meta"],
            payload["cases"],
            payload["traceability"],
            resolved_sheet,
            len(pending_entries),
            case_task_statuses=normalized_task_statuses,
            folded_keys=effective_folded_keys,
        ),
        _build_traceability_sheet(
            covered_entries,
            folded_keys=effective_folded_keys,
        ),
    ]
    if pending_entries:
        content_sheets.append(
            _build_pending_sheet(
                pending_entries,
                folded_keys=effective_folded_keys,
            )
        )

    metadata = {
        "dataStructureVersion": XMIND_DATA_STRUCTURE_VERSION,
        "layoutEngineVersion": XMIND_LAYOUT_ENGINE_VERSION,
        "creator": {"name": XMIND_CREATOR_NAME, "version": XMIND_CREATOR_VERSION},
        "activeSheetId": content_sheets[0]["id"],
    }
    manifest = {"file-entries": {"content.json": {}, "metadata.json": {}}}
    return {
        "content.json": _json_bytes(content_sheets),
        "metadata.json": _json_bytes(metadata),
        "manifest.json": _json_bytes(manifest),
    }


def _pack_xmind_entries(entries: dict[str, bytes]) -> bytes:
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w") as archive:
        for name in entries:
            info = zipfile.ZipInfo(filename=name, date_time=XMIND_ZIP_DATETIME)
            info.compress_type = zipfile.ZIP_STORED
            info.create_system = 3
            info.external_attr = 0o644 << 16
            archive.writestr(info, entries[name])
    return buffer.getvalue()


def build_xmind_bytes(
    ir: dict[str, Any],
    sheet_name: str | None = None,
    *,
    case_task_statuses: dict[str, str] | None = None,
    folded_keys: set[tuple[str, ...]] | frozenset[tuple[str, ...]] | None = None,
) -> bytes:
    """Return the complete deterministic ``.xmind`` bytes for ``ir``."""
    return _pack_xmind_entries(
        build_xmind_files(
            ir,
            sheet_name=sheet_name,
            case_task_statuses=case_task_statuses,
            folded_keys=folded_keys,
        )
    )


def save_xmind_atomic(xmind_files_or_bytes: dict[str, bytes] | bytes, path: Path) -> None:
    """Write ``.xmind`` bytes through a sibling temp file and an atomic replace."""
    if isinstance(xmind_files_or_bytes, dict):
        data = _pack_xmind_entries(xmind_files_or_bytes)
    else:
        data = bytes(xmind_files_or_bytes)
    path = Path(path)
    fd, temp_name = tempfile.mkstemp(
        prefix=f".{path.stem}.", suffix=path.suffix or ".xmind", dir=str(path.parent)
    )
    os.close(fd)
    try:
        Path(temp_name).write_bytes(data)
        replace_file_atomic(temp_name, path)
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


def main(argv: list[str] | None = None) -> int:
    configure_utf8_stdio()
    parser = argparse.ArgumentParser(description="将合并 IR 渲染为 XMind 测试用例。")
    parser.add_argument("--baseline", required=True, help="合并 IR JSON 路径")
    parser.add_argument("--output", required=True, help="输出 .xmind 文件路径")
    parser.add_argument("--sheet-name", default=None, help="主画布名称")
    parser.add_argument("--force", action="store_true", help="输出文件已存在时确认覆盖")
    parser.add_argument(
        "--reset-xmind-state",
        action="store_true",
        help="覆盖既有 .xmind 时清空勾选进度并恢复默认折叠状态",
    )
    args = parser.parse_args(argv)

    output_path = Path(args.output).expanduser().resolve()
    if output_path.exists() and output_path.is_dir():
        print("输出路径必须是文件路径，不能是目录。", file=sys.stderr)
        return 1
    if output_path.exists() and not args.force:
        print(
            f"输出文件已存在: {output_path}。确认覆盖后请追加 --force。",
            file=sys.stderr,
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

        resolved_sheet = (
            str(args.sheet_name).strip() if args.sheet_name else ""
        ) or ir["meta"]["sheet_name"]

        output_path.parent.mkdir(parents=True, exist_ok=True)
        preserved_task_statuses: dict[str, str] | None = None
        preserved_folded_keys: set[tuple[str, ...]] | None = None
        if output_path.is_file() and not args.reset_xmind_state:
            preserved_task_statuses, preserved_folded_keys, view_warning = (
                resolve_preserved_xmind_view_state(
                    output_path,
                    ir,
                    sheet_name=resolved_sheet,
                )
            )
            if view_warning:
                warnings.append(view_warning)
        xmind_bytes = build_xmind_bytes(
            ir,
            sheet_name=resolved_sheet,
            case_task_statuses=preserved_task_statuses,
            folded_keys=preserved_folded_keys,
        )
        temp = sibling_temp_path(output_path)
        save_xmind_atomic(xmind_bytes, temp)
        xmind_errors = validate_xmind_file(temp, sheet_name=resolved_sheet)
        if xmind_errors:
            print("\n".join(xmind_errors), file=sys.stderr)
            return 1
        commit_errors = commit_files_atomic([(output_path, temp)])
        if commit_errors:
            print("\n".join(commit_errors), file=sys.stderr)
            return 1
        committed = True
    except (OSError, RuntimeError, ValueError) as exc:
        print(str(exc), file=sys.stderr)
        return 1
    finally:
        if temp is not None and not committed:
            try:
                Path(temp).unlink(missing_ok=True)
            except OSError:
                pass

    for warning in warnings:
        print(f"提示：{warning}", file=sys.stderr)
    print(f"成功生成 XMind 测试用例: {output_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
