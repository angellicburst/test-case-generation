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
    XMIND_DATA_STRUCTURE_VERSION,
    XMIND_LAYOUT_ENGINE_VERSION,
    canonical_tree_order,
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


def _make_topic(
    topic_id: str,
    title: str,
    *,
    structure_class: str | None = None,
    labels: list[str] | None = None,
    notes: str | None = None,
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
    if children:
        topic["children"] = {"attached": children}
    return topic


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
) -> dict[str, Any]:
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
                children=item_topics,
            )
        )

    return _make_topic(
        _deterministic_id("cases", "case", case["id"]),
        f"{case['id']} {case['title']}",
        labels=labels,
        children=field_topics,
    )


def _build_cases_sheet(
    meta: dict[str, Any],
    cases: list[dict[str, Any]],
    traceability: list[dict[str, Any]],
    resolved_sheet: str,
    pending_count: int = 0,
) -> dict[str, Any]:
    trace_order = {entry["id"]: index for index, entry in enumerate(traceability)}
    default_order = len(trace_order)

    tree: dict[str, dict[str, list[dict[str, Any]]]] = {}
    for case in canonical_tree_order(cases):
        module_key = str(case.get("module") or "").strip()
        group_key = str(case.get("group") or "").strip()
        tree.setdefault(module_key, {}).setdefault(group_key, []).append(case)

    module_topics: list[dict[str, Any]] = []
    for module_index, (module, groups) in enumerate(tree.items(), start=1):
        attached: list[dict[str, Any]] = []
        for group_index, group_name in enumerate(
            [name for name in groups if name], start=1
        ):
            case_topics = [
                _build_case_topic(case, trace_order, default_order)
                for case in groups[group_name]
            ]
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
                    children=case_topics,
                )
            )
        attached.extend(
            _build_case_topic(case, trace_order, default_order)
            for case in groups.get("", [])
        )
        module_topics.append(
            _make_topic(
                _deterministic_id("cases", "module", module_index, module),
                module,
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
        children=module_topics,
    )
    return {
        "id": _deterministic_id("sheet", "cases"),
        "class": "sheet",
        "title": resolved_sheet,
        "rootTopic": root_topic,
    }


def _build_traceability_sheet(covered_entries: list[dict[str, Any]]) -> dict[str, Any]:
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
            children=entry_topics,
        ),
    }


def _build_pending_sheet(pending_entries: list[dict[str, Any]]) -> dict[str, Any]:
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
            children=entry_topics,
        ),
    }


def _json_bytes(payload: Any) -> bytes:
    return json.dumps(payload, ensure_ascii=False, separators=(",", ":")).encode("utf-8")


def build_xmind_files(
    ir: dict[str, Any],
    sheet_name: str | None = None,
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
        ),
        _build_traceability_sheet(covered_entries),
    ]
    if pending_entries:
        content_sheets.append(_build_pending_sheet(pending_entries))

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


def build_xmind_bytes(ir: dict[str, Any], sheet_name: str | None = None) -> bytes:
    """Return the complete deterministic ``.xmind`` bytes for ``ir``."""
    return _pack_xmind_entries(build_xmind_files(ir, sheet_name=sheet_name))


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
        for warning in warnings:
            print(f"提示：{warning}", file=sys.stderr)

        resolved_sheet = (
            str(args.sheet_name).strip() if args.sheet_name else ""
        ) or ir["meta"]["sheet_name"]

        output_path.parent.mkdir(parents=True, exist_ok=True)
        xmind_bytes = build_xmind_bytes(ir, sheet_name=resolved_sheet)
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

    print(f"成功生成 XMind 测试用例: {output_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
