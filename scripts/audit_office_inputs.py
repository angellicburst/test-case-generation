#!/usr/bin/env python3
"""Read-only OOXML (.docx / .xlsx) implicit-content and body auditor."""

from __future__ import annotations

import argparse
import json
import posixpath
import stat
import sys
import xml.etree.ElementTree as ET
import zipfile
import zlib
from pathlib import Path
from typing import Any

from validation_utils import configure_utf8_stdio

OLE2_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
MAX_ARCHIVE_ENTRIES = 4096
MAX_ENTRY_BYTES = 16 * 1024 * 1024
MAX_TOTAL_BYTES = 32 * 1024 * 1024
MAX_COMPRESSION_RATIO = 200.0
RATIO_MIN_UNCOMPRESSED = 2 * 1024 * 1024
DECOMPRESS_ERRORS = (zipfile.BadZipFile, zlib.error, RuntimeError, EOFError, OSError)

DEFAULT_MAX_ITEMS = 50
DEFAULT_MAX_CHARS = 300
DEFAULT_MAX_OUTPUT_BYTES = 8192
DEFAULT_BODY_LIMIT = 6000


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _attr(elem: ET.Element, name: str, default: str = "") -> str:
    if name in elem.attrib:
        return elem.attrib[name]
    for key, value in elem.attrib.items():
        if _local(key) == name:
            return value
    return default


def _bad_entry_path(name: str) -> bool:
    if not name or "\x00" in name:
        return True
    if name.startswith(("/", "\\")):
        return True
    normalized = name.replace("\\", "/")
    if ":" in normalized:
        return True
    return ".." in normalized.split("/")


def _normalize_zip_path(name: str) -> str:
    return posixpath.normpath(name.replace("\\", "/"))


def _resolve_rels_target(base_part: str, target: str) -> str:
    clean = target.replace("\\", "/")
    if clean.startswith("/"):
        return posixpath.normpath(clean.lstrip("/"))
    base_dir = posixpath.dirname(base_part)
    return posixpath.normpath(posixpath.join(base_dir, clean))


def _truncate_chars(text: str, max_chars: int | None) -> tuple[str, bool]:
    if max_chars is None or max_chars <= 0 or len(text) <= max_chars:
        return text, False
    return text[:max_chars] + "…", True


def _truncate_utf8_bytes(text: str, max_bytes: int | None) -> tuple[str, int]:
    if max_bytes is None or max_bytes <= 0:
        return text, 0
    raw = text.encode("utf-8")
    if len(raw) <= max_bytes:
        return text, 0
    used = 0
    end_idx = 0
    for idx, ch in enumerate(text):
        ch_len = len(ch.encode("utf-8"))
        if used + ch_len > max_bytes:
            break
        used += ch_len
        end_idx = idx + 1
    return text[:end_idx], len(raw) - used


def _read_ooxml_entries_safe(
    path: Path,
) -> tuple[dict[str, bytes], list[dict[str, Any]], list[str]]:
    """Read XML/rels entries safely; inspect media/embeddings headers without inflating."""
    if not path.exists():
        return {}, [], [f"文件不存在: {path}"]
    if not path.is_file():
        return {}, [], [f"输入路径不是文件: {path}"]
    try:
        with path.open("rb") as handle:
            head = handle.read(8)
    except OSError as exc:
        return {}, [], [f"无法读取文件 {path}（{exc}）"]
    if head.startswith(OLE2_MAGIC):
        return {}, [], [f"不支持二进制 OLE2 或加密包装文件: {path}（请另存为未加密 .docx/.xlsx）"]

    try:
        archive = zipfile.ZipFile(path)
    except DECOMPRESS_ERRORS as exc:
        return {}, [], [f"无法作为 OOXML ZIP 解析文件 {path}（{exc}）"]

    xml_entries: dict[str, bytes] = {}
    binary_headers: list[dict[str, Any]] = []
    with archive:
        infos = archive.infolist()
        if len(infos) > MAX_ARCHIVE_ENTRIES:
            return {}, [], [f"归档条目数 {len(infos)} 超过安全上限 {MAX_ARCHIVE_ENTRIES}: {path}"]
        names = [_normalize_zip_path(info.filename) for info in infos]
        if len(names) != len(set(names)):
            return {}, [], [f"归档包含重复条目，拒绝解析: {path}"]
        for info in infos:
            norm = _normalize_zip_path(info.filename)
            if info.flag_bits & 0x1 or norm in ("EncryptionInfo", "EncryptedPackage"):
                return {}, [], [f"文件已加密，无法审计内容: {path}"]
            if _bad_entry_path(info.filename) or stat.S_ISLNK(info.external_attr >> 16):
                return {}, [], [f"归档包含非法路径条目 {info.filename}: {path}"]

        total = 0
        for info in infos:
            if info.is_dir():
                continue
            norm = _normalize_zip_path(info.filename)
            if "/media/" in f"/{norm}" or "/embeddings/" in f"/{norm}":
                binary_headers.append({"name": norm, "size": info.file_size})
                continue
            if not (norm.endswith(".xml") or norm.endswith(".rels")):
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
                        if size > MAX_ENTRY_BYTES:
                            return {}, [], [f"超出安全限制：{norm} 解压后超过单条上限 16 MiB。"]
                        if total > MAX_TOTAL_BYTES:
                            return {}, [], [f"超出安全限制：{path} XML 总解压体积超过 32 MiB。"]
                        chunks.append(chunk)
            except DECOMPRESS_ERRORS as exc:
                return {}, [], [f"读取归档条目 {norm} 失败（{exc}）: {path}"]
            if (
                info.compress_type != zipfile.ZIP_STORED
                and size > RATIO_MIN_UNCOMPRESSED
                and info.compress_size > 0
                and size / info.compress_size > MAX_COMPRESSION_RATIO
            ):
                return {}, [], [
                    f"超出安全限制：{norm} 压缩比 {size / info.compress_size:.1f} 超过 {MAX_COMPRESSION_RATIO:.0f}。"
                ]
            xml_entries[norm] = b"".join(chunks)
    return xml_entries, binary_headers, []


def _parse_xml(raw: bytes, part_name: str) -> ET.Element:
    try:
        return ET.fromstring(raw)
    except ET.ParseError as exc:
        raise ValueError(f"XML 解析失败 ({part_name}): {exc}") from exc


def _docx_paragraph_text(p_elem: ET.Element) -> str:
    parts: list[str] = []
    for node in p_elem.iter():
        tag = _local(node.tag)
        if tag == "t" and node.text:
            parts.append(node.text)
        elif tag == "tab":
            parts.append("\t")
        elif tag in ("br", "cr"):
            parts.append("\n")
    return "".join(parts).strip()


def _docx_rich_text(container: ET.Element) -> str:
    paragraphs: list[str] = []
    for node in container:
        tag = _local(node.tag)
        if tag == "p":
            txt = _docx_paragraph_text(node)
            if txt:
                paragraphs.append(txt)
        elif tag == "tbl":
            tbl_txt = _docx_table_text(node)
            if tbl_txt:
                paragraphs.append(tbl_txt)
    if paragraphs:
        return "\n".join(paragraphs)
    return _docx_paragraph_text(container)


def _docx_table_text(tbl_elem: ET.Element) -> str:
    rows: list[str] = []
    for tr in tbl_elem:
        if _local(tr.tag) != "tr":
            continue
        cells: list[str] = []
        for tc in tr:
            if _local(tc.tag) != "tc":
                continue
            cell_paras = [
                _docx_paragraph_text(child)
                for child in tc
                if _local(child.tag) == "p"
            ]
            cell_text = " / ".join(p for p in cell_paras if p)
            cells.append(cell_text)
        if any(cells):
            rows.append(" | ".join(cells))
    return "\n".join(rows)


def _audit_docx(
    path: Path,
    xml_entries: dict[str, bytes],
    binary_headers: list[dict[str, Any]],
    *,
    include_body: bool = False,
    offset: int = 0,
    limit: int = DEFAULT_BODY_LIMIT,
) -> dict[str, Any]:
    doc_raw = xml_entries.get("word/document.xml")
    if doc_raw is None:
        raise ValueError(f"无效的 .docx 文件（缺少 word/document.xml）: {path}")
    doc_root = _parse_xml(doc_raw, "word/document.xml")
    body = next((child for child in doc_root if _local(child.tag) == "body"), None)
    if body is None:
        raise ValueError(f"无效的 .docx 文件（缺少 <w:body>）: {path}")

    body_paragraphs = 0
    body_tables = 0
    body_blocks: list[str] = []
    comment_anchors: dict[str, str] = {}
    pending_range_ids: list[str] = []

    for child in body:
        tag = _local(child.tag)
        if tag == "commentRangeStart":
            cid = _attr(child, "id")
            if cid:
                pending_range_ids.append(cid)
        elif tag == "p":
            body_paragraphs += 1
            p_text = _docx_paragraph_text(child)
            if include_body and p_text:
                body_blocks.append(p_text)
            if pending_range_ids and p_text:
                for cid in pending_range_ids:
                    comment_anchors.setdefault(cid, p_text[:60])
                pending_range_ids.clear()
            for node in child.iter():
                if _local(node.tag) == "commentRangeStart":
                    cid = _attr(node, "id")
                    if cid and cid not in comment_anchors:
                        comment_anchors[cid] = p_text[:60]
        elif tag == "tbl":
            body_tables += 1
            tbl_text = _docx_table_text(child)
            if include_body and tbl_text:
                body_blocks.append(tbl_text)
            if pending_range_ids and tbl_text:
                for cid in pending_range_ids:
                    comment_anchors.setdefault(cid, tbl_text[:60])
                pending_range_ids.clear()
            for node in child.iter():
                if _local(node.tag) == "commentRangeStart":
                    cid = _attr(node, "id")
                    if cid and cid not in comment_anchors:
                        comment_anchors[cid] = tbl_text[:60]

    extended_status: dict[str, bool] = {}
    if "word/commentsExtended.xml" in xml_entries:
        ext_root = _parse_xml(
            xml_entries["word/commentsExtended.xml"], "word/commentsExtended.xml"
        )
        for node in ext_root.iter():
            if _local(node.tag) == "commentEx":
                para_id = _attr(node, "paraId") or _attr(node, "id")
                done_val = _attr(node, "done").strip().lower()
                if para_id:
                    extended_status[para_id] = done_val in ("1", "true")

    comments: list[dict[str, Any]] = []
    if "word/comments.xml" in xml_entries:
        c_root = _parse_xml(xml_entries["word/comments.xml"], "word/comments.xml")
        for node in c_root:
            if _local(node.tag) != "comment":
                continue
            cid = _attr(node, "id")
            text = _docx_rich_text(node)
            para_ids = [
                _attr(p, "paraId")
                for p in node.iter()
                if _local(p.tag) == "p" and _attr(p, "paraId")
            ]
            done: bool | None = None
            for pid in para_ids:
                if pid in extended_status:
                    done = extended_status[pid]
                    break
            if done is None and cid in extended_status:
                done = extended_status[cid]
            comments.append(
                {
                    "id": cid,
                    "author": _attr(node, "author"),
                    "date": _attr(node, "date"),
                    "done": done,
                    "anchor": comment_anchors.get(cid, ""),
                    "text": text,
                }
            )

    def _parse_notes(part: str, item_tag: str) -> list[dict[str, str]]:
        notes: list[dict[str, str]] = []
        if part not in xml_entries:
            return notes
        root = _parse_xml(xml_entries[part], part)
        for node in root:
            if _local(node.tag) != item_tag:
                continue
            ntype = _attr(node, "type")
            if ntype in ("separator", "continuationSeparator"):
                continue
            text = _docx_rich_text(node)
            if not text:
                continue
            notes.append({"id": _attr(node, "id"), "text": text})
        return notes

    footnotes = _parse_notes("word/footnotes.xml", "footnote")
    endnotes = _parse_notes("word/endnotes.xml", "endnote")

    media = [item for item in binary_headers if item["name"].startswith("word/media/")]
    embeddings = [
        item for item in binary_headers if item["name"].startswith("word/embeddings/")
    ]

    result: dict[str, Any] = {
        "file": str(path),
        "type": "docx",
        "stats": {"paragraphs": body_paragraphs, "tables": body_tables},
        "comments": comments,
        "footnotes": footnotes,
        "endnotes": endnotes,
        "media": media,
        "embeddings": embeddings,
        "notices": [],
    }
    if media:
        result["notices"].append(
            "含嵌入图片/媒体，无法通过纯文本提取，须视觉或人工核查，不得静默跳过。"
        )
    if embeddings:
        result["notices"].append(
            "含 OLE/内嵌附件，无法通过纯文本或视觉预览读取，须向用户核实内容或索取原件，不得静默跳过。"
        )
    if include_body:
        if offset < 0:
            raise ValueError("--offset 不能为负数。")
        if limit <= 0:
            raise ValueError("--limit 必须为正整数。")
        full_body = "\n".join(body_blocks)
        total_chars = len(full_body)
        text = full_body[offset : offset + limit]
        returned_chars = len(text)
        next_offset = (
            offset + returned_chars
            if (offset + returned_chars) < total_chars
            else None
        )
        result["body_slice"] = {
            "offset": offset,
            "limit": limit,
            "total_chars": total_chars,
            "returned_chars": returned_chars,
            "next_offset": next_offset,
            "offset_exceeds_total": offset > total_chars,
            "text": text,
        }
    return result


def _parse_rels(raw: bytes, rels_part: str) -> dict[str, tuple[str, str]]:
    root = _parse_xml(raw, rels_part)
    mapping: dict[str, tuple[str, str]] = {}
    for node in root:
        if _local(node.tag) != "Relationship":
            continue
        rid = _attr(node, "Id")
        rtype = _attr(node, "Type")
        target = _attr(node, "Target")
        if rid and target:
            mapping[rid] = (rtype, target)
    return mapping


def _xlsx_comment_text(container: ET.Element) -> str:
    parts = [node.text for node in container.iter() if _local(node.tag) == "t" and node.text]
    return "".join(parts).strip()


def _audit_xlsx(
    path: Path,
    xml_entries: dict[str, bytes],
    binary_headers: list[dict[str, Any]],
    *,
    include_body: bool = False,
    offset_explicit: bool = False,
    limit_explicit: bool = False,
) -> dict[str, Any]:
    wb_raw = xml_entries.get("xl/workbook.xml")
    if wb_raw is None:
        raise ValueError(f"无效的 .xlsx 文件（缺少 xl/workbook.xml）: {path}")
    wb_root = _parse_xml(wb_raw, "xl/workbook.xml")

    wb_rels: dict[str, tuple[str, str]] = {}
    if "xl/_rels/workbook.xml.rels" in xml_entries:
        wb_rels = _parse_rels(
            xml_entries["xl/_rels/workbook.xml.rels"], "xl/_rels/workbook.xml.rels"
        )

    sheets: list[dict[str, str]] = []
    part_to_sheet: dict[str, str] = {}
    for node in wb_root.iter():
        if _local(node.tag) != "sheet":
            continue
        name = _attr(node, "name")
        rid = _attr(node, "id")
        target_part = ""
        if rid in wb_rels:
            target_part = _resolve_rels_target("xl/workbook.xml", wb_rels[rid][1])
        sheets.append({"name": name, "part": target_part})
        if target_part:
            sheet_dir = posixpath.dirname(target_part)
            sheet_base = posixpath.basename(target_part)
            rels_part = posixpath.join(sheet_dir, "_rels", f"{sheet_base}.rels")
            if rels_part in xml_entries:
                s_rels = _parse_rels(xml_entries[rels_part], rels_part)
                for _srid, (stype, starget) in s_rels.items():
                    if stype.endswith("/comments") or stype.endswith("/threadedComment") or "comment" in starget.lower():
                        resolved = _resolve_rels_target(target_part, starget)
                        part_to_sheet[resolved] = name

    persons: dict[str, str] = {}
    if "xl/persons/person.xml" in xml_entries:
        p_root = _parse_xml(xml_entries["xl/persons/person.xml"], "xl/persons/person.xml")
        for node in p_root.iter():
            if _local(node.tag) == "person":
                pid = _attr(node, "id")
                display = _attr(node, "displayName") or _attr(node, "userId") or pid
                if pid:
                    persons[pid] = display

    comments: list[dict[str, Any]] = []
    for part_name, raw in sorted(xml_entries.items()):
        if not (part_name.startswith("xl/comments") and part_name.endswith(".xml")):
            continue
        root = _parse_xml(raw, part_name)
        authors: list[str] = [
            (node.text or "").strip()
            for node in root.iter()
            if _local(node.tag) == "author"
        ]
        sheet_name = part_to_sheet.get(part_name, "(未关联工作表)")
        for node in root.iter():
            if _local(node.tag) != "comment":
                continue
            ref = _attr(node, "ref")
            author_idx = _attr(node, "authorId")
            author = ""
            if author_idx.isdigit() and int(author_idx) < len(authors):
                author = authors[int(author_idx)]
            text = _xlsx_comment_text(node)
            comments.append(
                {
                    "sheet": sheet_name,
                    "ref": ref,
                    "kind": "cell_comment",
                    "author": author,
                    "done": None,
                    "text": text,
                }
            )

    for part_name, raw in sorted(xml_entries.items()):
        if not (
            part_name.startswith("xl/threadedComments/") and part_name.endswith(".xml")
        ):
            continue
        root = _parse_xml(raw, part_name)
        sheet_name = part_to_sheet.get(part_name, "(未关联工作表)")
        for node in root.iter():
            if _local(node.tag) != "threadedComment":
                continue
            pid = _attr(node, "personId")
            done_val = _attr(node, "done").strip().lower()
            done: bool | None = (
                done_val in ("1", "true") if done_val else None
            )
            comments.append(
                {
                    "sheet": sheet_name,
                    "ref": _attr(node, "ref"),
                    "kind": "threaded_comment",
                    "author": persons.get(pid, pid),
                    "date": _attr(node, "dT"),
                    "done": done,
                    "text": _xlsx_comment_text(node),
                }
            )

    media = [item for item in binary_headers if item["name"].startswith("xl/media/")]
    embeddings = [
        item for item in binary_headers if item["name"].startswith("xl/embeddings/")
    ]

    result: dict[str, Any] = {
        "file": str(path),
        "type": "xlsx",
        "sheets": [s["name"] for s in sheets],
        "comments": comments,
        "media": media,
        "embeddings": embeddings,
        "notices": [],
    }
    if include_body:
        notice = "--body 仅适用于 .docx 文件，.xlsx 仅输出默认隐含层审计。"
        if offset_explicit or limit_explicit:
            notice += "同时传入的 --offset/--limit 对 .xlsx 无效。"
        result["notices"].append(notice)
    if media:
        result["notices"].append(
            "含嵌入图片/媒体，无法通过纯文本提取，须视觉或人工核查，不得静默跳过。"
        )
    if embeddings:
        result["notices"].append(
            "含 OLE/内嵌附件，无法通过纯文本或视觉预览读取，须向用户核实内容或索取原件，不得静默跳过。"
        )
    return result


def _cap_list(
    items: list[dict[str, Any]],
    *,
    max_items: int | None,
    max_chars: int | None,
) -> tuple[list[dict[str, Any]], int]:
    omitted = 0
    selected = items
    if max_items is not None and max_items >= 0 and len(items) > max_items:
        omitted = len(items) - max_items
        selected = items[:max_items]
    capped: list[dict[str, Any]] = []
    for item in selected:
        copy_item = dict(item)
        if "text" in copy_item and isinstance(copy_item["text"], str):
            copy_item["text"], _ = _truncate_chars(copy_item["text"], max_chars)
        capped.append(copy_item)
    return capped, omitted


def _format_text_report(
    reports: list[dict[str, Any]],
    *,
    max_items: int | None,
    max_chars: int | None,
) -> str:
    lines: list[str] = []
    for rep in reports:
        lines.append(f"=== {rep['type'].upper()} 审计: {rep['file']} ===")
        if rep["type"] == "docx":
            stats = rep["stats"]
            lines.append(
                f"结构统计: 段落 {stats['paragraphs']} 个，表格 {stats['tables']} 个"
            )
            for label, key in (
                ("批注", "comments"),
                ("脚注", "footnotes"),
                ("尾注", "endnotes"),
            ):
                capped, omitted = _cap_list(
                    rep[key], max_items=max_items, max_chars=max_chars
                )
                lines.append(f"{label}（共 {len(rep[key])} 条）:")
                for item in capped:
                    if key == "comments":
                        status = (
                            "已解决"
                            if item.get("done") is True
                            else "未解决"
                            if item.get("done") is False
                            else "状态未知"
                        )
                        anchor = f" | 锚点: {item['anchor']}" if item.get("anchor") else ""
                        lines.append(
                            f"  - [#{item.get('id', '')} {item.get('author', '')} {status}{anchor}] {item.get('text', '')}"
                        )
                    else:
                        lines.append(f"  - [#{item.get('id', '')}] {item.get('text', '')}")
                if omitted:
                    lines.append(
                        f"  ...（剩余 {omitted} 条{label}已省略，可传 --full 或调大 --max-items 查看）"
                    )
        else:
            lines.append(f"工作表: {', '.join(rep['sheets']) or '无'}")
            capped, omitted = _cap_list(
                rep["comments"], max_items=max_items, max_chars=max_chars
            )
            lines.append(f"单元格批注（共 {len(rep['comments'])} 条）:")
            for item in capped:
                status = (
                    " | 已解决"
                    if item.get("done") is True
                    else " | 未解决"
                    if item.get("done") is False
                    else ""
                )
                lines.append(
                    f"  - [{item['sheet']}!{item['ref']} {item.get('author', '')}{status}] {item.get('text', '')}"
                )
            if omitted:
                lines.append(
                    f"  ...（剩余 {omitted} 条批注已省略，可传 --full 或调大 --max-items 查看）"
                )

        if rep["media"]:
            lines.append(f"嵌入媒体（共 {len(rep['media'])} 项，未解压）:")
            for item in rep["media"]:
                lines.append(f"  - {item['name']} ({item['size']} bytes)")
        if rep["embeddings"]:
            lines.append(f"嵌入附件（共 {len(rep['embeddings'])} 项，未解压）:")
            for item in rep["embeddings"]:
                lines.append(f"  - {item['name']} ({item['size']} bytes)")

        for notice in rep.get("notices", []):
            lines.append(f"提示：{notice}")

        if "body_slice" in rep:
            bs = rep["body_slice"]
            if bs["offset_exceeds_total"]:
                heading = (
                    f"--- 正文切片 (offset={bs['offset']}, limit={bs['limit']}, "
                    f"total_chars={bs['total_chars']}, returned_chars=0, "
                    "next_offset=已读完，offset 超过正文总长) ---"
                )
            elif bs["next_offset"] is None:
                heading = (
                    f"--- 正文切片 (offset={bs['offset']}, limit={bs['limit']}, "
                    f"total_chars={bs['total_chars']}, returned_chars={bs['returned_chars']}, "
                    "next_offset=已读完) ---"
                )
            else:
                heading = (
                    f"--- 正文切片 (offset={bs['offset']}, limit={bs['limit']}, "
                    f"total_chars={bs['total_chars']}, returned_chars={bs['returned_chars']}, "
                    f"next_offset={bs['next_offset']}) ---"
                )
            lines.append(heading)
            lines.append(bs["text"])
    return "\n".join(lines)


def audit_files(
    paths: list[Path],
    *,
    include_body: bool = False,
    offset: int = 0,
    limit: int = DEFAULT_BODY_LIMIT,
    offset_explicit: bool = False,
    limit_explicit: bool = False,
) -> tuple[list[dict[str, Any]], list[str]]:
    if include_body:
        if offset < 0:
            raise ValueError("--offset 不能为负数。")
        if limit <= 0:
            raise ValueError("--limit 必须为正整数。")
    reports: list[dict[str, Any]] = []
    errors: list[str] = []
    for path in paths:
        suffix = path.suffix.lower()
        if suffix not in (".docx", ".xlsx"):
            errors.append(f"不支持的文件类型（仅支持 .docx / .xlsx）: {path}")
            continue
        xml_entries, binary_headers, read_errors = _read_ooxml_entries_safe(path)
        if read_errors:
            errors.extend(read_errors)
            continue
        try:
            if suffix == ".docx":
                reports.append(
                    _audit_docx(
                        path,
                        xml_entries,
                        binary_headers,
                        include_body=include_body,
                        offset=offset,
                        limit=limit,
                    )
                )
            else:
                reports.append(
                    _audit_xlsx(
                        path,
                        xml_entries,
                        binary_headers,
                        include_body=include_body,
                        offset_explicit=offset_explicit,
                        limit_explicit=limit_explicit,
                    )
                )
        except ValueError as exc:
            errors.append(str(exc))
    return reports, errors


def main(argv: list[str] | None = None) -> int:
    configure_utf8_stdio()
    parser = argparse.ArgumentParser(
        description="只读审计 .docx/.xlsx 输入材料的批注、脚注、尾注、媒体清单及按需分页正文。"
    )
    parser.add_argument("files", nargs="+", type=Path, help="待审计的 .docx 或 .xlsx 文件路径")
    parser.add_argument("--json", action="store_true", help="以 JSON 格式输出审计结果")
    parser.add_argument(
        "--max-items",
        type=int,
        default=DEFAULT_MAX_ITEMS,
        help=f"每类条目默认最大输出条数（默认 {DEFAULT_MAX_ITEMS}；0 表示仅统计总数不展开明细）",
    )
    parser.add_argument(
        "--max-chars",
        type=int,
        default=DEFAULT_MAX_CHARS,
        help=f"单条文本最大字符数（默认 {DEFAULT_MAX_CHARS}，截断时追加“…”）",
    )
    parser.add_argument(
        "--max-output-bytes",
        type=int,
        default=None,
        help=(
            f"非 --body/--json 文本报告的 UTF-8 字节上限（默认 {DEFAULT_MAX_OUTPUT_BYTES}）；"
            "与 --body/--json 同传一律报错（含同时传 --full），仅在非 --body/--json 文本报告中生效，"
            "--full 时忽略"
        ),
    )
    parser.add_argument(
        "--full",
        action="store_true",
        help="取消 --max-items/--max-chars/--max-output-bytes 上限；不取消 --body 的 --limit 分页窗口",
    )
    parser.add_argument(
        "--body",
        action="store_true",
        help="按需分页输出 .docx 正文与表格文本（仅适用于 .docx，纯标准库零写盘；多文件时各文件独立分页）",
    )
    parser.add_argument(
        "--offset",
        type=int,
        default=None,
        help="--body 分页起始字符偏移（默认 0；仅可与 --body 连用）",
    )
    parser.add_argument(
        "--limit",
        type=int,
        default=None,
        help=f"--body 单页最大返回字符数（默认 {DEFAULT_BODY_LIMIT}；仅可与 --body 连用）",
    )
    args = parser.parse_args(argv)

    if not args.body and (args.offset is not None or args.limit is not None):
        parser.error("--offset / --limit 仅可与 --body 一起使用。")
    if args.max_output_bytes is not None and args.body:
        parser.error(
            "--max-output-bytes 仅适用于非 --body 的文本报告；--body 模式请使用 --offset/--limit 控制单页大小。"
        )
    if args.max_output_bytes is not None and args.json:
        parser.error("--max-output-bytes 仅适用于文本报告，不能与 --json 同时使用。")

    if args.offset is not None and args.offset < 0:
        parser.error("--offset 不能为负数。")
    if args.limit is not None and args.limit <= 0:
        parser.error("--limit 必须为正整数。")
    if args.max_items < 0:
        parser.error("--max-items 不能为负数。")
    if args.max_chars <= 0:
        parser.error("--max-chars 必须为正整数。")
    if args.max_output_bytes is not None and args.max_output_bytes <= 0:
        parser.error("--max-output-bytes 必须为正整数。")

    offset = 0 if args.offset is None else args.offset
    limit = DEFAULT_BODY_LIMIT if args.limit is None else args.limit
    max_bytes = (
        None
        if args.full or args.body or args.json
        else (
            args.max_output_bytes
            if args.max_output_bytes is not None
            else DEFAULT_MAX_OUTPUT_BYTES
        )
    )

    reports, errors = audit_files(
        args.files,
        include_body=args.body,
        offset=offset,
        limit=limit,
        offset_explicit=args.offset is not None,
        limit_explicit=args.limit is not None,
    )
    max_items = None if args.full else args.max_items
    max_chars = None if args.full else args.max_chars

    if reports:
        if args.json:
            json_reports: list[dict[str, Any]] = []
            for rep in reports:
                item_rep = dict(rep)
                for key in ("comments", "footnotes", "endnotes"):
                    if key in item_rep:
                        capped, omitted = _cap_list(
                            item_rep[key], max_items=max_items, max_chars=max_chars
                        )
                        item_rep[key] = capped
                        if omitted:
                            item_rep[f"{key}_omitted"] = omitted
                json_reports.append(item_rep)
            print(json.dumps(json_reports, ensure_ascii=False, indent=2))
        else:
            output = _format_text_report(
                reports, max_items=max_items, max_chars=max_chars
            )
            truncated, remaining = _truncate_utf8_bytes(output, max_bytes)
            if remaining > 0:
                print(truncated)
                print(
                    f"\n...（输出已达 {max_bytes} 字节上限，剩余 {remaining} 字节被截断，可传 --full 或调大 --max-output-bytes 查看）"
                )
            else:
                print(output)

    if errors:
        for err in errors:
            print(f"错误: {err}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
