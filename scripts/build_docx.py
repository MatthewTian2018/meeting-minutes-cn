#!/usr/bin/env python3
"""Build a Chinese official-style meeting-minutes DOCX from validated JSON.

The builder is intentionally deterministic: content is supplied as typed blocks,
and numbering / indentation / fonts / page numbers are applied here rather than
by the language model. It never appends a fixed chapter or invents meeting facts.
"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
import tempfile
import unicodedata
from datetime import date
from pathlib import Path
from typing import Any

from console import configure_console

try:
    from docx import Document
    from docx.enum.style import WD_STYLE_TYPE
    from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Mm, Pt, Twips
except ModuleNotFoundError as exc:  # pragma: no cover - dependency guard
    configure_console()
    raise SystemExit(
        "缺少 python-docx。请先安装 python-docx（建议 1.2.0 或兼容版本）后重试。"
    ) from exc

from font_detection import REQUIRED_FONTS, inspect_required_fonts
from review_schema import NEXT_STEPS_HEADING, next_steps_blocks, normalize_gaps, normalize_review


SCHEMA_VERSION = 1
SCHEMA_VERSION_V2 = 2
V2_TOP_KEYS = {"schema_version", "minutes", "review", "gaps"}
NEXT_STEPS_TYPE = "next_steps"
CLOSING_FIELDS = {
    "recorder": "记录",
    "reviewer": "审核",
    "attendees": "参会",
    "to": "主送",
    "cc": "抄送",
}
CLOSING_PREFIX = re.compile(r"^(" + "|".join(CLOSING_FIELDS.values()) + r")\s*[：:]")
CLOSING_LINE_PT = 28.0
BODY_INDEX_RE = re.compile(r"^body\[(\d+)\]")
FONT_TITLE = "方正小标宋简体"
FONT_HEITI = "黑体"
FONT_KAI = "楷体_GB2312"
FONT_FANGSONG = "仿宋_GB2312"
FONT_SONG = "宋体"

# Page geometry: A4 with the margins from the format brief.
PAGE_WIDTH_MM = 210.0
PAGE_HEIGHT_MM = 297.0
TOP_MARGIN_MM = 37.0
BOTTOM_MARGIN_MM = 37.0
LEFT_MARGIN_MM = 28.0
RIGHT_MARGIN_MM = 28.0
FOOTER_DISTANCE_MM = 25.0
MARGIN_TOLERANCE_MM = 1.0
DEFAULT_LINE_SPACING_PT = 28.5
MIN_LINE_SPACING_PT = 20.0
MAX_LINE_SPACING_PT = 36.0

BODY_SIZE_PT = 16.0
TITLE_SIZE_PT = 22.0
TABLE_TITLE_SIZE_PT = 14.0
TABLE_TEXT_SIZE_PT = 12.0
COMMENT_SIZE_PT = 10.5
PAGE_NUMBER_SIZE_PT = 14.0

PARAGRAPH_FIRST_LINE_CHARS = 2
ATTACHMENT_FIRST_LINE_CHARS = (2, 5)  # first line: 附件：1.xxx; rest: 2.xxx
TITLE_ROLES = ("title", "title_kind", "title_date")
FORBIDDEN_MINUTES_WORD = re.compile(r"关[\s\u200b-\u200d\ufeff]*于")

STYLE_NAMES = {
    "title": "MM Title",
    "title_kind": "MM Title Kind",
    "title_date": "MM Title Date",
    "h1": "MM Heading 1",
    "h2": "MM Heading 2",
    "h3": "MM Heading 3",
    "h4": "MM Heading 4",
    "h5": "MM Heading 5",
    "paragraph": "MM Body",
    "table_caption": "MM Table Caption",
    "table_text": "MM Table Text",
    "attachments_first": "MM Attachment First",
    "attachments_rest": "MM Attachment Rest",
    "signature": "MM Signature",
    "closing": "MM Closing",
}
ALLOWED_ROLES = set(STYLE_NAMES)
ALLOWED_TYPES = {
    "paragraph",
    "h1",
    "h2",
    "h3",
    "h4",
    "h5",
    "table",
    "attachments",
    "signature",
}
INLINE_TYPES = {"paragraph", "h1", "h2", "h3", "h4", "h5"}
CIRCLED_NUMBERS = [chr(0x2460 + i) for i in range(20)]
CIRCLED_NUMBER_SET = set(CIRCLED_NUMBERS)

# A heading that already begins with a hand-written number would be numbered twice.
HEADING_PREFIX_RE = re.compile(
    r"^\s*(?:[一二三四五六七八九十百零〇]+、|"
    r"（[一二三四五六七八九十百零〇]+）|"
    r"\([一二三四五六七八九十百零〇]+\)|"
    r"\d+\s*[、.．]|"
    r"（\d+）|"
    r"\(\d+\)|"
    r"[①-⑳])"
)
ATTACHMENT_PREFIX_RE = re.compile(
    r"^\s*(?:\d+\s*[、.．]|（\d+）|\(\d+\)|[①-⑳])\s*"
)

# Obvious unresolved placeholders are rejected before a final document is built.
PLACEHOLDER_PATTERNS = [
    re.compile(r"【[^】]*(?:待[^】]*|补充|确认|填写|占位|此处)[^】]*】"),
    re.compile(
        r"\[[^\]]*(?:TODO|TBD|待[^\]]*|填写|补充|确认|占位)[^\]]*\]",
        re.IGNORECASE,
    ),
    re.compile(r"\{\{[^{}]*\}\}"),
    re.compile(r"\b(?:TODO|TBD|FIXME)\b", re.IGNORECASE),
    re.compile(r"_{3,}"),
    re.compile(r"(?<![A-Za-z])[Xx]{4,}(?![A-Za-z])"),
]

# Chinese full-width parentheses (preferred) or ASCII parentheses mark explanatory
# notes inside normal body paragraphs. Parentheses in headings are ordinary text.
COMMENT_RE = re.compile(r"（[^（）]*）|\([^()]*\)")


class InputError(ValueError):
    """Raised when the minutes JSON fails validation."""

    def __init__(self, errors: list[str]):
        self.errors = list(errors)
        super().__init__("\n".join(self.errors))


class BuildError(RuntimeError):
    """Raised when a document cannot be built safely."""

    def __init__(self, message: str, *, details: list[str] | None = None):
        self.details = details or []
        super().__init__(message)


class _DuplicateKeyError(ValueError):
    pass


def _reject_duplicate_keys(pairs: list[tuple[str, Any]]) -> dict[str, Any]:
    result: dict[str, Any] = {}
    for key, value in pairs:
        if key in result:
            raise _DuplicateKeyError(f"重复的 JSON 键：{key}")
        result[key] = value
    return result


def find_placeholder(text: str) -> str | None:
    """Return the first obvious placeholder token, if present."""
    for pattern in PLACEHOLDER_PATTERNS:
        match = pattern.search(text)
        if match:
            return match.group(0)
    return None


def _clean_single_line(
    value: Any,
    path: str,
    errors: list[str],
    *,
    check_placeholder: bool = True,
) -> str:
    if not isinstance(value, str):
        errors.append(f"{path}：必须是字符串")
        return ""
    text = unicodedata.normalize("NFC", value).strip()
    if not text:
        errors.append(f"{path}：不能为空")
        return ""
    if "\n" in text or "\r" in text:
        errors.append(f"{path}：此处只允许单行文本；多个段落请拆成多个块")
    if any(ord(ch) < 32 for ch in text):
        errors.append(f"{path}：不能包含制表符或其他控制字符")
    if FORBIDDEN_MINUTES_WORD.search(text):
        errors.append(f"{path}：会议纪要全文禁止使用“关于”，请按原意改写")
    if check_placeholder:
        token = find_placeholder(text)
        if token:
            errors.append(f"{path}：存在未处理占位内容 {token!r}；请先与用户确认后再生成")
    return text


def _clean_cell(
    value: Any,
    path: str,
    errors: list[str],
) -> str:
    if not isinstance(value, str):
        errors.append(f"{path}：必须是字符串")
        return ""
    text = unicodedata.normalize("NFC", value).replace("\r\n", "\n").replace("\r", "\n").strip()
    if not text:
        errors.append(f"{path}：不能为空")
        return ""
    if any(ord(ch) < 32 and ch != "\n" for ch in text):
        errors.append(f"{path}：不能包含制表符或其他控制字符")
    if any(not line.strip() for line in text.split("\n")):
        errors.append(f"{path}：表格单元格内不能有空白行")
    if FORBIDDEN_MINUTES_WORD.search(text):
        errors.append(f"{path}：会议纪要全文禁止使用“关于”，请按原意改写")
    token = find_placeholder(text)
    if token:
        errors.append(f"{path}：存在未处理占位内容 {token!r}；请先与用户确认后再生成")
    return text


def _meeting_date(value: Any, path: str, errors: list[str]) -> str:
    """Normalize the meeting day independently of the optional signature date."""
    text = value.strip() if isinstance(value, str) else ""
    match = (
        re.fullmatch(r"([0-9]{4})([0-9]{2})([0-9]{2})", text)
        or re.fullmatch(r"([0-9]{4})年([0-9]{1,2})月([0-9]{1,2})日", text)
        or re.fullmatch(r"([0-9]{4})-([0-9]{2})-([0-9]{2})", text)
    )
    if not match:
        errors.append(f"{path}：请提供会议召开日期，如 20261226、2026年12月26日或 2026-12-26")
        return ""
    try:
        day = date(*map(int, match.groups()))
    except ValueError:
        errors.append(f"{path}：会议召开日期不是有效的日历日期")
        return ""
    if not 1900 <= day.year <= 2999:
        errors.append(f"{path}：年份超出合理范围（1900—2999）")
        return ""
    return day.strftime("%Y%m%d")


def _validate_date(value: Any, path: str, errors: list[str]) -> str:
    if not isinstance(value, str):
        errors.append(f"{path}：必须是字符串，例如 2026年12月25日")
        return ""
    text = unicodedata.normalize("NFC", value).strip()
    match = re.fullmatch(r"(\d{4})年(\d{1,2})月(\d{1,2})日", text)
    if not match:
        errors.append(f"{path}：成文日期须为“YYYY年M月D日”，例如 2026年12月25日")
        return text
    year, month, day = (int(part) for part in match.groups())
    if not 1900 <= year <= 2999:
        errors.append(f"{path}：年份超出合理范围（1900—2999）")
        return text
    try:
        date(year, month, day)
    except ValueError:
        errors.append(f"{path}：不是有效的日历日期")
        return text
    token = find_placeholder(text)
    if token:
        errors.append(f"{path}：存在未处理占位内容 {token!r}")
    return f"{year}年{month}月{day}日"


def _is_v2(data: Any) -> bool:
    if not isinstance(data, dict):
        return False
    version = data.get("schema_version")
    return type(version) is int and version == SCHEMA_VERSION_V2


def normalize_document(data: Any) -> tuple[dict[str, Any] | None, list[str]]:
    """Validate raw JSON (v1 or v2) and return the normalized minutes document.

    For v2 input only the ``minutes`` part is returned, with any
    ``next_steps`` block already expanded into an h1 and paragraphs. It
    is a v1-shaped document (``schema_version`` 1), so re-normalizing it, as
    ``create_document`` does, is idempotent and both versions build alike.
    """
    if _is_v2(data):
        document, errors = normalize_v2_document(data)
        return (document["minutes"], []) if document is not None else (None, errors)
    return _normalize_v1(data)


def normalize_v2_document(data: Any) -> tuple[dict[str, Any] | None, list[str]]:
    """Validate a v2 document: minutes (v1 shape + next_steps), review, gaps."""
    if not isinstance(data, dict):
        return None, ["输入数据顶层必须是 JSON 对象"]
    errors: list[str] = []
    unknown = sorted(set(data) - V2_TOP_KEYS)
    if unknown:
        errors.append(f"顶层存在未知字段：{', '.join(unknown)}")
    if not _is_v2(data):
        errors.append(f"schema_version：v2 文档必须为整数 {SCHEMA_VERSION_V2}")

    raw_review = data.get("review")
    review: dict[str, Any] | None = None
    if raw_review is not None:
        actions_only = isinstance(raw_review, dict) and set(raw_review) == {"actions"}
        review, review_errors = normalize_review(raw_review, full=not actions_only)
        errors.extend(review_errors)
    gaps, gap_errors = normalize_gaps(data.get("gaps"))
    errors.extend(gap_errors)

    minutes = data.get("minutes")
    if not isinstance(minutes, dict):
        errors.append("minutes：必须是包含 title 与 body 的对象")
        return None, errors
    unknown_minutes = sorted(set(minutes) - {"title", "meeting_date", "body", "closing"})
    if unknown_minutes:
        errors.append(f"minutes：未知字段 {', '.join(unknown_minutes)}")

    body = minutes.get("body")
    origins: list[str] | None = None
    if isinstance(body, list):
        body, origins = _expand_next_steps(body, raw_review, review, errors)

    review_date = (review or {}).get("meeting", {}).get("date")
    normalized_minutes, minutes_errors = _normalize_v1({
        "schema_version": SCHEMA_VERSION,
        "title": minutes.get("title"),
        "meeting_date": minutes.get("meeting_date", review_date),
        "body": body,
        "closing": minutes.get("closing", {}),
    })
    if normalized_minutes and "meeting_date" in minutes and review_date is not None:
        other_day = _meeting_date(review_date, "review.meeting.date", errors)
        if other_day and normalized_minutes["meeting_date"] != other_day:
            errors.append("minutes.meeting_date 与 review.meeting.date 不一致，请核实会议召开日期")
    errors.extend(f"minutes.{_relabel(error, origins)}" for error in minutes_errors)
    if errors or normalized_minutes is None:
        return None, errors
    return {"minutes": normalized_minutes, "review": review, "gaps": gaps}, []


def _expand_next_steps(
    body: list[Any], raw_review: Any, review: dict[str, Any] | None, errors: list[str]
) -> tuple[list[Any], list[str] | None]:
    """Replace the ``next_steps`` block with its h1 and one paragraph per action.

    Also returns, for every expanded block, the label of the block the model
    wrote, so later v1 errors point at the JSON rather than the expansion.
    """
    positions = [
        index for index, block in enumerate(body)
        if isinstance(block, dict) and block.get("type") == NEXT_STEPS_TYPE
    ]
    if not positions:
        return body, None
    if len(positions) > 1:
        errors.append("minutes.body：next_steps 最多出现一次；全部行动项都放进同一个“下一步计划”")
    for index, block in enumerate(body):
        if (
            isinstance(block, dict)
            and block.get("type") in {"h1", "h2", "h3", "h4", "h5"}
            and isinstance(block.get("text"), str)
            and block["text"].strip() == NEXT_STEPS_HEADING
        ):
            errors.append(
                f"minutes.body[{index}]：next_steps 会自动生成标题“{NEXT_STEPS_HEADING}”，删除这个同名标题"
            )
    raw_actions = raw_review.get("actions") if isinstance(raw_review, dict) else None
    expanded: list[Any] = []
    origins: list[str] = []
    for index, block in enumerate(body):
        if index not in positions:
            expanded.append(block)
            origins.append(f"body[{index}]")
            continue
        extra = sorted(set(block) - {"type"})
        if extra:
            errors.append(
                f"minutes.body[{index}]：next_steps 只允许 type 字段，未知字段 {', '.join(extra)}"
            )
        if not raw_actions:
            errors.append(f"minutes.body[{index}]：next_steps 需要 review.actions 中至少一条行动项")
        if review is not None and review["actions"] and not extra:
            generated = next_steps_blocks(review["actions"])
            expanded.extend(generated)
            origins.append(f"body[{index}]（next_steps 标题）")
            origins.extend(
                f"body[{index}]（next_steps 第 {number} 条行动项）" for number in range(1, len(generated))
            )
        else:
            # Keep the document shape (it still has its h1); it is invalid anyway.
            expanded.append({"type": "h1", "text": NEXT_STEPS_HEADING})
            origins.append(f"body[{index}]")
    return expanded, origins


def _relabel(error: str, origins: list[str] | None) -> str:
    match = BODY_INDEX_RE.match(error)
    if origins is None or match is None or int(match.group(1)) >= len(origins):
        return error
    return origins[int(match.group(1))] + error[match.end():]


def _normalize_closing(raw: Any, blocks: list[dict[str, Any]], errors: list[str]) -> dict[str, str]:
    """Collect final roster lines from legacy drafts and normalize explicit fields."""
    if not isinstance(raw, dict):
        errors.append("closing：必须是对象")
        raw = {}
    unknown = sorted(set(raw) - CLOSING_FIELDS.keys())
    if unknown:
        errors.append(f"closing：未知字段 {', '.join(unknown)}")
    values = dict(raw)
    by_label = {label: key for key, label in CLOSING_FIELDS.items()}
    # Legacy drafts sometimes put the roster just before attachments or the signature.
    for index in reversed(range(len(blocks))):
        block = blocks[index]
        if block["type"] in {"attachments", "signature"}:
            continue
        if block["type"] != "paragraph":
            break
        text = block["text"]
        prefix = CLOSING_PREFIX.match(text)
        if not prefix:
            break
        key = by_label[prefix[1]]
        if key in values:
            errors.append(f"closing.{key}：文末“{prefix[1]}”重复填写，请只保留一处")
        values[key] = text[prefix.end():]
        blocks.pop(index)

    closing = {}
    for key in CLOSING_FIELDS:
        path = f"closing.{key}"
        value = values.get(key, "待明确")
        if isinstance(value, list):
            if not value:
                errors.append(f"{path}：名单不能为空，未知时请写“待明确”")
            names = [_clean_single_line(name, f"{path}[{i}]", errors) for i, name in enumerate(value)]
        else:
            names = [_clean_single_line(value, path, errors)]
        if any(CLOSING_PREFIX.match(name) for name in names):
            errors.append(f"{path}：只填写内容，文末标签由脚本生成")
        closing[key] = "、".join(names)
    return closing


def _normalize_v1(data: Any) -> tuple[dict[str, Any] | None, list[str]]:
    """Validate a v1 minutes document, including its optional closing data."""
    errors: list[str] = []
    if not isinstance(data, dict):
        return None, ["输入数据顶层必须是 JSON 对象"]

    allowed_top = {"schema_version", "title", "meeting_date", "body", "closing"}
    unknown = sorted(set(data) - allowed_top)
    if unknown:
        errors.append(f"顶层存在未知字段：{', '.join(unknown)}")
    version = data.get("schema_version", SCHEMA_VERSION)
    if type(version) is not int or version != SCHEMA_VERSION:
        errors.append(f"schema_version：仅支持整数 {SCHEMA_VERSION} 或 {SCHEMA_VERSION_V2}")

    title = _clean_single_line(data.get("title"), "title", errors)
    if (len(title) < 2 or not title.endswith("会") or "会议纪要" in title
            or "*" in title or len(title.splitlines()) != 1):
        errors.append("title：只填写以“会”结尾的具体会议名称，不写“会议纪要”、日期或星号")
    if _visual_width(title) > 38:
        errors.append("title：会议名称需在一行内排完，请缩短至 19 个全角字符以内")
    meeting_date = _meeting_date(data.get("meeting_date"), "meeting_date", errors)
    raw_body = data.get("body")
    blocks: list[dict[str, Any]] = []
    if not isinstance(raw_body, list) or not raw_body:
        errors.append("body：必须是非空数组")
        raw_body = []
    elif len(raw_body) > 1000:
        errors.append("body：块数量超过 1000，请拆分或精简")

    h1_count = 0

    for index, raw in enumerate(raw_body):
        base = f"body[{index}]"
        if not isinstance(raw, dict):
            errors.append(f"{base}：必须是对象")
            continue
        block_type = raw.get("type")
        if block_type not in ALLOWED_TYPES:
            allowed = "、".join(sorted(ALLOWED_TYPES))
            errors.append(f"{base}.type：未知块类型 {block_type!r}，只允许 {allowed}")
            continue

        if block_type in INLINE_TYPES:
            unknown_fields = sorted(set(raw) - {"type", "text"})
            if unknown_fields:
                errors.append(f"{base}：未知字段 {', '.join(unknown_fields)}")
            text = _clean_single_line(raw.get("text"), f"{base}.text", errors)
            if block_type.startswith("h") and HEADING_PREFIX_RE.match(text):
                errors.append(
                    f"{base}.text：标题不要手写编号（如“一、”“（一）”“1.”）；编号由生成器自动添加"
                )
            if block_type == "h1":
                h1_count += 1
            blocks.append({"type": block_type, "text": text})
            continue

        if block_type == "table":
            unknown_fields = sorted(set(raw) - {"type", "title", "columns", "rows", "alignments"})
            if unknown_fields:
                errors.append(f"{base}：未知字段 {', '.join(unknown_fields)}")
            table_title = _clean_single_line(raw.get("title"), f"{base}.title", errors)
            columns_raw = raw.get("columns")
            columns: list[str] = []
            if not isinstance(columns_raw, list) or not columns_raw:
                errors.append(f"{base}.columns：必须是非空数组")
            else:
                if len(columns_raw) > 8:
                    errors.append(f"{base}.columns：最多支持 8 列")
                for col_index, col in enumerate(columns_raw):
                    columns.append(_clean_single_line(col, f"{base}.columns[{col_index}]", errors))
                if len(set(columns)) != len(columns):
                    errors.append(f"{base}.columns：列名不能重复")

            rows_raw = raw.get("rows")
            rows: list[list[str]] = []
            if not isinstance(rows_raw, list) or not rows_raw:
                errors.append(f"{base}.rows：必须是非空数组")
            else:
                if len(rows_raw) > 200:
                    errors.append(f"{base}.rows：最多支持 200 行，请精简或拆分")
                for row_index, row in enumerate(rows_raw):
                    if not isinstance(row, list):
                        errors.append(f"{base}.rows[{row_index}]：必须是数组")
                        continue
                    if len(row) != len(columns):
                        errors.append(
                            f"{base}.rows[{row_index}]：单元格数量（{len(row)}）必须等于列数（{len(columns)}）"
                        )
                        continue
                    cells = [
                        _clean_cell(cell, f"{base}.rows[{row_index}][{col_index}]", errors)
                        for col_index, cell in enumerate(row)
                    ]
                    rows.append(cells)

            alignments: list[str] | None = None
            if "alignments" in raw:
                alignments_raw = raw["alignments"]
                if not isinstance(alignments_raw, list) or len(alignments_raw) != len(columns):
                    errors.append(f"{base}.alignments：必须是长度等于列数的数组")
                else:
                    valid_alignments = {"left", "center", "right"}
                    if any(not isinstance(item, str) or item not in valid_alignments for item in alignments_raw):
                        errors.append(f"{base}.alignments：每个值只能是 left、center、right")
                    else:
                        alignments = list(alignments_raw)

            table_block: dict[str, Any] = {
                "type": "table",
                "title": table_title,
                "columns": columns,
                "rows": rows,
            }
            if alignments is not None:
                table_block["alignments"] = alignments
            blocks.append(table_block)
            continue

        if block_type == "attachments":
            unknown_fields = sorted(set(raw) - {"type", "items"})
            if unknown_fields:
                errors.append(f"{base}：未知字段 {', '.join(unknown_fields)}")
            items_raw = raw.get("items")
            items: list[str] = []
            if not isinstance(items_raw, list) or not items_raw:
                errors.append(f"{base}.items：必须是非空数组")
            else:
                if len(items_raw) > 50:
                    errors.append(f"{base}.items：最多支持 50 个附件")
                for item_index, item in enumerate(items_raw):
                    item_text = _clean_single_line(
                        item, f"{base}.items[{item_index}]", errors
                    )
                    if ATTACHMENT_PREFIX_RE.match(item_text):
                        errors.append(
                            f"{base}.items[{item_index}]：附件名称不要手写编号；编号由生成器自动添加"
                        )
                    items.append(item_text)
            blocks.append({"type": "attachments", "items": items})
            continue

        # signature
        unknown_fields = sorted(set(raw) - {"type", "issuer", "date"})
        if unknown_fields:
            errors.append(f"{base}：未知字段 {', '.join(unknown_fields)}")
        issuer = ""
        if "issuer" in raw and raw.get("issuer") is not None:
            issuer = _clean_single_line(raw.get("issuer"), f"{base}.issuer", errors)
        sign_date = _validate_date(raw.get("date"), f"{base}.date", errors)
        signature_block: dict[str, Any] = {"type": "signature", "date": sign_date}
        if issuer:
            signature_block["issuer"] = issuer
        blocks.append(signature_block)

    if raw_body and len(blocks) != len(raw_body):
        # Individual block errors were already recorded. Do not run structural checks
        # against a partially normalized body, which could produce noisy cascades.
        return None, errors

    # Structural rules.
    closing = _normalize_closing(data.get("closing", {}), blocks, errors)
    if not any(block["type"] == "paragraph" for block in blocks):
        errors.append("body：至少需要一个普通段落 paragraph（例如会议概况或议定事项正文）")
    if h1_count < 1:
        errors.append("body：至少需要一个一级标题 h1，按议题或事项组织正文")

    attachments_indices = [i for i, block in enumerate(blocks) if block["type"] == "attachments"]
    if len(attachments_indices) > 1:
        errors.append("body：附件块 attachments 只能出现一次；所有附件名称放在同一个 items 数组中")
    if attachments_indices:
        first_attachments = attachments_indices[0]
        non_signature_after = [
            i
            for i, block in enumerate(blocks)
            if i > first_attachments and block["type"] != "signature"
        ]
        if non_signature_after:
            errors.append("body：附件说明应位于正文末尾、落款之前，其后只能有 signature")

    signature_indices = [i for i, block in enumerate(blocks) if block["type"] == "signature"]
    if len(signature_indices) > 1:
        errors.append("body：落款块 signature 最多出现一次")
    if signature_indices and signature_indices[0] != len(blocks) - 1:
        errors.append("body：落款块 signature 必须是最后一个块")

    # Heading hierarchy: no skipped levels, and each counter resets on a higher level.
    counters = [0] * 5
    for index, block in enumerate(blocks):
        if block["type"] not in {"h1", "h2", "h3", "h4", "h5"}:
            continue
        level = int(block["type"][1])
        if level > 1 and counters[level - 2] == 0:
            parent = f"h{level - 1}"
            errors.append(
                f"body[{index}].type：出现 h{level} 前必须已有可归属的 {parent}；不能跳级"
            )
            continue
        maximum = 20 if level == 5 else 99
        if counters[level - 1] >= maximum:
            errors.append(f"body[{index}].type：h{level} 编号超过上限 {maximum}")
        counters[level - 1] += 1
        for deeper in range(level, 5):
            counters[deeper] = 0

    normalized = {
        "schema_version": SCHEMA_VERSION,
        "title": title,
        "meeting_date": meeting_date,
        "body": blocks,
        "closing": closing,
    }
    return (None, errors) if errors else (normalized, [])


def read_json(path: str | Path) -> Any:
    """Read a JSON file (BOM tolerated), rejecting duplicate keys."""
    source = Path(path)
    try:
        text = source.read_text(encoding="utf-8-sig")
    except OSError as exc:
        raise InputError([f"无法读取输入文件 {source}：{exc}"]) from exc
    try:
        raw = json.loads(text, object_pairs_hook=_reject_duplicate_keys)
    except _DuplicateKeyError as exc:
        raise InputError([str(exc)]) from exc
    except json.JSONDecodeError as exc:
        raise InputError(
            [f"JSON 语法错误：第 {exc.lineno} 行第 {exc.colno} 列，{exc.msg}"]
        ) from exc
    return raw


def load_input(path: str | Path) -> dict[str, Any]:
    """Read, normalize, and validate a minutes JSON file (v1 or v2)."""
    normalized, errors = normalize_document(read_json(path))
    if errors or normalized is None:
        raise InputError(errors or ["输入数据无效"])
    return normalized


def chinese_number(number: int) -> str:
    """Return a Chinese numeral for 1..99 (enough for official numbering)."""
    if not isinstance(number, int) or number < 1:
        raise ValueError("number must be a positive integer")
    if number >= 100:
        raise ValueError("number must be below 100")
    digits = "零一二三四五六七八九"
    if number < 10:
        return digits[number]
    tens, ones = divmod(number, 10)
    prefix = "" if tens == 1 else digits[tens]
    return f"{prefix}十{digits[ones] if ones else ''}"


def heading_number(level: int, number: int) -> str:
    """Return the marker for a heading level without inventing an index gap."""
    if level == 1:
        return f"{chinese_number(number)}、"
    if level == 2:
        return f"（{chinese_number(number)}）"
    if level == 3:
        return f"{number}."
    if level == 4:
        return f"（{number}）"
    if level == 5:
        if not 1 <= number <= 20:
            raise ValueError("level-5 number must be 1..20")
        return CIRCLED_NUMBERS[number - 1]
    raise ValueError("heading level must be 1..5")


def number_body_blocks(blocks: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Attach display text and role information to each document element."""
    counters = [0] * 5
    sequence: list[dict[str, Any]] = []
    for block in blocks:
        block_type = block["type"]
        if block_type in {"h1", "h2", "h3", "h4", "h5"}:
            level = int(block_type[1])
            counters[level - 1] += 1
            for deeper in range(level, 5):
                counters[deeper] = 0
            marker = heading_number(level, counters[level - 1])
            sequence.append(
                {
                    "kind": "paragraph",
                    "role": block_type,
                    "text": f"{marker}{block['text']}",
                    "number": counters[level - 1],
                }
            )
        elif block_type == "paragraph":
            sequence.append(
                {"kind": "paragraph", "role": "paragraph", "text": block["text"]}
            )
        elif block_type == "attachments":
            for item_index, item in enumerate(block["items"], start=1):
                if item_index == 1:
                    text = f"附件：1.{item}"
                    role = "attachments_first"
                else:
                    text = f"{item_index}.{item}"
                    role = "attachments_rest"
                sequence.append({"kind": "paragraph", "role": role, "text": text})
        elif block_type == "signature":
            if block.get("issuer"):
                sequence.append(
                    {
                        "kind": "paragraph",
                        "role": "signature",
                        "text": block["issuer"],
                        "signature_line": "issuer",
                    }
                )
            sequence.append(
                {
                    "kind": "paragraph",
                    "role": "signature",
                    "text": block["date"],
                    "signature_line": "date",
                }
            )
        elif block_type == "table":
            sequence.append(
                {
                    "kind": "paragraph",
                    "role": "table_caption",
                    "text": block["title"],
                }
            )
            sequence.append(
                {
                    "kind": "table",
                    "block": block,
                }
            )
    return sequence


def split_comment_segments(text: str) -> list[tuple[str, bool]]:
    """Split a body paragraph into (text, is_comment) segments.

    Chinese full-width parentheses are preferred; ASCII parentheses are accepted
    for mixed-language material. Nested parentheses are not interpreted as a
    complete outer note.
    """
    segments: list[tuple[str, bool]] = []
    position = 0
    for match in COMMENT_RE.finditer(text):
        if match.start() > position:
            segments.append((text[position : match.start()], False))
        segments.append((match.group(0), True))
        position = match.end()
    if position < len(text):
        segments.append((text[position:], False))
    if not segments:
        segments.append((text, False))
    return segments


def _set_paragraph_spacing(
    paragraph_format: Any,
    line_spacing_pt: float,
    *,
    before_pt: float = 0.0,
    after_pt: float = 0.0,
    single: bool = False,
) -> None:
    paragraph_format.space_before = Pt(before_pt)
    paragraph_format.space_after = Pt(after_pt)
    if single:
        paragraph_format.line_spacing = 1.0
        paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    else:
        paragraph_format.line_spacing = Pt(line_spacing_pt)
        paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY


def _set_east_asian_indent(
    paragraph_format: Any,
    *,
    first_line_chars: int | None = None,
    font_size_pt: float = BODY_SIZE_PT,
    left_chars: int | None = None,
    right_chars: int | None = None,
    left_pt: float | None = None,
    right_pt: float | None = None,
) -> None:
    """Set East Asian character-based indents and equivalent twips fallbacks."""
    owner = getattr(paragraph_format, "_element", None)
    if owner is None:
        raise TypeError("paragraph_format has no owning pPr")
    pPr = owner.get_or_add_pPr() if hasattr(owner, "get_or_add_pPr") else owner
    ind = pPr.get_or_add_ind()
    if first_line_chars is not None:
        ind.set(qn("w:firstLineChars"), str(first_line_chars * 100))
        ind.set(qn("w:firstLine"), str(round(font_size_pt * first_line_chars * 20)))
    if left_chars is not None:
        ind.set(qn("w:leftChars"), str(left_chars * 100))
        ind.set(qn("w:left"), str(round(font_size_pt * left_chars * 20)))
    if right_chars is not None:
        ind.set(qn("w:rightChars"), str(right_chars * 100))
        ind.set(qn("w:right"), str(round(font_size_pt * right_chars * 20)))
    if left_pt is not None:
        ind.set(qn("w:left"), str(round(left_pt * 20)))
    if right_pt is not None:
        ind.set(qn("w:right"), str(round(right_pt * 20)))


def _set_indent_on_pPr(
    pPr: Any,
    *,
    first_line_chars: int | None = None,
    font_size_pt: float = BODY_SIZE_PT,
    left_chars: int | None = None,
    right_chars: int | None = None,
) -> None:
    ind = pPr.get_or_add_ind()
    if first_line_chars is not None:
        ind.set(qn("w:firstLineChars"), str(first_line_chars * 100))
        ind.set(qn("w:firstLine"), str(round(font_size_pt * first_line_chars * 20)))
    if left_chars is not None:
        ind.set(qn("w:leftChars"), str(left_chars * 100))
        ind.set(qn("w:left"), str(round(font_size_pt * left_chars * 20)))
    if right_chars is not None:
        ind.set(qn("w:rightChars"), str(right_chars * 100))
        ind.set(qn("w:right"), str(round(font_size_pt * right_chars * 20)))


def _set_run_font(run: Any, font_name: str, size_pt: float, bold: bool = False) -> None:
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.get_or_add_rFonts()
    for attr in ("ascii", "hAnsi", "eastAsia", "cs"):
        rFonts.set(qn(f"w:{attr}"), font_name)


def _add_run(paragraph: Any, text: str, font_name: str, size_pt: float, bold: bool = False) -> Any:
    run = paragraph.add_run(text)
    _set_run_font(run, font_name, size_pt, bold)
    return run


def _set_style_font(style: Any, font_name: str, size_pt: float, bold: bool = False) -> None:
    style.font.name = font_name
    style.font.size = Pt(size_pt)
    style.font.bold = bold
    rPr = style.element.get_or_add_rPr()
    rFonts = rPr.get_or_add_rFonts()
    for attr in ("ascii", "hAnsi", "eastAsia", "cs"):
        rFonts.set(qn(f"w:{attr}"), font_name)


def _role_format(role: str) -> dict[str, Any]:
    """Formatting contract for a paragraph role (except role-specific spacing)."""
    common = {
        "font": FONT_FANGSONG,
        "size": BODY_SIZE_PT,
        "bold": False,
        "alignment": WD_ALIGN_PARAGRAPH.LEFT,
        "first_line_chars": 2,
        "keep_with_next": False,
    }
    if role in TITLE_ROLES:
        return {
            "font": FONT_KAI if role == "title_date" else FONT_TITLE,
            "size": BODY_SIZE_PT if role == "title_date" else TITLE_SIZE_PT,
            "bold": False,
            "alignment": WD_ALIGN_PARAGRAPH.CENTER,
            "first_line_chars": None,
            "keep_with_next": True,
        }
    if role == "h1":
        return {**common, "font": FONT_HEITI, "keep_with_next": True}
    if role == "h2":
        return {**common, "font": FONT_KAI, "keep_with_next": True}
    if role == "h3":
        return {**common, "bold": True, "keep_with_next": True}
    if role == "h4":
        return {**common, "keep_with_next": True}
    if role == "h5":
        return {**common, "keep_with_next": True}
    if role in {"paragraph", "closing"}:
        return common
    if role == "table_caption":
        return {
            "font": FONT_HEITI,
            "size": TABLE_TITLE_SIZE_PT,
            "bold": False,
            "alignment": WD_ALIGN_PARAGRAPH.CENTER,
            "first_line_chars": None,
            "keep_with_next": True,
        }
    if role == "table_text":
        return {
            "font": FONT_FANGSONG,
            "size": TABLE_TEXT_SIZE_PT,
            "bold": False,
            "alignment": WD_ALIGN_PARAGRAPH.LEFT,
            "first_line_chars": None,
            "keep_with_next": False,
        }
    if role == "attachments_first":
        return {**common, "first_line_chars": ATTACHMENT_FIRST_LINE_CHARS[0]}
    if role == "attachments_rest":
        return {**common, "first_line_chars": ATTACHMENT_FIRST_LINE_CHARS[1]}
    if role == "signature":
        return {
            "font": FONT_FANGSONG,
            "size": BODY_SIZE_PT,
            "bold": False,
            "alignment": WD_ALIGN_PARAGRAPH.CENTER,
            "first_line_chars": None,
            "keep_with_next": False,
        }
    raise ValueError(f"unknown paragraph role: {role}")


def _setup_normal_style(doc: Any, line_spacing_pt: float) -> None:
    normal = doc.styles["Normal"]
    _set_style_font(normal, FONT_FANGSONG, BODY_SIZE_PT, False)
    _set_paragraph_spacing(
        normal.paragraph_format,
        line_spacing_pt,
        before_pt=0,
        after_pt=0,
    )
    # Normal should not carry a first-line indent; roles that need one opt in.


def _setup_styles(doc: Any, line_spacing_pt: float) -> None:
    _setup_normal_style(doc, line_spacing_pt)
    for role, style_name in STYLE_NAMES.items():
        if style_name in [style.name for style in doc.styles]:
            style = doc.styles[style_name]
        else:
            style = doc.styles.add_style(style_name, WD_STYLE_TYPE.PARAGRAPH)
        style.base_style = doc.styles["Normal"]
        spec = _role_format(role)
        _set_style_font(style, spec["font"], spec["size"], spec["bold"])
        style.paragraph_format.alignment = spec["alignment"]
        if role == "closing":
            _set_paragraph_spacing(style.paragraph_format, CLOSING_LINE_PT)
        elif role == "table_text":
            _set_paragraph_spacing(style.paragraph_format, line_spacing_pt, single=True)
        else:
            before = 0.0
            after = 0.0
            if role == "title_date":
                after = line_spacing_pt
            elif role == "table_caption":
                before = 6.0
                after = 3.0
            _set_paragraph_spacing(
                style.paragraph_format,
                line_spacing_pt,
                before_pt=before,
                after_pt=after,
            )
        style.paragraph_format.keep_with_next = bool(spec["keep_with_next"])
        if spec["first_line_chars"]:
            _set_indent_on_pPr(
                style.element.get_or_add_pPr(),
                first_line_chars=spec["first_line_chars"],
                font_size_pt=spec["size"],
            )


def _configure_section(section: Any) -> None:
    section.page_width = Mm(PAGE_WIDTH_MM)
    section.page_height = Mm(PAGE_HEIGHT_MM)
    section.top_margin = Mm(TOP_MARGIN_MM)
    section.bottom_margin = Mm(BOTTOM_MARGIN_MM)
    section.left_margin = Mm(LEFT_MARGIN_MM)
    section.right_margin = Mm(RIGHT_MARGIN_MM)
    section.header_distance = Mm(15.0)
    section.footer_distance = Mm(FOOTER_DISTANCE_MM)


def _clear_footer_paragraph(paragraph: Any) -> None:
    p = paragraph._p
    pPr = p.get_or_add_pPr()
    for child in list(p):
        if child is not pPr:
            p.remove(child)


def _style_footer_paragraph(
    paragraph: Any,
    *,
    alignment: Any,
    keep_side: str,
) -> None:
    pf = paragraph.paragraph_format
    pf.alignment = alignment
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = 1.0
    pf.line_spacing_rule = WD_LINE_SPACING.SINGLE
    pPr = paragraph._p.get_or_add_pPr()
    # One character of the page-number font (14 pt) is kept blank on the outer side.
    _set_indent_on_pPr(
        pPr,
        left_chars=1 if keep_side == "left" else None,
        right_chars=1 if keep_side == "right" else None,
        font_size_pt=PAGE_NUMBER_SIZE_PT,
    )


def _add_page_field(paragraph: Any) -> None:
    _add_run(paragraph, "— ", FONT_SONG, PAGE_NUMBER_SIZE_PT)
    begin_run = paragraph.add_run()
    _set_run_font(begin_run, FONT_SONG, PAGE_NUMBER_SIZE_PT)
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    begin_run._r.append(begin)

    instr_run = paragraph.add_run()
    _set_run_font(instr_run, FONT_SONG, PAGE_NUMBER_SIZE_PT)
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE \\* Arabic \\* MERGEFORMAT "
    instr_run._r.append(instr)

    sep_run = paragraph.add_run()
    _set_run_font(sep_run, FONT_SONG, PAGE_NUMBER_SIZE_PT)
    sep = OxmlElement("w:fldChar")
    sep.set(qn("w:fldCharType"), "separate")
    sep_run._r.append(sep)

    result_run = paragraph.add_run("1")
    _set_run_font(result_run, FONT_SONG, PAGE_NUMBER_SIZE_PT)

    end_run = paragraph.add_run()
    _set_run_font(end_run, FONT_SONG, PAGE_NUMBER_SIZE_PT)
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    end_run._r.append(end)

    _add_run(paragraph, " —", FONT_SONG, PAGE_NUMBER_SIZE_PT)


def _configure_footers(doc: Any) -> None:
    doc.settings.odd_and_even_pages_header_footer = True
    section = doc.sections[0]
    odd_footer = section.footer
    odd_footer.is_linked_to_previous = False
    odd_p = odd_footer.paragraphs[0]
    _clear_footer_paragraph(odd_p)
    _style_footer_paragraph(odd_p, alignment=WD_ALIGN_PARAGRAPH.RIGHT, keep_side="right")
    _add_page_field(odd_p)

    even_footer = section.even_page_footer
    even_footer.is_linked_to_previous = False
    even_p = even_footer.paragraphs[0]
    _clear_footer_paragraph(even_p)
    _style_footer_paragraph(even_p, alignment=WD_ALIGN_PARAGRAPH.LEFT, keep_side="left")
    _add_page_field(even_p)


def _apply_paragraph_format(
    paragraph: Any,
    role: str,
    line_spacing_pt: float,
    *,
    alignment: Any | None = None,
    space_before_pt: float = 0.0,
    space_after_pt: float = 0.0,
) -> None:
    spec = _role_format(role)
    pf = paragraph.paragraph_format
    pf.alignment = alignment if alignment is not None else spec["alignment"]
    pf.keep_with_next = bool(spec["keep_with_next"])
    if role == "table_text":
        _set_paragraph_spacing(pf, line_spacing_pt, single=True)
    else:
        _set_paragraph_spacing(
            pf,
            line_spacing_pt,
            before_pt=space_before_pt,
            after_pt=space_after_pt,
        )
    if spec["first_line_chars"]:
        _set_east_asian_indent(
            pf,
            first_line_chars=spec["first_line_chars"],
            font_size_pt=spec["size"],
        )


def _new_paragraph(
    doc: Any,
    role: str,
    line_spacing_pt: float,
    *,
    alignment: Any | None = None,
    space_before_pt: float = 0.0,
    space_after_pt: float = 0.0,
) -> Any:
    paragraph = doc.add_paragraph(style=STYLE_NAMES[role])
    _apply_paragraph_format(
        paragraph,
        role,
        line_spacing_pt,
        alignment=alignment,
        space_before_pt=space_before_pt,
        space_after_pt=space_after_pt,
    )
    return paragraph


def _add_title(doc: Any, title: str, meeting_date: str, line_spacing_pt: float) -> None:
    for role, text in zip(TITLE_ROLES, (title, "会议纪要", f"（{meeting_date}）")):
        spec = _role_format(role)
        p = _new_paragraph(
            doc, role, line_spacing_pt,
            space_after_pt=line_spacing_pt if role == "title_date" else 0,
        )
        _add_run(p, text, spec["font"], spec["size"])


def _add_heading(doc: Any, text: str, role: str, line_spacing_pt: float) -> None:
    spec = _role_format(role)
    p = _new_paragraph(doc, role, line_spacing_pt)
    _add_run(p, text, spec["font"], spec["size"], spec["bold"])


def _add_body_paragraph(doc: Any, text: str, line_spacing_pt: float) -> None:
    p = _new_paragraph(doc, "paragraph", line_spacing_pt)
    for segment, is_comment in split_comment_segments(text):
        if is_comment:
            _add_run(p, segment, FONT_KAI, COMMENT_SIZE_PT)
        else:
            _add_run(p, segment, FONT_FANGSONG, BODY_SIZE_PT)


def _visual_width(text: str) -> int:
    width = 0
    for ch in text:
        width += 2 if unicodedata.east_asian_width(ch) in {"W", "F"} else 1
    return width


def _column_widths_twips(columns: list[str], rows: list[list[str]]) -> list[int]:
    total_twips = round((PAGE_WIDTH_MM - LEFT_MARGIN_MM - RIGHT_MARGIN_MM) * 1440 / 25.4)
    weights: list[float] = []
    for col_index, column in enumerate(columns):
        lengths = [_visual_width(column)]
        for row in rows:
            lengths.extend(_visual_width(line) for line in row[col_index].split("\n"))
        # Keep very short and very long columns readable; normalized weights set
        # only the proportional geometry and leave the full text intact.
        weights.append(float(min(36, max(7, max(lengths)))))
    weight_sum = sum(weights)
    widths = [int(total_twips * weight / weight_sum) for weight in weights]
    widths[-1] += total_twips - sum(widths)
    return widths


def _set_repeat_table_header(row: Any) -> None:
    trPr = row._tr.get_or_add_trPr()
    header = OxmlElement("w:tblHeader")
    header.set(qn("w:val"), "true")
    trPr.append(header)


def _set_cant_split(row: Any) -> None:
    trPr = row._tr.get_or_add_trPr()
    cant_split = OxmlElement("w:cantSplit")
    cant_split.set(qn("w:val"), "true")
    trPr.append(cant_split)


def _set_table_borders(table: Any) -> None:
    """Write the grid explicitly so viewers need not resolve the table style."""
    tblPr = table._tbl.tblPr
    existing = tblPr.find(qn("w:tblBorders"))
    if existing is not None:
        tblPr.remove(existing)
    borders = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        edge = OxmlElement(f"w:{side}")
        edge.set(qn("w:val"), "single")
        edge.set(qn("w:sz"), "4")
        edge.set(qn("w:space"), "0")
        edge.set(qn("w:color"), "auto")
        borders.append(edge)
    # OOXML requires tblBorders before shd/tblLayout/tblCellMar/tblLook.
    tblPr.insert_element_before(
        borders,
        "w:shd",
        "w:tblLayout",
        "w:tblCellMar",
        "w:tblLook",
        "w:tblCaption",
        "w:tblDescription",
        "w:tblPrChange",
    )


def _alignment_value(value: str) -> Any:
    return {
        "left": WD_ALIGN_PARAGRAPH.LEFT,
        "center": WD_ALIGN_PARAGRAPH.CENTER,
        "right": WD_ALIGN_PARAGRAPH.RIGHT,
    }[value]


def _add_table(doc: Any, block: dict[str, Any], line_spacing_pt: float) -> None:
    caption = _new_paragraph(
        doc,
        "table_caption",
        line_spacing_pt,
        space_before_pt=6.0,
        space_after_pt=3.0,
    )
    _add_run(caption, block["title"], FONT_HEITI, TABLE_TITLE_SIZE_PT)

    columns = block["columns"]
    rows = block["rows"]
    alignments = block.get("alignments", ["left"] * len(columns))
    table = doc.add_table(rows=1, cols=len(columns))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    _set_table_borders(table)

    widths = _column_widths_twips(columns, rows)
    total_twips = sum(widths)
    tblPr = table._tbl.tblPr
    tblW = tblPr.find(qn("w:tblW"))
    if tblW is None:
        tblW = OxmlElement("w:tblW")
        tblPr.append(tblW)
    tblW.set(qn("w:w"), str(total_twips))
    tblW.set(qn("w:type"), "dxa")
    for col_index, width in enumerate(widths):
        table.columns[col_index].width = Twips(width)

    header_cells = table.rows[0].cells
    for col_index, column in enumerate(columns):
        cell = header_cells[col_index]
        cell.width = Twips(widths[col_index])
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        p = cell.paragraphs[0]
        p.style = doc.styles[STYLE_NAMES["table_text"]]
        _apply_paragraph_format(
            p,
            "table_text",
            line_spacing_pt,
            alignment=WD_ALIGN_PARAGRAPH.CENTER,
        )
        _add_run(p, column, FONT_FANGSONG, TABLE_TEXT_SIZE_PT, True)
    _set_repeat_table_header(table.rows[0])
    _set_cant_split(table.rows[0])

    for row_values in rows:
        row = table.add_row()
        _set_cant_split(row)
        for col_index, cell_value in enumerate(row_values):
            cell = row.cells[col_index]
            cell.width = Twips(widths[col_index])
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            lines = cell_value.split("\n")
            first_line = True
            for line in lines:
                p = cell.paragraphs[0] if first_line else cell.add_paragraph()
                first_line = False
                p.style = doc.styles[STYLE_NAMES["table_text"]]
                _apply_paragraph_format(
                    p,
                    "table_text",
                    line_spacing_pt,
                    alignment=_alignment_value(alignments[col_index]),
                )
                _add_run(p, line, FONT_FANGSONG, TABLE_TEXT_SIZE_PT, False)


def _add_attachments(doc: Any, items: list[str], line_spacing_pt: float) -> None:
    for index, item in enumerate(items, start=1):
        if index == 1:
            role = "attachments_first"
            text = f"附件：1.{item}"
        else:
            role = "attachments_rest"
            text = f"{index}.{item}"
        p = _new_paragraph(doc, role, line_spacing_pt)
        _add_run(p, text, FONT_FANGSONG, BODY_SIZE_PT)


def _add_signature(doc: Any, block: dict[str, Any], line_spacing_pt: float) -> None:
    lines = []
    if block.get("issuer"):
        lines.append(block["issuer"])
    lines.append(block["date"])
    for index, line in enumerate(lines):
        p = _new_paragraph(
            doc,
            "signature",
            line_spacing_pt,
            space_before_pt=line_spacing_pt if index == 0 else 0.0,
        )
        _add_run(p, line, FONT_FANGSONG, BODY_SIZE_PT)


def _add_closing(doc: Any, closing: dict[str, str]) -> None:
    for i, (key, label) in enumerate(CLOSING_FIELDS.items()):
        p = _new_paragraph(
            doc, "closing", CLOSING_LINE_PT,
            space_before_pt=2 * CLOSING_LINE_PT if i == 0 else 0,
        )
        p.paragraph_format.keep_together = True
        p.paragraph_format.keep_with_next = i < len(CLOSING_FIELDS) - 1
        _add_run(p, label + "：", FONT_HEITI, BODY_SIZE_PT)
        _add_run(p, closing[key], FONT_FANGSONG, BODY_SIZE_PT)


def _set_core_properties(doc: Any, title: str) -> None:
    props = doc.core_properties
    props.title = title
    props.subject = "会议纪要"
    props.author = "meeting-minutes-cn"
    props.last_modified_by = "meeting-minutes-cn"
    props.category = "会议纪要"
    props.keywords = "会议纪要,公文格式"
    props.comments = "由 meeting-minutes-cn 按结构化内容与公文版式规范生成。"


def create_document(data: dict[str, Any], line_spacing_pt: float = DEFAULT_LINE_SPACING_PT) -> Any:
    """Create and return a python-docx Document from normalized data."""
    normalized, errors = normalize_document(data)
    if errors or normalized is None:
        raise InputError(errors or ["输入数据无效"])
    if not MIN_LINE_SPACING_PT <= line_spacing_pt <= MAX_LINE_SPACING_PT:
        raise BuildError(
            f"行距必须在 {MIN_LINE_SPACING_PT:g}—{MAX_LINE_SPACING_PT:g} 磅之间"
        )

    doc = Document()
    _setup_styles(doc, line_spacing_pt)
    _configure_section(doc.sections[0])
    _configure_footers(doc)
    _set_core_properties(doc, normalized["title"])
    _add_title(doc, normalized["title"], normalized["meeting_date"], line_spacing_pt)

    counters = [0] * 5
    for block in normalized["body"]:
        block_type = block["type"]
        if block_type in {"h1", "h2", "h3", "h4", "h5"}:
            level = int(block_type[1])
            counters[level - 1] += 1
            for deeper in range(level, 5):
                counters[deeper] = 0
            marker = heading_number(level, counters[level - 1])
            _add_heading(doc, f"{marker}{block['text']}", block_type, line_spacing_pt)
        elif block_type == "paragraph":
            _add_body_paragraph(doc, block["text"], line_spacing_pt)
        elif block_type == "table":
            _add_table(doc, block, line_spacing_pt)
        elif block_type == "attachments":
            _add_attachments(doc, block["items"], line_spacing_pt)
        elif block_type == "signature":
            _add_signature(doc, block, line_spacing_pt)
    _add_closing(doc, normalized["closing"])
    return doc


def check_required_fonts(
    extra_dirs: tuple[str | Path, ...] = (),
) -> tuple[list[str] | None, str | None]:
    """Return (missing_fonts, note) using fontconfig or direct name-table scans.

    missing_fonts is None only when no detector could produce a font inventory.
    In that case callers may still build, but must surface the uncertainty.
    """
    inspection = inspect_required_fonts(extra_dirs=extra_dirs)
    if not inspection.available:
        note = "；".join(inspection.notes) or "未检测到可用的字体信息。"
        return None, (
            f"无法自动检测字体（{note}）；生成器仍会把规范字体名写入 DOCX，"
            "请在打开文件前确认已安装全部五款字体。"
        )
    return list(inspection.missing), ("；".join(inspection.notes) or None)


def build_docx(
    input_path: str | Path,
    output_path: str | Path,
    *,
    line_spacing_pt: float = DEFAULT_LINE_SPACING_PT,
    force: bool = False,
    skip_font_check: bool = False,
    font_dirs: tuple[str | Path, ...] = (),
) -> dict[str, Any]:
    """Validate JSON, check prerequisites, and atomically write a DOCX."""
    normalized = load_input(input_path)
    output = Path(output_path)
    if output.suffix.lower() != ".docx":
        raise BuildError("输出文件扩展名必须是 .docx")
    if output.exists() and not force:
        raise BuildError(
            f"输出文件已存在：{output}。为防误覆盖，请指定新路径或显式使用 --force。"
        )
    if not output.parent.exists():
        raise BuildError(f"输出目录不存在：{output.parent}")
    if not MIN_LINE_SPACING_PT <= line_spacing_pt <= MAX_LINE_SPACING_PT:
        raise BuildError(
            f"行距必须在 {MIN_LINE_SPACING_PT:g}—{MAX_LINE_SPACING_PT:g} 磅之间"
        )

    font_note: str | None = None
    missing: list[str] | None
    if skip_font_check:
        missing, font_note = None, "已按 --skip-font-check 跳过字体检测。"
    else:
        missing, font_note = check_required_fonts(font_dirs)
        if missing:
            details = [f"缺少 {name}：{usage}" for name, usage in REQUIRED_FONTS if name in missing]
            raise BuildError("缺少规范要求的字体，已停止生成，避免产出静默回退字体的 DOCX。", details=details)

    doc = create_document(normalized, line_spacing_pt)
    temp_path: Path | None = None
    try:
        with tempfile.NamedTemporaryFile(
            prefix=".meeting-minutes-",
            suffix=".docx",
            dir=str(output.parent),
            delete=False,
        ) as handle:
            temp_path = Path(handle.name)
        doc.save(str(temp_path))
        os.replace(temp_path, output)
        temp_path = None
    finally:
        if temp_path is not None:
            try:
                temp_path.unlink()
            except OSError:
                pass

    return {
        "output": str(output.resolve()),
        "title": normalized["title"],
        "paragraph_count": len(doc.paragraphs),
        "table_count": len(doc.tables),
        "line_spacing_pt": line_spacing_pt,
        "font_note": font_note,
        "pending_closing": [
            label for key, label in CLOSING_FIELDS.items() if normalized["closing"][key] == "待明确"
        ],
    }


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description=(
            "根据结构化 JSON（v1 或 v2）生成中文公文版式会议纪要 DOCX。"
            "生成前需完成阻断检查；不带 --confirm 不会写文件。"
        )
    )
    parser.add_argument("--input", required=True, help="纪要素材 JSON 路径")
    parser.add_argument("--output", required=True, help="输出 .docx 文件路径（目录需已存在）")
    parser.add_argument(
        "--confirm",
        action="store_true",
        help="确认已完成阻断检查（素材无矛盾、关键结论无冲突），允许正式生成",
    )
    parser.add_argument(
        "--force",
        action="store_true",
        help="允许覆盖已存在的输出 DOCX（仍建议另存新版本）",
    )
    parser.add_argument(
        "--line-spacing",
        type=float,
        default=DEFAULT_LINE_SPACING_PT,
        help=f"正文固定行距（磅），默认 {DEFAULT_LINE_SPACING_PT}",
    )
    parser.add_argument(
        "--skip-font-check",
        action="store_true",
        help="跳过本机字体检测；仅在已人工确认字体齐全或非最终环境时使用",
    )
    parser.add_argument(
        "--font-dir",
        action="append",
        default=[],
        metavar="DIR",
        help="额外的字体目录或字体文件（可重复）；系统字体缓存未收录时可指定",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    configure_console()
    args = _build_parser().parse_args(argv)
    try:
        # Parse and validate first so JSON errors are reported even when the agent
        # forgot --confirm. No output is written before confirmation.
        load_input(args.input)
        if not args.confirm:
            print(
                "未生成文件：请先完成阻断检查（会议名称/日期是否矛盾、关键结论是否冲突），"
                "确认无误后追加 --confirm。",
                file=sys.stderr,
            )
            return 3
        summary = build_docx(
            args.input,
            args.output,
            line_spacing_pt=args.line_spacing,
            force=args.force,
            skip_font_check=args.skip_font_check,
            font_dirs=tuple(args.font_dir),
        )
    except InputError as exc:
        print("❌ 输入数据未通过校验，未生成文件：", file=sys.stderr)
        for error in exc.errors:
            print(f"  - {error}", file=sys.stderr)
        return 2
    except BuildError as exc:
        print(f"❌ 未生成文件：{exc}", file=sys.stderr)
        for detail in exc.details:
            print(f"  - {detail}", file=sys.stderr)
        return 4

    print("✅ 已生成会议纪要 DOCX")
    print(f"   文件：{summary['output']}")
    print(f"   标题：{summary['title']}")
    print(f"   段落：{summary['paragraph_count']}，表格：{summary['table_count']}")
    print(f"   正文固定行距：{summary['line_spacing_pt']:g} 磅")
    if summary["pending_closing"]:
        print(f"   文末待明确：{'、'.join(summary['pending_closing'])}")
    if summary.get("font_note"):
        print(f"   提示：{summary['font_note']}")
    print("   下一步：运行 validate_docx.py --docx <文件> --input <素材JSON> 校验。")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
