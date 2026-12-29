#!/usr/bin/env python3
"""Structural, content, and official-letter-layout checks for a minutes DOCX.

This script validates the DOCX produced by build_docx.py (or a Word-edited copy
that preserves its named paragraph styles). It does not pretend to perform visual
rendering: page pagination and glyph appearance should additionally be checked
in Word or an Office renderer.
"""

from __future__ import annotations

import argparse
import json
import re
import sys
import unicodedata
from datetime import date
from pathlib import Path
from typing import Any

from console import configure_console

try:
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.shared import Pt
    from docx.table import Table
    from docx.text.paragraph import Paragraph
except ModuleNotFoundError as exc:  # pragma: no cover - dependency guard
    configure_console()
    raise SystemExit(
        "缺少 python-docx。请先安装 python-docx（建议 1.2.0 或兼容版本）后重试。"
    ) from exc

from build_docx import (
    ALLOWED_ROLES,
    ATTACHMENT_FIRST_LINE_CHARS,
    BODY_SIZE_PT,
    CLOSING_FIELDS,
    CLOSING_LINE_PT,
    COMMENT_SIZE_PT,
    DEFAULT_LINE_SPACING_PT,
    FONT_FANGSONG,
    FONT_HEITI,
    FONT_KAI,
    FONT_SONG,
    FONT_TITLE,
    FORBIDDEN_MINUTES_WORD,
    LEFT_MARGIN_MM,
    MARGIN_TOLERANCE_MM,
    MAX_LINE_SPACING_PT,
    MIN_LINE_SPACING_PT,
    PAGE_HEIGHT_MM,
    PAGE_NUMBER_SIZE_PT,
    PAGE_WIDTH_MM,
    RIGHT_MARGIN_MM,
    STYLE_NAMES,
    TABLE_TEXT_SIZE_PT,
    TABLE_TITLE_SIZE_PT,
    TITLE_ROLES,
    TITLE_SIZE_PT,
    TOP_MARGIN_MM,
    BOTTOM_MARGIN_MM,
    InputError,
    find_placeholder,
    heading_number,
    load_input,
    number_body_blocks,
    split_comment_segments,
)


STYLE_TO_ROLE = {style_name: role for role, style_name in STYLE_NAMES.items()}

ALIGNMENT_NAMES = {
    WD_ALIGN_PARAGRAPH.LEFT: "left",
    WD_ALIGN_PARAGRAPH.CENTER: "center",
    WD_ALIGN_PARAGRAPH.RIGHT: "right",
    WD_ALIGN_PARAGRAPH.JUSTIFY: "justify",
    WD_ALIGN_PARAGRAPH.DISTRIBUTE: "distribute",
}


def _alignment_name(paragraph: Any) -> str:
    value = paragraph.paragraph_format.alignment
    if value is None:
        return "left"
    return ALIGNMENT_NAMES.get(value, str(value))


def _find_ind(paragraph: Any) -> Any | None:
    pPr = paragraph._p.pPr
    if pPr is None:
        return None
    return pPr.find(qn("w:ind"))


def _check_first_line(
    paragraph: Any,
    expected_chars: int | None,
    font_size_pt: float,
    context: str,
    errors: list[str],
) -> None:
    ind = _find_ind(paragraph)
    first_chars = ind.get(qn("w:firstLineChars")) if ind is not None else None
    first_twips = ind.get(qn("w:firstLine")) if ind is not None else None

    def as_int(value: str | None) -> int:
        try:
            return int(value) if value is not None else 0
        except (TypeError, ValueError):
            return 0

    if expected_chars is None:
        if as_int(first_chars) != 0 or as_int(first_twips) != 0:
            errors.append(
                f"{context}：不应有首行缩进，实际 firstLineChars={first_chars!r}, firstLine={first_twips!r}"
            )
        return

    expected_chars_attr = expected_chars * 100
    expected_twips = round(font_size_pt * expected_chars * 20)
    if as_int(first_chars) != expected_chars_attr or as_int(first_twips) != expected_twips:
        errors.append(
            f"{context}：首行缩进应为 {expected_chars} 字符"
            f"（firstLineChars={expected_chars_attr}, firstLine={expected_twips}），"
            f"实际为 ({first_chars!r}, {first_twips!r})"
        )


def _check_exact_spacing(
    paragraph: Any,
    line_spacing_pt: float,
    context: str,
    errors: list[str],
) -> None:
    pPr = paragraph._p.pPr
    spacing = pPr.find(qn("w:spacing")) if pPr is not None else None
    if spacing is None:
        errors.append(f"{context}：未设置固定行距（缺少 w:spacing）")
        return
    line = spacing.get(qn("w:line"))
    rule = spacing.get(qn("w:lineRule"))
    expected_line = str(round(line_spacing_pt * 20))
    if rule != "exact" or line != expected_line:
        errors.append(
            f"{context}：行距应为固定值 {line_spacing_pt:g} 磅"
            f"（line={expected_line}, lineRule=exact），实际 line={line!r}, lineRule={rule!r}"
        )


def _check_alignment(
    paragraph: Any,
    expected: str,
    context: str,
    errors: list[str],
    *,
    allow_justify_for_body: bool = False,
) -> str:
    actual = _alignment_name(paragraph)
    allowed = {expected}
    if allow_justify_for_body and expected == "left":
        allowed.add("justify")
    if actual not in allowed:
        errors.append(f"{context}：对齐方式应为 {expected}，实际为 {actual}")
    return actual


def _run_font_details(run: Any) -> tuple[str | None, str | None, str | None, float | None]:
    rPr = run._r.rPr
    rFonts = rPr.find(qn("w:rFonts")) if rPr is not None else None
    get_attr = lambda name: rFonts.get(qn(f"w:{name}")) if rFonts is not None else None
    size_pt = run.font.size.pt if run.font.size is not None else None
    return run.font.name, get_attr("hAnsi"), get_attr("eastAsia"), size_pt


def _check_run_font(
    run: Any,
    font_name: str,
    size_pt: float,
    expected_bold: bool,
    context: str,
    errors: list[str],
) -> None:
    ascii_name, hansi_name, east_name, actual_size = _run_font_details(run)
    if ascii_name != font_name or hansi_name != font_name or east_name != font_name:
        errors.append(
            f"{context}：字体应为 {font_name}（ascii/hAnsi/eastAsia 均需设置），"
            f"实际为 {ascii_name!r}/{hansi_name!r}/{east_name!r}"
        )
    if actual_size is None or abs(actual_size - size_pt) > 0.01:
        errors.append(f"{context}：字号应为 {size_pt:g} 磅，实际为 {actual_size!r}")
    if bool(run.bold) != expected_bold:
        errors.append(f"{context}：加粗应为 {expected_bold}，实际为 {bool(run.bold)}")


def _check_text_content(text: str, context: str, errors: list[str]) -> None:
    if FORBIDDEN_MINUTES_WORD.search(text):
        errors.append(f"{context}：会议纪要全文禁止使用“关于”")
    token = find_placeholder(text)
    if token:
        errors.append(f"{context}：存在未处理占位内容 {token!r}")


def _process_footer(
    footer: Any,
    *,
    expected_alignment: str,
    keep_side: str,
    context: str,
    errors: list[str],
) -> None:
    nonempty = [p for p in footer.paragraphs if p.text.strip()]
    if len(nonempty) != 1:
        errors.append(f"{context}：应有且只有一个非空页码段落，实际为 {len(nonempty)} 个")
        if not nonempty:
            return
    paragraph = nonempty[0]
    _check_alignment(paragraph, expected_alignment, context, errors)
    _check_first_line(paragraph, None, PAGE_NUMBER_SIZE_PT, context, errors)

    text = paragraph.text.strip()
    if not re.fullmatch(r"—\s*\d+\s*—", text):
        errors.append(
            f"{context}：页码显示应为“— 页码 —”，实际文字为 {text!r}"
        )

    instr_texts = [
        node.text or ""
        for node in paragraph._p.iter(qn("w:instrText"))
    ]
    instruction = " ".join(instr_texts)
    if not re.search(r"\bPAGE\b", instruction):
        errors.append(f"{context}：缺少 PAGE 域（实际域指令为 {instruction!r}）")
    if "\\* Arabic" not in instruction:
        errors.append(f"{context}：PAGE 域应使用半角阿拉伯数字开关 \\* Arabic")

    field_types = [
        node.get(qn("w:fldCharType"))
        for node in paragraph._p.iter(qn("w:fldChar"))
    ]
    if field_types != ["begin", "separate", "end"]:
        errors.append(
            f"{context}：页码域结构应完整为 begin→separate→end，实际为 {field_types!r}"
        )

    ind = _find_ind(paragraph)
    if keep_side == "right":
        chars = ind.get(qn("w:rightChars")) if ind is not None else None
        twips = ind.get(qn("w:right")) if ind is not None else None
        if chars != "100" or twips != "280":
            errors.append(
                f"{context}：单页码应右空一字（rightChars=100, right=280），实际为 ({chars!r}, {twips!r})"
            )
    else:
        chars = ind.get(qn("w:leftChars")) if ind is not None else None
        twips = ind.get(qn("w:left")) if ind is not None else None
        if chars != "100" or twips != "280":
            errors.append(
                f"{context}：双页码应左空一字（leftChars=100, left=280），实际为 ({chars!r}, {twips!r})"
            )

    for run in paragraph.runs:
        _check_run_font(
            run,
            FONT_SONG,
            PAGE_NUMBER_SIZE_PT,
            False,
            f"{context}页脚 run",
            errors,
        )


def _inspect_paragraph_semantics(
    doc: Any,
    actual: list[dict[str, Any]],
    errors: list[str],
) -> None:
    body = doc.element.body
    for child in body.iterchildren():
        if child.tag == qn("w:p"):
            paragraph = Paragraph(child, doc)
            try:
                style_name = paragraph.style.name if paragraph.style is not None else None
            except (KeyError, ValueError):
                style_name = None
            role = STYLE_TO_ROLE.get(style_name)
            if role is None:
                errors.append(
                    f"正文段落使用了未识别的样式 {style_name!r}：{paragraph.text[:32]!r}…"
                )
                actual.append({"kind": "paragraph", "role": "invalid", "text": paragraph.text})
                continue
            actual.append(
                {
                    "kind": "paragraph",
                    "role": role,
                    "text": paragraph.text,
                    "paragraph": paragraph,
                }
            )
        elif child.tag == qn("w:tbl"):
            table = Table(child, doc)
            actual.append({"kind": "table", "table": table})
        elif child.tag == qn("w:sectPr"):
            continue
        else:
            errors.append(f"正文出现不支持的顶层 XML 元素：{child.tag}")


def _table_data(table_obj: Any) -> tuple[list[str], list[list[str]], list[str]]:
    rows = table_obj.rows
    columns = [cell.text.strip() for cell in rows[0].cells]
    body_rows: list[list[str]] = []
    for row in rows[1:]:
        body_rows.append(
            [
                "\n".join(paragraph.text for paragraph in cell.paragraphs).strip()
                for cell in row.cells
            ]
        )
    alignments: list[str] = []
    if len(rows) > 1:
        for cell in rows[1].cells:
            alignments.append(_alignment_name(cell.paragraphs[0]))
    else:
        alignments = ["left"] * len(columns)
    return columns, body_rows, alignments


def _validate_title(actual: list[dict[str, Any]], line_spacing_pt: float, errors: list[str]) -> None:
    """Verify the three native paragraphs even when the source JSON is unavailable."""
    if (tuple(item.get("role") for item in actual[:3]) != TITLE_ROLES
            or any(item.get("role") in TITLE_ROLES for item in actual[3:])):
        errors.append("文档必须以会议名称、会议纪要、（yyyyMMdd）三行标题开头，且只出现一次")
        return

    for index, item in enumerate(actual[:3]):
        p = item["paragraph"]
        text = p.text
        context = f"标题第 {index + 1} 行"
        if not text or text.strip() != text or len(text.splitlines()) != 1 or "\t" in text:
            errors.append(f"{context}：只允许一行文字，请去掉换行、制表符或首尾空白")
        if index == 0:
            if len(text) < 2 or not text.endswith("会") or "会议纪要" in text or "*" in text:
                errors.append(f"{context}：应为以“会”结尾的具体会议名称")
            if sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in text) > 38:
                errors.append(f"{context}：会议名称应控制在 19 个全角字符以内")
        elif index == 1:
            if text != "会议纪要":
                errors.append(f"{context}：必须为“会议纪要”")
        else:
            match = re.fullmatch(r"（([0-9]{4})([0-9]{2})([0-9]{2})）", text)
            if not match:
                errors.append(f"{context}：日期须使用全角括号和八位数字，如（20261226）")
            else:
                try:
                    day = date(*map(int, match.groups()))
                except ValueError:
                    errors.append(f"{context}：不是有效的日历日期")
                else:
                    if not 1900 <= day.year <= 2999:
                        errors.append(f"{context}：年份超出合理范围（1900—2999）")
        _check_text_content(text, context, errors)
        font, size = (FONT_KAI, BODY_SIZE_PT) if index == 2 else (FONT_TITLE, TITLE_SIZE_PT)
        _check_alignment(p, "center", context, errors)
        _check_first_line(p, None, size, context, errors)
        _check_exact_spacing(p, line_spacing_pt, context, errors)
        fmt = p.paragraph_format
        if fmt.left_indent or fmt.right_indent or fmt.first_line_indent:
            errors.append(f"{context}：三行均须无缩进居中")
        if not fmt.keep_with_next or fmt.page_break_before:
            errors.append(f"{context}：标题须连排且与下段同页")
        after = round(line_spacing_pt * 20) if index == 2 else 0
        if fmt.space_before or (fmt.space_after or Pt(0)).twips != after:
            errors.append(f"{context}：只在日期行后留一个行距")
        if not p.runs or "".join(r.text for r in p.runs) != text:
            errors.append(f"{context}：缺少可核对的标题文字")
        for run in p.runs:
            if run.text:
                _check_run_font(run, font, size, False, f"{context} run", errors)


def _validate_heading(
    paragraph: Any,
    role: str,
    marker: str,
    *,
    line_spacing_pt: float,
    context: str,
    errors: list[str],
) -> None:
    text = paragraph.text
    if not text.strip():
        errors.append(f"{context}：标题不能为空")
        return
    if not text.startswith(marker):
        errors.append(f"{context}：{role} 标题应以自动编号 {marker!r} 开头，实际为 {text!r}")
    elif not text[len(marker) :].strip():
        errors.append(f"{context}：自动编号后没有标题文字")
    _check_text_content(text, context, errors)
    _check_alignment(paragraph, "left", context, errors)
    _check_first_line(paragraph, 2, BODY_SIZE_PT, context, errors)
    _check_exact_spacing(paragraph, line_spacing_pt, context, errors)

    level = int(role[1])
    expected_font = {1: FONT_HEITI, 2: FONT_KAI}.get(level, FONT_FANGSONG)
    expected_bold = level == 3
    if not paragraph.runs:
        errors.append(f"{context}：缺少文本 run")
    for run in paragraph.runs:
        _check_run_font(
            run,
            expected_font,
            BODY_SIZE_PT,
            expected_bold,
            f"{context} run",
            errors,
        )


def _validate_body_paragraph(
    paragraph: Any,
    *,
    line_spacing_pt: float,
    context: str,
    errors: list[str],
) -> None:
    text = paragraph.text
    if not text.strip():
        errors.append(f"{context}：正文段落不能为空")
        return
    _check_text_content(text, context, errors)
    _check_alignment(paragraph, "left", context, errors, allow_justify_for_body=True)
    _check_first_line(paragraph, 2, BODY_SIZE_PT, context, errors)
    _check_exact_spacing(paragraph, line_spacing_pt, context, errors)
    if not paragraph.runs:
        errors.append(f"{context}：缺少文本 run")
        return

    flags: list[bool] = []
    for segment, is_comment in split_comment_segments(text):
        flags.extend([is_comment] * len(segment))

    position = 0
    for run in paragraph.runs:
        run_text = run.text
        if not run_text:
            continue
        run_flags = flags[position : position + len(run_text)]
        if len(run_flags) != len(run_text):
            errors.append(f"{context}：run 文本与段落文本不对应，无法核对注释格式")
            position += len(run_text)
            continue
        kinds = set(run_flags)
        if len(kinds) > 1:
            errors.append(
                f"{context}：同一个 run 混排了正文与注释，无法保证小括号注释使用楷体小字号"
            )
        elif kinds == {True}:
            _check_run_font(
                run,
                FONT_KAI,
                COMMENT_SIZE_PT,
                False,
                f"{context}注释 run",
                errors,
            )
        else:
            _check_run_font(
                run,
                FONT_FANGSONG,
                BODY_SIZE_PT,
                False,
                f"{context}正文 run",
                errors,
            )
        position += len(run_text)
    if position != len(text):
        errors.append(f"{context}：段落 run 总长度与文本不一致")


def _validate_table_caption(
    paragraph: Any,
    *,
    line_spacing_pt: float,
    context: str,
    errors: list[str],
) -> None:
    text = paragraph.text
    if not text.strip():
        errors.append(f"{context}：表格标题不能为空")
        return
    _check_text_content(text, context, errors)
    _check_alignment(paragraph, "center", context, errors)
    _check_first_line(paragraph, None, TABLE_TITLE_SIZE_PT, context, errors)
    _check_exact_spacing(paragraph, line_spacing_pt, context, errors)
    if not paragraph.runs:
        errors.append(f"{context}：缺少文本 run")
    for run in paragraph.runs:
        _check_run_font(run, FONT_HEITI, TABLE_TITLE_SIZE_PT, False, f"{context} run", errors)


def _validate_table(
    table_obj: Any,
    *,
    expected_alignments: list[str] | None,
    line_spacing_pt: float,
    context: str,
    errors: list[str],
) -> tuple[list[str], list[list[str]], list[str]]:
    rows = table_obj.rows
    columns, body_rows, actual_alignments = _table_data(table_obj)
    if len(columns) < 1:
        errors.append(f"{context}：表格没有列")
        return columns, body_rows, actual_alignments
    if len(columns) > 8:
        errors.append(f"{context}：表格列数超过 8")
    if len(rows) < 2:
        errors.append(f"{context}：表格应至少包含一行表头和一行数据")
    if not body_rows:
        errors.append(f"{context}：表格没有数据行")

    tblPr = table_obj._tbl.tblPr
    borders = tblPr.find(qn("w:tblBorders"))
    if borders is None:
        errors.append(f"{context}：缺少显式表格边框（w:tblBorders）")
    else:
        for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
            edge = borders.find(qn(f"w:{side}"))
            if edge is None:
                errors.append(f"{context}：表格边框缺少 {side} 边")
                continue
            if edge.get(qn("w:val")) != "single":
                errors.append(f"{context}：表格 {side} 边框应为单实线（single）")
            try:
                size = int(edge.get(qn("w:sz"), "0"))
            except ValueError:
                size = 0
            if size < 4:
                errors.append(f"{context}：表格 {side} 边框线宽不足（sz 应 ≥ 4）")
    layouts = tblPr.findall(qn("w:tblLayout"))
    if len(layouts) != 1 or layouts[0].get(qn("w:type")) != "fixed":
        errors.append(f"{context}：表格应恰好有一个固定布局（w:tblLayout type=fixed）")
    table_alignment = tblPr.find(qn("w:jc"))
    if table_alignment is None or table_alignment.get(qn("w:val")) != "center":
        errors.append(f"{context}：表格整体应居中")
    expected_total = round(
        (PAGE_WIDTH_MM - LEFT_MARGIN_MM - RIGHT_MARGIN_MM) * 1440 / 25.4
    )
    grid = table_obj._tbl.tblGrid
    grid_cols = grid.findall(qn("w:gridCol")) if grid is not None else []
    widths: list[int] = []
    try:
        widths = [int(col.get(qn("w:w"), "")) for col in grid_cols]
    except ValueError:
        widths = []
    if len(widths) != len(columns) or any(w <= 0 for w in widths):
        errors.append(f"{context}：表格网格列数或列宽无效")
    elif sum(widths) != expected_total:
        errors.append(
            f"{context}：列宽之和应为版心宽度 {expected_total} twips，实际为 {sum(widths)}"
        )
    else:
        for row_index, row in enumerate(rows):
            for col_index, cell in enumerate(row.cells):
                tcPr = cell._tc.tcPr
                tcW = tcPr.find(qn("w:tcW")) if tcPr is not None else None
                if tcW is None:
                    errors.append(f"{context}：第 {row_index + 1} 行第 {col_index + 1} 列缺少单元格宽度")
                    continue
                try:
                    actual_width = int(tcW.get(qn("w:w"), ""))
                except ValueError:
                    actual_width = -1
                if tcW.get(qn("w:type")) != "dxa" or actual_width != widths[col_index]:
                    errors.append(
                        f"{context}：第 {row_index + 1} 行第 {col_index + 1} 列宽与表格网格不一致"
                    )

    # Header row repeats on the next page and uses the same font, bold, centered.
    header_props = rows[0]._tr.trPr
    header_flag = header_props.find(qn("w:tblHeader")) if header_props is not None else None
    if header_flag is None or header_flag.get(qn("w:val"), "true") not in {"true", "1", "on"}:
        errors.append(f"{context}：表头行未设置跨页重复（w:tblHeader）")

    for row_index, row in enumerate(rows):
        if len(row.cells) != len(columns):
            errors.append(f"{context}：第 {row_index + 1} 行的单元格数与表头不一致")
            continue
        for col_index, cell in enumerate(row.cells):
            cell_context = f"{context} 第{row_index + 1}行第{col_index + 1}列"
            cell_text = "\n".join(p.text for p in cell.paragraphs).strip()
            if not cell_text:
                errors.append(f"{cell_context}：单元格不能为空")
            _check_text_content(cell_text, cell_context, errors)
            if not cell.paragraphs:
                errors.append(f"{cell_context}：缺少段落")
                continue
            for p in cell.paragraphs:
                if p.style is None or p.style.name != STYLE_NAMES["table_text"]:
                    errors.append(
                        f"{cell_context}：表格内段落应使用样式 {STYLE_NAMES['table_text']!r}"
                    )
                _check_first_line(p, None, TABLE_TEXT_SIZE_PT, cell_context, errors)
                if row_index == 0:
                    _check_alignment(p, "center", cell_context, errors)
                elif expected_alignments is not None:
                    _check_alignment(
                        p,
                        expected_alignments[col_index],
                        cell_context,
                        errors,
                    )
                elif _alignment_name(p) not in {"left", "center", "right"}:
                    errors.append(
                        f"{cell_context}：表格正文对齐方式只能是 left、center 或 right，实际为 {_alignment_name(p)}"
                    )
                if not p.text.strip():
                    errors.append(f"{cell_context}：表格单元格内存在空段落")
                for run in p.runs:
                    _check_run_font(
                        run,
                        FONT_FANGSONG,
                        TABLE_TEXT_SIZE_PT,
                        row_index == 0,
                        f"{cell_context} run",
                        errors,
                    )
    return columns, body_rows, actual_alignments


def _validate_attachment(
    paragraph: Any,
    role: str,
    number: int,
    *,
    line_spacing_pt: float,
    context: str,
    errors: list[str],
) -> None:
    text = paragraph.text.strip()
    if role == "attachments_first":
        prefix = "附件：1."
    else:
        prefix = f"{number}."
    if not text.startswith(prefix) or not text[len(prefix) :].strip():
        errors.append(
            f"{context}：附件条目的自动编号/文字不符合预期（应以 {prefix!r} 开头且有名称），实际为 {text!r}"
        )
    _check_text_content(text, context, errors)
    _check_alignment(paragraph, "left", context, errors)
    chars = (
        ATTACHMENT_FIRST_LINE_CHARS[0]
        if role == "attachments_first"
        else ATTACHMENT_FIRST_LINE_CHARS[1]
    )
    _check_first_line(paragraph, chars, BODY_SIZE_PT, context, errors)
    _check_exact_spacing(paragraph, line_spacing_pt, context, errors)
    if not paragraph.runs:
        errors.append(f"{context}：缺少文本 run")
    for run in paragraph.runs:
        _check_run_font(run, FONT_FANGSONG, BODY_SIZE_PT, False, f"{context} run", errors)


def _validate_signature(
    paragraph: Any,
    *,
    line_spacing_pt: float,
    context: str,
    errors: list[str],
) -> None:
    text = paragraph.text.strip()
    if not text:
        errors.append(f"{context}：落款文字不能为空")
        return
    _check_text_content(text, context, errors)
    _check_alignment(paragraph, "center", context, errors)
    _check_first_line(paragraph, None, BODY_SIZE_PT, context, errors)
    _check_exact_spacing(paragraph, line_spacing_pt, context, errors)
    if not paragraph.runs:
        errors.append(f"{context}：缺少文本 run")
    for run in paragraph.runs:
        _check_run_font(run, FONT_FANGSONG, BODY_SIZE_PT, False, f"{context} run", errors)


def _validate_closing(actual: list[dict[str, Any]], errors: list[str]) -> None:
    count = len(CLOSING_FIELDS)
    if (
        sum(item.get("role") == "closing" for item in actual) != count
        or any(item.get("role") != "closing" for item in actual[-count:])
    ):
        errors.append("文末必须依次包含记录、审核、参会、主送、抄送五段，且只出现一次")
        return
    for i, (item, label) in enumerate(zip(actual[-count:], CLOSING_FIELDS.values())):
        p = item["paragraph"]
        context = f"文末“{label}”"
        prefix = label + "："
        if not p.text.startswith(prefix) or not p.text[len(prefix):].strip():
            errors.append(f"{context}：应以“{prefix}”开头并填写内容")
        if any(c in p.text for c in "\r\n\t"):
            errors.append(f"{context}：请用单段文字，名单过长时让 Word 自动换行")
        _check_text_content(p.text, context, errors)
        _check_alignment(p, "left", context, errors)
        _check_first_line(p, 2, BODY_SIZE_PT, context, errors)
        _check_exact_spacing(p, CLOSING_LINE_PT, context, errors)
        before = 2 * CLOSING_LINE_PT if i == 0 else 0
        fmt = p.paragraph_format
        if (fmt.space_before or 0) != Pt(before) or fmt.space_after:
            errors.append(f"{context}：段前应为 {before:g} 磅，段后应为 0 磅")
        if not fmt.keep_together or (i < count - 1 and not fmt.keep_with_next):
            errors.append(f"{context}：应设置段中不分页，前四项还需与下段同页")
        # Editors can split either part into multiple runs without changing its font.
        offset = 0
        for run in p.runs:
            if not run.text:
                continue
            font = FONT_HEITI if offset < len(prefix) else FONT_FANGSONG
            if offset < len(prefix) < offset + len(run.text):
                errors.append(f"{context}：标签与名单应分开设置字体")
            _check_run_font(run, font, BODY_SIZE_PT, False, context, errors)
            offset += len(run.text)
        if offset != len(p.text):
            errors.append(f"{context}：存在无法核对字体的文字")


def _check_date_text(text: str, context: str, errors: list[str]) -> None:
    match = re.fullmatch(r"(\d{4})年(\d{1,2})月(\d{1,2})日", text.strip())
    if not match:
        errors.append(f"{context}：落款最后一行应为“YYYY年M月D日”，实际为 {text!r}")
        return
    year, month, day = (int(part) for part in match.groups())
    try:
        date(year, month, day)
    except ValueError:
        errors.append(f"{context}：落款日期 {text!r} 不是有效日期")


def _expected_items(data: dict[str, Any]) -> list[dict[str, Any]]:
    expected: list[dict[str, Any]] = [
        {"kind": "paragraph", "role": "title", "text": data["title"]},
        {"kind": "paragraph", "role": "title_kind", "text": "会议纪要"},
        {"kind": "paragraph", "role": "title_date", "text": f"（{data['meeting_date']}）"},
    ]
    for item in number_body_blocks(data["body"]):
        if item["kind"] == "paragraph":
            expected.append(
                {
                    "kind": "paragraph",
                    "role": item["role"],
                    "text": item["text"],
                }
            )
        else:
            block = item["block"]
            expected.append(
                {
                    "kind": "table",
                    "columns": block["columns"],
                    "rows": block["rows"],
                    "alignments": block.get("alignments", ["left"] * len(block["columns"])),
                }
            )
    for key, label in CLOSING_FIELDS.items():
        expected.append({"kind": "paragraph", "role": "closing", "text": f"{label}：{data['closing'][key]}"})
    return expected


def _compare_content(
    expected: list[dict[str, Any]],
    actual: list[dict[str, Any]],
    errors: list[str],
) -> None:
    if len(expected) != len(actual):
        errors.append(
            f"内容元素数量与输入不一致：输入应生成 {len(expected)} 个元素，"
            f"DOCX 实际有 {len(actual)} 个"
        )
    for index, (exp, got) in enumerate(zip(expected, actual)):
        context = f"内容元素[{index}]"
        if exp["kind"] != got["kind"]:
            errors.append(
                f"{context}：类型不一致，应为 {exp['kind']}，实际为 {got['kind']}"
            )
            continue
        if exp["kind"] == "paragraph":
            if exp["role"] != got.get("role"):
                errors.append(
                    f"{context}：段落角色/样式不一致，应为 {exp['role']}，实际为 {got.get('role')}"
                )
            if exp["text"] != got.get("text"):
                errors.append(
                    f"{context}：文字与输入不一致，应为 {exp['text']!r}，实际为 {got.get('text')!r}"
                )
        else:
            for key in ("columns", "rows", "alignments"):
                if exp[key] != got.get(key):
                    errors.append(
                        f"{context}：表格 {key} 与输入不一致，应为 {exp[key]!r}，实际为 {got.get(key)!r}"
                    )


def validate_docx(
    docx_path: str | Path,
    *,
    input_path: str | Path | None = None,
    line_spacing_pt: float = DEFAULT_LINE_SPACING_PT,
) -> dict[str, Any]:
    """Validate DOCX layout and optionally compare against the source JSON."""
    errors: list[str] = []
    source = Path(docx_path)
    if not source.exists():
        return {
            "ok": False,
            "file": str(source),
            "errors": [f"文件不存在：{source}"],
            "summary": {},
        }
    if not MIN_LINE_SPACING_PT <= line_spacing_pt <= MAX_LINE_SPACING_PT:
        return {
            "ok": False,
            "file": str(source),
            "errors": [
                f"期望行距超出范围：应在 {MIN_LINE_SPACING_PT:g}—{MAX_LINE_SPACING_PT:g} 磅之间"
            ],
            "summary": {},
        }
    data: dict[str, Any] | None = None
    if input_path is not None:
        try:
            data = load_input(input_path)
        except InputError as exc:
            return {
                "ok": False,
                "file": str(source),
                "errors": [f"输入 JSON 未通过校验：{error}" for error in exc.errors],
                "summary": {},
            }
    try:
        doc = Document(str(source))
    except Exception as exc:  # python-docx raises several package/zip types
        return {
            "ok": False,
            "file": str(source),
            "errors": [f"无法打开 DOCX：{exc}"],
            "summary": {},
        }

    sections = doc.sections
    if len(sections) != 1:
        errors.append(f"仅支持单节 DOCX；实际有 {len(sections)} 节")
    else:
        section = sections[0]
        width_mm = section.page_width.mm
        height_mm = section.page_height.mm
        if abs(width_mm - PAGE_WIDTH_MM) > 0.2 or abs(height_mm - PAGE_HEIGHT_MM) > 0.2:
            errors.append(
                f"纸张应为 A4 {PAGE_WIDTH_MM:g}×{PAGE_HEIGHT_MM:g} mm，"
                f"实际 {width_mm:.2f}×{height_mm:.2f} mm"
            )
        for label, actual_mm, target_mm in (
            ("上", section.top_margin.mm, TOP_MARGIN_MM),
            ("下", section.bottom_margin.mm, BOTTOM_MARGIN_MM),
            ("左", section.left_margin.mm, LEFT_MARGIN_MM),
            ("右", section.right_margin.mm, RIGHT_MARGIN_MM),
        ):
            if abs(actual_mm - target_mm) > MARGIN_TOLERANCE_MM + 0.01:
                errors.append(
                    f"{label}页边距应在 {target_mm:g} mm±{MARGIN_TOLERANCE_MM:g} mm 内，"
                    f"实际 {actual_mm:.2f} mm"
                )

        if not doc.settings.odd_and_even_pages_header_footer:
            errors.append("未启用奇偶页不同页脚（w:evenAndOddHeaders）")
        odd_footer = section.footer
        even_footer = section.even_page_footer
        if odd_footer.is_linked_to_previous or even_footer.is_linked_to_previous:
            errors.append("奇偶页页脚必须为显式定义，不能链接到未定义的前节")
        else:
            try:
                if odd_footer.part.partname == even_footer.part.partname:
                    errors.append("奇偶页页脚共用了同一个部件，无法实现左右位置切换")
            except (AttributeError, ValueError):
                errors.append("无法读取奇、偶页页脚部件")
        _process_footer(
            odd_footer,
            expected_alignment="right",
            keep_side="right",
            context="单页码（奇数页）页脚",
            errors=errors,
        )
        _process_footer(
            even_footer,
            expected_alignment="left",
            keep_side="left",
            context="双页码（偶数页）页脚",
            errors=errors,
        )

    actual: list[dict[str, Any]] = []
    _inspect_paragraph_semantics(doc, actual, errors)

    # First pass: validate formatting, semantic ordering, and generic structure.
    heading_counters = [0] * 5
    heading_totals = [0] * 5
    body_paragraph_count = 0
    table_count = 0
    caption_count = 0
    table_checks_done: list[dict[str, Any]] = []
    attachment_started = False
    attachment_closed = False
    attachment_number = 0
    attachment_blocks = 0
    signature_lines: list[str] = []
    signature_started = False
    _validate_title(actual, line_spacing_pt, errors)
    _validate_closing(actual, errors)

    # Resolve actual tables once so the generic checks and source comparison share results.
    expected_table_alignments: list[list[str]] = []
    if data is not None:
        expected_table_alignments = [
            item["block"].get(
                "alignments",
                ["left"] * len(item["block"]["columns"]),
            )
            for item in number_body_blocks(data["body"])
            if item["kind"] == "table"
        ]
    for index, item in enumerate(actual):
        if item["kind"] != "table":
            continue
        table_count += 1
        role_before = actual[index - 1].get("role") if index > 0 and actual[index - 1]["kind"] == "paragraph" else None
        if role_before != "table_caption":
            errors.append(f"表格[{table_count}]：前面必须紧邻一个表格标题段落（{STYLE_NAMES['table_caption']}）")
        elif index + 1 < len(actual) and actual[index + 1].get("role") == "table_caption":
            pass
        columns, rows, alignments = _validate_table(
            item["table"],
            expected_alignments=(
                expected_table_alignments[table_count - 1]
                if table_count - 1 < len(expected_table_alignments)
                else None
            ),
            line_spacing_pt=line_spacing_pt,
            context=f"表格[{table_count}]",
            errors=errors,
        )
        item["columns"] = columns
        item["rows"] = rows
        item["alignments"] = alignments
        table_checks_done.append(item)

    for index, item in enumerate(actual):
        if item["kind"] == "table":
            continue
        role = item.get("role")
        paragraph = item.get("paragraph")
        context = f"段落[{index + 1}]（{role or '未知'}）"

        if role in {"invalid", "closing"} or role in TITLE_ROLES:
            continue

        if role in {"h1", "h2", "h3", "h4", "h5"}:
            if signature_started:
                errors.append(f"{context}：落款之后不能再出现标题")
            level = int(role[1])
            if level > 1 and heading_counters[level - 2] == 0:
                errors.append(f"{context}：出现 {role} 前缺少可归属的 h{level - 1}，不能跳级")
            maximum = 20 if level == 5 else 99
            if heading_counters[level - 1] >= maximum:
                errors.append(f"{context}：{role} 编号超过上限 {maximum}")
                marker = ""
            else:
                heading_counters[level - 1] += 1
                marker = heading_number(level, heading_counters[level - 1])
            for deeper in range(level, 5):
                heading_counters[deeper] = 0
            heading_totals[level - 1] += 1
            _validate_heading(
                paragraph,
                role,
                marker,
                line_spacing_pt=line_spacing_pt,
                context=context,
                errors=errors,
            )
            continue

        if role == "paragraph":
            if signature_started:
                errors.append(f"{context}：落款之后不能再出现正文段落")
            body_paragraph_count += 1
            _validate_body_paragraph(
                paragraph,
                line_spacing_pt=line_spacing_pt,
                context=context,
                errors=errors,
            )
            if attachment_started:
                attachment_closed = True
            continue

        if role == "table_caption":
            if signature_started:
                errors.append(f"{context}：落款之后不能再出现表格标题")
            caption_count += 1
            _validate_table_caption(
                paragraph,
                line_spacing_pt=line_spacing_pt,
                context=context,
                errors=errors,
            )
            if index + 1 >= len(actual) or actual[index + 1]["kind"] != "table":
                errors.append(f"{context}：表格标题后面必须紧接表格")
            if attachment_started:
                attachment_closed = True
            continue

        if role in {"attachments_first", "attachments_rest"}:
            if signature_started:
                errors.append(f"{context}：落款之后不能再出现附件说明")
            if role == "attachments_first":
                if attachment_started:
                    if attachment_closed:
                        errors.append(f"{context}：附件说明只能有一个连续列表，不能拆分")
                    else:
                        errors.append(f"{context}：附件首项“附件：1.”重复出现")
                    continue
                attachment_started = True
                attachment_closed = False
                attachment_number = 1
                attachment_blocks += 1
                _validate_attachment(
                    paragraph,
                    role,
                    1,
                    line_spacing_pt=line_spacing_pt,
                    context=context,
                    errors=errors,
                )
            else:
                if not attachment_started:
                    errors.append(f"{context}：续项附件出现在“附件：1.”之前")
                    continue
                if attachment_closed:
                    errors.append(f"{context}：附件列表中间混入了其他类型的内容")
                    continue
                attachment_number += 1
                _validate_attachment(
                    paragraph,
                    role,
                    attachment_number,
                    line_spacing_pt=line_spacing_pt,
                    context=context,
                    errors=errors,
                )
            continue

        if role == "signature":
            signature_started = True
            signature_lines.append(paragraph.text.strip())
            if len(signature_lines) > 2:
                errors.append(f"{context}：落款最多包含署名和日期两行")
            _validate_signature(
                paragraph,
                line_spacing_pt=line_spacing_pt,
                context=context,
                errors=errors,
            )
            continue

        errors.append(f"{context}：无法识别的段落角色")

    if heading_totals[0] < 1:
        errors.append("正文至少需要一个一级标题（MM Heading 1）")
    if body_paragraph_count < 1:
        errors.append("正文至少需要一个普通正文段落（MM Body）")
    if caption_count != table_count:
        errors.append(
            f"表格标题数量（{caption_count}）必须等于表格数量（{table_count}）"
        )
    if attachment_blocks > 1:
        errors.append("只能有一个附件说明块")
    if signature_lines:
        if len(signature_lines) == 1:
            _check_date_text(signature_lines[0], "落款日期", errors)
        else:
            _check_date_text(signature_lines[-1], "落款日期", errors)
            if not signature_lines[0]:
                errors.append("落款署名不能为空")

    # Source-vs-DOCX content check. This is deliberately separate from the generic
    # checks so validator also works on a DOCX-only review.
    if data is not None:
        expected = _expected_items(data)
        actual_for_compare: list[dict[str, Any]] = []
        for item in actual:
            if item["kind"] == "paragraph":
                actual_for_compare.append(
                    {"kind": "paragraph", "role": item.get("role"), "text": item.get("text", "")}
                )
            else:
                actual_for_compare.append(
                    {
                        "kind": "table",
                        "columns": item.get("columns"),
                        "rows": item.get("rows"),
                        "alignments": item.get("alignments"),
                    }
                )
        _compare_content(expected, actual_for_compare, errors)

    # Known content fallback: if no input was provided, ensure the visible document
    # has at least one non-empty element beyond the title.
    if len(actual) <= len(TITLE_ROLES):
        errors.append("文档除标题外没有正文内容")

    return {
        "ok": not errors,
        "file": str(source.resolve()) if source.exists() else str(source),
        "errors": errors,
        "summary": {
            "title": actual[0].get("text") if actual and actual[0].get("role") == "title" else None,
            "paragraphs": sum(1 for item in actual if item["kind"] == "paragraph"),
            "body_paragraphs": body_paragraph_count,
            "headings": {f"h{i + 1}": count for i, count in enumerate(heading_totals)},
            "tables": table_count,
            "attachments": attachment_number if attachment_started else 0,
            "signature_lines": len(signature_lines),
            "page_numbers": "odd-right / even-left",
        },
    }


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="校验会议纪要 DOCX 的内容一致性、字体字号、行距、首行缩进、表格、附件和奇偶页码。"
    )
    parser.add_argument("--docx", required=True, help="待校验的 .docx 文件")
    parser.add_argument(
        "--input",
        help="生成时使用的 JSON；提供后会逐段核对文字、自动编号和表格数据",
    )
    parser.add_argument(
        "--line-spacing",
        type=float,
        default=DEFAULT_LINE_SPACING_PT,
        help=f"期望正文固定行距（磅），默认 {DEFAULT_LINE_SPACING_PT}；应等于生成参数",
    )
    parser.add_argument("--json", action="store_true", help="以 JSON 输出校验结果")
    return parser


def main(argv: list[str] | None = None) -> int:
    configure_console()
    args = _build_parser().parse_args(argv)
    result = validate_docx(
        args.docx,
        input_path=args.input,
        line_spacing_pt=args.line_spacing,
    )
    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    elif result["ok"]:
        print("✅ 校验通过：内容与版式均符合当前规则")
        print(f"   文件：{result['file']}")
        print(
            "   摘要："
            f"正文段落 {result['summary']['body_paragraphs']}，"
            f"表格 {result['summary']['tables']}，"
            f"页脚 {result['summary']['page_numbers']}"
        )
    else:
        print("❌ 校验未通过：", file=sys.stderr)
        for error in result["errors"]:
            print(f"  - {error}", file=sys.stderr)
    return 0 if result["ok"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
