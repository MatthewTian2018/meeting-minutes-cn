#!/usr/bin/env python3
"""Build the private meeting review DOCX and the chat summary from v2 JSON.

The review is for the requester only (it scores the meeting and names who
held which position), so it is a plain business document, not the formal
minutes. Every evidence ID must exist in the numbered source files; the
决策闭环率 dimension is recomputed from the action items and overrides
whatever the JSON says.

Usage:
  python3 scripts/build_review.py --input materials.json \
      --sources cleaned.txt notes.txt --output review.docx
"""

from __future__ import annotations

import argparse
import copy
import os
import re
import sys
import tempfile
from pathlib import Path
from typing import Any, Iterator

from console import configure_console

try:
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Mm, Pt
except ModuleNotFoundError as exc:  # pragma: no cover - dependency guard
    configure_console()
    raise SystemExit("缺少 python-docx。请先安装 python-docx（建议 1.2.0）后重试。") from exc

from build_docx import InputError, _is_v2, normalize_v2_document, read_json
from prep_transcript import PrepError, read_text_any
from review_schema import (
    CLOSURE_DIMENSION,
    FIELD_SEPARATOR,
    UNSPECIFIED,
    action_sentence,
    compute_closure,
    total_and_grade,
)

HEADER_TEXT = "内部资料 仅供本人参考 不对外分发"
NOTES_ONLY_TEXT = "仅依据笔记，评分可信度较低"
OVERRIDE_HINT = "提示：决策闭环率已按行动项重新计算"
SECTION_TITLES = (
    "一、总评", "二、会议定位", "三、参会角色与关注点", "四、重点、共识与分歧",
    "五、下一步行动与闭环检查", "六、评分明细", "七、改进建议", "八、附录",
)
SOURCE_LINE_RE = re.compile(r"^([PNMU]\d{2,4})\b\s*(.*)$")
TIMESTAMP_PREFIX_RE = re.compile(r"^\[\d{2}:\d{2}\]\s*")
EXCERPT_CHARS = 60
UNSPECIFIED_FILL = "FFF2CC"
FONT_BODY = "宋体"
FONT_HEADING = "黑体"
EMPTY_CELL = "—"
TRAILING_PUNCT = "。；;.，, "
MAX_KEY_CONCLUSIONS = 3
MAX_GAPS_IN_SUMMARY = 3


class ReviewError(Exception):
    """User-facing failure; ``code`` is the CLI exit status (2 or 4)."""

    def __init__(self, errors: list[str], code: int = 2) -> None:
        super().__init__("\n".join(errors))
        self.errors = errors
        self.code = code


def load_sources(paths: list[Path]) -> dict[str, str]:
    """Map evidence IDs to their text; only lines starting with an ID count."""
    sources: dict[str, str] = {}
    errors: list[str] = []
    for path in paths:
        try:
            text = read_text_any(Path(path))
        except PrepError as exc:
            raise ReviewError([str(exc)]) from exc
        for line in text.split("\n"):
            match = SOURCE_LINE_RE.match(line.rstrip())
            if not match:
                continue
            evidence_id, body = match.groups()
            if evidence_id in sources:
                errors.append(f"编号 {evidence_id} 在素材文件中重复出现（{path}）")
                continue
            sources[evidence_id] = TIMESTAMP_PREFIX_RE.sub("", body).strip()
    if errors:
        raise ReviewError(errors)
    return sources


def load_review_document(path: str | Path) -> dict[str, Any]:
    try:
        raw = read_json(path)
    except InputError as exc:
        raise ReviewError(exc.errors) from exc
    if not _is_v2(raw):
        raise ReviewError(["build_review 需要 schema_version 2 的 JSON（v1 只能生成纪要）"])
    document, errors = normalize_v2_document(raw)
    if errors or document is None:
        raise ReviewError(errors or ["输入数据无效"])
    review = document["review"]
    if review is None or set(review) == {"actions"}:
        raise ReviewError(["复盘需要完整 review（当前缺失或仅含 actions）"])
    return document


def _evidence_fields(review: dict[str, Any]) -> Iterator[tuple[str, list[str]]]:
    yield "review.meeting.evidence", review["meeting"]["evidence"]
    for i, item in enumerate(review["participants"]):
        yield f"review.participants[{i}].evidence", item["evidence"]
    for i, topic in enumerate(review["topics"]):
        yield f"review.topics[{i}].evidence", topic["evidence"]
        for j, item in enumerate(topic["disagreements"]):
            yield f"review.topics[{i}].disagreements[{j}].evidence", item["evidence"]
        for j, item in enumerate(topic["decisions"]):
            yield f"review.topics[{i}].decisions[{j}].evidence", item["evidence"]
    for i, item in enumerate(review["actions"]):
        yield f"review.actions[{i}].evidence", item["evidence"]
    for i, item in enumerate(review["condensed"]):
        yield f"review.condensed[{i}].evidence", item["evidence"]
    for i, score in enumerate(review["scores"]):
        for j, item in enumerate(score["deductions"]):
            yield f"review.scores[{i}].deductions[{j}].evidence", item["evidence"]


def check_evidence(review: dict[str, Any], sources: dict[str, str]) -> list[str]:
    return [
        f"{path}：编号 {evidence_id} 在素材文件中不存在"
        for path, ids in _evidence_fields(review)
        for evidence_id in ids
        if evidence_id not in sources
    ]


def finalize_review(review: dict[str, Any], sources: dict[str, str]) -> dict[str, Any]:
    final = copy.deepcopy(review)
    closure = compute_closure(final)
    entry = next(s for s in final["scores"] if s["dimension"] == CLOSURE_DIMENSION)
    final["closure_overridden"] = entry["score"] != closure["score"]
    entry["score"] = closure["score"]
    entry["deductions"] = closure["deductions"]
    final["closure"] = {k: closure[k] for k in ("closed", "denominator")}
    final["closure_note"] = closure["note"]
    final["total"], final["grade"], final["grade_label"] = total_and_grade(final["scores"])
    final["notes_only"] = not any(key.startswith("P") for key in sources)
    return final


# ---------------------------------------------------------------- rendering


def _set_font(run: Any, name: str, size: float, bold: bool = False) -> None:
    run.font.name = name
    run.font.size = Pt(size)
    run.font.bold = bold
    run._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), name)


def _para(document: Any, text: str, *, size: float = 10.5, bold: bool = False,
          font: str = FONT_BODY, center: bool = False) -> Any:
    paragraph = document.add_paragraph()
    if center:
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _set_font(paragraph.add_run(text), font, size, bold)
    return paragraph


def _heading(document: Any, text: str) -> None:
    _para(document, text, size=13, bold=True, font=FONT_HEADING)


def _shade(run: Any, fill: str) -> None:
    """Character shading; call after ``_set_font`` so ``w:shd`` follows ``w:sz`` in rPr."""
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    run._element.get_or_add_rPr().append(shd)


def _para_marked(document: Any, text: str, mark: str, fill: str) -> None:
    """A body paragraph in which every occurrence of ``mark`` is shaded."""
    paragraph = document.add_paragraph()
    for index, piece in enumerate(text.split(mark)):
        if index:
            run = paragraph.add_run(mark)
            _set_font(run, FONT_BODY, 10.5)
            _shade(run, fill)
        if piece:
            _set_font(paragraph.add_run(piece), FONT_BODY, 10.5)


def _action_line(action: dict[str, Any], number: int | None, topic_titles: list[str]) -> str:
    """The minutes' next-step sentence plus the review-only 交付物 and 所属议题."""
    fields = [action_sentence(action, number)]
    if action["deliverable"]:
        fields.append(f"交付物：{action['deliverable']}")
    if action["topic"] is not None:
        fields.append(f"所属议题：{topic_titles[action['topic']]}")
    return FIELD_SEPARATOR.join(fields)


def _set_borders(table: Any) -> None:
    """Explicit single-line borders; some viewers ignore style-defined borders."""
    borders = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        edge = OxmlElement(f"w:{side}")
        edge.set(qn("w:val"), "single")
        edge.set(qn("w:sz"), "4")
        edge.set(qn("w:space"), "0")
        edge.set(qn("w:color"), "000000")
        borders.append(edge)
    table._tbl.tblPr.append(borders)


def _table(document: Any, columns: list[str], rows: list[list[str]]) -> None:
    table = document.add_table(rows=1, cols=len(columns))
    table.style = "Table Grid"
    _set_borders(table)
    for cell, text in zip(table.rows[0].cells, columns):
        cell.text = ""
        _set_font(cell.paragraphs[0].add_run(text), FONT_HEADING, 10.5, bold=True)
    for row in rows:
        cells = table.add_row().cells
        for cell, text in zip(cells, row):
            _set_font(cell.paragraphs[0].add_run(text or EMPTY_CELL), FONT_BODY, 10.5)


def _ids(ids: list[str]) -> str:
    return "、".join(ids) if ids else EMPTY_CELL


def _referenced_ids(review: dict[str, Any]) -> set[str]:
    return {evidence_id for _, ids in _evidence_fields(review) for evidence_id in ids}


def render_review_docx(document_data: dict[str, Any], sources: dict[str, str], output: Path) -> None:
    review = document_data["review"]
    meeting = review["meeting"]
    doc = Document()
    section = doc.sections[0]
    section.page_width, section.page_height = Mm(210), Mm(297)
    for side in ("top_margin", "bottom_margin", "left_margin", "right_margin"):
        setattr(section, side, Mm(25))
    header = section.header.paragraphs[0]
    header.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _set_font(header.add_run(HEADER_TEXT), FONT_BODY, 9)

    _para(doc, f"会议复盘报告：{meeting['name']}", size=16, bold=True, font=FONT_HEADING, center=True)
    duration = f"约 {meeting['duration_min']} 分钟" if meeting["duration_min"] is not None else "未知"
    _para(doc, f"会议日期：{meeting['date'] or '未知'}　时长：{duration}", center=True)

    _heading(doc, SECTION_TITLES[0])
    _para(doc, f"总分 {review['total']}/100（{review['grade']} {review['grade_label']}）", bold=True)
    _para(doc, review["verdict"])
    if review["notes_only"]:
        _para(doc, NOTES_ONLY_TEXT, bold=True)

    _heading(doc, SECTION_TITLES[1])
    _para(doc, f"会议类型：{meeting['type']}（{meeting['type_basis']}）")
    _para(doc, f"召开原因：{meeting['trigger']}")
    _para(doc, f"预期效果：{meeting['expected_outcome']}")
    _para(doc, f"实际达成：{meeting['actual_outcome']}")
    _para(doc, f"依据：{_ids(meeting['evidence'])}")

    _heading(doc, SECTION_TITLES[2])
    _table(doc, ["层级", "人员", "职务", "关注点", "判定"], [
        [p["tier"], p["name"], p["title"], p["focus"], p["tier_basis"]] for p in review["participants"]
    ])
    for tier, focus in review["tier_focus"].items():
        _para(doc, f"{tier}关注：{focus}")

    _heading(doc, SECTION_TITLES[3])
    for index, topic in enumerate(review["topics"], start=1):
        suffix = "（仅见于笔记）" if topic["only_in_notes"] else ""
        _para(doc, f"{index}. {topic['title']}（{topic['importance']}）{suffix}", bold=True)
        if topic["decisions"]:
            for decision in topic["decisions"]:
                _para(doc, f"结论：{decision['text']}（{decision['strength']}；依据 {_ids(decision['evidence'])}）")
        else:
            _para(doc, "结论：未形成结论")
        if topic["consensus"]:
            _para(doc, "共识：" + "；".join(topic["consensus"]))
        for item in topic["disagreements"]:
            views = "；".join(
                f"{pos['who']}：{pos['view'].rstrip(TRAILING_PUNCT)}" for pos in item["positions"]
            )
            resolver = f"，裁决人：{item['resolved_by']}" if item["resolved_by"] else ""
            _para(doc, f"分歧：{item['point']}——{views}（处理：{item['status']}{resolver}）")

    _heading(doc, SECTION_TITLES[4])
    titles = [t["title"] for t in review["topics"]]
    actions = review["actions"]
    for number, action in enumerate(actions, start=1):
        line = _action_line(action, number if len(actions) > 1 else None, titles)
        _para_marked(doc, line, UNSPECIFIED, UNSPECIFIED_FILL)
    if not actions:
        _para(doc, "无")
    if review["closure_note"]:
        _para(doc, f"闭环检查：{review['closure_note']}")
    else:
        closure = review["closure"]
        _para(doc, f"闭环检查：需形成结论的议题 {closure['denominator']} 个，已闭环 {closure['closed']} 个。")

    _heading(doc, SECTION_TITLES[5])
    _table(doc, ["维度", "得分", "扣分原因", "依据"], [
        [s["dimension"], f"{s['score']}/20",
         "；".join(f"−{d['points']} {d['reason']}" for d in s["deductions"]),
         _ids([i for d in s["deductions"] for i in d["evidence"]])]
        for s in review["scores"]
    ])

    _heading(doc, SECTION_TITLES[6])
    for index, suggestion in enumerate(review["suggestions"], start=1):
        _para(doc, f"{index}. {suggestion}")

    _heading(doc, SECTION_TITLES[7])
    _para(doc, "一句话带过的细节", bold=True)
    for item in review["condensed"] or []:
        _para(doc, f"{item['what']}：{item['one_line']}（{_ids(item['evidence'])}）")
    if not review["condensed"]:
        _para(doc, "无")
    _para(doc, "待补充", bold=True)
    for gap in document_data["gaps"]:
        _para(doc, f"{gap['item']}（影响：{gap['impact']}；建议：{gap['suggest']}）")
    if not document_data["gaps"]:
        _para(doc, "无")
    _para(doc, "依据摘录", bold=True)
    referenced = _referenced_ids(review)
    for evidence_id, text in sources.items():
        if evidence_id in referenced:
            _para(doc, f"{evidence_id}：{text[:EXCERPT_CHARS]}", size=9)

    handle = tempfile.NamedTemporaryFile(prefix=".meeting-review-", suffix=".docx",
                                         dir=str(output.parent), delete=False)
    temp_path = Path(handle.name)
    handle.close()
    try:
        doc.save(str(temp_path))
        os.replace(temp_path, output)
    finally:
        if temp_path.exists():
            temp_path.unlink()


def summary_lines(document_data: dict[str, Any], output: Path) -> list[str]:
    review = document_data["review"]
    meeting = review["meeting"]
    lines = [
        f"【会议复盘】{meeting['name']}｜{meeting['type']}｜总分 {review['total']}/100"
        f"（{review['grade']} {review['grade_label']}）",
        f"总评：{review['verdict']}",
    ]
    if review["notes_only"]:
        lines.append(NOTES_ONLY_TEXT)
    ordered = sorted(review["topics"], key=lambda t: t["importance"] != "重点")
    decided = [t for t in ordered if t["decisions"]][:MAX_KEY_CONCLUSIONS]
    if decided:
        lines.append("关键结论：")
        lines.extend(f"{i}. {t['title']}：{t['decisions'][0]['text']}" for i, t in enumerate(decided, start=1))
    actions = review["actions"]
    unspecified = sum(1 for a in actions if UNSPECIFIED in (a["owner"], a["due"]))
    lines.append(f"行动项：共 {len(actions)} 项，其中 {unspecified} 项责任方或时限待明确")
    gaps = document_data["gaps"]
    if gaps:
        shown = "；".join(g["item"] for g in gaps[:MAX_GAPS_IN_SUMMARY])
        lines.append(f"待补充：{shown}（共 {len(gaps)} 项）")
    else:
        lines.append("待补充：无")
    lines.append(f"复盘文件：{output.resolve()}")
    return lines


def _build(input_path: str | Path, source_paths: list, output_path: str | Path,
           *, force: bool) -> tuple[list[str], dict[str, Any]]:
    output = Path(output_path)
    document_data = load_review_document(input_path)
    sources = load_sources([Path(p) for p in source_paths])
    errors = check_evidence(document_data["review"], sources)
    if errors:
        raise ReviewError(errors)
    if output.suffix.lower() != ".docx":
        raise ReviewError(["输出文件扩展名必须是 .docx"], code=4)
    if not output.parent.exists():
        raise ReviewError([f"输出目录不存在：{output.parent}"], code=4)
    if output.exists() and not force:
        raise ReviewError([f"输出文件已存在：{output}。请换新路径或使用 --force。"], code=4)
    document_data = dict(document_data, review=finalize_review(document_data["review"], sources))
    render_review_docx(document_data, sources, output)
    return summary_lines(document_data, output), document_data["review"]


def build_review(input_path: str | Path, source_paths: list, output_path: str | Path,
                 *, force: bool = False) -> list[str]:
    """Validate, render the review DOCX atomically, and return the chat summary."""
    lines, _ = _build(input_path, source_paths, output_path, force=force)
    return lines


def main(argv: list[str] | None = None) -> int:
    configure_console()
    parser = argparse.ArgumentParser(description="从 v2 JSON 生成会议复盘（内部）DOCX，并输出对话摘要。")
    parser.add_argument("--input", required=True, help="v2 materials JSON")
    parser.add_argument("--sources", required=True, nargs="+", help="带编号的素材文件：清洗稿、笔记、其他材料、用户补充")
    parser.add_argument("--output", required=True, help="复盘 .docx 输出路径（目录需已存在）")
    parser.add_argument("--force", action="store_true", help="允许覆盖已存在的输出文件")
    args = parser.parse_args(argv)
    try:
        lines, review = _build(args.input, args.sources, args.output, force=args.force)
    except ReviewError as exc:
        print("❌ 未生成复盘：", file=sys.stderr)
        for error in exc.errors:
            print(f"  - {error}", file=sys.stderr)
        return exc.code
    print("\n".join(lines))
    if review["closure_overridden"]:
        print(OVERRIDE_HINT)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
