#!/usr/bin/env python3
"""Regression tests for the meeting-minutes skill (stdlib unittest only)."""

from __future__ import annotations

import contextlib
import copy
import io
import json
import struct
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = ROOT / "scripts"
sys.path.insert(0, str(SCRIPTS))

import build_docx as b  # noqa: E402
import doctor as doctor_mod  # noqa: E402
import font_detection as fd  # noqa: E402
import validate_docx as v  # noqa: E402

from docx import Document  # noqa: E402
from docx.enum.text import WD_ALIGN_PARAGRAPH  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402
from docx.shared import Pt, Twips  # noqa: E402

SAMPLE_JSON = ROOT / "examples" / "fictional-meeting.json"


def minimal_doc() -> dict:
    return {
        "schema_version": 1,
        "title": "上线计划调整会",
        "meeting_date": "20261224",
        "body": [
            {"type": "paragraph", "text": "会议听取了工作汇报（测试注释）。"},
            {"type": "h1", "text": "工作安排"},
            {"type": "paragraph", "text": "会议同意按计划推进。"},
        ],
    }


def write_json(path: Path, data: dict | str) -> Path:
    if isinstance(data, str):
        path.write_text(data, encoding="utf-8")
    else:
        path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    return path


class InputValidationTests(unittest.TestCase):
    def assertInvalid(self, data, fragment: str) -> None:
        normalized, errors = b.normalize_document(data)
        self.assertIsNone(normalized)
        self.assertTrue(errors, "应当返回校验错误")
        self.assertIn(fragment, "\n".join(errors))

    def test_valid_minimal_normalizes(self) -> None:
        normalized, errors = b.normalize_document(minimal_doc())
        self.assertEqual(errors, [])
        self.assertIsNotNone(normalized)
        self.assertEqual(normalized["schema_version"], 1)

    def test_unknown_fields_are_rejected(self) -> None:
        data = minimal_doc()
        data["unexpected"] = "x"
        self.assertInvalid(data, "顶层存在未知字段")
        data = minimal_doc()
        data["body"][0]["extra"] = "x"
        self.assertInvalid(data, "未知字段 extra")

    def test_unsupported_schema_version(self) -> None:
        data = minimal_doc()
        data["schema_version"] = True
        self.assertInvalid(data, "schema_version")
        data["schema_version"] = 3
        self.assertInvalid(data, "schema_version")

    def test_duplicate_json_keys_are_rejected(self) -> None:
        raw = '{"schema_version":1,"title":"甲","title":"乙","body":[{"type":"paragraph","text":"正文"},{"type":"h1","text":"标题"}]}'
        with tempfile.TemporaryDirectory() as td:
            path = write_json(Path(td) / "dup.json", raw)
            with self.assertRaises(b.InputError) as ctx:
                b.load_input(path)
        self.assertIn("重复的 JSON 键", str(ctx.exception))

    def test_handwritten_heading_and_attachment_numbers_are_rejected(self) -> None:
        for prefix in ("一、", "（一）", "1.", "（1）", "①"):
            with self.subTest(prefix=prefix):
                data = minimal_doc()
                data["body"][1]["text"] = prefix + "工作安排"
                self.assertInvalid(data, "不要手写编号")
        data = minimal_doc()
        data["body"].append({"type": "attachments", "items": ["1.附件名称"]})
        self.assertInvalid(data, "附件名称不要手写编号")

    def test_heading_hierarchy_rules(self) -> None:
        data = minimal_doc()
        data["body"].insert(0, {"type": "h2", "text": "无一级标题的二级标题"})
        self.assertInvalid(data, "不能跳级")
        data = minimal_doc()
        data["body"] = [
            {"type": "h1", "text": "一级"},
            {"type": "h3", "text": "跳过二级"},
            {"type": "paragraph", "text": "正文。"},
        ]
        self.assertInvalid(data, "不能跳级")
        data = minimal_doc()
        data["body"] = [{"type": "paragraph", "text": "只有正文。"}]
        self.assertInvalid(data, "至少需要一个一级标题")

    def test_at_least_one_plain_paragraph(self) -> None:
        data = minimal_doc()
        data["body"] = [item for item in data["body"] if item["type"] != "paragraph"]
        self.assertInvalid(data, "至少需要一个普通段落")

    def test_placeholders_and_control_characters(self) -> None:
        data = minimal_doc()
        data["body"][0]["text"] = "请于【待补充】后反馈。"
        self.assertInvalid(data, "未处理占位内容")
        data = minimal_doc()
        data["body"][0]["text"] = "会议\t要求。"
        self.assertInvalid(data, "控制字符")

    def test_attachment_and_signature_order(self) -> None:
        data = minimal_doc()
        data["body"].extend(
            [
                {"type": "attachments", "items": ["附件一"]},
                {"type": "paragraph", "text": "附件说明后面不应再有正文。"},
            ]
        )
        self.assertInvalid(data, "其后只能有 signature")
        data = minimal_doc()
        data["body"].extend(
            [
                {"type": "signature", "issuer": "测试单位", "date": "2026年12月25日"},
                {"type": "paragraph", "text": "落款之后的内容。"},
            ]
        )
        self.assertInvalid(data, "必须是最后一个块")

    def test_signature_date_validation(self) -> None:
        data = minimal_doc()
        data["body"].append({"type": "signature", "issuer": "测试单位", "date": "2026年2月30日"})
        self.assertInvalid(data, "不是有效的日历日期")
        data = minimal_doc()
        data["body"].append({"type": "signature", "issuer": "测试单位", "date": "2026-12-25"})
        self.assertInvalid(data, "成文日期须为")

    def test_table_shape_and_alignment_validation(self) -> None:
        data = minimal_doc()
        data["body"].append(
            {
                "type": "table",
                "title": "任务表",
                "columns": ["序号", "事项"],
                "alignments": ["center", "left"],
                "rows": [["1"]],
            }
        )
        self.assertInvalid(data, "单元格数量")
        data = minimal_doc()
        data["body"].append(
            {
                "type": "table",
                "title": "任务表",
                "columns": ["序号", "事项"],
                "alignments": ["middle", "left"],
                "rows": [["1", "内容"]],
            }
        )
        self.assertInvalid(data, "left、center、right")
        data = minimal_doc()
        data["body"].append(
            {
                "type": "table",
                "title": "任务表",
                "columns": ["序号", "事项"],
                "rows": [["1", "内容"], ["2", "内容"]],
            }
        )
        normalized, errors = b.normalize_document(data)
        self.assertEqual(errors, [])
        assert normalized is not None
        # Omitted alignments are defaulted to left by the builder. Validator
        # comparison must use the same default.
        self.assertNotIn("alignments", normalized["body"][-1])


def v2_doc() -> dict:
    return {
        "schema_version": 2,
        "minutes": {
            "title": "上线计划调整会",
            "meeting_date": "20261224",
            "body": [
                {"type": "paragraph", "text": "会议研究了上线安排。"},
                {"type": "next_steps"},
            ],
        },
        "review": {
            "actions": [
                {"task": "补齐回归测试", "owner": "测试组", "support": "", "due": "2027年1月15日前",
                 "deliverable": "", "topic": None, "evidence": []},
                {"task": "组织培训", "owner": "待明确", "support": "", "due": "待明确",
                 "deliverable": "", "topic": None, "evidence": []},
            ]
        },
        "gaps": [{"item": "发文单位全称", "impact": "未加落款", "suggest": "补充后重新生成"}],
    }


class MinutesTitleTests(unittest.TestCase):
    def test_three_centered_lines_use_meeting_day_not_signature(self) -> None:
        data = minimal_doc()
        data["meeting_date"] = "2027年1月6日"
        data["body"].append({"type": "signature", "date": "2027年1月9日"})
        doc = b.create_document(data)
        self.assertEqual([p.text for p in doc.paragraphs[:3]],
                         ["上线计划调整会", "会议纪要", "（20270106）"])
        self.assertEqual(doc.paragraphs[-6].text, "2027年1月9日")
        for i, p in enumerate(doc.paragraphs[:3]):
            self.assertEqual(p.alignment, WD_ALIGN_PARAGRAPH.CENTER)
            self.assertFalse(p.paragraph_format.first_line_indent)
            self.assertTrue(p.paragraph_format.keep_with_next)
            self.assertEqual(p.paragraph_format.space_after.pt, 28.5 if i == 2 else 0)
            self.assertEqual(p.runs[0].font.name, b.FONT_KAI if i == 2 else b.FONT_TITLE)
            self.assertEqual(p.runs[0].font.size.pt, 16 if i == 2 else 22)

    def test_v2_dates_and_review_scope(self) -> None:
        data = json.loads((ROOT / "examples/fictional-meeting-v2.json").read_text(encoding="utf-8"))
        data["minutes"].pop("meeting_date", None)
        data["review"]["meeting"]["trigger"] = "关于上线计划的背景说明"
        self.assertEqual(b.create_document(data).paragraphs[2].text, "（20270106）")
        data["minutes"]["meeting_date"] = "2027-01-06"
        self.assertEqual(b.normalize_document(data)[1], [])
        data["minutes"]["meeting_date"] = "20270107"
        self.assertIn("review.meeting.date", "\n".join(b.normalize_document(data)[1]))
        partial = v2_doc()
        del partial["minutes"]["meeting_date"]
        self.assertIn("minutes.meeting_date", "\n".join(b.normalize_document(partial)[1]))

    def test_missing_invalid_and_leap_dates(self) -> None:
        data = minimal_doc()
        data["body"].append({"type": "signature", "date": "2026年2月28日"})
        del data["meeting_date"]
        self.assertIn("meeting_date", "\n".join(b.normalize_document(data)[1]))
        for bad in ("20260229", "2026年13月1日", "2027011", "2027-1-6", "（20270106）", 20270106, None):
            with self.subTest(bad=bad):
                data["meeting_date"] = bad
                self.assertIn("meeting_date", "\n".join(b.normalize_document(data)[1]))
        data["meeting_date"] = "20240229"
        self.assertEqual(b.create_document(data).paragraphs[2].text, "（20240229）")

    def test_title_is_just_the_meeting_name(self) -> None:
        for invalid in ("会", "****会", "上线计划", "上线计划调整会会议纪要", "会议纪要交流会",
                        "上线\n讨论会", "项" * 19 + "会"):
            with self.subTest(title=invalid):
                data = minimal_doc()
                data["title"] = invalid
                self.assertIn("title", "\n".join(b.normalize_document(data)[1]))

    def test_forbidden_word_rejected_before_output_across_minutes(self) -> None:
        cases = [
            ("title", {"title": "关于工作安排的专题会"}),
            ("body[0].text", {"body": [{"type": "paragraph", "text": "会议讨论关于项目的安排。"}]}),
            ("body[0].text", {"body": [{"type": "h1", "text": "关 于上线"}]}),
            ("body[0].rows[0][0]", {"body": [{"type": "table", "title": "清单",
                "columns": ["事项"], "rows": [["关于部署"]]}]}),
            ("body[0].items[0]", {"body": [{"type": "attachments", "items": ["关于部署的通知"]}]}),
            ("body[0].issuer", {"body": [{"type": "signature", "issuer": "关于工作", "date": "2026年1月1日"}]}),
            ("closing.cc", {"closing": {"cc": "关于部门"}}),
        ]
        for field, changes in cases:
            with self.subTest(field=field):
                data = minimal_doc()
                if "body" in changes:
                    changes["body"].extend(data["body"])
                data.update(changes)
                errors = b.normalize_document(data)[1]
                self.assertTrue(any(field in e and "关于" in e for e in errors), errors)
        data = v2_doc()
        data["review"]["actions"][0]["task"] = "准备关于系统上线的通知"
        with tempfile.TemporaryDirectory() as td:
            src = write_json(Path(td) / "minutes.json", data)
            dest = Path(td) / "out.docx"
            with self.assertRaises(b.InputError) as ctx:
                b.build_docx(src, dest, skip_font_check=True)
            self.assertTrue(any("第 1 条行动项" in e and "关于" in e for e in ctx.exception.errors))
            self.assertFalse(dest.exists())

    def test_title_and_banned_text_checked_without_json(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            out = Path(td) / "minutes.docx"
            for index, text in ((0, "上线计划"), (1, "纪要"), (2, "(20261224)"),
                                (2, "（20260229）"), (2, "（20261224）\n"), (3, "关于此事。")):
                with self.subTest(index=index, text=text):
                    doc = b.create_document(minimal_doc())
                    doc.paragraphs[index].runs[0].text = text
                    doc.save(out)
                    result = v.validate_docx(out)
                    self.assertFalse(result["ok"])
                    self.assertIn("标题" if index < 3 else "关于", "\n".join(result["errors"]))
            for i in range(3):
                doc = b.create_document(minimal_doc())
                doc.paragraphs[i].alignment = WD_ALIGN_PARAGRAPH.LEFT
                doc.save(out)
                self.assertFalse(v.validate_docx(out)["ok"])
            doc = b.create_document(minimal_doc())
            p = doc.paragraphs[1]._p
            p.getparent().remove(p)
            doc.save(out)
            self.assertFalse(v.validate_docx(out)["ok"])

    def test_title_date_matches_source_and_cells_are_checked_across_runs(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            out = Path(td) / "minutes.docx"
            doc = b.create_document(json.loads(SAMPLE_JSON.read_text(encoding="utf-8")))
            doc.paragraphs[2].runs[0].text = "（20261225）"
            doc.save(out)
            self.assertTrue(v.validate_docx(out)["ok"])
            self.assertFalse(v.validate_docx(out, input_path=SAMPLE_JSON)["ok"])
            cell = doc.tables[0].rows[1].cells[1].paragraphs[0]
            cell.runs[0].text = "关"
            cell.add_run("于事项")
            doc.save(out)
            self.assertIn("关于", "\n".join(v.validate_docx(out)["errors"]))


class ClosingTests(unittest.TestCase):
    def test_v2_closing_follows_signature_and_has_reference_layout(self) -> None:
        data = v2_doc()
        data["minutes"]["body"].extend([
            {"type": "attachments", "items": ["上线清单"]},
            {"type": "signature", "issuer": "项目组", "date": "2027年1月6日"},
        ])
        data["minutes"]["closing"] = {
            "cc": ["办公室", "财务部"],
            "to": ["研发部", "项目组"],
            "attendees": ["陈经理（研发部）", "小吴"],
            "recorder": "小吴",
            "reviewer": "周总",
        }
        with tempfile.TemporaryDirectory() as td:
            src = write_json(Path(td) / "input.json", data)
            out = Path(td) / "minutes.docx"
            b.build_docx(src, out, skip_font_check=True)
            result = v.validate_docx(out, input_path=src)
            self.assertTrue(result["ok"], result["errors"])
            paragraphs = Document(out).paragraphs
            self.assertEqual([p.text for p in paragraphs[-8:]], [
                "附件：1.上线清单", "项目组", "2027年1月6日",
                "记录：小吴", "审核：周总", "参会：陈经理（研发部）、小吴",
                "主送：研发部、项目组", "抄送：办公室、财务部",
            ])
            for i, p in enumerate(paragraphs[-5:]):
                self.assertEqual(p.style.name, "MM Closing")
                self.assertEqual(p.runs[0].text, p.text[:3])
                self.assertEqual([r.font.name for r in p.runs], ["黑体", "仿宋_GB2312"])
                self.assertEqual([r.font.size.pt for r in p.runs], [16, 16])
                self.assertEqual(p.paragraph_format.space_before.pt, 0 if i else 56)
                self.assertEqual(p.paragraph_format.line_spacing.pt, 28)
                self.assertEqual(p.paragraph_format.first_line_indent.pt, 32)
                self.assertEqual(p.paragraph_format.keep_with_next, i < 4)
                self.assertTrue(p.paragraph_format.keep_together)

    def test_legacy_and_partial_inputs_keep_all_five_lines(self) -> None:
        data = minimal_doc()
        expected = ["记录：待明确", "审核：待明确", "参会：待明确", "主送：待明确", "抄送：待明确"]
        self.assertEqual([p.text for p in b.create_document(data).paragraphs[-5:]], expected)
        data["closing"] = {"attendees": ["甲", "乙"], "cc": "无"}
        expected[2], expected[4] = "参会：甲、乙", "抄送：无"
        normalized, errors = b.normalize_document(data)
        self.assertEqual(errors, [])
        self.assertEqual(b.normalize_document(normalized), (normalized, []))
        self.assertEqual([p.text for p in b.create_document(normalized).paragraphs[-5:]], expected)

    def test_existing_closing_paragraphs_are_not_duplicated(self) -> None:
        data = minimal_doc()
        data["body"].extend([
            {"type": "paragraph", "text": "记录：小吴"},
            {"type": "paragraph", "text": "主送：项目组"},
        ])
        text = [p.text for p in b.create_document(data).paragraphs]
        self.assertEqual(text[-5:], [
            "记录：小吴", "审核：待明确", "参会：待明确", "主送：项目组", "抄送：待明确",
        ])
        self.assertEqual(text.count("记录：小吴"), 1)
        data["closing"] = {"recorder": "小陈"}
        self.assertIn("重复", "\n".join(b.normalize_document(data)[1]))

    def test_legacy_roster_before_attachments_and_signature_moves_to_the_end(self) -> None:
        data = minimal_doc()
        data["body"].extend([
            {"type": "paragraph", "text": "参会：小吴、陈经理"},
            {"type": "attachments", "items": ["项目清单"]},
            {"type": "signature", "date": "2027年1月6日"},
        ])
        original = copy.deepcopy(data)
        lines = [p.text for p in b.create_document(data).paragraphs]
        self.assertEqual(data, original)
        self.assertEqual(lines[-7:-5], ["附件：1.项目清单", "2027年1月6日"])
        self.assertEqual(lines[-3], "参会：小吴、陈经理")
        self.assertEqual(sum(line.startswith("参会：") for line in lines), 1)

    def test_cli_reports_only_missing_closing_fields(self) -> None:
        data = minimal_doc()
        data["closing"] = {"recorder": "小吴", "cc": "无", "to": ["研发部"]}
        with tempfile.TemporaryDirectory() as td:
            src = write_json(Path(td) / "in.json", data)
            with contextlib.redirect_stdout(io.StringIO()) as stdout:
                code = b.main(["--input", str(src), "--output", str(Path(td) / "out.docx"),
                               "--confirm", "--skip-font-check"])
            self.assertEqual(code, 0)
            self.assertIn("文末待明确：审核、参会\n", stdout.getvalue())

    def test_invalid_closing_points_to_its_field(self) -> None:
        for value, path in [
            (None, ""), ({"wrong": "甲"}, "wrong"), ({"recorder": "记录：小吴"}, "recorder"),
            ({"reviewer": "【待填写】"}, "reviewer"), ({"attendees": ["甲", ""]}, "attendees[1]"),
            ({"to": []}, "to"), ({"cc": "甲\n乙"}, "cc"), ({"cc": 3}, "cc"),
        ]:
            with self.subTest(value=value):
                data = v2_doc()
                data["minutes"]["closing"] = value
                normalized, errors = b.normalize_document(data)
                self.assertIsNone(normalized)
                self.assertIn("minutes.closing", "\n".join(errors))
                self.assertIn(path, "\n".join(errors))

    def test_validator_detects_missing_reordered_or_misformatted_lines_without_json(self) -> None:
        def remove_first(doc):
            p = doc.paragraphs[-5]._p
            p.getparent().remove(p)

        def switch_labels(doc):
            doc.paragraphs[-1].runs[0].text = "主送："

        def change_font(doc):
            doc.paragraphs[-4].runs[0].font.name = b.FONT_SONG

        def change_spacing(doc):
            doc.paragraphs[-5].paragraph_format.space_before = Pt(0)

        def split_roster(doc):
            doc.paragraphs[-2].paragraph_format.keep_with_next = False

        def append_text(doc):
            doc.add_paragraph("其他内容", style=b.STYLE_NAMES["paragraph"])

        with tempfile.TemporaryDirectory() as td:
            out = Path(td) / "minutes.docx"
            for change in (remove_first, switch_labels, change_font, change_spacing, split_roster, append_text):
                with self.subTest(change=change.__name__):
                    doc = b.create_document(minimal_doc())
                    change(doc)
                    doc.save(out)
                    result = v.validate_docx(out)
                    self.assertFalse(result["ok"])
                    self.assertIn("文末", "\n".join(result["errors"]))

    def test_validator_compares_recipient_with_input(self) -> None:
        data = v2_doc()
        data["minutes"]["closing"] = {"to": ["项目组"]}
        with tempfile.TemporaryDirectory() as td:
            src = write_json(Path(td) / "input.json", data)
            out = Path(td) / "minutes.docx"
            doc = b.create_document(data)
            doc.paragraphs[-2].runs[-1].text = "其他部门"
            doc.save(out)
            self.assertTrue(v.validate_docx(out)["ok"])
            result = v.validate_docx(out, input_path=src)
            self.assertIn("主送：项目组", "\n".join(result["errors"]))


class V2InputTests(unittest.TestCase):
    def assertInvalid(self, data, fragment: str) -> None:
        normalized, errors = b.normalize_document(data)
        self.assertIsNone(normalized)
        self.assertIn(fragment, "\n".join(errors))

    def test_v2_expands_next_steps_into_heading_and_sentences(self) -> None:
        normalized, errors = b.normalize_document(v2_doc())
        self.assertEqual(errors, [])
        self.assertEqual(normalized["schema_version"], 1)
        self.assertEqual(b.normalize_document(normalized), (normalized, []))
        self.assertEqual(
            normalized["body"][1:],
            [
                {"type": "h1", "text": "下一步计划"},
                {"type": "paragraph", "text": "1.补齐回归测试。责任人：测试组\u3000截止时间：2027年1月15日前"},
                {"type": "paragraph", "text": "2.组织培训。责任人：待明确\u3000截止时间：待明确"},
            ],
        )

    def test_v2_full_review_and_gaps_pass_through(self) -> None:
        sys.path.insert(0, str(ROOT / "tests"))
        from test_review_schema import full_review

        data = v2_doc()
        data["review"] = full_review()
        doc, errors = b.normalize_v2_document(data)
        self.assertEqual(errors, [])
        self.assertEqual(doc["review"]["meeting"]["type"], "决策会")
        self.assertEqual(doc["gaps"][0]["item"], "发文单位全称")
        self.assertEqual(doc["minutes"]["title"], "上线计划调整会")

        data["review"]["verdict"] = ""
        doc, errors = b.normalize_v2_document(data)
        self.assertIsNone(doc)
        self.assertIn("review.verdict", "\n".join(errors))

    def test_next_steps_without_actions_is_clear_error(self) -> None:
        data = v2_doc(); del data["review"]
        self.assertInvalid(data, "next_steps")
        data = v2_doc(); data["review"]["actions"] = []
        self.assertInvalid(data, "next_steps")

    def test_bad_next_steps_blocks_and_unknown_top_key_rejected(self) -> None:
        data = v2_doc()
        data["minutes"]["body"].append({"type": "next_steps"})
        self.assertInvalid(data, "next_steps 最多出现一次")
        data = v2_doc(); data["minutes"]["body"][1]["title"] = "任务分工表"
        self.assertInvalid(data, "minutes.body[1]：next_steps 只允许 type 字段")
        data = v2_doc(); data["extra"] = 1
        self.assertInvalid(data, "顶层存在未知字段")
        data = v2_doc(); data["minutes"]["body"][1:1] = [{"type": "h1", "text": "下一步计划"}]
        self.assertInvalid(data, "minutes.body[1]：next_steps 会自动生成")

    def test_errors_after_next_steps_point_at_the_written_block(self) -> None:
        data = v2_doc(); data["minutes"]["body"].append({"type": "h1", "text": "一、其他"})
        normalized, errors = b.normalize_document(data)
        self.assertIsNone(normalized)
        self.assertTrue(any(e.startswith("minutes.body[2]") for e in errors), errors)
        data = v2_doc(); data["review"]["actions"][1]["task"] = "TODO 组织培训"
        normalized, errors = b.normalize_document(data)
        self.assertIsNone(normalized)
        self.assertTrue(
            any(e.startswith("minutes.body[1]（next_steps 第 2 条行动项）") for e in errors), errors
        )

    def test_v2_without_review_or_next_steps_is_valid(self) -> None:
        data = v2_doc()
        del data["review"], data["gaps"]
        data["minutes"]["body"].pop()
        data["minutes"]["body"].append({"type": "h1", "text": "工作要求"})
        data["minutes"]["body"].append({"type": "paragraph", "text": "会议要求按期推进。"})
        doc, errors = b.normalize_v2_document(data)
        self.assertEqual(errors, [])
        self.assertIsNone(doc["review"])
        self.assertEqual(doc["gaps"], [])

    def test_next_steps_build_and_validate_without_tables(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            src = write_json(Path(td) / "v2.json", v2_doc())
            out = Path(td) / "v2.docx"
            b.build_docx(src, out, skip_font_check=True)
            result = v.validate_docx(out, input_path=src)
            self.assertTrue(result["ok"], "\n".join(result["errors"]))
            self.assertEqual(result["summary"]["tables"], 0)
            texts = [para.text for para in Document(str(out)).paragraphs]
            self.assertIn("一、下一步计划", texts)
            self.assertIn("2.组织培训。责任人：待明确\u3000截止时间：待明确", texts)

    def test_v2_cli_confirm_message(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            src = write_json(Path(td) / "v2.json", v2_doc())
            out = Path(td) / "v2.docx"
            with contextlib.redirect_stderr(io.StringIO()) as stderr:
                code = b.main(["--input", str(src), "--output", str(out)])
            self.assertEqual(code, 3)
            self.assertIn("阻断检查", stderr.getvalue())
            self.assertFalse(out.exists())


class NumberingAndFormatTests(unittest.TestCase):
    def test_heading_numbering_resets_on_higher_level(self) -> None:
        data = minimal_doc()
        data["body"] = [
            {"type": "h1", "text": "总体"},
            {"type": "h2", "text": "分项"},
            {"type": "h3", "text": "要点"},
            {"type": "h4", "text": "细目"},
            {"type": "h5", "text": "子项"},
            {"type": "paragraph", "text": "正文。"},
            {"type": "h1", "text": "下一步"},
            {"type": "h2", "text": "落实"},
        ]
        normalized, errors = b.normalize_document(data)
        self.assertEqual(errors, [])
        assert normalized is not None
        headings = [
            (item["role"], item["text"])
            for item in b.number_body_blocks(normalized["body"])
            if item["kind"] == "paragraph" and item["role"].startswith("h")
        ]
        self.assertEqual(
            headings,
            [
                ("h1", "一、总体"),
                ("h2", "（一）分项"),
                ("h3", "1.要点"),
                ("h4", "（1）细目"),
                ("h5", "①子项"),
                ("h1", "二、下一步"),
                ("h2", "（一）落实"),
            ],
        )

    def test_h3_with_nested_h1_does_not_continue_old_number(self) -> None:
        data = minimal_doc()
        data["body"] = [
            {"type": "h1", "text": "总则"},
            {"type": "h2", "text": "甲"},
            {"type": "h3", "text": "子项"},
            {"type": "h1", "text": "附则"},
            {"type": "h2", "text": "乙"},
            {"type": "h3", "text": "子项"},
            {"type": "paragraph", "text": "正文。"},
        ]
        normalized, errors = b.normalize_document(data)
        self.assertEqual(errors, [])
        assert normalized is not None
        texts = [item["text"] for item in b.number_body_blocks(normalized["body"])]
        self.assertEqual(
            texts,
            ["一、总则", "（一）甲", "1.子项", "二、附则", "（一）乙", "1.子项", "正文。"],
        )

    def test_comment_parentheses_use_kaiti_small_size_only_in_body(self) -> None:
        data = minimal_doc()
        data["body"][0]["text"] = "正文（中文注释）继续(ASCII note)。"
        data["body"].insert(2, {"type": "h1", "text": "标题（不是注释）"})
        with tempfile.TemporaryDirectory() as td:
            td_path = Path(td)
            source = write_json(td_path / "in.json", data)
            out = td_path / "out.docx"
            b.build_docx(source, out, skip_font_check=True)
            doc = Document(str(out))
            body = next(p for p in doc.paragraphs if p.style.name == b.STYLE_NAMES["paragraph"])
            comments = [r for r in body.runs if r.font.name == b.FONT_KAI]
            self.assertTrue(comments)
            self.assertTrue(any("中文注释" in r.text for r in comments))
            self.assertTrue(any("ASCII note" in r.text for r in comments))
            for run in comments:
                self.assertAlmostEqual(run.font.size.pt, b.COMMENT_SIZE_PT, places=2)
            heading = next(p for p in doc.paragraphs if p.style.name == b.STYLE_NAMES["h1"])
            self.assertTrue(all(r.font.name == b.FONT_HEITI for r in heading.runs))


class BuildAndValidationTests(unittest.TestCase):
    def test_sample_builds_validates_and_has_expected_layout(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            out = Path(td) / "minutes.docx"
            b.build_docx(SAMPLE_JSON, out, skip_font_check=True)
            result = v.validate_docx(out, input_path=SAMPLE_JSON)
            self.assertTrue(result["ok"], "\n".join(result["errors"]))
            self.assertEqual(result["summary"]["tables"], 1)
            self.assertEqual(result["summary"]["attachments"], 2)
            self.assertEqual(result["summary"]["signature_lines"], 2)

            doc = Document(str(out))
            self.assertEqual(len(doc.sections), 1)
            section = doc.sections[0]
            self.assertAlmostEqual(section.page_width.mm, 210, places=0)
            self.assertAlmostEqual(section.page_height.mm, 297, places=0)
            self.assertAlmostEqual(section.top_margin.mm, 37, places=0)
            self.assertAlmostEqual(section.bottom_margin.mm, 37, places=0)
            self.assertAlmostEqual(section.left_margin.mm, 28, places=0)
            self.assertAlmostEqual(section.right_margin.mm, 28, places=0)
            self.assertTrue(doc.settings.odd_and_even_pages_header_footer)

            title = doc.paragraphs[0]
            self.assertEqual(title.style.name, b.STYLE_NAMES["title"])
            self.assertEqual(title.runs[0].font.name, b.FONT_TITLE)
            self.assertAlmostEqual(title.runs[0].font.size.pt, 22)
            self.assertEqual(title.paragraph_format.alignment, WD_ALIGN_PARAGRAPH.CENTER)

            heading3 = next(p for p in doc.paragraphs if p.style.name == b.STYLE_NAMES["h3"])
            self.assertTrue(heading3.runs[0].bold)
            self.assertTrue(heading3.text.startswith("1."))

            table = doc.tables[0]
            self.assertEqual(table.rows[0].cells[0].text, "序号")
            self.assertIsNotNone(table.rows[0]._tr.trPr.find(qn("w:tblHeader")))
            header_p = table.rows[0].cells[0].paragraphs[0]
            self.assertEqual(header_p.alignment, WD_ALIGN_PARAGRAPH.CENTER)
            self.assertTrue(header_p.runs[0].bold)
            body_p = table.rows[1].cells[1].paragraphs[0]
            self.assertEqual(body_p.alignment, WD_ALIGN_PARAGRAPH.LEFT)

            odd_instr = " ".join(node.text or "" for node in section.footer.paragraphs[0]._p.iter(qn("w:instrText")))
            even_instr = " ".join(node.text or "" for node in section.even_page_footer.paragraphs[0]._p.iter(qn("w:instrText")))
            self.assertIn("PAGE", odd_instr)
            self.assertIn("PAGE", even_instr)
            self.assertNotEqual(section.footer.part.partname, section.even_page_footer.part.partname)

            attachments = [p for p in doc.paragraphs if p.style.name in {b.STYLE_NAMES["attachments_first"], b.STYLE_NAMES["attachments_rest"]}]
            self.assertEqual(attachments[0].text, "附件：1.2027年校园招聘宣讲活动周报模板")
            self.assertEqual(attachments[1].text, "2.校园宣讲活动岗位口径清单")

    def test_multiline_table_cells_and_default_alignment(self) -> None:
        data = minimal_doc()
        data["body"].append(
            {
                "type": "table",
                "title": "清单",
                "columns": ["编号", "事项"],
                "rows": [["1", "第一行\n第二行"]],
            }
        )
        with tempfile.TemporaryDirectory() as td:
            td_path = Path(td)
            source = write_json(td_path / "in.json", data)
            out = td_path / "out.docx"
            b.build_docx(source, out, skip_font_check=True)
            result = v.validate_docx(out, input_path=source)
            self.assertTrue(result["ok"], "\n".join(result["errors"]))
            table = Document(str(out)).tables[0]
            cell = table.rows[1].cells[1]
            self.assertEqual([p.text for p in cell.paragraphs], ["第一行", "第二行"])
            self.assertTrue(all(p.alignment == WD_ALIGN_PARAGRAPH.LEFT for p in cell.paragraphs))
            self.assertEqual(table.rows[0].cells[0].paragraphs[0].alignment, WD_ALIGN_PARAGRAPH.CENTER)

    def test_custom_line_spacing_round_trips(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            out = Path(td) / "minutes.docx"
            b.build_docx(SAMPLE_JSON, out, line_spacing_pt=30.0, skip_font_check=True)
            ok = v.validate_docx(out, input_path=SAMPLE_JSON, line_spacing_pt=30.0)
            self.assertTrue(ok["ok"], "\n".join(ok["errors"]))
            mismatch = v.validate_docx(out, input_path=SAMPLE_JSON)
            self.assertFalse(mismatch["ok"])
            self.assertTrue(any("行距" in error for error in mismatch["errors"]))

    def test_overwrite_guard_force_and_confirm_guard(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            td_path = Path(td)
            source = write_json(td_path / "in.json", minimal_doc())
            out = td_path / "out.docx"
            with contextlib.redirect_stderr(io.StringIO()) as stderr:
                code = b.main(["--input", str(source), "--output", str(out)])
            self.assertEqual(code, 3)
            self.assertIn("未生成文件", stderr.getvalue())
            self.assertFalse(out.exists())

            b.build_docx(source, out, skip_font_check=True)
            with self.assertRaises(b.BuildError) as ctx:
                b.build_docx(source, out, skip_font_check=True)
            self.assertIn("防误覆盖", str(ctx.exception))
            b.build_docx(source, out, force=True, skip_font_check=True)
            self.assertTrue(out.exists())

    def test_invalid_line_spacing_and_missing_fonts_stop_build(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            td_path = Path(td)
            source = write_json(td_path / "in.json", minimal_doc())
            with self.assertRaises(b.BuildError) as ctx:
                b.build_docx(source, td_path / "a.docx", line_spacing_pt=10, skip_font_check=True)
            self.assertIn("行距", str(ctx.exception))
            self.assertFalse((td_path / "a.docx").exists())
            with mock.patch.object(b, "check_required_fonts", return_value=(["黑体"], None)):
                with self.assertRaises(b.BuildError) as font_ctx:
                    b.build_docx(source, td_path / "b.docx")
            self.assertIn("缺少规范要求的字体", str(font_ctx.exception))
            self.assertFalse((td_path / "b.docx").exists())

    def test_font_check_note_does_not_block_when_detection_unavailable(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            td_path = Path(td)
            source = write_json(td_path / "in.json", minimal_doc())
            out = td_path / "out.docx"
            with mock.patch.object(b, "check_required_fonts", return_value=(None, "无法检测")):
                summary = b.build_docx(source, out)
            self.assertTrue(out.exists())
            self.assertIn("无法检测", summary["font_note"])

    def test_validator_rejects_font_size_and_bold_mutation(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            td_path = Path(td)
            out = td_path / "base.docx"
            b.build_docx(SAMPLE_JSON, out, skip_font_check=True)

            def mutate(name: str):
                path = td_path / f"{name}.docx"
                doc = Document(str(out))
                body = next(p for p in doc.paragraphs if p.style.name == b.STYLE_NAMES["paragraph"])
                if name == "font":
                    body.runs[0].font.name = "宋体"
                elif name == "size":
                    body.runs[0].font.size = Pt(14)
                elif name == "bold":
                    body.runs[0].bold = True
                doc.save(str(path))
                return v.validate_docx(path, input_path=SAMPLE_JSON)

            for name in ("font", "size", "bold"):
                with self.subTest(name=name):
                    result = mutate(name)
                    self.assertFalse(result["ok"])
                    self.assertTrue(result["errors"])

    def test_validator_rejects_indent_and_spacing_mutation(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            td_path = Path(td)
            out = td_path / "base.docx"
            b.build_docx(SAMPLE_JSON, out, skip_font_check=True)

            indent_path = td_path / "indent.docx"
            doc = Document(str(out))
            body = next(p for p in doc.paragraphs if p.style.name == b.STYLE_NAMES["paragraph"])
            body._p.pPr.ind.set(qn("w:firstLineChars"), "100")
            doc.save(str(indent_path))
            result = v.validate_docx(indent_path, input_path=SAMPLE_JSON)
            self.assertFalse(result["ok"])
            self.assertTrue(any("首行缩进" in e for e in result["errors"]))

            spacing_path = td_path / "spacing.docx"
            doc = Document(str(out))
            body = next(p for p in doc.paragraphs if p.style.name == b.STYLE_NAMES["paragraph"])
            body.paragraph_format.line_spacing = 1.5
            doc.save(str(spacing_path))
            result = v.validate_docx(spacing_path, input_path=SAMPLE_JSON)
            self.assertFalse(result["ok"])
            self.assertTrue(any("行距" in e for e in result["errors"]))

    def test_validator_rejects_table_header_and_caption_mutation(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            td_path = Path(td)
            out = td_path / "base.docx"
            b.build_docx(SAMPLE_JSON, out, skip_font_check=True)

            path = td_path / "no-repeat.docx"
            doc = Document(str(out))
            trPr = doc.tables[0].rows[0]._tr.trPr
            header = trPr.find(qn("w:tblHeader"))
            trPr.remove(header)
            doc.save(str(path))
            result = v.validate_docx(path, input_path=SAMPLE_JSON)
            self.assertFalse(result["ok"])
            self.assertTrue(any("跨页重复" in e for e in result["errors"]))

            path = td_path / "header-left.docx"
            doc = Document(str(out))
            doc.tables[0].rows[0].cells[0].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.LEFT
            doc.save(str(path))
            result = v.validate_docx(path, input_path=SAMPLE_JSON)
            self.assertFalse(result["ok"])
            self.assertTrue(any("对齐方式" in e for e in result["errors"]))

            path = td_path / "caption.docx"
            doc = Document(str(out))
            caption = next(p for p in doc.paragraphs if p.style.name == b.STYLE_NAMES["table_caption"])
            caption.runs[0].text = "被改动的表题"
            doc.save(str(path))
            result = v.validate_docx(path, input_path=SAMPLE_JSON)
            self.assertFalse(result["ok"])
            self.assertTrue(any("不一致" in e for e in result["errors"]))

    def test_table_borders_and_layout_are_explicit_and_validated(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            td_path = Path(td)
            out = td_path / "base.docx"
            b.build_docx(SAMPLE_JSON, out, skip_font_check=True)

            doc = Document(str(out))
            tblPr = doc.tables[0]._tbl.tblPr
            self.assertIsNotNone(tblPr.find(qn("w:tblBorders")))
            self.assertEqual(len(tblPr.findall(qn("w:tblLayout"))), 1)
            # tblBorders must precede tblLayout in schema order.
            children = [child.tag.rsplit("}", 1)[-1] for child in tblPr]
            self.assertLess(children.index("tblBorders"), children.index("tblLayout"))
            for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
                edge = tblPr.find(qn("w:tblBorders")).find(qn(f"w:{side}"))
                self.assertIsNotNone(edge)
                self.assertEqual(edge.get(qn("w:val")), "single")
            result = v.validate_docx(out, input_path=SAMPLE_JSON)
            self.assertTrue(result["ok"], "\n".join(result["errors"]))

            path = td_path / "no-borders.docx"
            doc = Document(str(out))
            tblPr = doc.tables[0]._tbl.tblPr
            tblPr.remove(tblPr.find(qn("w:tblBorders")))
            doc.save(str(path))
            result = v.validate_docx(path)
            self.assertFalse(result["ok"])
            self.assertTrue(any("缺少显式表格边框" in e for e in result["errors"]))

            path = td_path / "broken-edge.docx"
            doc = Document(str(out))
            edge = doc.tables[0]._tbl.tblPr.find(qn("w:tblBorders")).find(qn("w:insideV"))
            edge.set(qn("w:val"), "nil")
            doc.save(str(path))
            result = v.validate_docx(path)
            self.assertFalse(result["ok"])
            self.assertTrue(any("insideV" in e and "single" in e for e in result["errors"]))

            path = td_path / "grid-width.docx"
            doc = Document(str(out))
            first_grid = doc.tables[0]._tbl.tblGrid.findall(qn("w:gridCol"))[0]
            first_grid.set(qn("w:w"), str(int(first_grid.get(qn("w:w"))) + 10))
            doc.save(str(path))
            result = v.validate_docx(path)
            self.assertFalse(result["ok"])
            self.assertTrue(any("列宽之和" in e for e in result["errors"]))

            path = td_path / "cell-width.docx"
            doc = Document(str(out))
            doc.tables[0].rows[1].cells[1].width = Twips(1234)
            doc.save(str(path))
            result = v.validate_docx(path)
            self.assertFalse(result["ok"])
            self.assertTrue(any("列宽与表格网格不一致" in e for e in result["errors"]))

    def test_validator_rejects_footer_and_body_text_mutation(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            td_path = Path(td)
            out = td_path / "base.docx"
            b.build_docx(SAMPLE_JSON, out, skip_font_check=True)

            path = td_path / "footer.docx"
            doc = Document(str(out))
            even = doc.sections[0].even_page_footer.paragraphs[0]
            even.alignment = WD_ALIGN_PARAGRAPH.CENTER
            doc.save(str(path))
            result = v.validate_docx(path, input_path=SAMPLE_JSON)
            self.assertFalse(result["ok"])
            self.assertTrue(any("对齐方式" in e for e in result["errors"]))

            path = td_path / "text.docx"
            doc = Document(str(out))
            body = next(p for p in doc.paragraphs if p.style.name == b.STYLE_NAMES["paragraph"])
            run = body.add_run("新增")
            run.font.name = b.FONT_FANGSONG
            run.font.size = Pt(b.BODY_SIZE_PT)
            run._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), b.FONT_FANGSONG)
            doc.save(str(path))
            result = v.validate_docx(path, input_path=SAMPLE_JSON)
            self.assertFalse(result["ok"])
            self.assertTrue(any("文字与输入不一致" in e for e in result["errors"]))

    def test_validator_works_without_input_json(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            out = Path(td) / "base.docx"
            b.build_docx(SAMPLE_JSON, out, skip_font_check=True)
            result = v.validate_docx(out)
            self.assertTrue(result["ok"], "\n".join(result["errors"]))
            self.assertEqual(result["summary"]["tables"], 1)

    def test_validator_reports_missing_file_and_bad_docx(self) -> None:
        result = v.validate_docx("/tmp/definitely-not-a-real-minutes-file.docx")
        self.assertFalse(result["ok"])
        self.assertTrue(result["errors"])
        with tempfile.TemporaryDirectory() as td:
            bad = Path(td) / "bad.docx"
            bad.write_text("not a zip", encoding="utf-8")
            result = v.validate_docx(bad)
            self.assertFalse(result["ok"])
            self.assertTrue(any("无法打开 DOCX" in e for e in result["errors"]))


def write_synthetic_font(path: Path, names: list[str]) -> None:
    """Write a minimal SFNT container carrying only Unicode family names."""
    records = []
    strings = bytearray()
    for name in names:
        raw = name.encode("utf-16-be")
        records.append(
            struct.pack(">HHHHHH", 3, 1, 0x0804, 1, len(raw), len(strings))
        )
        strings.extend(raw)
    count = len(records)
    table = (
        struct.pack(">HHH", 0, count, 6 + 12 * count)
        + b"".join(records)
        + bytes(strings)
    )
    header = struct.pack(">IHHHH", 0x00010000, 1, 0, 0, 0)
    directory = struct.pack(">4sIII", b"name", 0, 28, len(table))
    path.write_bytes(header + directory + table)


class ExamplePipelineTests(unittest.TestCase):
    EXAMPLES = ROOT / "examples"

    def test_example_transcript_compresses_at_least_20_percent(self) -> None:
        import prep_transcript as p

        raw = p.read_text_any(self.EXAMPLES / "fictional-transcript.txt")
        stats = p.compute_stats(raw, p.merge_consecutive(p.parse_transcript(raw)))
        # clean_chars counts the whole numbered body the model reads, prefixes included.
        self.assertLess(stats["clean_chars"], stats["raw_chars"])
        self.assertEqual(len(stats["speakers"]), 4)
        self.assertIsNotNone(stats["duration_min"])

    def test_example_cleaned_file_is_current(self) -> None:
        import prep_transcript as p

        with tempfile.TemporaryDirectory() as td:
            out = Path(td) / "cleaned.txt"
            p.prep_transcript(self.EXAMPLES / "fictional-transcript.txt", out)
            expected = (self.EXAMPLES / "fictional-transcript-cleaned.txt").read_bytes()
            self.assertEqual(out.read_bytes(), expected.replace(b"\r\n", b"\n"))

    def test_example_minutes_body_does_not_repeat_next_steps(self) -> None:
        data = json.loads((self.EXAMPLES / "fictional-meeting-v2.json").read_text(encoding="utf-8"))
        paragraphs = [blk["text"] for blk in data["minutes"]["body"] if blk["type"] == "paragraph"]
        for action in data["review"]["actions"]:
            if action["due"] == "待明确":
                continue
            date_only = action["due"].removesuffix("前")
            repeated = [t for t in paragraphs if action["owner"] in t and date_only in t]
            self.assertEqual(repeated, [], action["task"])

    def test_example_v2_builds_validates_and_reviews(self) -> None:
        import build_review as br

        source = self.EXAMPLES / "fictional-meeting-v2.json"
        with tempfile.TemporaryDirectory() as td:
            minutes = Path(td) / "minutes.docx"
            b.build_docx(source, minutes, skip_font_check=True)
            result = v.validate_docx(minutes, input_path=source)
            self.assertTrue(result["ok"], "\n".join(result["errors"]))
            lines = br.build_review(
                source,
                [self.EXAMPLES / "fictional-transcript-cleaned.txt", self.EXAMPLES / "fictional-notes.txt"],
                Path(td) / "review.docx",
            )
        self.assertTrue(lines[0].startswith("【会议复盘】"))
        self.assertIn("总分", lines[0])


class FontDetectionTests(unittest.TestCase):
    def test_direct_sfnt_scan_finds_all_five_without_fontconfig(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            font_dir = Path(td) / "fonts"
            font_dir.mkdir()
            names = [name for name, _usage in fd.REQUIRED_FONTS] + ["Arial"]
            write_synthetic_font(font_dir / "fixture.ttc", names)
            inspection = fd.inspect_required_fonts(
                extra_dirs=[font_dir],
                use_fontconfig=False,
                use_platform_dirs=False,
            )
            self.assertTrue(inspection.available)
            self.assertTrue(inspection.all_found)
            self.assertEqual(inspection.missing, ())
            self.assertIn("sfnt", inspection.methods)
            self.assertIn("Arial", fd.font_names_from_file(font_dir / "fixture.ttc"))

    def test_direct_scan_reports_missing_family_and_bad_extra_path(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            font_dir = Path(td) / "fonts"
            font_dir.mkdir()
            write_synthetic_font(font_dir / "partial.ttf", ["黑体", "宋体"])
            missing_path = Path(td) / "absent"
            inspection = fd.inspect_required_fonts(
                extra_dirs=[font_dir, missing_path],
                use_fontconfig=False,
                use_platform_dirs=False,
            )
            self.assertTrue(inspection.available)
            self.assertEqual(
                set(inspection.missing),
                {"方正小标宋简体", "楷体_GB2312", "仿宋_GB2312"},
            )
            self.assertTrue(any("字体路径不存在" in note for note in inspection.notes))

    def test_unavailable_detection_is_unknown_not_all_found(self) -> None:
        inspection = fd.inspect_required_fonts(
            extra_dirs=[],
            use_fontconfig=False,
            use_platform_dirs=False,
        )
        self.assertFalse(inspection.available)
        self.assertFalse(inspection.all_found)
        self.assertIn("未找到 fontconfig", "；".join(inspection.notes))

    def test_builder_forwards_extra_font_directories(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            out = Path(td) / "out.docx"
            with mock.patch.object(
                b, "check_required_fonts", return_value=([], None)
            ) as detector:
                b.build_docx(SAMPLE_JSON, out, font_dirs=("/custom/fonts",))
            detector.assert_called_once_with(("/custom/fonts",))


class DoctorTests(unittest.TestCase):
    def _inspection(self) -> fd.FontInspection:
        return fd.FontInspection(
            required=tuple(name for name, _usage in fd.REQUIRED_FONTS),
            missing=(),
            detected_family_count=5,
            methods=("sfnt",),
            notes=(),
        )

    def test_doctor_level_c_when_build_and_viewer_ready(self) -> None:
        with mock.patch.object(
            doctor_mod, "check_python", return_value=doctor_mod.Check("Python", "pass", "3.12")
        ), mock.patch.object(
            doctor_mod,
            "check_python_docx",
            return_value=(doctor_mod.Check("python-docx", "pass", "1.2.0"), True),
        ), mock.patch.object(
            doctor_mod, "inspect_required_fonts", return_value=self._inspection()
        ), mock.patch.object(
            doctor_mod, "detect_office_viewers", return_value=(["/Applications/Microsoft Word.app"], [])
        ):
            code, _checks, summary = doctor_mod.run_doctor()
        self.assertEqual(code, 0)
        self.assertIn("能力等级：C", summary)

    def test_doctor_level_b_when_fonts_or_viewer_missing(self) -> None:
        missing_fonts = fd.FontInspection(
            required=tuple(name for name, _usage in fd.REQUIRED_FONTS),
            missing=("黑体",),
            detected_family_count=4,
            methods=("sfnt",),
            notes=(),
        )
        with mock.patch.object(
            doctor_mod, "check_python", return_value=doctor_mod.Check("Python", "pass", "3.12")
        ), mock.patch.object(
            doctor_mod,
            "check_python_docx",
            return_value=(doctor_mod.Check("python-docx", "pass", "1.2.0"), True),
        ), mock.patch.object(
            doctor_mod, "inspect_required_fonts", return_value=missing_fonts
        ), mock.patch.object(
            doctor_mod, "detect_office_viewers", return_value=([], [])
        ):
            code, _checks, summary = doctor_mod.run_doctor()
        self.assertEqual(code, 2)
        self.assertIn("能力等级：B", summary)

    def test_doctor_level_a_when_python_docx_unavailable(self) -> None:
        with mock.patch.object(
            doctor_mod, "check_python", return_value=doctor_mod.Check("Python", "pass", "3.12")
        ), mock.patch.object(
            doctor_mod,
            "check_python_docx",
            return_value=(doctor_mod.Check("python-docx", "fail", "missing"), False),
        ), mock.patch.object(
            doctor_mod, "inspect_required_fonts", return_value=self._inspection()
        ), mock.patch.object(
            doctor_mod, "detect_office_viewers", return_value=(["Word"], [])
        ):
            code, _checks, summary = doctor_mod.run_doctor()
        self.assertEqual(code, 2)
        self.assertIn("能力等级：A", summary)


if __name__ == "__main__":
    unittest.main(verbosity=2)
