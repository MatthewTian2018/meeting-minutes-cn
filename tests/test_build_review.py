#!/usr/bin/env python3
"""Tests for the internal review report builder (stdlib unittest only)."""

from __future__ import annotations

import contextlib
import io
import json
import os
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = ROOT / "scripts"
sys.path.insert(0, str(SCRIPTS))
sys.path.insert(0, str(ROOT / "tests"))

import build_review as br  # noqa: E402
from docx import Document  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402
from test_review_schema import full_review  # noqa: E402

CLEANED = (
    "# 清洗稿：raw.txt\n"
    "# 原始字数：100；清洗后字数：80；压缩：20%\n"
    "P001 [00:00] 王某：今天定上线日期。\n"
    "P002 [00:05] 李某：测试还差两周。\n"
    "P003 [00:10] 李某：建议压缩测试。\n"
    "P004 [00:20] 王某：定 1 月 20 日上线，测试组补齐回归测试。\n"
    "P005 [00:30] 张某：培训放在上线前。\n"
    "P006 [00:40] 赵某：接口字段再讨论一下。\n"
)
NOTES = "# 手写笔记\n\nN01 王总拍板 1 月 20 日上线\n"
SECTION_HEADINGS = (
    "一、总评", "二、会议定位", "三、参会角色与关注点", "四、重点、共识与分歧",
    "五、下一步行动与闭环检查", "六、评分明细", "七、改进建议", "八、附录",
)


def v2_document(review: dict | None = None) -> dict:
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
        "review": review if review is not None else full_review(),
        "gaps": [{"item": "发文单位全称", "impact": "未加落款", "suggest": "补充后重新生成"}],
    }


class Fixture:
    def __init__(self, td: str, document: dict | None = None) -> None:
        self.dir = Path(td)
        self.cleaned = self.dir / "cleaned.txt"
        self.cleaned.write_text(CLEANED, encoding="utf-8")
        self.notes = self.dir / "notes.txt"
        self.notes.write_text(NOTES, encoding="utf-8")
        self.json = self.dir / "materials.json"
        self.write(document if document is not None else v2_document())
        self.out = self.dir / "review.docx"

    def write(self, document: dict) -> None:
        self.json.write_text(json.dumps(document, ensure_ascii=False), encoding="utf-8")

    @property
    def sources(self) -> list[Path]:
        return [self.cleaned, self.notes]


class SourceTests(unittest.TestCase):
    def test_load_sources_ignores_non_id_lines(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            notes = Path(td) / "notes.txt"
            notes.write_text("# 标题\n\n  缩进说明\nN01 已定 3 月上线\n备注：无\n", encoding="utf-8")
            self.assertEqual(br.load_sources([notes]), {"N01": "已定 3 月上线"})

    def test_load_sources_strips_timestamp_and_rejects_duplicate_ids(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            fx = Fixture(td)
            sources = br.load_sources(fx.sources)
            self.assertEqual(sources["P001"], "王某：今天定上线日期。")
            self.assertEqual(sources["N01"], "王总拍板 1 月 20 日上线")
            dup = Path(td) / "dup.txt"
            dup.write_text("N01 重复编号\n", encoding="utf-8")
            with self.assertRaises(br.ReviewError) as ctx:
                br.load_sources([fx.notes, dup])
            self.assertEqual(ctx.exception.code, 2)
            self.assertIn("N01", "\n".join(ctx.exception.errors))


class ValidationTests(unittest.TestCase):
    def test_missing_evidence_id_is_reported(self) -> None:
        review = full_review()
        review["topics"][0]["evidence"] = ["P099"]
        with tempfile.TemporaryDirectory() as td:
            fx = Fixture(td, v2_document(review))
            with self.assertRaises(br.ReviewError) as ctx:
                br.build_review(fx.json, fx.sources, fx.out)
            self.assertEqual(ctx.exception.code, 2)
            self.assertIn("P099", "\n".join(ctx.exception.errors))
            self.assertIn("review.topics[0].evidence", "\n".join(ctx.exception.errors))
            self.assertFalse(fx.out.exists())

    def test_v1_and_partial_review_rejected(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            fx = Fixture(td)
            fx.write({"schema_version": 1, "title": "纪要",
                      "body": [{"type": "paragraph", "text": "正文。"}, {"type": "h1", "text": "事项"}]})
            with self.assertRaises(br.ReviewError) as ctx:
                br.load_review_document(fx.json)
            self.assertIn("schema_version 2", "\n".join(ctx.exception.errors))
            fx.write(v2_document({"actions": full_review()["actions"]}))
            with self.assertRaises(br.ReviewError) as ctx:
                br.load_review_document(fx.json)
            self.assertIn("完整 review", "\n".join(ctx.exception.errors))


class FinalizeTests(unittest.TestCase):
    def test_closure_override_total_and_grade(self) -> None:
        review = full_review()
        review["actions"][1]["due"] = "待明确"
        with tempfile.TemporaryDirectory() as td:
            fx = Fixture(td, v2_document(review))
            doc = br.load_review_document(fx.json)
            final = br.finalize_review(doc["review"], br.load_sources(fx.sources))
        closure = next(s for s in final["scores"] if s["dimension"] == "决策闭环率")
        self.assertEqual(closure["score"], 10)
        self.assertTrue(closure["deductions"])
        self.assertTrue(final["closure_overridden"])
        self.assertEqual(final["total"], 16 + 20 + 10 + 20 + 18)
        self.assertEqual((final["grade"], final["grade_label"]), ("B", "良好"))
        self.assertFalse(final["notes_only"])

    def test_notes_only_flag(self) -> None:
        review = full_review()

        def to_notes(node):
            if isinstance(node, dict):
                return {k: (["N01"] if k == "evidence" else to_notes(v)) for k, v in node.items()}
            if isinstance(node, list):
                return [to_notes(item) for item in node]
            return node

        review = to_notes(review)
        with tempfile.TemporaryDirectory() as td:
            fx = Fixture(td, v2_document(review))
            lines = br.build_review(fx.json, [fx.notes], fx.out)
        self.assertIn("仅依据笔记，评分可信度较低", lines)


class RenderTests(unittest.TestCase):
    def test_docx_structure_header_and_tables(self) -> None:
        review = full_review()
        review["actions"][1]["owner"] = "待明确"
        with tempfile.TemporaryDirectory() as td:
            fx = Fixture(td, v2_document(review))
            br.build_review(fx.json, fx.sources, fx.out)
            doc = Document(str(fx.out))
        header_text = "".join(p.text for p in doc.sections[0].header.paragraphs)
        self.assertEqual(header_text, br.HEADER_TEXT)
        self.assertEqual(br.HEADER_TEXT, "内部资料 仅供本人参考 不对外分发")
        texts = [p.text for p in doc.paragraphs]
        positions = [texts.index(h) for h in SECTION_HEADINGS]
        self.assertEqual(positions, sorted(positions))
        self.assertEqual(len(doc.tables), 2)
        for table in doc.tables:
            borders = table._tbl.tblPr.find(qn("w:tblBorders"))
            self.assertIsNotNone(borders)
            self.assertEqual(
                {child.tag.split("}")[1] for child in borders},
                {"top", "left", "bottom", "right", "insideH", "insideV"},
            )
        self.assertTrue(any("上线日期" in t for t in texts))
        self.assertTrue(any("（仅见于笔记）" in t for t in texts))
        self.assertTrue(any(t.startswith("P001：") for t in texts))

    def test_next_steps_are_sentences_with_unspecified_shaded(self) -> None:
        review = full_review()
        review["actions"][1]["owner"] = "待明确"
        with tempfile.TemporaryDirectory() as td:
            fx = Fixture(td, v2_document(review))
            br.build_review(fx.json, fx.sources, fx.out)
            doc = Document(str(fx.out))
        texts = [p.text for p in doc.paragraphs]
        first = "1.补齐回归测试。责任人：测试组\u3000截止时间：1月15日前\u3000交付物：测试报告\u3000所属议题：上线日期"
        second = "2.组织用户培训。责任人：待明确\u3000配合人：研发部\u3000截止时间：1月18日前\u3000所属议题：培训安排"
        self.assertEqual(texts.index(second), texts.index(first) + 1)
        self.assertGreater(texts.index(first), texts.index("五、下一步行动与闭环检查"))
        for table in doc.tables:
            self.assertNotIn("补齐回归测试", "".join(cell.text for row in table.rows for cell in row.cells))

        def shaded(run) -> bool:
            shd = run._element.rPr.find(qn("w:shd"))
            return shd is not None and shd.get(qn("w:fill")) == "FFF2CC"

        para = doc.paragraphs[texts.index(second)]
        self.assertEqual([run.text for run in para.runs if shaded(run)], ["待明确"])
        para = doc.paragraphs[texts.index(first)]
        self.assertFalse(any(shaded(run) for run in para.runs))

    def test_disagreement_positions_do_not_double_punctuate(self) -> None:
        review = full_review()
        review["topics"][0]["disagreements"][0]["positions"] = [
            {"who": "李某", "view": "压缩测试。"}, {"who": "陈某", "view": "不能压缩；"}]
        with tempfile.TemporaryDirectory() as td:
            fx = Fixture(td, v2_document(review))
            br.build_review(fx.json, fx.sources, fx.out)
            texts = [p.text for p in Document(str(fx.out)).paragraphs]
        line = next(t for t in texts if t.startswith("分歧："))
        self.assertIn("李某：压缩测试；陈某：不能压缩（处理", line)

    def test_summary_lines_format_and_limit(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            fx = Fixture(td)
            lines = br.build_review(fx.json, fx.sources, fx.out)
        self.assertEqual(lines[0], "【会议复盘】上线计划调整会｜决策会｜总分 94/100（A 优秀）")
        self.assertEqual(lines[1], "总评：目标达成，开场可更聚焦")
        self.assertIn("关键结论：", lines)
        self.assertIn("1. 上线日期：1 月 20 日上线", lines)
        self.assertIn("行动项：共 2 项，其中 0 项责任方或时限待明确", lines)
        self.assertIn("待补充：发文单位全称（共 1 项）", lines)
        self.assertTrue(lines[-1].startswith("复盘文件："))
        self.assertLessEqual(len(lines), 15)


class CliTests(unittest.TestCase):
    def test_cli_exit_codes(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            fx = Fixture(td)
            argv = ["--input", str(fx.json), "--sources", str(fx.cleaned), str(fx.notes),
                    "--output", str(fx.out)]
            with contextlib.redirect_stdout(io.StringIO()) as stdout:
                self.assertEqual(br.main(argv), 0)
            self.assertIn("【会议复盘】", stdout.getvalue())
            with contextlib.redirect_stderr(io.StringIO()):
                self.assertEqual(br.main(argv), 4)
            with contextlib.redirect_stdout(io.StringIO()):
                self.assertEqual(br.main(argv + ["--force"]), 0)
            fx.json.write_text("{坏", encoding="utf-8")
            with contextlib.redirect_stderr(io.StringIO()):
                self.assertEqual(br.main(argv + ["--force"]), 2)

    def test_cli_reports_closure_override(self) -> None:
        review = full_review()
        review["actions"][0]["owner"] = "待明确"
        with tempfile.TemporaryDirectory() as td:
            fx = Fixture(td, v2_document(review))
            argv = ["--input", str(fx.json), "--sources", str(fx.cleaned), str(fx.notes),
                    "--output", str(fx.out)]
            with contextlib.redirect_stdout(io.StringIO()) as stdout:
                self.assertEqual(br.main(argv), 0)
        self.assertIn("提示：决策闭环率已按行动项重新计算", stdout.getvalue())

    def test_cli_output_works_with_legacy_windows_encoding(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            fx = Fixture(td)
            env = os.environ.copy()
            env["PYTHONIOENCODING"] = "cp1252"
            env["PYTHONUTF8"] = "0"
            completed = subprocess.run(
                [sys.executable, str(SCRIPTS / "build_review.py"), "--input", str(fx.json),
                 "--sources", str(fx.cleaned), str(fx.notes), "--output", str(fx.out)],
                env=env,
                capture_output=True,
                timeout=60,
            )
            self.assertEqual(completed.returncode, 0, completed.stderr.decode("utf-8", "replace"))
            self.assertIn("【会议复盘】", completed.stdout.decode("utf-8"))


if __name__ == "__main__":
    unittest.main()
