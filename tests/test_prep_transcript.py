#!/usr/bin/env python3
"""Tests for the transcript cleaner (stdlib unittest only)."""

from __future__ import annotations

import contextlib
import io
import os
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = ROOT / "scripts"
sys.path.insert(0, str(SCRIPTS))

import prep_transcript as p  # noqa: E402


class CleanTextTests(unittest.TestCase):
    def test_clean_text_removes_fillers_but_keeps_meaning(self) -> None:
        self.assertEqual(p.clean_text("嗯，我们下周上线。"), "我们下周上线。")
        self.assertEqual(p.clean_text("那个，预算是 120 万。"), "预算是 120 万。")
        self.assertEqual(p.clean_text("那个方案不行。"), "那个方案不行。")
        self.assertEqual(p.clean_text("不不不，不能延期。"), "不，不能延期。")
        self.assertEqual(p.clean_text("看看再说，谢谢。"), "看看再说，谢谢。")
        self.assertEqual(p.clean_text("这个不行啊。"), "这个不行啊。")
        self.assertEqual(p.clean_text("嗯。"), "")

    def test_phrase_fillers_after_punctuation_and_repeated_interjections(self) -> None:
        self.assertEqual(p.clean_text("好的。就是说，下周交。"), "好的。下周交。")
        self.assertEqual(p.clean_text("嗯嗯，对对对，可以。"), "可以。")
        self.assertEqual(p.clean_text("我我我先说。"), "我先说。")


class ParseTests(unittest.TestCase):
    def test_header_line_format_a_and_merge(self) -> None:
        text = (
            "张三 00:01:23\n嗯，先说进度。\n张三 00:01:40\n测试还没完。\n"
            "李四 00:02:05\n我补充一下。\n张三 00:03:00\n好。"
        )
        paras = p.merge_consecutive(p.parse_transcript(text))
        self.assertEqual([u.speaker for u in paras], ["张三", "李四", "张三"])
        self.assertEqual(paras[0].start, 83)
        self.assertEqual(paras[0].text, "先说进度。 测试还没完。")

    def test_inline_formats_b_c_d(self) -> None:
        for text in (
            "[00:01:23] 张三：开始。\n[00:02:00] 李四：好。",
            "张三 00:01:23：开始。\n李四 00:02:00：好。",
            "张三：开始。\n李四：好。",
        ):
            with self.subTest(text=text):
                paras = p.parse_transcript(text)
                self.assertEqual([u.speaker for u in paras], ["张三", "李四"])

    def test_two_part_timestamp_is_minutes_seconds(self) -> None:
        paras = p.parse_transcript("[01:30] 张三：开始。")
        self.assertEqual(paras[0].start, 90)

    def test_continuation_lines_join_previous_utterance(self) -> None:
        paras = p.parse_transcript("张三：第一句。\n接着说。\n李四：好。")
        self.assertEqual(len(paras), 2)
        self.assertIn("接着说", paras[0].text)

    def test_srt_vtt_and_fallback(self) -> None:
        srt = (
            "1\n00:00:01,000 --> 00:00:03,000\n张三：开始\n\n"
            "2\n00:00:04,000 --> 00:00:06,000\n继续\n"
        )
        self.assertEqual([u.speaker for u in p.parse_transcript(srt)], ["张三", "?"])
        vtt = "WEBVTT\n\n00:00:01.000 --> 00:00:03.000\n<v 李四>好的\n"
        parsed = p.parse_transcript(vtt)
        self.assertEqual(parsed[0].speaker, "李四")
        self.assertEqual(parsed[0].start, 1)
        plain = "第一段。\n\n第二段。"
        self.assertEqual([u.speaker for u in p.parse_transcript(plain)], ["?", "?"])

    def test_colon_variants_and_spaced_speaker_labels(self) -> None:
        text = "说话人 1：开始。\n说话人 2:收到。\n说话人  1：继续。"
        paras = p.parse_transcript(text)
        self.assertEqual([u.speaker for u in paras], ["说话人 1", "说话人 2", "说话人 1"])

    def test_encodings_and_crlf_parse_identically(self) -> None:
        text = "张三：开始。\n李四：好。\n"
        expected = p.parse_transcript(text)
        with tempfile.TemporaryDirectory() as td:
            variants = {
                "utf8.txt": text.encode("utf-8"),
                "bom.txt": text.encode("utf-8-sig"),
                "gb.txt": text.encode("gb18030"),
                "crlf.txt": text.replace("\n", "\r\n").encode("utf-8"),
            }
            for name, data in variants.items():
                with self.subTest(name=name):
                    path = Path(td) / name
                    path.write_bytes(data)
                    self.assertEqual(p.parse_transcript(p.read_text_any(path)), expected)


class PipelineTests(unittest.TestCase):
    """Review fixes: run parse + merge together, the way prep_transcript does."""

    def pipeline(self, text: str) -> list:
        return p.merge_consecutive(p.parse_transcript(text))

    def test_unlabelled_paragraphs_are_never_merged(self) -> None:
        paras = self.pipeline("第一段讨论预算。\n\n第二段讨论人员。\n\n第三段讨论时间。")
        self.assertEqual(len(paras), 3)

    def test_unlabelled_srt_keeps_one_paragraph_per_cue_with_times(self) -> None:
        srt = "".join(
            f"{i}\n00:0{i}:00,000 --> 00:0{i}:05,000\n第{i}句内容\n\n" for i in range(1, 4)
        )
        paras = self.pipeline(srt)
        self.assertEqual([u.start for u in paras], [60, 120, 180])

    def test_multiline_turns_still_detect_inline_speakers(self) -> None:
        text = (
            "张三：今天讨论预算。\n第一，研发预算 120 万。\n第二，市场预算 80 万。\n第三，不能超支。\n"
            "李四：我不同意市场预算。\n理由有两点。\n一是投放效果差。\n二是渠道没谈好。\n"
            "张三：那就搁置市场预算。"
        )
        paras = self.pipeline(text)
        self.assertEqual([u.speaker for u in paras], ["张三", "李四", "张三"])
        self.assertIn("第三，不能超支。", paras[0].text)

    def test_headings_alone_do_not_trigger_speaker_format(self) -> None:
        text = "议题一：预算。\n大家讨论了很久。\n没有结论。\n还要再议。\n议题二：人员。\n同意招聘。\n下周落实。\n人力负责。"
        self.assertEqual({u.speaker for u in self.pipeline(text)}, {"?"})

    def test_cantonese_negation_and_spoken_numbers_survive(self) -> None:
        self.assertEqual(p.clean_text("唔同意这个方案。"), "唔同意这个方案。")
        self.assertEqual(p.clean_text("唔得。"), "唔得。")
        self.assertEqual(p.clean_text("唔，我再想想。"), "我再想想。")
        self.assertEqual(p.clean_text("预算二零零零万，编号一零零零号。"), "预算二零零零万，编号一零零零号。")
        self.assertEqual(p.clean_text("我我我先说。"), "我先说。")


class RenderTests(unittest.TestCase):
    def test_render_ids_timestamps_and_stats_header(self) -> None:
        paras = [p.Utterance("张三", 3725, "开始。"), p.Utterance("李四", None, "好。")]
        stats = p.compute_stats("张三：开始。\n李四：好。", paras)
        out = p.render(paras, stats, source_name="raw.txt")
        lines = out.splitlines()
        self.assertTrue(lines[0].startswith("# 清洗稿："))
        self.assertIn("P001 [01:02] 张三：开始。", lines)
        self.assertIn("P002 李四：好。", lines)

        many = [p.Utterance(f"人{i % 2}", None, "说。") for i in range(1000)]
        rendered = p.render(many, p.compute_stats("x", many), source_name="raw.txt")
        self.assertIn("P0001 人0：说。", rendered.splitlines())

    def test_stats_duration_and_speaker_share(self) -> None:
        paras = [
            p.Utterance("张三", 0, "一二三四五六"),
            p.Utterance("李四", 1800, "一二"),
            p.Utterance("张三", 3600, "一二"),
        ]
        stats = p.compute_stats("原文一二三四五六七八九十", paras)
        self.assertEqual(stats["duration_min"], 60)
        self.assertEqual(stats["speakers"], [("张三", 80), ("李四", 20)])
        rendered = p.render(paras, stats, source_name="raw.txt")
        body = [line for line in rendered.splitlines() if line.startswith("P")]
        self.assertEqual(stats["clean_chars"], sum(1 for line in body for ch in line if not ch.isspace()))
        self.assertIsNone(p.compute_stats("x", [p.Utterance("甲", None, "好")])["duration_min"])


class CliTests(unittest.TestCase):
    def test_cli_exit_codes_and_force(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            td_path = Path(td)
            empty = td_path / "empty.txt"
            empty.write_text("  \n", encoding="utf-8")
            out = td_path / "clean.txt"
            with contextlib.redirect_stderr(io.StringIO()):
                self.assertEqual(p.main(["--input", str(empty), "--output", str(out)]), 2)
            self.assertFalse(out.exists())

            raw = td_path / "raw.txt"
            raw.write_text("张三：嗯，开始。\n李四：好。\n", encoding="utf-8")
            with contextlib.redirect_stdout(io.StringIO()):
                self.assertEqual(p.main(["--input", str(raw), "--output", str(out)]), 0)
            self.assertTrue(out.exists())
            with contextlib.redirect_stderr(io.StringIO()):
                self.assertEqual(p.main(["--input", str(raw), "--output", str(out)]), 4)
            with contextlib.redirect_stdout(io.StringIO()):
                self.assertEqual(
                    p.main(["--input", str(raw), "--output", str(out), "--force"]), 0
                )

    def test_refuses_to_overwrite_its_input(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            raw = Path(td) / "raw.txt"
            raw.write_text("张三：开始。\n", encoding="utf-8")
            with contextlib.redirect_stderr(io.StringIO()):
                code = p.main(["--input", str(raw), "--output", str(raw), "--force"])
            self.assertEqual(code, 4)
            self.assertEqual(raw.read_text(encoding="utf-8"), "张三：开始。\n")

    def test_multiple_inputs_are_cleaned_as_one_meeting(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            part1 = Path(td) / "part1.txt"
            part2 = Path(td) / "part2.txt"
            part1.write_text("张三：上半场。\n李四：好。\n", encoding="utf-8")
            part2.write_bytes("张三：下半场。\n".encode("utf-8-sig"))
            out = Path(td) / "clean.txt"
            with contextlib.redirect_stdout(io.StringIO()):
                code = p.main(["--input", str(part1), str(part2), "--output", str(out)])
            self.assertEqual(code, 0)
            lines = [l for l in out.read_text(encoding="utf-8").splitlines() if l.startswith("P")]
            self.assertEqual(len(lines), 3)
            self.assertTrue(lines[2].startswith("P003 张三："))
            self.assertNotIn("\ufeff", out.read_text(encoding="utf-8"))

    def test_cli_output_works_with_legacy_windows_encoding(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            raw = Path(td) / "raw.txt"
            raw.write_text("张三：开始。\n", encoding="utf-8")
            env = os.environ.copy()
            env["PYTHONIOENCODING"] = "cp1252"
            env["PYTHONUTF8"] = "0"
            completed = subprocess.run(
                [sys.executable, str(SCRIPTS / "prep_transcript.py"),
                 "--input", str(raw), "--output", str(Path(td) / "out.txt")],
                env=env,
                capture_output=True,
                timeout=60,
            )
            self.assertEqual(completed.returncode, 0, completed.stderr.decode("utf-8", "replace"))
            self.assertIn("清洗完成", completed.stdout.decode("utf-8"))


if __name__ == "__main__":
    unittest.main()
