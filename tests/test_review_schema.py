#!/usr/bin/env python3
"""Tests for the review data model and closure scoring (stdlib unittest only)."""

from __future__ import annotations

import copy
import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))

import review_schema as rs  # noqa: E402


def full_review() -> dict:
    """A valid review: 2 topics, both decided, each with one complete action."""
    return {
        "meeting": {
            "name": "上线计划调整会",
            "date": "2026年12月24日",
            "duration_min": 60,
            "type": "决策会",
            "type_basis": "推断",
            "trigger": "上线延期两周",
            "expected_outcome": "确定新上线日期",
            "actual_outcome": "确定 1 月 20 日上线",
            "evidence": ["P001"],
        },
        "participants": [
            {"name": "王某", "title": "总经理", "tier": "决策层", "tier_basis": "明示",
             "focus": "上线日期与风险", "evidence": ["N01"]},
        ],
        "tier_focus": {"决策层": "结论与风险", "执行层": "任务与时限"},
        "topics": [
            {"title": "上线日期", "importance": "重点", "evidence": ["P002"],
             "consensus": ["测试需补齐"],
             "disagreements": [
                 {"point": "是否压缩测试", "positions": [{"who": "李某", "view": "压缩"}],
                  "status": "已裁决", "resolved_by": "王某", "evidence": ["P003"]},
             ],
             "decisions": [{"text": "1 月 20 日上线", "strength": "决定", "evidence": ["P004"]}],
             "only_in_notes": False},
            {"title": "培训安排", "importance": "一般", "evidence": ["P005"],
             "consensus": [], "disagreements": [],
             "decisions": [{"text": "上线前完成培训", "strength": "要求", "evidence": ["P005"]}],
             "only_in_notes": True},
        ],
        "actions": [
            {"task": "补齐回归测试", "owner": "测试组", "support": "", "due": "1月15日前",
             "deliverable": "测试报告", "topic": 0, "evidence": ["P004"]},
            {"task": "组织用户培训", "owner": "运营部", "support": "研发部", "due": "1月18日前",
             "deliverable": "", "topic": 1, "evidence": ["P005"]},
        ],
        "condensed": [{"what": "接口字段讨论", "one_line": "以技术方案为准", "evidence": ["P006"]}],
        "scores": [
            {"dimension": "目标明确度", "score": 16,
             "deductions": [{"points": 4, "reason": "开场未说明目标", "evidence": ["P001"]}]},
            {"dimension": "讨论聚焦度", "score": 20, "deductions": []},
            {"dimension": "决策闭环率", "score": 20, "deductions": []},
            {"dimension": "拍板/共识", "score": 20, "deductions": []},
            {"dimension": "时间效率", "score": 18,
             "deductions": [{"points": 2, "reason": "重复讨论", "evidence": ["P006"]}]},
        ],
        "verdict": "目标达成，开场可更聚焦",
        "suggestions": ["开场先说明要做的决定"],
    }


def topic(title: str, strengths: list[str], evidence: str = "P009") -> dict:
    return {"title": title, "importance": "一般", "evidence": [evidence], "consensus": [],
            "disagreements": [],
            "decisions": [{"text": f"{title}结论", "strength": s, "evidence": [evidence]}
                          for s in strengths],
            "only_in_notes": False}


def action(task: str, topic_index: int | None, owner: str = "甲部", due: str = "1月9日前") -> dict:
    return {"task": task, "owner": owner, "support": "", "due": due, "deliverable": "",
            "topic": topic_index, "evidence": ["P009"]}


class NormalizeReviewTests(unittest.TestCase):
    def assertErrorContains(self, review: dict, fragment: str, *, full: bool = True) -> None:
        normalized, errors = rs.normalize_review(review, full=full)
        self.assertIsNone(normalized)
        self.assertIn(fragment, "\n".join(errors))

    def test_full_review_normalizes(self) -> None:
        normalized, errors = rs.normalize_review(full_review(), full=True)
        self.assertEqual(errors, [])
        self.assertEqual(len(normalized["topics"]), 2)
        self.assertEqual(normalized["meeting"]["type"], "决策会")

    def test_enum_unknown_key_and_evidence_errors(self) -> None:
        r = full_review(); r["meeting"]["type"] = "闲聊会"
        self.assertErrorContains(r, "review.meeting.type")
        r = full_review(); r["topics"][0]["x"] = 1
        self.assertErrorContains(r, "未知字段")
        r = full_review(); r["topics"][0]["evidence"] = ["X1"]
        self.assertErrorContains(r, "review.topics[0].evidence")
        r = full_review(); r["topics"][0]["evidence"] = []
        self.assertErrorContains(r, "review.topics[0].evidence")
        r = full_review(); del r["verdict"]
        self.assertErrorContains(r, "verdict")

    def test_action_topic_index_must_exist(self) -> None:
        r = full_review(); r["actions"][0]["topic"] = 5
        self.assertErrorContains(r, "review.actions[0].topic")

    def test_score_sum_rule_skips_closure_dimension(self) -> None:
        r = full_review()
        r["scores"][0]["deductions"][0]["points"] = 3
        self.assertErrorContains(r, "目标明确度")
        r = full_review()
        r["scores"][2]["score"] = 7
        _, errors = rs.normalize_review(r, full=True)
        self.assertEqual(errors, [])

    def test_scores_must_follow_dimension_order(self) -> None:
        r = full_review()
        r["scores"][0], r["scores"][1] = r["scores"][1], r["scores"][0]
        self.assertErrorContains(r, "review.scores")

    def test_resolved_disagreement_requires_resolver(self) -> None:
        r = full_review(); r["topics"][0]["disagreements"][0]["resolved_by"] = None
        self.assertErrorContains(r, "resolved_by")
        r = full_review()
        r["topics"][0]["disagreements"][0].update(status="搁置", resolved_by=None)
        self.assertEqual(rs.normalize_review(r, full=True)[1], [])

    def test_partial_mode_actions_only(self) -> None:
        normalized, errors = rs.normalize_review(
            {"actions": [{"task": "整理清单", "owner": "待明确", "support": "", "due": "待明确",
                          "deliverable": "", "topic": None, "evidence": []}]},
            full=False,
        )
        self.assertEqual(errors, [])
        self.assertEqual(normalized["actions"][0]["owner"], rs.UNSPECIFIED)
        _, errors = rs.normalize_review({"actions": [], "verdict": "x"}, full=False)
        self.assertTrue(errors)

    def test_normalize_gaps(self) -> None:
        self.assertEqual(rs.normalize_gaps(None), ([], []))
        gaps, errors = rs.normalize_gaps([{"item": "发文单位", "impact": "未加落款", "suggest": "补充"}])
        self.assertEqual(errors, [])
        self.assertEqual(gaps[0]["item"], "发文单位")
        _, errors = rs.normalize_gaps([{"item": "发文单位"}])
        self.assertIn("gaps[0]", "\n".join(errors))


class ActionsTableTests(unittest.TestCase):
    def test_actions_table_block_columns_and_dash(self) -> None:
        acts = [{"task": "甲", "owner": "A部", "support": "B部", "due": "1月9日前"},
                {"task": "乙", "owner": "待明确", "support": "", "due": "待明确"}]
        table = rs.actions_table_block("任务分工表", acts)
        self.assertEqual(table["type"], "table")
        self.assertEqual(table["title"], "任务分工表")
        self.assertEqual(table["columns"], ["序号", "工作事项", "责任单位", "配合单位", "完成时限"])
        self.assertEqual(table["rows"][1], ["2", "乙", "待明确", "—", "待明确"])
        self.assertEqual(table["alignments"], ["center", "left", "center", "center", "center"])
        narrow = rs.actions_table_block("任务分工表", [dict(acts[1])])
        self.assertEqual(narrow["columns"], ["序号", "工作事项", "责任单位", "完成时限"])
        self.assertEqual(narrow["alignments"], ["center", "left", "center", "center"])


class ClosureTests(unittest.TestCase):
    def test_closure_all_closed_and_partial(self) -> None:
        self.assertEqual(rs.compute_closure(full_review())["score"], 20)
        r = full_review(); r["actions"][1]["due"] = "待明确"
        c = rs.compute_closure(r)
        self.assertEqual((c["closed"], c["denominator"], c["score"]), (1, 2, 10))
        self.assertEqual(c["deductions"][0]["points"], 10)
        self.assertIn("缺时限", c["deductions"][0]["reason"])
        self.assertIn("培训安排", c["deductions"][0]["reason"])
        self.assertEqual(c["deductions"][0]["evidence"], ["P005"])

    def test_closure_reasons_for_missing_decision_action_and_owner(self) -> None:
        r = full_review()
        r["topics"] = [topic("甲", ["讨论未定"]), topic("乙", ["决定"]), topic("丙", ["决定"])]
        r["actions"] = [action("任务甲", 0), action("任务丙", 2, owner="待明确", due="待明确")]
        c = rs.compute_closure(r)
        reasons = [d["reason"] for d in c["deductions"]]
        self.assertIn("缺少正式结论", reasons[0])
        self.assertIn("缺少行动项", reasons[1])
        self.assertIn("行动项「任务丙」缺责任方和时限", reasons[2])

    def test_closure_rounding_and_point_split(self) -> None:
        r = full_review()
        r["topics"] = [topic("甲", ["决定"]), topic("乙", ["决定"]), topic("丙", ["决定"])]
        r["actions"] = []
        c = rs.compute_closure(r)
        self.assertEqual(c["score"], 0)
        self.assertEqual([d["points"] for d in c["deductions"]], [7, 7, 6])
        r["actions"] = [action("a", 0), action("b", 1)]
        self.assertEqual(rs.compute_closure(r)["score"], 13)

    def test_closure_excludes_briefing_and_handles_zero_denominator(self) -> None:
        r = full_review()
        r["topics"] = [topic("通报", ["听取"])]
        r["actions"] = []
        c = rs.compute_closure(r)
        self.assertEqual((c["score"], c["denominator"]), (20, 0))
        self.assertTrue(c["note"])
        r["topics"] = [topic("通报", ["听取"]), topic("决策", ["决定"])]
        r["actions"] = [action("a", 1)]
        c = rs.compute_closure(r)
        self.assertEqual((c["score"], c["denominator"], c["closed"]), (20, 1, 1))

    def test_closure_research_meeting_ignores_strength(self) -> None:
        r = full_review()
        r["meeting"]["type"] = "研讨会"
        r["topics"] = [topic("方向", [])]
        r["actions"] = [action("出备选方案", 0)]
        self.assertEqual(rs.compute_closure(r)["closed"], 1)

    def test_total_and_grade_boundaries(self) -> None:
        def scores(total: int) -> list[dict]:
            values, remaining = [], total
            for _ in rs.DIMENSIONS:
                values.append(min(20, remaining))
                remaining -= values[-1]
            return [{"dimension": d, "score": v, "deductions": []}
                    for d, v in zip(rs.DIMENSIONS, values)]
        for total, letter, label in ((90, "A", "优秀"), (89, "B", "良好"), (75, "B", "良好"),
                                     (74, "C", "合格"), (60, "C", "合格"), (59, "D", "低效")):
            with self.subTest(total=total):
                self.assertEqual(rs.total_and_grade(scores(total)), (total, letter, label))


if __name__ == "__main__":
    unittest.main()
