#!/usr/bin/env python3
"""Data model for the private meeting review (JSON v2 ``review`` and ``gaps``).

Pure functions only. This module deliberately does not import ``build_docx``:
``build_docx`` imports it to expand ``next_steps`` blocks, so the reverse
import would be circular.
"""

from __future__ import annotations

import re
import unicodedata
from typing import Any

MEETING_TYPES = ("决策会", "协调会", "汇报会", "研讨会", "例会", "复盘会")
TIERS = ("决策层", "管理层", "执行层", "外部")
BASIS = ("明示", "推断")
IMPORTANCE = ("重点", "一般")
DISAGREEMENT_STATUS = ("已裁决", "搁置", "待上报", "待进一步论证")
STRENGTHS = ("决定", "审议通过", "原则同意", "要求", "听取", "讨论未定")
CLOSING_STRENGTHS = ("决定", "审议通过", "原则同意", "要求")
DIMENSIONS = ("目标明确度", "讨论聚焦度", "决策闭环率", "拍板/共识", "时间效率")
CLOSURE_DIMENSION = "决策闭环率"
DIMENSION_MAX = 20
GRADES = ((90, "A", "优秀"), (75, "B", "良好"), (60, "C", "合格"), (0, "D", "低效"))
UNSPECIFIED = "待明确"
EVIDENCE_ID_RE = re.compile(r"^[PNMU]\d{2,4}$")
NEXT_STEPS_HEADING = "下一步计划"
# Full-width space between 责任人/配合人/截止时间, as in hand-written 公文.
FIELD_SEPARATOR = "\u3000"
TASK_TRAILING_PUNCT = "。；;，,.、 \u3000"
RESEARCH_MEETING = "研讨会"
BRIEFING_STRENGTH = "听取"

FULL_KEYS = (
    "meeting", "participants", "tier_focus", "topics", "actions",
    "condensed", "scores", "verdict", "suggestions",
)
MEETING_KEYS = (
    "name", "date", "duration_min", "type", "type_basis", "trigger",
    "expected_outcome", "actual_outcome", "evidence",
)
PARTICIPANT_KEYS = ("name", "title", "tier", "tier_basis", "focus", "evidence")
TOPIC_KEYS = (
    "title", "importance", "evidence", "consensus", "disagreements", "decisions", "only_in_notes",
)
DISAGREEMENT_KEYS = ("point", "positions", "status", "resolved_by", "evidence")
DECISION_KEYS = ("text", "strength", "evidence")
ACTION_KEYS = ("task", "owner", "support", "due", "deliverable", "topic", "evidence")
CONDENSED_KEYS = ("what", "one_line", "evidence")
SCORE_KEYS = ("dimension", "score", "deductions")
DEDUCTION_KEYS = ("points", "reason", "evidence")
GAP_KEYS = ("item", "impact", "suggest")


def _text(value: Any, path: str, errors: list[str], *, allow_empty: bool = False) -> str:
    if not isinstance(value, str):
        errors.append(f"{path}：必须是字符串")
        return ""
    text = unicodedata.normalize("NFC", value).strip()
    if any(ord(ch) < 32 or ord(ch) == 127 for ch in text):
        errors.append(f"{path}：不能包含换行、制表符或其他控制字符")
    if not text and not allow_empty:
        errors.append(f"{path}：必须是非空字符串")
    return text


def _optional_text(value: Any, path: str, errors: list[str]) -> str | None:
    return None if value is None else _text(value, path, errors)


def _enum(value: Any, choices: tuple[str, ...], path: str, errors: list[str]) -> str:
    if value not in choices:
        errors.append(f"{path}：取值 {value!r} 无效，只允许 {'、'.join(choices)}")
        return ""
    return value


def _int(value: Any, path: str, errors: list[str], *, low: int, high: int | None = None) -> int:
    if type(value) is not int or value < low or (high is not None and value > high):
        bound = f"{low}—{high}" if high is not None else f"≥{low}"
        errors.append(f"{path}：必须是整数（{bound}）")
        return 0
    return value


def _evidence(value: Any, path: str, errors: list[str], *, required: bool) -> list[str]:
    if not isinstance(value, list):
        errors.append(f"{path}：必须是编号数组")
        return []
    ids: list[str] = []
    for item in value:
        if not isinstance(item, str) or not EVIDENCE_ID_RE.match(item):
            errors.append(f"{path}：编号 {item!r} 格式无效（应为 P001、N01、M01、U01 这类）")
        else:
            ids.append(item)
    if required and not value:
        errors.append(f"{path}：至少需要一个依据编号")
    return ids


def _object(raw: Any, keys: tuple[str, ...], path: str, errors: list[str]) -> dict | None:
    if not isinstance(raw, dict):
        errors.append(f"{path}：必须是对象")
        return None
    unknown = sorted(set(raw) - set(keys))
    if unknown:
        errors.append(f"{path}：未知字段 {', '.join(unknown)}")
    missing = [key for key in keys if key not in raw]
    for key in missing:
        errors.append(f"{path}.{key}：缺少必填字段")
    return None if unknown or missing else raw


def _list(raw: Any, path: str, errors: list[str], *, min_len: int = 0, max_len: int | None = None) -> list:
    if not isinstance(raw, list):
        errors.append(f"{path}：必须是数组")
        return []
    if len(raw) < min_len or (max_len is not None and len(raw) > max_len):
        bound = f"{min_len}—{max_len}" if max_len is not None else f"至少 {min_len}"
        errors.append(f"{path}：条目数应为 {bound} 条")
    return raw


def _text_list(raw: Any, path: str, errors: list[str], **bounds: int) -> list[str]:
    return [_text(item, f"{path}[{i}]", errors) for i, item in enumerate(_list(raw, path, errors, **bounds))]


def _meeting(raw: Any, errors: list[str]) -> dict:
    path = "review.meeting"
    obj = _object(raw, MEETING_KEYS, path, errors)
    if obj is None:
        return {}
    duration = obj["duration_min"]
    return {
        "name": _text(obj["name"], f"{path}.name", errors),
        "date": _optional_text(obj["date"], f"{path}.date", errors),
        "duration_min": None if duration is None else _int(duration, f"{path}.duration_min", errors, low=0),
        "type": _enum(obj["type"], MEETING_TYPES, f"{path}.type", errors),
        "type_basis": _enum(obj["type_basis"], BASIS, f"{path}.type_basis", errors),
        "trigger": _text(obj["trigger"], f"{path}.trigger", errors),
        "expected_outcome": _text(obj["expected_outcome"], f"{path}.expected_outcome", errors),
        "actual_outcome": _text(obj["actual_outcome"], f"{path}.actual_outcome", errors),
        "evidence": _evidence(obj["evidence"], f"{path}.evidence", errors, required=True),
    }


def _participant(raw: Any, path: str, errors: list[str]) -> dict:
    obj = _object(raw, PARTICIPANT_KEYS, path, errors)
    if obj is None:
        return {}
    return {
        "name": _text(obj["name"], f"{path}.name", errors),
        "title": _text(obj["title"], f"{path}.title", errors),
        "tier": _enum(obj["tier"], TIERS, f"{path}.tier", errors),
        "tier_basis": _enum(obj["tier_basis"], BASIS, f"{path}.tier_basis", errors),
        "focus": _text(obj["focus"], f"{path}.focus", errors),
        "evidence": _evidence(obj["evidence"], f"{path}.evidence", errors, required=True),
    }


def _tier_focus(raw: Any, errors: list[str]) -> dict:
    path = "review.tier_focus"
    if not isinstance(raw, dict) or not raw:
        errors.append(f"{path}：必须是非空对象，键为 {'、'.join(TIERS)}")
        return {}
    result: dict[str, str] = {}
    for key, value in raw.items():
        if key not in TIERS:
            errors.append(f"{path}：未知层级 {key!r}，只允许 {'、'.join(TIERS)}")
            continue
        result[key] = _text(value, f"{path}.{key}", errors)
    return result


def _disagreement(raw: Any, path: str, errors: list[str]) -> dict:
    obj = _object(raw, DISAGREEMENT_KEYS, path, errors)
    if obj is None:
        return {}
    positions = []
    for i, item in enumerate(_list(obj["positions"], f"{path}.positions", errors, min_len=1)):
        pos = _object(item, ("who", "view"), f"{path}.positions[{i}]", errors)
        if pos is not None:
            positions.append({
                "who": _text(pos["who"], f"{path}.positions[{i}].who", errors),
                "view": _text(pos["view"], f"{path}.positions[{i}].view", errors),
            })
    status = _enum(obj["status"], DISAGREEMENT_STATUS, f"{path}.status", errors)
    resolved_by = _optional_text(obj["resolved_by"], f"{path}.resolved_by", errors)
    if status == "已裁决" and not resolved_by:
        errors.append(f"{path}.resolved_by：状态为“已裁决”时必须写明裁决人")
    return {
        "point": _text(obj["point"], f"{path}.point", errors),
        "positions": positions,
        "status": status,
        "resolved_by": resolved_by,
        "evidence": _evidence(obj["evidence"], f"{path}.evidence", errors, required=True),
    }


def _decision(raw: Any, path: str, errors: list[str]) -> dict:
    obj = _object(raw, DECISION_KEYS, path, errors)
    if obj is None:
        return {}
    return {
        "text": _text(obj["text"], f"{path}.text", errors),
        "strength": _enum(obj["strength"], STRENGTHS, f"{path}.strength", errors),
        "evidence": _evidence(obj["evidence"], f"{path}.evidence", errors, required=True),
    }


def _topic(raw: Any, path: str, errors: list[str]) -> dict:
    obj = _object(raw, TOPIC_KEYS, path, errors)
    if obj is None:
        return {}
    if type(obj["only_in_notes"]) is not bool:
        errors.append(f"{path}.only_in_notes：必须是 true 或 false")
    return {
        "title": _text(obj["title"], f"{path}.title", errors),
        "importance": _enum(obj["importance"], IMPORTANCE, f"{path}.importance", errors),
        "evidence": _evidence(obj["evidence"], f"{path}.evidence", errors, required=True),
        "consensus": _text_list(obj["consensus"], f"{path}.consensus", errors),
        "disagreements": [
            _disagreement(item, f"{path}.disagreements[{i}]", errors)
            for i, item in enumerate(_list(obj["disagreements"], f"{path}.disagreements", errors))
        ],
        "decisions": [
            _decision(item, f"{path}.decisions[{i}]", errors)
            for i, item in enumerate(_list(obj["decisions"], f"{path}.decisions", errors))
        ],
        "only_in_notes": obj["only_in_notes"] is True,
    }


def _action(raw: Any, path: str, errors: list[str], *, full: bool, topic_count: int) -> dict:
    obj = _object(raw, ACTION_KEYS, path, errors)
    if obj is None:
        return {}
    topic = obj["topic"]
    if topic is not None:
        if type(topic) is not int or topic < 0:
            errors.append(f"{path}.topic：必须是议题下标（从 0 开始的整数）或 null")
            topic = None
        elif full and topic >= topic_count:
            errors.append(f"{path}.topic：议题下标 {topic} 不存在（共 {topic_count} 个议题）")
    return {
        "task": _text(obj["task"], f"{path}.task", errors),
        "owner": _text(obj["owner"], f"{path}.owner", errors),
        "support": _text(obj["support"], f"{path}.support", errors, allow_empty=True),
        "due": _text(obj["due"], f"{path}.due", errors),
        "deliverable": _text(obj["deliverable"], f"{path}.deliverable", errors, allow_empty=True),
        "topic": topic,
        "evidence": _evidence(obj["evidence"], f"{path}.evidence", errors, required=full),
    }


def _actions(raw: Any, errors: list[str], *, full: bool, topic_count: int) -> list[dict]:
    return [
        _action(item, f"review.actions[{i}]", errors, full=full, topic_count=topic_count)
        for i, item in enumerate(_list(raw, "review.actions", errors))
    ]


def _condensed(raw: Any, path: str, errors: list[str]) -> dict:
    obj = _object(raw, CONDENSED_KEYS, path, errors)
    if obj is None:
        return {}
    return {
        "what": _text(obj["what"], f"{path}.what", errors),
        "one_line": _text(obj["one_line"], f"{path}.one_line", errors),
        "evidence": _evidence(obj["evidence"], f"{path}.evidence", errors, required=True),
    }


def _scores(raw: Any, errors: list[str]) -> list[dict]:
    path = "review.scores"
    items = _list(raw, path, errors, min_len=len(DIMENSIONS), max_len=len(DIMENSIONS))
    result: list[dict] = []
    for i, item in enumerate(items):
        item_path = f"{path}[{i}]"
        obj = _object(item, SCORE_KEYS, item_path, errors)
        if obj is None:
            continue
        expected = DIMENSIONS[i] if i < len(DIMENSIONS) else None
        if obj["dimension"] != expected:
            errors.append(f"{item_path}.dimension：应为 {expected!r}（顺序：{'、'.join(DIMENSIONS)}）")
        score = _int(obj["score"], f"{item_path}.score", errors, low=0, high=DIMENSION_MAX)
        deductions: list[dict] = []
        for j, ded in enumerate(_list(obj["deductions"], f"{item_path}.deductions", errors)):
            ded_path = f"{item_path}.deductions[{j}]"
            ded_obj = _object(ded, DEDUCTION_KEYS, ded_path, errors)
            if ded_obj is None:
                continue
            deductions.append({
                "points": _int(ded_obj["points"], f"{ded_path}.points", errors, low=1),
                "reason": _text(ded_obj["reason"], f"{ded_path}.reason", errors),
                "evidence": _evidence(ded_obj["evidence"], f"{ded_path}.evidence", errors, required=True),
            })
        if expected != CLOSURE_DIMENSION and score + sum(d["points"] for d in deductions) != DIMENSION_MAX:
            errors.append(
                f"{item_path}：{obj['dimension']} 得分 {score} 加扣分合计 "
                f"{sum(d['points'] for d in deductions)} 应等于 {DIMENSION_MAX}"
            )
        result.append({"dimension": obj["dimension"], "score": score, "deductions": deductions})
    return result


def normalize_review(raw: Any, *, full: bool) -> tuple[dict | None, list[str]]:
    """Validate a review object; ``full=False`` accepts only ``{"actions": [...]}``."""
    errors: list[str] = []
    if not full:
        if not isinstance(raw, dict) or set(raw) != {"actions"}:
            return None, ["review：“只要纪要”模式下 review 只能包含 actions 字段"]
        actions = _actions(raw["actions"], errors, full=False, topic_count=0)
        return (None, errors) if errors else ({"actions": actions}, [])

    obj = _object(raw, FULL_KEYS, "review", errors)
    if obj is None:
        return None, errors
    topics = [
        _topic(item, f"review.topics[{i}]", errors)
        for i, item in enumerate(_list(obj["topics"], "review.topics", errors, min_len=1))
    ]
    review = {
        "meeting": _meeting(obj["meeting"], errors),
        "participants": [
            _participant(item, f"review.participants[{i}]", errors)
            for i, item in enumerate(_list(obj["participants"], "review.participants", errors, min_len=1))
        ],
        "tier_focus": _tier_focus(obj["tier_focus"], errors),
        "topics": topics,
        "actions": _actions(obj["actions"], errors, full=True, topic_count=len(topics)),
        "condensed": [
            _condensed(item, f"review.condensed[{i}]", errors)
            for i, item in enumerate(_list(obj["condensed"], "review.condensed", errors))
        ],
        "scores": _scores(obj["scores"], errors),
        "verdict": _text(obj["verdict"], "review.verdict", errors),
        "suggestions": _text_list(obj["suggestions"], "review.suggestions", errors, min_len=1, max_len=3),
    }
    return (None, errors) if errors else (review, [])


def normalize_gaps(raw: Any) -> tuple[list[dict], list[str]]:
    if raw is None:
        return [], []
    errors: list[str] = []
    gaps: list[dict] = []
    for i, item in enumerate(_list(raw, "gaps", errors)):
        obj = _object(item, GAP_KEYS, f"gaps[{i}]", errors)
        if obj is not None:
            gaps.append({key: _text(obj[key], f"gaps[{i}].{key}", errors) for key in GAP_KEYS})
    return (gaps, errors) if not errors else ([], errors)


def action_sentence(action: dict, number: int | None = None) -> str:
    """One next-step line: ``1.事项。责任人：甲　配合人：乙　截止时间：丙``."""
    fields = [f"责任人：{action['owner']}"]
    if action.get("support"):
        fields.append(f"配合人：{action['support']}")
    fields.append(f"截止时间：{action['due']}")
    prefix = f"{number}." if number is not None else ""
    return f"{prefix}{action['task'].rstrip(TASK_TRAILING_PUNCT)}。{FIELD_SEPARATOR.join(fields)}"


def next_steps_blocks(actions: list[dict]) -> list[dict]:
    """Raw v1 blocks for the minutes' 下一步计划: an h1 plus one paragraph per action.

    Items are numbered only when there is more than one.
    """
    numbered = len(actions) > 1
    return [{"type": "h1", "text": NEXT_STEPS_HEADING}] + [
        {"type": "paragraph", "text": action_sentence(action, index if numbered else None)}
        for index, action in enumerate(actions, start=1)
    ]


def _action_problem(action: dict) -> str | None:
    no_owner = action["owner"] == UNSPECIFIED
    no_due = action["due"] == UNSPECIFIED
    if no_owner and no_due:
        return f"行动项「{action['task']}」缺责任方和时限"
    if no_owner:
        return f"行动项「{action['task']}」缺责任方"
    if no_due:
        return f"行动项「{action['task']}」缺时限"
    return None


def compute_closure(review: dict) -> dict:
    """Deterministic 决策闭环率: closed topics / topics that need a conclusion × 20."""
    research = review["meeting"]["type"] == RESEARCH_MEETING
    counted = [
        (index, topic)
        for index, topic in enumerate(review["topics"])
        if not (topic["decisions"] and all(d["strength"] == BRIEFING_STRENGTH for d in topic["decisions"]))
    ]
    denominator = len(counted)
    if denominator == 0:
        return {"score": DIMENSION_MAX, "closed": 0, "denominator": 0, "deductions": [],
                "note": "无需形成结论的议题，本项记满分"}

    open_topics: list[tuple[dict, list[str]]] = []
    for index, topic in counted:
        actions = [a for a in review["actions"] if a["topic"] == index]
        problems: list[str] = []
        if not research and not any(d["strength"] in CLOSING_STRENGTHS for d in topic["decisions"]):
            problems.append("缺少正式结论")
        if not actions:
            problems.append("缺少行动项")
        problems.extend(p for p in (_action_problem(a) for a in actions) if p)
        if problems:
            open_topics.append((topic, problems))

    closed = denominator - len(open_topics)
    score = (closed * 40 + denominator) // (2 * denominator)
    deductions: list[dict] = []
    if open_topics:
        base, extra = divmod(DIMENSION_MAX - score, len(open_topics))
        for k, (topic, problems) in enumerate(open_topics):
            deductions.append({
                "points": base + (1 if k < extra else 0),
                "reason": f"议题「{topic['title']}」：" + "；".join(problems),
                "evidence": list(topic["evidence"]),
            })
    return {"score": score, "closed": closed, "denominator": denominator,
            "deductions": deductions, "note": None}


def total_and_grade(scores: list[dict]) -> tuple[int, str, str]:
    total = sum(item["score"] for item in scores)
    for threshold, letter, label in GRADES:
        if total >= threshold:
            return total, letter, label
    return total, GRADES[-1][1], GRADES[-1][2]
