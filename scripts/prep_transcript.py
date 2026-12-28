#!/usr/bin/env python3
"""Clean a meeting transcript and number its paragraphs as evidence IDs.

The model reads only the cleaned file: timestamps are reduced to minutes,
consecutive turns by the same speaker are merged, and filler words that carry
no meaning are removed. Each paragraph gets an ID (P001, P002, ...) that the
minutes and review JSON cite instead of quoting the transcript.

Usage:
  python3 scripts/prep_transcript.py --input raw.txt --output cleaned.txt
"""

from __future__ import annotations

import argparse
import re
import sys
from dataclasses import dataclass
from pathlib import Path

from console import configure_console


class PrepError(Exception):
    """Raised for user-facing failures; ``code`` is the CLI exit status."""

    def __init__(self, message: str, code: int = 2) -> None:
        super().__init__(message)
        self.code = code


@dataclass
class Utterance:
    speaker: str
    start: int | None  # seconds from the start of the recording
    text: str


UNKNOWN_SPEAKER = "?"
MAX_SPEAKER_CHARS = 20

_TS = r"\d{1,2}:\d{2}(?::\d{2})?"
_NAME = r"[^\s：:\[\]](?:[^：:\[\]]*?[^\s：:\[\]])?"
# A: "名字 00:01:23" alone on a line; the speech follows on the next lines.
FMT_A = re.compile(rf"^(?P<speaker>{_NAME})\s+(?P<ts>{_TS})\s*$")
# B: "[00:01:23] 名字：正文"
FMT_B = re.compile(rf"^\[(?P<ts>{_TS})\]\s*(?P<speaker>{_NAME})\s*[：:]\s*(?P<text>.*)$")
# C: "名字 00:01:23：正文"
FMT_C = re.compile(rf"^(?P<speaker>{_NAME})\s+(?P<ts>{_TS})\s*[：:](?!\d)\s*(?P<text>.*)$")
# D: "名字：正文" (a colon directly followed by two digits is a clock time, not a label)
FMT_D = re.compile(r"^(?P<speaker>[^\s：:\[\]](?:[^：:\[\]]{0,10}[^\s：:\[\]])?)\s*[：:](?!\d{2})\s*(?P<text>.+)$")

SUBTITLE_TIME = re.compile(r"^\s*(?:(\d{1,2}):)?(\d{1,2}):(\d{2})[,.]\d{1,3}\s*-->")
VTT_VOICE = re.compile(r"^<v(?:\.[^\s>]+)?\s+([^>]+)>")
TAG = re.compile(r"<[^>]+>")

_PUNCT = "，。！？、；：,.!?;:…—"
_BOUNDARY = rf"(?:^|(?<=[{_PUNCT}\s]))"
# An interjection counts only when it stands alone: "唔同意" (Cantonese "disagree") must survive.
INTERJECTION_RE = re.compile(rf"{_BOUNDARY}(?:嗯+|呃+|啊+|哦+|唔+)(?=[{_PUNCT}\s]|$)[{_PUNCT}\s]*")
PHRASE_FILLER_RE = re.compile(
    rf"{_BOUNDARY}(?:对对对|就是说|然后呢|那个|这个|就是|对对)[，,]\s*"
)
# Stutters like "我我我" collapse; spoken numbers like "二零零零" must not.
REPEATED_HAN_RE = re.compile(r"(?![零一二三四五六七八九十百千万亿两幺])([\u4e00-\u9fff])\1{2,}")
WHITESPACE_RE = re.compile(r"\s+")


def read_text_any(path: Path) -> str:
    """Read UTF-8 (with or without BOM) or GB18030 text with LF line endings."""
    try:
        data = Path(path).read_bytes()
    except OSError as exc:
        raise PrepError(f"无法读取输入文件 {path}：{exc}") from exc
    for encoding in ("utf-8-sig", "gb18030"):
        try:
            text = data.decode(encoding)
            break
        except UnicodeDecodeError:
            continue
    else:
        raise PrepError(f"无法识别文件编码（仅支持 UTF-8 或 GB18030）：{path}")
    return text.replace("\ufeff", "").replace("\r\n", "\n").replace("\r", "\n")


def clean_text(text: str) -> str:
    """Remove meaningless fillers; never touches digits, negations or names."""
    previous = None
    while previous != text:
        previous = text
        text = INTERJECTION_RE.sub("", text)
        text = PHRASE_FILLER_RE.sub("", text)
    text = REPEATED_HAN_RE.sub(r"\1", text)
    return WHITESPACE_RE.sub(" ", text).strip()


def _seconds(ts: str) -> int:
    parts = [int(part) for part in ts.split(":")]
    if len(parts) == 2:  # two-part stamps are minutes:seconds
        return parts[0] * 60 + parts[1]
    return parts[0] * 3600 + parts[1] * 60 + parts[2]


def _speaker(name: str) -> str:
    return WHITESPACE_RE.sub(" ", name).strip() or UNKNOWN_SPEAKER


def _join(left: str, right: str) -> str:
    if not left:
        return right
    if not right:
        return left
    if left[-1].isascii() and right[0].isascii():
        return f"{left} {right}"
    return left + right


def _valid_name(match: re.Match[str] | None) -> bool:
    return bool(match) and len(match.group("speaker")) <= MAX_SPEAKER_CHARS


def _parse_subtitles(lines: list[str]) -> list[Utterance]:
    result: list[Utterance] = []
    block: list[str] = []

    def flush() -> None:
        timing_index = next(
            (i for i, line in enumerate(block) if SUBTITLE_TIME.match(line)), None
        )
        if timing_index is None:
            return
        hours, minutes, seconds = SUBTITLE_TIME.match(block[timing_index]).groups()
        start = int(hours or 0) * 3600 + int(minutes) * 60 + int(seconds)
        body = ""
        for line in block[timing_index + 1:]:
            body = _join(body, line.strip())
        speaker = UNKNOWN_SPEAKER
        voice = VTT_VOICE.match(body)
        if voice:
            speaker = _speaker(voice.group(1))
            body = body[voice.end():]
        body = TAG.sub("", body)
        if speaker == UNKNOWN_SPEAKER:
            labelled = FMT_D.match(body)
            if _valid_name(labelled):
                speaker = _speaker(labelled.group("speaker"))
                body = labelled.group("text")
        result.append(Utterance(speaker, start, body))

    for line in lines:
        if line.strip():
            block.append(line)
        else:
            flush()
            block = []
    flush()
    return result


def _parse_header_lines(lines: list[str]) -> list[Utterance]:
    result: list[Utterance] = []
    for line in lines:
        stripped = line.strip()
        if not stripped:
            continue
        header = FMT_A.match(stripped)
        if _valid_name(header):
            result.append(Utterance(_speaker(header.group("speaker")), _seconds(header.group("ts")), ""))
        elif result:
            result[-1].text = _join(result[-1].text, stripped)
        else:
            result.append(Utterance(UNKNOWN_SPEAKER, None, stripped))
    return result


def _parse_inline(lines: list[str], pattern: re.Pattern[str]) -> list[Utterance]:
    result: list[Utterance] = []
    for line in lines:
        stripped = line.strip()
        if not stripped:
            continue
        match = pattern.match(stripped)
        if _valid_name(match):
            groups = match.groupdict()
            start = _seconds(groups["ts"]) if groups.get("ts") else None
            result.append(Utterance(_speaker(groups["speaker"]), start, groups["text"]))
        elif result:
            result[-1].text = _join(result[-1].text, stripped)
        else:
            result.append(Utterance(UNKNOWN_SPEAKER, None, stripped))
    return result


def _parse_paragraphs(text: str) -> list[Utterance]:
    result: list[Utterance] = []
    for chunk in re.split(r"\n\s*\n", text):
        body = ""
        for line in chunk.splitlines():
            body = _join(body, line.strip())
        if body:
            result.append(Utterance(UNKNOWN_SPEAKER, None, body))
    return result


def _raw_utterances(text: str) -> list[Utterance]:
    lines = text.split("\n")
    non_empty = [line.strip() for line in lines if line.strip()]
    if not non_empty:
        return []
    if non_empty[0] == "WEBVTT" or any("-->" in line for line in non_empty):
        return _parse_subtitles(lines)

    counts = {
        "B": sum(1 for line in non_empty if _valid_name(FMT_B.match(line))),
        "C": sum(1 for line in non_empty if _valid_name(FMT_C.match(line))),
        "A": sum(1 for line in non_empty if _valid_name(FMT_A.match(line))),
        "D": sum(1 for line in non_empty if _valid_name(FMT_D.match(line))),
    }
    # "名字：正文" is also how headings look ("议题一：预算"). Accept it when it covers half
    # the lines, or a quarter of them with some label repeating (speakers take turns;
    # headings rarely repeat).
    labels = [m.group("speaker") for m in map(FMT_D.match, non_empty) if _valid_name(m)]
    repeats = len(set(labels)) < len(labels)
    if not (counts["D"] * 2 >= len(non_empty) or (counts["D"] * 4 >= len(non_empty) and repeats)):
        counts["D"] = 0
    best = max(counts, key=lambda key: counts[key])  # ties keep B, C, A, D order
    if counts[best] == 0:
        return _parse_paragraphs(text)
    if best == "A":
        return _parse_header_lines(lines)
    return _parse_inline(lines, {"B": FMT_B, "C": FMT_C, "D": FMT_D}[best])


def parse_transcript(text: str) -> list[Utterance]:
    """Parse a transcript into cleaned utterances; empty ones are dropped."""
    result: list[Utterance] = []
    for utt in _raw_utterances(text):
        cleaned = clean_text(utt.text)
        if cleaned:
            result.append(Utterance(utt.speaker, utt.start, cleaned))
    return result


def merge_consecutive(utts: list[Utterance]) -> list[Utterance]:
    merged: list[Utterance] = []
    for utt in utts:
        if merged and utt.speaker != UNKNOWN_SPEAKER and merged[-1].speaker == utt.speaker:
            merged[-1].text = f"{merged[-1].text} {utt.text}"
        else:
            merged.append(Utterance(utt.speaker, utt.start, utt.text))
    return merged


def _stamp(seconds: int) -> str:
    return f"[{seconds // 3600:02d}:{seconds % 3600 // 60:02d}]"


def _body_lines(paragraphs: list[Utterance]) -> list[str]:
    width = 3 if len(paragraphs) <= 999 else 4
    lines = []
    for index, para in enumerate(paragraphs, start=1):
        stamp = f" {_stamp(para.start)}" if para.start is not None else ""
        lines.append(f"P{index:0{width}d}{stamp} {para.speaker}：{para.text}")
    return lines


def _char_count(text: str) -> int:
    return sum(1 for ch in text if not ch.isspace())


def compute_stats(raw_text: str, paragraphs: list[Utterance]) -> dict:
    per_speaker: dict[str, int] = {}
    for para in paragraphs:
        per_speaker[para.speaker] = per_speaker.get(para.speaker, 0) + _char_count(para.text)
    total = sum(per_speaker.values())
    ranked = sorted(per_speaker.items(), key=lambda item: -item[1])
    starts = [para.start for para in paragraphs if para.start is not None]
    duration = round((max(starts) - min(starts)) / 60) if len(starts) >= 2 else None
    return {
        "raw_chars": _char_count(raw_text),
        # What the model actually reads: the numbered lines, prefixes included.
        "clean_chars": sum(_char_count(line) for line in _body_lines(paragraphs)),
        "duration_min": duration,
        "speakers": [(name, round(count * 100 / total) if total else 0) for name, count in ranked],
    }


def render(paragraphs: list[Utterance], stats: dict, *, source_name: str) -> str:
    raw, clean = stats["raw_chars"], stats["clean_chars"]
    ratio = round((raw - clean) * 100 / raw) if raw else 0
    duration = stats["duration_min"]
    shares = "、".join(f"{name} {pct}%" for name, pct in stats["speakers"])
    lines = [
        f"# 清洗稿：{source_name}",
        f"# 原始字数：{raw}；清洗后字数：{clean}；压缩：{ratio}%",
        f"# 时长：约 {duration} 分钟" if duration is not None else "# 时长：未知",
        f"# 说话人：{len(stats['speakers'])} 人；发言占比：{shares}",
        "# 格式：P### [时:分] 说话人：内容",
    ]
    lines.extend(_body_lines(paragraphs))
    return "\n".join(lines) + "\n"


def prep_transcript(
    input_path: str | Path | list[str | Path], output_path: str | Path, *, force: bool = False
) -> dict:
    """Clean one transcript, or several parts of one meeting in order, into one file."""
    sources = [Path(p) for p in input_path] if isinstance(input_path, (list, tuple)) else [Path(input_path)]
    output = Path(output_path)
    if any(output.resolve() == source.resolve() for source in sources):
        raise PrepError(f"输出路径不能与输入相同，以免覆盖原始逐字稿：{output}", code=4)
    raw = "\n\n".join(read_text_any(source) for source in sources)
    names = "、".join(source.name for source in sources)
    if not raw.strip():
        raise PrepError(f"输入文件为空：{names}")
    paragraphs = merge_consecutive(parse_transcript(raw))
    if not paragraphs:
        raise PrepError(f"清洗后没有可用内容：{names}")
    if output.exists() and not force:
        raise PrepError(f"输出文件已存在：{output}。请换新路径或使用 --force。", code=4)
    if not output.parent.exists():
        raise PrepError(f"输出目录不存在：{output.parent}", code=4)
    stats = compute_stats(raw, paragraphs)
    output.write_text(render(paragraphs, stats, source_name=names), encoding="utf-8", newline="\n")
    return stats


def main(argv: list[str] | None = None) -> int:
    configure_console()
    parser = argparse.ArgumentParser(description="清洗会议逐字稿：合并发言、删除语气词、按段编号（P001…）。")
    parser.add_argument("--input", required=True, nargs="+", help="原始逐字稿（UTF-8 / GB18030 文本、SRT 或 VTT）；同一会议分成多个文件时按顺序全部列出")
    parser.add_argument("--output", required=True, help="清洗稿输出路径（目录需已存在）")
    parser.add_argument("--force", action="store_true", help="允许覆盖已存在的输出文件")
    args = parser.parse_args(argv)
    try:
        stats = prep_transcript(args.input, args.output, force=args.force)
    except PrepError as exc:
        print(f"❌ 未生成清洗稿：{exc}", file=sys.stderr)
        return exc.code
    raw, clean = stats["raw_chars"], stats["clean_chars"]
    ratio = round((raw - clean) * 100 / raw) if raw else 0
    print(f"✅ 清洗完成：{Path(args.output).resolve()}")
    print(f"   原始 {raw} 字 → {clean} 字（压缩 {ratio}%），{len(stats['speakers'])} 位说话人")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
