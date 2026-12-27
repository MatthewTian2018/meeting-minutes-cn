#!/usr/bin/env python3
"""Report which part of the meeting-minutes workflow this machine can run.

Capability levels:
  A  drafting and JSON authoring only (always available to an agent)
  B  DOCX scripts partially runnable, but missing fonts/detection/office viewer
  C  Python + python-docx + all five fonts + an office viewer detected;
     generation and automated validation are ready.  Final delivery still
     requires the visual rendering check described in SKILL.md step 8.

Exit codes: 0 = C (ready to generate and validate), 2 = A or B.
"""

from __future__ import annotations

import argparse
import importlib
import importlib.metadata
import os
import platform
import shutil
import sys
from dataclasses import dataclass
from pathlib import Path

from console import configure_console
from font_detection import REQUIRED_FONTS, FontInspection, inspect_required_fonts


@dataclass
class Check:
    name: str
    level: str  # pass | warn | fail
    detail: str


def check_python() -> Check:
    version = platform.python_version()
    if sys.version_info >= (3, 10):
        return Check("Python", "pass", f"{version}（要求 ≥3.10）")
    return Check("Python", "fail", f"{version} 过旧；需要 Python ≥3.10，推荐 3.12")


def check_python_docx() -> tuple[Check, bool]:
    try:
        importlib.import_module("docx")
    except Exception as exc:  # pragma: no cover - depends on host
        return Check("python-docx", "fail", f"无法 import docx：{exc}；请先安装 requirements.txt"), False
    try:
        version = importlib.metadata.version("python-docx")
    except importlib.metadata.PackageNotFoundError:
        return Check("python-docx", "warn", "可以导入，但无法读取发行版本；已验证版本为 1.2.0"), True
    if version == "1.2.0":
        return Check("python-docx", "pass", f"{version}（已验证版本）"), True
    return Check("python-docx", "warn", f"{version} 可导入；本技能只在 1.2.0 上验证，建议固定 requirements.txt"), True


def check_fonts(inspection: FontInspection) -> Check:
    if not inspection.available:
        return Check("五款规范字体", "fail", "无法自动检测；" + "；".join(inspection.notes))
    if inspection.missing:
        return Check(
            "五款规范字体",
            "fail",
            "缺少：" + "、".join(inspection.missing) + "（安装字体或用 --font-dir 指定目录）",
        )
    methods = " + ".join(inspection.methods)
    return Check(
        "五款规范字体",
        "pass",
        f"全部检测到；共识别 {inspection.detected_family_count} 个字族（检测方式：{methods}）",
    )


def detect_office_viewers() -> tuple[list[str], list[str]]:
    """Return detected local office viewers and notes.  Detection only."""
    found: list[str] = []
    notes: list[str] = []

    env_value = os.environ.get("MEETING_MINUTES_OFFICE")
    if env_value:
        candidate = Path(env_value).expanduser()
        if candidate.exists():
            found.append(str(candidate))
        else:
            which_env = shutil.which(env_value)
            if which_env:
                found.append(which_env)
            else:
                notes.append(f"环境变量 MEETING_MINUTES_OFFICE 指向的路径不存在：{env_value}")

    for command in ("soffice", "libreoffice", "lowriter", "winword", "wps"):
        located = shutil.which(command)
        if located:
            found.append(located)

    home = Path.home()
    if sys.platform == "darwin":
        candidates = [
            Path("/Applications/Microsoft Word.app"),
            home / "Applications/Microsoft Word.app",
            Path("/Applications/WPS Office.app"),
            home / "Applications/WPS Office.app",
            Path("/Applications/wpsoffice.app"),
            Path("/Applications/LibreOffice.app"),
            home / "Applications/LibreOffice.app",
        ]
    elif os.name == "nt":
        program_roots = [
            Path(value)
            for value in (
                os.environ.get("ProgramFiles"),
                os.environ.get("ProgramFiles(x86)"),
            )
            if value
        ]
        candidates = []
        for root in program_roots:
            candidates.extend(
                [
                    root / "Microsoft Office" / "root" / "Office16" / "WINWORD.EXE",
                    root / "Microsoft Office" / "Office16" / "WINWORD.EXE",
                    root / "Microsoft Office 15" / "Client" / "WINWORD.EXE",
                    root / "Microsoft Office" / "root" / "Office15" / "WINWORD.EXE",
                    root / "Kingsoft" / "WPS Office" / "office6" / "wps.exe",
                    root / "WPS Office" / "office6" / "wps.exe",
                ]
            )
        local = os.environ.get("LOCALAPPDATA")
        if local:
            candidates.append(Path(local) / "Kingsoft" / "WPS Office" / "office6" / "wps.exe")
    else:
        candidates = [
            Path("/usr/bin/libreoffice"),
            Path("/usr/bin/soffice"),
            Path("/opt/libreoffice/program/soffice"),
        ]

    for candidate in candidates:
        if candidate.exists():
            found.append(str(candidate))

    unique = list(dict.fromkeys(found))
    return unique, notes


def check_office_viewer(viewers: list[str], notes: list[str]) -> Check:
    if viewers:
        return Check(
            "办公软件渲染器",
            "pass",
            "检测到 " + "、".join(viewers)
            + "；这只证明已安装，仍需实际打开/导出并目视核对分页、字形与页码。",
        )
    hint = "未检测到 Word/WPS/LibreOffice；可通过 MEETING_MINUTES_OFFICE 指定可执行文件/应用路径。"
    if notes:
        hint = "；".join(notes) + "；" + hint
    return Check("办公软件渲染器", "fail", hint)


def run_doctor(extra_dirs: tuple[str, ...] = ()) -> tuple[int, list[Check], str]:
    checks: list[Check] = []
    py_check = check_python()
    docx_check, docx_ok = check_python_docx()
    inspection = inspect_required_fonts(extra_dirs=extra_dirs)
    font_check = check_fonts(inspection)
    viewers, viewer_notes = detect_office_viewers()
    viewer_check = check_office_viewer(viewers, viewer_notes)
    checks.extend([py_check, docx_check, font_check, viewer_check])

    python_ok = py_check.level == "pass"
    fonts_ok = font_check.level == "pass"
    viewers_ok = viewer_check.level == "pass"
    if python_ok and docx_ok and fonts_ok and viewers_ok:
        grade = "C"
        summary = "具备 DOCX 生成、自动校验与实际渲染核对条件；交付前仍须完成 SKILL.md 第 8 步。"
        return_code = 0
    elif python_ok and docx_ok:
        grade = "B"
        summary = "脚本可以运行，但仍缺少字体检测、五款字体或可用办公软件；不要声称已交付合规 DOCX。"
        return_code = 2
    else:
        grade = "A"
        summary = "当前只能起草纪要并保存 JSON；补齐 Python ≥3.10、python-docx 与五款字体后再生成 DOCX。"
        return_code = 2
    return return_code, checks, f"能力等级：{grade}\n{summary}"


def main(argv: list[str] | None = None) -> int:
    configure_console()
    parser = argparse.ArgumentParser(
        description="检查会议纪要技能在当前机器的能力等级（A 起草 / B 部分环节 / C 具备出件条件）。"
    )
    parser.add_argument(
        "--font-dir",
        action="append",
        default=[],
        metavar="DIR",
        help="额外的字体目录或字体文件（可重复）",
    )
    args = parser.parse_args(argv)
    code, checks, summary = run_doctor(tuple(args.font_dir))
    print("会议纪要技能环境检查")
    print("=" * 24)
    for check in checks:
        marker = {"pass": "✅", "warn": "⚠️", "fail": "❌"}[check.level]
        print(f"{marker} {check.name}：{check.detail}")
    print("-" * 24)
    print(f"能力等级：{summary.splitlines()[0].removeprefix('能力等级：')}")
    print(summary.splitlines()[1])
    print("可随时仅做内容起草与 JSON（A）；未完成目视渲染核对前，不把自动校验等同于最终出件验收。")
    return code


if __name__ == "__main__":
    raise SystemExit(main())
