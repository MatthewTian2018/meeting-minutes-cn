#!/usr/bin/env python3
"""Check the five Chinese font families required by the meeting-minutes skill.

Exit codes:
  0  all required families detected by fontconfig (or check was explicitly skipped)
  1  at least one required family is missing
  2  automatic detection is unavailable on this machine
"""

from __future__ import annotations

import argparse
import sys

from build_docx import REQUIRED_FONTS, check_required_fonts


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="检查会议纪要 DOCX 需要的五款中文字体。"
    )
    parser.add_argument(
        "--skip",
        action="store_true",
        help="人工确认字体齐全时跳过自动检测（仍会列出规范字体）。",
    )
    args = parser.parse_args(argv)

    print("规范要求字体：")
    for name, usage in REQUIRED_FONTS:
        print(f"  - {name}：{usage}")

    if args.skip:
        print("已跳过字体检测；请确认上述五款字体已在打开 DOCX 的电脑上安装。")
        return 0

    missing, note = check_required_fonts()
    if missing is None:
        print(f"无法自动确认：{note}")
        return 2
    if missing:
        print("缺少以下字体：")
        for name in missing:
            print(f"  - {name}")
        print("请先安装字体；如确需继续，可在构建时显式使用 --skip-font-check。")
        return 1

    print("五款必需字体均已检测到。")
    return 0


if __name__ == "__main__":
    sys.exit(main())
