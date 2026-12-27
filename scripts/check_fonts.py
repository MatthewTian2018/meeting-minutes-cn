#!/usr/bin/env python3
"""Check the five Chinese font families required by the meeting-minutes skill.

Detection uses fontconfig when available, otherwise reads SFNT name tables
directly on Windows, macOS and Linux.  Extra font directories/files can be
passed with ``--font-dir``.

Exit codes:
  0  all required families detected (or check was explicitly skipped)
  1  at least one required family is missing
  2  automatic detection is unavailable on this machine
"""

from __future__ import annotations

import argparse
import sys

from console import configure_console
from font_detection import REQUIRED_FONTS, inspect_required_fonts


def main(argv: list[str] | None = None) -> int:
    configure_console()
    parser = argparse.ArgumentParser(
        description="检查会议纪要 DOCX 需要的五款中文字体。"
    )
    parser.add_argument(
        "--skip",
        action="store_true",
        help="人工确认字体齐全时跳过自动检测（仍会列出规范字体）。",
    )
    parser.add_argument(
        "--font-dir",
        action="append",
        default=[],
        metavar="DIR",
        help="额外的字体目录或字体文件（可重复）",
    )
    args = parser.parse_args(argv)

    print("规范要求字体：")
    for name, usage in REQUIRED_FONTS:
        print(f"  - {name}：{usage}")

    if args.skip:
        print("已跳过字体检测；请确认上述五款字体已在打开 DOCX 的电脑上安装。")
        return 0

    inspection = inspect_required_fonts(extra_dirs=tuple(args.font_dir))
    if not inspection.available:
        print("无法自动确认：" + "；".join(inspection.notes))
        return 2
    if inspection.missing:
        print("缺少以下字体：")
        for name in inspection.missing:
            print(f"  - {name}")
        print("请先安装字体；如确需继续，可在构建时显式使用 --skip-font-check。")
        return 1

    print("五款必需字体均已检测到。")
    if inspection.notes:
        print(f"检测提示：{'；'.join(inspection.notes)}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
