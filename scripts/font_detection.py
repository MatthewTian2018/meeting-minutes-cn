#!/usr/bin/env python3
"""Cross-platform detection of the five required Chinese font families.

Detection is read-only and dependency-free.  When fontconfig (``fc-list``) is
available it is used first.  Otherwise, and for explicitly supplied font
directories, font files are scanned and the Unicode ``name`` tables of
OpenType/TrueType fonts (including TTC collections) are read directly.

This module deliberately knows nothing about DOCX generation so that
``doctor.py`` can still inspect fonts when ``python-docx`` is not installed.
"""

from __future__ import annotations

import os
import shutil
import struct
import subprocess
import sys
import tempfile
import unicodedata
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable, Sequence

REQUIRED_FONTS: list[tuple[str, str]] = [
    ("方正小标宋简体", "标题（二号）"),
    ("黑体", "一级标题、表格标题"),
    ("楷体_GB2312", "二级标题、正文注释"),
    ("仿宋_GB2312", "正文、三级/四级/五级标题、表格正文、附件、落款"),
    ("宋体", "页码（四号）"),
]

FONT_EXTENSIONS = {".ttf", ".ttc", ".otf", ".otc"}
_NAME_IDS = {1, 4, 6, 16, 21}  # family, full name, PostScript, typographic, WWS
_MAX_FONTS_PER_COLLECTION = 4096
_MAX_NAME_RECORDS = 20000


def normalize_family(value: str) -> str:
    """Normalize a font family for exact-name comparison."""
    cleaned = value.replace("\x00", "")
    return " ".join(unicodedata.normalize("NFKC", cleaned).split())


def _read_at(handle, offset: int, size: int) -> bytes:
    handle.seek(offset)
    data = handle.read(size)
    if len(data) != size:
        raise ValueError("truncated font file")
    return data


def _names_at(handle, sfnt_offset: int) -> set[str]:
    """Read family/full-name records from one SFNT entry in an open file."""
    header = _read_at(handle, sfnt_offset, 12)
    num_tables = struct.unpack_from(">H", header, 4)[0]
    if not 0 < num_tables <= 4096:
        return set()
    directory = _read_at(handle, sfnt_offset + 12, num_tables * 16)
    name_offset = None
    name_length = None
    for index in range(num_tables):
        record = directory[index * 16 : (index + 1) * 16]
        if record[:4] != b"name":
            continue
        _checksum, name_offset, name_length = struct.unpack_from(">III", record, 4)
        break
    if name_offset is None or name_length is None or not 0 < name_length <= 8 * 1024 * 1024:
        return set()

    table = _read_at(handle, name_offset, name_length)
    if len(table) < 6:
        return set()
    _format, count, string_offset = struct.unpack_from(">HHH", table, 0)
    if not 0 < count <= _MAX_NAME_RECORDS or string_offset > len(table):
        return set()
    records_end = 6 + count * 12
    if records_end > len(table):
        return set()

    names: set[str] = set()
    for index in range(count):
        platform_id, _encoding_id, _language_id, name_id, length, offset = struct.unpack_from(
            ">HHHHHH", table, 6 + index * 12
        )
        if name_id not in _NAME_IDS:
            continue
        start = string_offset + offset
        end = start + length
        if start < 0 or end > len(table):
            continue
        raw = table[start:end]
        try:
            if platform_id in (0, 3):
                decoded = raw.decode("utf-16-be")
            elif platform_id == 1:
                decoded = raw.decode("mac_roman")
            else:
                continue
        except UnicodeDecodeError:
            decoded = raw.decode("utf-8", errors="ignore")
        decoded = normalize_family(decoded)
        if decoded:
            names.add(decoded)
    return names


def font_names_from_file(path: str | Path) -> set[str]:
    """Return names from all SFNT faces in a font file.  Unreadable files raise."""
    target = Path(path)
    names: set[str] = set()
    with target.open("rb") as handle:
        tag = _read_at(handle, 0, 4)
        if tag == b"ttcf":
            head = _read_at(handle, 0, 12)
            num_fonts = struct.unpack_from(">I", head, 8)[0]
            if not 0 < num_fonts <= _MAX_FONTS_PER_COLLECTION:
                return names
            offsets = struct.unpack(
                f">{num_fonts}I", _read_at(handle, 12, num_fonts * 4)
            )
            for offset in offsets:
                try:
                    names.update(_names_at(handle, offset))
                except (ValueError, struct.error, OSError):
                    continue
        else:
            names.update(_names_at(handle, 0))
    return names


def _is_font_file(path: Path) -> bool:
    return path.suffix.lower() in FONT_EXTENSIONS and path.is_file()


def _font_paths_in(root: Path) -> list[Path]:
    if root.is_file():
        return [root] if _is_font_file(root) else []
    if not root.exists() or not root.is_dir():
        return []
    paths: list[Path] = []
    for dirpath, dirnames, filenames in os.walk(root, followlinks=False):
        dirnames.sort()
        for filename in sorted(filenames):
            candidate = Path(dirpath) / filename
            if _is_font_file(candidate):
                paths.append(candidate)
    return paths


def scan_font_directories(
    directories: Iterable[str | Path],
) -> tuple[set[str], int, list[str]]:
    """Scan directories (or single font files) for SFNT family names.

    Returns (families, readable_font_files, notes).  Notes contain only concise
    diagnostics; they never include file contents.
    """
    families: set[str] = set()
    readable = 0
    notes: list[str] = []
    seen: set[Path] = set()
    for item in directories:
        root = Path(item).expanduser()
        if not root.exists():
            notes.append(f"字体路径不存在：{root}")
            continue
        paths = _font_paths_in(root)
        if not paths:
            notes.append(f"未找到字体文件：{root}")
            continue
        for path in paths:
            try:
                key = path.resolve()
            except OSError:
                key = path
            if key in seen:
                continue
            seen.add(key)
            try:
                names = font_names_from_file(path)
            except (OSError, ValueError, struct.error):
                continue
            if names:
                families.update(names)
                readable += 1
    return families, readable, notes


def _platform_font_directories() -> list[Path]:
    home = Path.home()
    if sys.platform == "darwin":
        return [
            home / "Library" / "Fonts",
            Path("/Library/Fonts"),
            Path("/System/Library/Fonts"),
            Path("/System/Library/Fonts/Supplemental"),
            Path("/Network/Library/Fonts"),
        ]
    if os.name == "nt":
        roots: list[Path] = []
        windir = os.environ.get("WINDIR") or os.environ.get("SystemRoot")
        if windir:
            roots.append(Path(windir) / "Fonts")
        local = os.environ.get("LOCALAPPDATA")
        if local:
            roots.append(Path(local) / "Microsoft" / "Windows" / "Fonts")
        return roots
    return [
        home / ".fonts",
        home / ".local" / "share" / "fonts",
        Path("/usr/share/fonts"),
        Path("/usr/local/share/fonts"),
    ]


def _fontconfig_families(timeout: int = 20) -> tuple[set[str] | None, str | None]:
    fc_list = shutil.which("fc-list")
    if not fc_list:
        return None, "未找到 fc-list"
    try:
        with tempfile.TemporaryDirectory(prefix="meeting-minutes-fontcache-") as cache_dir:
            env = os.environ.copy()
            env["XDG_CACHE_HOME"] = cache_dir
            completed = subprocess.run(
                [fc_list, ":", "family"],
                check=False,
                capture_output=True,
                text=True,
                timeout=timeout,
                env=env,
            )
    except (OSError, subprocess.SubprocessError) as exc:
        return None, f"fc-list 执行失败：{exc}"
    if completed.returncode != 0:
        return None, "fc-list 返回非零退出码"
    families: set[str] = set()
    for line in completed.stdout.splitlines():
        for family in line.split(","):
            cleaned = family.replace("\\-", "-").replace("\\ ", " ")
            cleaned = normalize_family(cleaned)
            if cleaned:
                families.add(cleaned)
    return families, None


@dataclass(frozen=True)
class FontInspection:
    """Result of checking the five required families on this machine."""

    required: tuple[str, ...]
    missing: tuple[str, ...]
    detected_family_count: int
    methods: tuple[str, ...]
    notes: tuple[str, ...]

    @property
    def available(self) -> bool:
        return bool(self.methods)

    @property
    def all_found(self) -> bool:
        return self.available and bool(self.required) and not self.missing


def inspect_required_fonts(
    required: Iterable[str] | None = None,
    extra_dirs: Iterable[str | Path] = (),
    *,
    use_fontconfig: bool = True,
    use_platform_dirs: bool = True,
) -> FontInspection:
    """Detect required families via fontconfig and/or direct name-table scans."""
    required_names = tuple(required) if required is not None else tuple(
        name for name, _usage in REQUIRED_FONTS
    )
    extras = [Path(item).expanduser() for item in extra_dirs]
    families: set[str] = set()
    methods: list[str] = []
    notes: list[str] = []

    if use_fontconfig:
        fc_families, fc_note = _fontconfig_families()
        if fc_families is not None:
            families.update(fc_families)
            methods.append("fontconfig")
        elif fc_note:
            notes.append(fc_note)

    # Direct scanning is a fallback only when no other detector worked, plus an
    # explicit path for fonts the system cache has not indexed.
    if not methods or extras:
        scan_roots: list[Path] = []
        if use_platform_dirs and not methods:
            scan_roots.extend(
                path for path in _platform_font_directories() if path.exists()
            )
        scan_roots.extend(extras)
        if scan_roots:
            scanned, readable, scan_notes = scan_font_directories(scan_roots)
            notes.extend(scan_notes)
            if readable:
                families.update(scanned)
                methods.append("sfnt")

    normalized = {normalize_family(name) for name in required_names}
    missing = tuple(
        name for name in required_names if normalize_family(name) not in normalized.intersection(families)
    )
    if not methods:
        notes.append(
            "未找到 fontconfig，也无法读取任何平台字体目录；请安装字体检测工具或使用 --font-dir 指定字体目录。"
        )
    return FontInspection(
        required=required_names,
        missing=missing,
        detected_family_count=len(families),
        methods=tuple(methods),
        notes=tuple(notes),
    )
