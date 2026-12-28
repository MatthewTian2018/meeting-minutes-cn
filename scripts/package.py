#!/usr/bin/env python3
"""Build deterministic release packages for Claude, WorkBuddy and ChatGPT/Codex.

The repository is the single source of truth.  This script reads the root
SKILL.md and packaging/release.json, validates their consistency, and emits
channel-specific ZIP archives.  It never uploads or publishes anything.

Usage:
  python3 scripts/package.py --check
  python3 scripts/package.py --output-dir dist
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import shutil
import struct
import sys
import tempfile
import zipfile
from pathlib import Path
from typing import Any

from console import configure_console

ROOT = Path(__file__).resolve().parents[1]
PACKAGING_DIR = ROOT / "packaging"
RELEASE_CONFIG = PACKAGING_DIR / "release.json"
SEMVER = re.compile(r"^\d+\.\d+\.\d+(?:[-+][0-9A-Za-z.-]+)?$")
SKILL_NAME = re.compile(r"^[a-z0-9]+(?:-[a-z0-9]+)*$")

# Runtime files installed with the skill.  Repository-only material (tests,
# packaging inputs, package.py itself, caches and outputs) is excluded.
CORE_FILES: tuple[str, ...] = (
    "SKILL.md",
    "README.md",
    "CHANGELOG.md",
    "LICENSE",
    "PRIVACY.md",
    "TERMS.md",
    "requirements.txt",
    "examples/fictional-meeting.json",
    "examples/fictional-meeting.docx",
    "examples/fictional-meeting-preview.png",
    "examples/fictional-transcript.txt",
    "examples/fictional-notes.txt",
    "examples/fictional-transcript-cleaned.txt",
    "examples/fictional-meeting-v2.json",
    "examples/fictional-meeting-v2.docx",
    "examples/fictional-meeting-v2-review.docx",
    "references/format-spec.md",
    "references/analysis-guide.md",
    "references/content-guide.md",
    "references/data-schema.md",
    "references/implementation-notes.md",
    "references/compatibility.md",
    "scripts/prep_transcript.py",
    "scripts/build_docx.py",
    "scripts/review_schema.py",
    "scripts/build_review.py",
    "scripts/validate_docx.py",
    "scripts/check_fonts.py",
    "scripts/font_detection.py",
    "scripts/console.py",
    "scripts/doctor.py",
)

TEXT_SUFFIXES = {".md", ".txt", ".json", ".py"}
FORBIDDEN_ARCHIVE_PARTS = (
    "__pycache__",
    ".git",
    ".DS_Store",
    ".pytest_cache",
    "output",
    ".render-check",
    ".venv",
)
ICON_SIZES = (48, 128, 256, 512)


class PackageError(RuntimeError):
    """Release inputs or generated archives failed validation."""


def _normalize_newlines(text: str) -> str:
    """Treat CRLF and lone CR checkouts as the same logical text."""
    return text.replace("\r\n", "\n").replace("\r", "\n")


def _read_text(path: Path) -> str:
    return _normalize_newlines(path.read_text(encoding="utf-8"))


def _scalar(value: str) -> Any:
    value = value.strip()
    if len(value) >= 2 and value[0] == '"' and value[-1] == '"':
        try:
            return json.loads(value)
        except json.JSONDecodeError as exc:
            raise PackageError(f"frontmatter 字符串无法解析：{value[:60]}") from exc
    if len(value) >= 2 and value[0] == "'" and value[-1] == "'":
        return value[1:-1].replace("''", "'")
    return value


def parse_frontmatter(text: str) -> tuple[dict[str, Any], str]:
    """Parse the small YAML subset used by SKILL.md, preserving the body."""
    text = _normalize_newlines(text)
    if not text.startswith("---\n"):
        raise PackageError("SKILL.md 必须以 --- 开头")
    end = text.find("\n---\n", 4)
    if end < 0:
        raise PackageError("SKILL.md frontmatter 未闭合")
    raw_frontmatter = text[4:end]
    body = text[end + 5 :]
    data: dict[str, Any] = {}
    parent: str | None = None
    for raw_line in raw_frontmatter.splitlines():
        if not raw_line.strip() or raw_line.lstrip().startswith("#"):
            continue
        if raw_line.startswith(("  - ", "- ")):
            if parent is None or not isinstance(data.get(parent), list):
                raise PackageError("frontmatter 列表缺少父字段")
            item = raw_line.lstrip()[2:]
            data[parent].append(_scalar(item))
            continue
        if raw_line.startswith("  "):
            if parent is None or not isinstance(data.get(parent), dict):
                raise PackageError("frontmatter 缩进字段缺少父字段")
            if ":" not in raw_line:
                raise PackageError(f"frontmatter 字段无法解析：{raw_line}")
            key, value = raw_line.strip().split(":", 1)
            data[parent][key.strip()] = _scalar(value)
            continue
        if ":" not in raw_line:
            raise PackageError(f"frontmatter 字段无法解析：{raw_line}")
        key, value = raw_line.split(":", 1)
        key = key.strip()
        if value.strip():
            data[key] = _scalar(value)
            parent = None
        elif key == "metadata":
            data[key] = {}
            parent = key
        else:
            data[key] = []
            parent = key
    return data, body


def _quoted(value: str) -> str:
    return json.dumps(value, ensure_ascii=False)


def load_release_config(root: Path = ROOT) -> dict[str, Any]:
    config_path = root / "packaging" / "release.json"
    try:
        config = json.loads(_read_text(config_path))
    except FileNotFoundError as exc:
        raise PackageError(f"缺少发布配置：{config_path}") from exc
    except json.JSONDecodeError as exc:
        raise PackageError(f"发布配置不是合法 JSON：{exc}") from exc
    if not isinstance(config, dict):
        raise PackageError("发布配置必须是 JSON 对象")
    return config


def build_plugin_manifest(root: Path, config: dict[str, Any]) -> dict[str, Any]:
    """Create the portable Agent Plugins manifest plus OpenAI presentation data."""
    name = config["name"]
    version = config["version"]
    homepage = config["homepage"].rstrip("/")
    openai = config["openai"]
    privacy = f"{homepage}/blob/main/PRIVACY.md"
    terms = f"{homepage}/blob/main/TERMS.md"
    return {
        "$schema": "https://agent-plugins.org/schemas/1.0.0/plugin.schema.json",
        "name": name,
        "version": version,
        "description": openai["shortDescription"],
        "author": {"name": config["author"], "url": homepage},
        "homepage": homepage,
        "repository": config["repository"],
        "license": config["license"],
        "keywords": [
            "meeting-minutes",
            "chinese",
            "official-document",
            "docx",
            "productivity",
        ],
        "extensions": {
            "com.openai": {
                "interface": {
                    "displayName": openai["displayName"],
                    "shortDescription": openai["shortDescription"],
                    "longDescription": openai["longDescription"],
                    "developerName": config["author"],
                    "category": openai["category"],
                    "capabilities": list(openai["capabilities"]),
                    "websiteURL": homepage,
                    "privacyPolicyURL": privacy,
                    "termsOfServiceURL": terms,
                    "defaultPrompt": list(openai["defaultPrompt"]),
                    "brandColor": config["brand_color"],
                    "composerIcon": f"./assets/{openai['composerIcon']}",
                    "logo": f"./assets/{openai['logo']}",
                }
            }
        },
    }


def build_workbuddy_skill(original_text: str, config: dict[str, Any]) -> str:
    """Re-emit the SKILL with the WorkBuddy open-platform metadata fields."""
    frontmatter, body = parse_frontmatter(original_text)
    meta = config["workbuddy"]
    lines = [
        "---",
        f"name: {_quoted(config['name'])}",
        f"display_name: {_quoted(meta['display_name'])}",
        f"display_name_en: {_quoted(meta['display_name_en'])}",
        f"description: {_quoted(frontmatter.get('description', ''))}",
        f"description_zh: {_quoted(meta['description_zh'])}",
        f"description_en: {_quoted(meta['description_en'])}",
        "examples_zh:",
        *[f"  - {_quoted(item)}" for item in meta["examples_zh"]],
        "examples_en:",
        *[f"  - {_quoted(item)}" for item in meta["examples_en"]],
        f"version: {_quoted(config['version'])}",
        f"author: {_quoted(config['author'])}",
        "---",
    ]
    return "\n".join(lines) + "\n" + body


def _png_dimensions(data: bytes) -> tuple[int, int]:
    if data[:8] != b"\x89PNG\r\n\x1a\n" or data[12:16] != b"IHDR":
        raise PackageError("图标不是合法 PNG")
    width, height = struct.unpack(">II", data[16:24])
    return width, height


def _contains_personal_path(text: str) -> bool:
    markers = ("/Users/apple/", "/home/apple/", "C:\\Users\\apple\\")
    return any(marker in text for marker in markers)


def validate_release_sources(root: Path = ROOT) -> tuple[dict[str, Any], dict[str, Any]]:
    """Validate the single source of truth before any package is generated."""
    config = load_release_config(root)
    for key in (
        "name",
        "version",
        "license",
        "author",
        "homepage",
        "repository",
        "brand_color",
        "icons",
        "workbuddy",
        "openai",
    ):
        if not config.get(key):
            raise PackageError(f"发布配置缺少字段：{key}")
    if not SEMVER.match(str(config["version"])):
        raise PackageError("version 必须为语义化版本")
    if len(config["name"]) > 64 or not SKILL_NAME.match(str(config["name"])):
        raise PackageError("name 须为不超过 64 字符的小写字母、数字和单个连字符组合")
    if not isinstance(config["icons"], dict):
        raise PackageError("发布配置 icons 必须是对象")
    workbuddy = config["workbuddy"]
    if not isinstance(workbuddy, dict):
        raise PackageError("发布配置 workbuddy 必须是对象")
    for key in (
        "display_name",
        "display_name_en",
        "description_zh",
        "description_en",
        "examples_zh",
        "examples_en",
    ):
        if not workbuddy.get(key):
            raise PackageError(f"workbuddy 配置缺少字段：{key}")
    for key in ("examples_zh", "examples_en"):
        if not isinstance(workbuddy[key], list) or not all(
            isinstance(item, str) and item.strip() for item in workbuddy[key]
        ):
            raise PackageError(f"workbuddy.{key} 必须是非空字符串列表")
    openai = config["openai"]
    if not isinstance(openai, dict):
        raise PackageError("发布配置 openai 必须是对象")
    for key in (
        "displayName",
        "shortDescription",
        "longDescription",
        "category",
        "capabilities",
        "defaultPrompt",
        "composerIcon",
        "logo",
    ):
        if not openai.get(key):
            raise PackageError(f"openai 配置缺少字段：{key}")
    for key in ("capabilities", "defaultPrompt"):
        if not isinstance(openai[key], list) or not all(
            isinstance(item, str) and item.strip() for item in openai[key]
        ):
            raise PackageError(f"openai.{key} 必须是非空字符串列表")

    skill_path = root / "SKILL.md"
    original = _read_text(skill_path)
    frontmatter, body = parse_frontmatter(original)
    if frontmatter.get("name") != config["name"]:
        raise PackageError("SKILL.md 的 name 与发布配置不一致")
    metadata = frontmatter.get("metadata")
    if not isinstance(metadata, dict) or metadata.get("version") != config["version"]:
        raise PackageError("SKILL.md 的 metadata.version 与发布配置不一致")
    if metadata.get("author") != config["author"]:
        raise PackageError("SKILL.md 的 metadata.author 与发布配置不一致")
    if frontmatter.get("license") != config["license"]:
        raise PackageError("SKILL.md 的 license 与发布配置不一致")
    if not frontmatter.get("description") or not frontmatter.get("compatibility"):
        raise PackageError("SKILL.md 必须提供 description 与 compatibility")
    if len(frontmatter["description"]) > 1024:
        raise PackageError("SKILL.md description 超过 1024 字符")
    if len(frontmatter["compatibility"]) > 500:
        raise PackageError("SKILL.md compatibility 超过 500 字符")
    if key_types := [key for key, value in metadata.items() if not isinstance(value, str)]:
        raise PackageError(f"SKILL.md metadata 的值必须为字符串：{', '.join(key_types)}")
    if not body.strip():
        raise PackageError("SKILL.md 正文为空")

    for extra in ("PRIVACY.md", "TERMS.md"):
        if not (root / extra).is_file():
            raise PackageError(f"缺少发布文档：{extra}")
    license_text = _read_text(root / "LICENSE")
    if config["license"] == "Apache-2.0" and "Apache License" not in license_text:
        raise PackageError("LICENSE 与 Apache-2.0 声明不一致")
    changelog = _read_text(root / "CHANGELOG.md")
    if f"## [{config['version']}]" not in changelog:
        raise PackageError(f"CHANGELOG.md 缺少 {config['version']} 条目")

    for relative in CORE_FILES:
        path = root / relative
        if not path.is_file():
            raise PackageError(f"缺少发布文件：{relative}")
        if path.stat().st_size == 0:
            raise PackageError(f"发布文件为空：{relative}")
        if path.suffix.lower() in TEXT_SUFFIXES:
            text = _read_text(path)
            if _contains_personal_path(text):
                raise PackageError(f"发布文件含本机个人路径：{relative}")
    if _contains_personal_path(original):
        raise PackageError("SKILL.md 含本机个人路径")

    for size in ICON_SIZES:
        filename = config["icons"].get(str(size))
        if not filename:
            raise PackageError(f"发布配置缺少 {size}px 图标")
        icon_path = root / "packaging" / "assets" / filename
        if not icon_path.is_file():
            raise PackageError(f"缺少图标：{filename}")
        width, height = _png_dimensions(icon_path.read_bytes())
        if width != size or height != size:
            raise PackageError(f"{filename} 尺寸应为 {size}×{size}，实际为 {width}×{height}")

    workbuddy_skill = build_workbuddy_skill(original, config)
    wb_frontmatter, _wb_body = parse_frontmatter(workbuddy_skill)
    for key in (
        "display_name",
        "display_name_en",
        "description_zh",
        "description_en",
        "version",
        "author",
    ):
        if not wb_frontmatter.get(key):
            raise PackageError(f"WorkBuddy frontmatter 缺少 {key}")
    if wb_frontmatter["name"] != config["name"] or wb_frontmatter["version"] != config["version"]:
        raise PackageError("WorkBuddy frontmatter 的 name/version 不一致")

    manifest = build_plugin_manifest(root, config)
    if manifest["name"] != config["name"] or manifest["version"] != config["version"]:
        raise PackageError("plugin.json 与发布配置不一致")
    interface = manifest["extensions"]["com.openai"]["interface"]
    for key in ("composerIcon", "logo"):
        relative = interface[key].removeprefix("./")
        if not (root / "packaging" / relative).is_file():
            raise PackageError(f"plugin.json 引用的图标不存在：{relative}")
    return config, manifest


def _core_payload(root: Path) -> dict[str, bytes]:
    payload: dict[str, bytes] = {}
    for relative in CORE_FILES:
        data = (root / relative).read_bytes()
        path = Path(relative)
        if relative == "LICENSE" or path.suffix.lower() in TEXT_SUFFIXES:
            # Canonical LF bytes keep archives identical across Git checkouts
            # with different core.autocrlf settings.
            data = _normalize_newlines(data.decode("utf-8")).encode("utf-8")
        payload[relative] = data
    return payload


def _archive_entries(
    root: Path, config: dict[str, Any], manifest: dict[str, Any]
) -> dict[str, dict[str, bytes]]:
    files = _core_payload(root)
    name = config["name"]
    archives: dict[str, dict[str, bytes]] = {}
    for channel in ("core", "claude", "workbuddy"):
        archives[channel] = {f"{name}/{relative}": data for relative, data in files.items()}
    original_skill = files["SKILL.md"].decode("utf-8")
    archives["workbuddy"][f"{name}/SKILL.md"] = build_workbuddy_skill(
        original_skill, config
    ).encode("utf-8")

    plugin_files: dict[str, bytes] = {}
    for relative, data in files.items():
        plugin_files[f"skills/{name}/{relative}"] = data
    for extra in ("README.md", "LICENSE", "PRIVACY.md", "TERMS.md"):
        plugin_files[extra] = files[extra]
    plugin_files["plugin.json"] = (
        json.dumps(manifest, ensure_ascii=False, indent=2) + "\n"
    ).encode("utf-8")
    for size in ICON_SIZES:
        filename = config["icons"][str(size)]
        plugin_files[f"assets/{filename}"] = (
            root / "packaging" / "assets" / filename
        ).read_bytes()
    archives["codex-plugin"] = plugin_files
    return archives


def _validate_entries(channel: str, entries: dict[str, bytes], name: str) -> None:
    names = list(entries)
    if len(names) != len(set(names)):
        raise PackageError(f"{channel} 包含重复归档路径")
    for filename in names:
        if filename.startswith("/") or "\\" in filename or ".." in Path(filename).parts:
            raise PackageError(f"{channel} 包含不安全归档路径：{filename}")
        parts = set(Path(filename).parts)
        if parts & set(FORBIDDEN_ARCHIVE_PARTS) or filename.endswith((".pyc", ".pyo")):
            raise PackageError(f"{channel} 包含不应分发的内容：{filename}")
    if channel in ("core", "claude", "workbuddy"):
        skill_md = f"{name}/SKILL.md"
        if skill_md not in entries:
            raise PackageError(f"{channel} 缺少技能根部 {skill_md}")
        fm, _body = parse_frontmatter(entries[skill_md].decode("utf-8"))
        if fm.get("name") != name:
            raise PackageError(f"{channel} 的 SKILL.md name 不一致")
        if channel == "workbuddy":
            for key in ("display_name", "display_name_en", "description_zh", "description_en", "version", "author"):
                if not fm.get(key):
                    raise PackageError(f"WorkBuddy 包缺少 {key}")
    elif channel == "codex-plugin":
        for required in ("plugin.json", f"skills/{name}/SKILL.md", "assets/icon-48.png"):
            if required not in entries:
                raise PackageError(f"{channel} 缺少 {required}")
        manifest = json.loads(entries["plugin.json"].decode("utf-8"))
        if manifest.get("name") != name:
            raise PackageError("plugin.json name 不一致")
        interface = manifest.get("extensions", {}).get("com.openai", {}).get("interface", {})
        for key in ("composerIcon", "logo"):
            relative = interface.get(key, "").removeprefix("./")
            if relative not in entries:
                raise PackageError(f"plugin.json 引用的资源不在包内：{relative}")
    else:
        raise PackageError(f"未知渠道：{channel}")


def _write_zip(path: Path, entries: dict[str, bytes]) -> None:
    """Write a reproducible ZIP (fixed timestamp and POSIX permissions)."""
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary: Path | None = None
    try:
        with tempfile.NamedTemporaryFile(
            prefix=".release-", suffix=".zip", dir=str(path.parent), delete=False
        ) as handle:
            temporary = Path(handle.name)
        with zipfile.ZipFile(temporary, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=9) as archive:
            for filename in sorted(entries):
                info = zipfile.ZipInfo(filename, date_time=(2024, 1, 1, 0, 0, 0))
                info.create_system = 3
                info.compress_type = zipfile.ZIP_DEFLATED
                executable = filename.endswith(".py") and "/scripts/" in f"/{filename}"
                info.external_attr = (0o100755 if executable else 0o100644) << 16
                info.flag_bits |= 0x800
                archive.writestr(info, entries[filename])
        os.replace(temporary, path)
        temporary = None
    finally:
        if temporary is not None:
            try:
                temporary.unlink()
            except OSError:
                pass


def _write_tree(directory: Path, entries: dict[str, bytes]) -> None:
    """Replace one generated channel directory with its exact payload."""
    if directory.is_symlink() or (directory.exists() and not directory.is_dir()):
        raise PackageError(f"输出路径不是普通目录：{directory}")
    if directory.exists():
        shutil.rmtree(directory)
    directory.mkdir(parents=True)
    base = directory.resolve()
    for filename in sorted(entries):
        target = (directory / filename).resolve()
        if base not in target.parents:
            raise PackageError(f"拒绝写出输出目录：{filename}")
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_bytes(entries[filename])


def build_packages(
    root: Path = ROOT, output_dir: str | Path | None = None
) -> dict[str, Any]:
    """Validate inputs, write all channel packages and a checksum manifest."""
    config, manifest = validate_release_sources(root)
    destination = Path(output_dir) if output_dir is not None else root / "dist"
    destination.mkdir(parents=True, exist_ok=True)
    name = config["name"]
    version = config["version"]
    filenames = {
        "claude": f"{name}-{version}-claude.zip",
        "workbuddy": f"{name}-{version}-workbuddy.zip",
        "codex-plugin": f"{name}-{version}-codex-plugin.zip",
    }
    directories = {
        "core": ("core", f"core/{name}"),
        "claude": ("claude", f"claude/{name}"),
        "workbuddy": ("workbuddy", f"workbuddy/{name}"),
        "codex-plugin": ("chatgpt-plugin", "chatgpt-plugin"),
    }
    archives = _archive_entries(root, config, manifest)
    result: dict[str, Any] = {
        "name": name,
        "version": version,
        "license": config["license"],
        "artifacts": {},
        "directories": {},
    }
    for channel, (folder, relative) in directories.items():
        entries = archives[channel]
        _validate_entries(channel, entries, name)
        _write_tree(destination / folder, entries)
        result["directories"][channel] = relative
    for channel, filename in filenames.items():
        entries = archives[channel]
        target = destination / filename
        _write_zip(target, entries)
        with zipfile.ZipFile(target) as archive:
            bad = archive.testzip()
            if bad is not None:
                raise PackageError(f"{filename} CRC 校验失败：{bad}")
            if sorted(archive.namelist()) != sorted(entries):
                raise PackageError(f"{filename} 写入后的文件清单不一致")
        payload = target.read_bytes()
        result["artifacts"][channel] = {
            "filename": filename,
            "sha256": hashlib.sha256(payload).hexdigest(),
            "size": len(payload),
            "entry_count": len(entries),
        }
    legacy_zip = destination / f"{name}-{version}-chatgpt-plugin.zip"
    if legacy_zip.exists():
        legacy_zip.unlink()
    manifest_path = destination / "release-manifest.json"
    manifest_path.write_text(
        json.dumps(result, ensure_ascii=False, indent=2, sort_keys=True) + "\n",
        encoding="utf-8",
        newline="\n",
    )
    result["manifest"] = str(manifest_path.resolve())
    return result


def main(argv: list[str] | None = None) -> int:
    configure_console()
    parser = argparse.ArgumentParser(
        description="校验发布元数据并生成 Claude / WorkBuddy / ChatGPT 插件候选包（不上传）。"
    )
    parser.add_argument("--check", action="store_true", help="只校验源文件和元数据，不写包")
    parser.add_argument("--output-dir", default=None, help="输出目录，默认技能目录下的 dist/")
    args = parser.parse_args(argv)
    try:
        if args.check:
            config, manifest = validate_release_sources()
            print("发布元数据校验通过：")
            print(f"  名称：{config['name']}；版本：{config['version']}；许可证：{config['license']}")
            print(f"  核心文件：{len(CORE_FILES)}；插件：{manifest['name']} {manifest['version']}")
            print("  未写入任何文件。")
            return 0
        result = build_packages(output_dir=args.output_dir)
    except (PackageError, OSError, KeyError) as exc:
        print(f"❌ 发布打包失败：{exc}", file=sys.stderr)
        return 1
    print(f"✅ 已生成 {result['name']} {result['version']} 候选包：")
    for channel, item in result["artifacts"].items():
        print(f"  - {channel}: {item['filename']}（{item['size']} bytes，sha256 {item['sha256'][:16]}…）")
    for channel, relative in result["directories"].items():
        print(f"  目录 {channel}: {relative}/")
    print(f"  清单：{result['manifest']}")
    print("提示：候选包尚未上传或提交任何平台审核。")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
