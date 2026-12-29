#!/usr/bin/env python3
"""Tests for release metadata and multi-channel package construction."""

from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = ROOT / "scripts"
sys.path.insert(0, str(SCRIPTS))

import package as pkg  # noqa: E402

NAME = "meeting-minutes-cn"
EXPECTED_VERSION = "2.0.2"
IGNORED = shutil.ignore_patterns(
    "__pycache__",
    "*.pyc",
    ".DS_Store",
    ".git",
    "dist",
    ".render-check",
    "output",
    ".pytest_cache",
    ".venv",
)


def copy_source(parent: Path) -> Path:
    """Copy the repository source under a correctly named temporary root."""
    target = parent / NAME
    shutil.copytree(ROOT, target, ignore=IGNORED)
    return target


def files_under(directory: Path) -> set[str]:
    return {
        path.relative_to(directory).as_posix()
        for path in directory.rglob("*")
        if path.is_file()
    }


def canonical_core_bytes(root: Path, relative: str) -> bytes:
    """Expected packaged bytes: LF for text, byte-identical for binaries."""
    data = (root / relative).read_bytes()
    if relative == "LICENSE" or Path(relative).suffix.lower() in pkg.TEXT_SUFFIXES:
        return data.replace(b"\r\n", b"\n").replace(b"\r", b"\n")
    return data


class ReleaseValidationTests(unittest.TestCase):
    def test_current_sources_validate_and_cli_check_succeeds(self) -> None:
        config, manifest = pkg.validate_release_sources(ROOT)
        self.assertEqual(config["version"], EXPECTED_VERSION)
        self.assertEqual(config["license"], "Apache-2.0")
        self.assertEqual(manifest["name"], NAME)
        self.assertEqual(manifest["version"], config["version"])
        self.assertIn("references/compatibility.md", pkg.CORE_FILES)
        self.assertEqual(len(pkg.CORE_FILES), 31)
        self.assertIn("scripts/build_review.py", pkg.CORE_FILES)
        self.assertIn("references/analysis-guide.md", pkg.CORE_FILES)
        self.assertIn(
            "https://agent-plugins.org/schemas/1.0.0/plugin.schema.json",
            manifest["$schema"],
        )
        self.assertEqual(
            manifest["extensions"]["com.openai"]["interface"]["capabilities"],
            ["Read", "Write"],
        )

    def test_skill_body_stays_within_token_budget(self) -> None:
        text = (ROOT / "SKILL.md").read_text(encoding="utf-8")
        body = text.split("\n---\n", 1)[1]
        self.assertLessEqual(len(body.encode("utf-8")), 7168)

    def test_cli_output_works_with_legacy_windows_encoding(self) -> None:
        env = os.environ.copy()
        env["PYTHONIOENCODING"] = "cp1252"
        env["PYTHONUTF8"] = "0"
        completed = subprocess.run(
            [sys.executable, str(SCRIPTS / "package.py"), "--check"],
            cwd=ROOT,
            env=env,
            capture_output=True,
            timeout=60,
        )
        stderr = completed.stderr.decode("utf-8", "replace")
        self.assertEqual(completed.returncode, 0, stderr)
        self.assertIn("发布元数据校验通过", completed.stdout.decode("utf-8"))

    def test_source_checkout_folder_name_is_not_hardcoded(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp) / "renamed-checkout"
            shutil.copytree(ROOT, root, ignore=IGNORED)
            config, manifest = pkg.validate_release_sources(root)
            self.assertEqual(config["name"], NAME)
            self.assertEqual(manifest["name"], NAME)
            result = pkg.build_packages(root=root, output_dir=Path(tmp) / "out")
            self.assertTrue(
                (Path(tmp) / "out" / "core" / NAME / "SKILL.md").is_file()
            )
            self.assertEqual(set(result["artifacts"]), {"claude", "workbuddy", "codex-plugin"})

    def test_crlf_checkout_produces_identical_lf_packages(self) -> None:
        lf_skill = (
            (ROOT / "SKILL.md").read_bytes().replace(b"\r\n", b"\n").replace(b"\r", b"\n")
        )
        crlf_skill = lf_skill.decode("utf-8").replace("\n", "\r\n")
        frontmatter, body = pkg.parse_frontmatter(crlf_skill)
        self.assertEqual(frontmatter["name"], NAME)
        self.assertNotIn("\r", body)

        with tempfile.TemporaryDirectory() as tmp:
            parent = Path(tmp)
            lf_root = copy_source(parent / "lf")
            crlf_root = copy_source(parent / "crlf")
            paths = [
                relative
                for relative in pkg.CORE_FILES
                if relative == "LICENSE"
                or Path(relative).suffix.lower() in pkg.TEXT_SUFFIXES
            ]
            paths.append("packaging/release.json")
            for relative in paths:
                lf_path = lf_root / relative
                crlf_path = crlf_root / relative
                lf_bytes = lf_path.read_bytes().replace(b"\r\n", b"\n").replace(b"\r", b"\n")
                lf_path.write_bytes(lf_bytes)
                crlf_path.write_bytes(lf_bytes.replace(b"\n", b"\r\n"))
                self.assertIn(b"\r\n", crlf_path.read_bytes())

            lf_result = pkg.build_packages(root=lf_root, output_dir=parent / "lf-out")
            crlf_result = pkg.build_packages(root=crlf_root, output_dir=parent / "crlf-out")
            self.assertEqual(lf_result["artifacts"], crlf_result["artifacts"])
            manifest = Path(crlf_result["manifest"]).read_bytes()
            self.assertNotIn(b"\r", manifest)
            for channel in ("claude", "workbuddy"):
                archive = parent / "crlf-out" / crlf_result["artifacts"][channel]["filename"]
                with zipfile.ZipFile(archive) as package:
                    skill = package.read(f"{NAME}/SKILL.md")
                self.assertNotIn(b"\r", skill)
                if channel == "workbuddy":
                    self.assertIn(b"display_name:", skill)
                    self.assertEqual(pkg.parse_frontmatter(skill.decode("utf-8"))[0]["name"], NAME)

    def _assert_error(self, mutate, fragment: str) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = copy_source(Path(tmp))
            mutate(root)
            with self.assertRaises(pkg.PackageError) as caught:
                pkg.validate_release_sources(root)
            self.assertIn(fragment, str(caught.exception))

    def test_skill_version_mismatch_is_rejected_before_output(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = copy_source(Path(tmp) / "src")
            skill = root / "SKILL.md"
            skill.write_text(
                skill.read_text(encoding="utf-8").replace(
                    f'  version: "{EXPECTED_VERSION}"', '  version: "1.0.0"', 1
                ),
                encoding="utf-8",
            )
            output = Path(tmp) / "out"
            with self.assertRaises(pkg.PackageError) as caught:
                pkg.build_packages(root=root, output_dir=output)
            self.assertIn("metadata.version", str(caught.exception))
            self.assertFalse(output.exists(), "校验失败时不应创建输出目录")

    def test_author_and_license_mismatches_are_rejected(self) -> None:
        def author(root: Path) -> None:
            path = root / "SKILL.md"
            path.write_text(
                path.read_text(encoding="utf-8").replace(
                    "  author: Matthew Tian", "  author: Someone Else", 1
                ),
                encoding="utf-8",
            )

        def license_name(root: Path) -> None:
            path = root / "SKILL.md"
            path.write_text(
                path.read_text(encoding="utf-8").replace(
                    "license: Apache-2.0", "license: MIT", 1
                ),
                encoding="utf-8",
            )

        self._assert_error(author, "metadata.author")
        self._assert_error(license_name, "license")

    def test_description_over_1024_characters_is_rejected(self) -> None:
        def mutate(root: Path) -> None:
            path = root / "SKILL.md"
            text = path.read_text(encoding="utf-8")
            text = re.sub(
                r"^description: .*$", "description: " + "工" * 1025, text, count=1, flags=re.M
            )
            path.write_text(text, encoding="utf-8")

        self._assert_error(mutate, "description 超过 1024")

    def test_compatibility_over_500_characters_is_rejected(self) -> None:
        def mutate(root: Path) -> None:
            path = root / "SKILL.md"
            text = path.read_text(encoding="utf-8")
            text = re.sub(
                r"^compatibility: .*$",
                "compatibility: " + "检" * 501,
                text,
                count=1,
                flags=re.M,
            )
            path.write_text(text, encoding="utf-8")

        self._assert_error(mutate, "compatibility 超过 500")

    def test_missing_changelog_version_is_rejected(self) -> None:
        def mutate(root: Path) -> None:
            path = root / "CHANGELOG.md"
            path.write_text(
                path.read_text(encoding="utf-8").replace(f"## [{EXPECTED_VERSION}]", "## [0.0.0]"),
                encoding="utf-8",
            )

        self._assert_error(mutate, EXPECTED_VERSION)

    def test_missing_core_reference_is_rejected(self) -> None:
        self._assert_error(
            lambda root: (root / "references" / "compatibility.md").unlink(),
            "缺少发布文件：references/compatibility.md",
        )

    def test_personal_absolute_path_in_shipped_text_is_rejected(self) -> None:
        def mutate(root: Path) -> None:
            path = root / "README.md"
            path.write_text(
                path.read_text(encoding="utf-8") + "\n本地路径：/Users/apple/secret\n",
                encoding="utf-8",
            )

        self._assert_error(mutate, "发布文件含本机个人路径：README.md")

    def test_icon_dimension_mismatch_is_rejected(self) -> None:
        def mutate(root: Path) -> None:
            assets = root / "packaging" / "assets"
            shutil.copyfile(assets / "icon-128.png", assets / "icon-48.png")

        self._assert_error(mutate, "尺寸应为 48×48")

    def test_invalid_release_config_license_is_rejected(self) -> None:
        def mutate(root: Path) -> None:
            path = root / "packaging" / "release.json"
            config = json.loads(path.read_text(encoding="utf-8"))
            config["license"] = ""
            path.write_text(json.dumps(config, ensure_ascii=False), encoding="utf-8")

        self._assert_error(mutate, "缺少字段：license")

    def test_incomplete_or_malformed_platform_metadata_is_rejected(self) -> None:
        def edit(key, value):
            def mutate(root: Path) -> None:
                path = root / "packaging" / "release.json"
                config = json.loads(path.read_text(encoding="utf-8"))
                target = config
                parts = key.split(".")
                for part in parts[:-1]:
                    target = target[part]
                if value is None:
                    del target[parts[-1]]
                else:
                    target[parts[-1]] = value
                path.write_text(json.dumps(config, ensure_ascii=False), encoding="utf-8")

            return mutate

        cases = (
            ("workbuddy.examples_en", None, "workbuddy 配置缺少字段：examples_en"),
            ("workbuddy.examples_zh", "not-a-list", "workbuddy.examples_zh 必须是非空字符串列表"),
            ("openai.defaultPrompt", [""], "openai.defaultPrompt 必须是非空字符串列表"),
            ("icons", "not-an-object", "发布配置 icons 必须是对象"),
        )
        for key, value, fragment in cases:
            with self.subTest(key=key):
                self._assert_error(edit(key, value), fragment)

    def test_unknown_skill_frontmatter_does_not_affect_core_manifest_check(self) -> None:
        # The parser accepts extra frontmatter keys, but the packager must keep
        # the generic Skill free of WorkBuddy presentation fields.
        fm, _body = pkg.parse_frontmatter((ROOT / "SKILL.md").read_text(encoding="utf-8"))
        for key in (
            "display_name",
            "display_name_en",
            "description_zh",
            "description_en",
            "examples_zh",
            "examples_en",
        ):
            self.assertNotIn(key, fm)
        self.assertEqual(fm["metadata"], {"version": EXPECTED_VERSION, "author": "Matthew Tian"})


class PackageBuildTests(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.out = Path(self._tmp.name) / "dist"
        self.config = json.loads(
            (ROOT / "packaging" / "release.json").read_text(encoding="utf-8")
        )
        self.result = pkg.build_packages(root=ROOT, output_dir=self.out)
        self.version = self.config["version"]
        self.core = set(pkg.CORE_FILES)

    def tearDown(self) -> None:
        self._tmp.cleanup()

    def test_directories_zips_and_manifest_are_present(self) -> None:
        for relative in (
            f"core/{NAME}/SKILL.md",
            f"claude/{NAME}/SKILL.md",
            f"workbuddy/{NAME}/SKILL.md",
            "chatgpt-plugin/plugin.json",
            "chatgpt-plugin/skills/meeting-minutes-cn/SKILL.md",
            "chatgpt-plugin/assets/icon-48.png",
            "chatgpt-plugin/assets/icon-512.png",
            "release-manifest.json",
        ):
            self.assertTrue((self.out / relative).is_file(), relative)
        expected_zips = {
            f"{NAME}-{self.version}-claude.zip",
            f"{NAME}-{self.version}-workbuddy.zip",
            f"{NAME}-{self.version}-codex-plugin.zip",
        }
        self.assertEqual(
            {path.name for path in self.out.glob("*.zip")}, expected_zips
        )
        self.assertEqual(
            self.result["directories"],
            {
                "core": f"core/{NAME}",
                "claude": f"claude/{NAME}",
                "workbuddy": f"workbuddy/{NAME}",
                "codex-plugin": "chatgpt-plugin",
            },
        )
        manifest = json.loads((self.out / "release-manifest.json").read_text(encoding="utf-8"))
        self.assertEqual(
            manifest, {key: value for key, value in self.result.items() if key != "manifest"}
        )
        self.assertEqual(
            set(manifest["artifacts"]), {"claude", "workbuddy", "codex-plugin"}
        )
        for channel, item in manifest["artifacts"].items():
            self.assertIn(channel, manifest["directories"])
            self.assertIsInstance(item["entry_count"], int)
            self.assertGreater(item["entry_count"], 0)
            self.assertRegex(item["sha256"], r"^[0-9a-f]{64}$")
            self.assertGreater(item["size"], 0)

    def test_directory_payloads_are_exact_core_files(self) -> None:
        core_dir = self.out / "core" / NAME
        claude_dir = self.out / "claude" / NAME
        workbuddy_dir = self.out / "workbuddy" / NAME
        self.assertEqual(files_under(core_dir), self.core)
        self.assertEqual(files_under(claude_dir), self.core)
        self.assertEqual(files_under(workbuddy_dir), self.core)
        for relative in self.core:
            expected = canonical_core_bytes(ROOT, relative)
            self.assertEqual((core_dir / relative).read_bytes(), expected, relative)
            self.assertEqual((claude_dir / relative).read_bytes(), expected, relative)
            if relative != "SKILL.md":
                self.assertEqual(
                    (workbuddy_dir / relative).read_bytes(), expected, relative
                )
            else:
                self.assertNotEqual(
                    (workbuddy_dir / relative).read_bytes(), expected
                )

        plugin_dir = self.out / "chatgpt-plugin"
        icon_files = set(self.config["icons"].values())
        expected_plugin = (
            {"plugin.json", "README.md", "LICENSE", "PRIVACY.md", "TERMS.md"}
            | {f"skills/{NAME}/{relative}" for relative in self.core}
            | {f"assets/{filename}" for filename in icon_files}
        )
        self.assertEqual(files_under(plugin_dir), expected_plugin)
        for relative in self.core:
            self.assertEqual(
                (plugin_dir / "skills" / NAME / relative).read_bytes(),
                canonical_core_bytes(ROOT, relative),
                relative,
            )

    def test_archives_are_safe_and_exclude_repository_only_material(self) -> None:
        forbidden = {"tests", "packaging", "output", ".render-check", "__pycache__", ".git"}
        forbidden_paths = {
            "scripts/package.py",
            "scripts/package_skill.py",
            "tests/test_meeting_minutes.py",
            "tests/test_packaging.py",
            "packaging/release.json",
            "dist",
        }
        for item in self.result["artifacts"].values():
            archive_path = self.out / item["filename"]
            with zipfile.ZipFile(archive_path) as archive:
                self.assertIsNone(archive.testzip())
                names = archive.namelist()
                self.assertEqual(len(names), len(set(names)), item["filename"])
                self.assertEqual(len(names), item["entry_count"])
                for name in names:
                    self.assertFalse(name.startswith("/"), name)
                    self.assertNotIn("..", Path(name).parts, name)
                    self.assertNotIn("\\", name, name)
                    self.assertFalse(set(Path(name).parts) & forbidden, name)
                    self.assertNotIn(name, forbidden_paths)
                    self.assertFalse(name.endswith((".pyc", ".pyo", ".DS_Store")), name)

    def test_zip_roots_and_channel_contents(self) -> None:
        expected_claude = {f"{NAME}/{relative}" for relative in self.core}
        icon_files = set(self.config["icons"].values())
        expected_plugin = (
            {"plugin.json", "README.md", "LICENSE", "PRIVACY.md", "TERMS.md"}
            | {f"skills/{NAME}/{relative}" for relative in self.core}
            | {f"assets/{filename}" for filename in icon_files}
        )
        with zipfile.ZipFile(self.out / f"{NAME}-{self.version}-claude.zip") as archive:
            self.assertEqual(set(archive.namelist()), expected_claude)
            self.assertTrue(all(name.startswith(f"{NAME}/") for name in archive.namelist()))
            for relative in self.core:
                self.assertEqual(
                    archive.read(f"{NAME}/{relative}"),
                    canonical_core_bytes(ROOT, relative),
                )
        with zipfile.ZipFile(self.out / f"{NAME}-{self.version}-workbuddy.zip") as archive:
            self.assertEqual(set(archive.namelist()), expected_claude)
            self.assertTrue(all(name.startswith(f"{NAME}/") for name in archive.namelist()))
            self.assertIn("display_name:", archive.read(f"{NAME}/SKILL.md").decode("utf-8"))
        with zipfile.ZipFile(self.out / f"{NAME}-{self.version}-codex-plugin.zip") as archive:
            self.assertEqual(set(archive.namelist()), expected_plugin)
            self.assertIn("plugin.json", archive.namelist())
            self.assertNotIn("SKILL.md", archive.namelist())
            manifest = json.loads(archive.read("plugin.json"))
            self.assertEqual(manifest["name"], NAME)
            self.assertEqual(manifest["version"], self.version)

    def test_workbuddy_metadata_is_isolated_to_its_variant(self) -> None:
        core_text = (self.out / "core" / NAME / "SKILL.md").read_text(encoding="utf-8")
        wb_text = (self.out / "workbuddy" / NAME / "SKILL.md").read_text(encoding="utf-8")
        core_fm, core_body = pkg.parse_frontmatter(core_text)
        wb_fm, wb_body = pkg.parse_frontmatter(wb_text)
        self.assertEqual(wb_body, core_body, "WorkBuddy 只能改写 frontmatter")
        self.assertNotIn("display_name", core_fm)
        self.assertEqual(core_fm["license"], "Apache-2.0")
        self.assertIn("compatibility", core_fm)
        self.assertEqual(wb_fm["name"], NAME)
        self.assertEqual(wb_fm["version"], self.version)
        self.assertEqual(wb_fm["author"], self.config["author"])
        self.assertEqual(wb_fm["description"], core_fm["description"])
        meta = self.config["workbuddy"]
        self.assertEqual(wb_fm["display_name"], meta["display_name"])
        self.assertEqual(wb_fm["description_zh"], meta["description_zh"])
        self.assertEqual(wb_fm["description_en"], meta["description_en"])
        self.assertEqual(wb_fm["examples_zh"], meta["examples_zh"])
        self.assertEqual(wb_fm["examples_en"], meta["examples_en"])
        for key in ("license", "compatibility", "metadata"):
            self.assertNotIn(key, wb_fm)

    def test_plugin_manifest_and_assets(self) -> None:
        plugin_dir = self.out / "chatgpt-plugin"
        manifest = json.loads((plugin_dir / "plugin.json").read_text(encoding="utf-8"))
        self.assertEqual(
            manifest["$schema"], "https://agent-plugins.org/schemas/1.0.0/plugin.schema.json"
        )
        self.assertEqual(manifest["name"], NAME)
        self.assertEqual(manifest["version"], self.version)
        self.assertEqual(manifest["license"], "Apache-2.0")
        self.assertEqual(manifest["author"]["name"], self.config["author"])
        self.assertEqual(manifest["homepage"], self.config["homepage"])
        self.assertEqual(manifest["repository"], self.config["repository"])
        interface = manifest["extensions"]["com.openai"]["interface"]
        self.assertEqual(interface["displayName"], self.config["openai"]["displayName"])
        self.assertEqual(interface["capabilities"], ["Read", "Write"])
        self.assertEqual(interface["category"], self.config["openai"]["category"])
        self.assertEqual(interface["websiteURL"], self.config["homepage"])
        self.assertTrue(interface["privacyPolicyURL"].endswith("/blob/main/PRIVACY.md"))
        self.assertTrue(interface["termsOfServiceURL"].endswith("/blob/main/TERMS.md"))
        for key in ("composerIcon", "logo"):
            relative = interface[key].removeprefix("./")
            self.assertTrue((plugin_dir / relative).is_file(), relative)
        for filename in self.config["icons"].values():
            data = (plugin_dir / "assets" / filename).read_bytes()
            self.assertEqual(data[:8], b"\x89PNG\r\n\x1a\n")

    def test_zip_entries_and_permissions_are_deterministic(self) -> None:
        archive_path = self.out / f"{NAME}-{self.version}-claude.zip"
        with zipfile.ZipFile(archive_path) as archive:
            for info in archive.infolist():
                self.assertEqual(info.date_time, (2024, 1, 1, 0, 0, 0))
                self.assertEqual(info.create_system, 3)
                mode = (info.external_attr >> 16) & 0o777
                is_script = "/scripts/" in f"/{info.filename}"
                self.assertEqual(mode, 0o755 if is_script else 0o644, info.filename)

    def test_repeated_build_is_reproducible_and_replaces_stale_files(self) -> None:
        first_manifest = (self.out / "release-manifest.json").read_bytes()
        first_zips = {
            name: (self.out / name).read_bytes()
            for name in (
                f"{NAME}-{self.version}-claude.zip",
                f"{NAME}-{self.version}-workbuddy.zip",
                f"{NAME}-{self.version}-codex-plugin.zip",
            )
        }
        core_dir = self.out / "core" / NAME
        first_tree = {
            relative: (core_dir / relative).read_bytes()
            for relative in files_under(core_dir)
        }
        (core_dir / "STALE.txt").write_text("stale", encoding="utf-8")
        (self.out / "chatgpt-plugin" / "STALE.txt").write_text("stale", encoding="utf-8")

        second = pkg.build_packages(root=ROOT, output_dir=self.out)
        self.assertEqual((self.out / "release-manifest.json").read_bytes(), first_manifest)
        self.assertEqual(second["artifacts"], self.result["artifacts"])
        for name, payload in first_zips.items():
            self.assertEqual((self.out / name).read_bytes(), payload, name)
        self.assertEqual(
            {
                relative: (core_dir / relative).read_bytes()
                for relative in files_under(core_dir)
            },
            first_tree,
        )
        self.assertFalse((core_dir / "STALE.txt").exists())
        self.assertFalse((self.out / "chatgpt-plugin" / "STALE.txt").exists())


if __name__ == "__main__":
    unittest.main(verbosity=2)
