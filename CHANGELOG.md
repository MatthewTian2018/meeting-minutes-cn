# Changelog

本项目采用语义化版本记录可复用规则与脚本的变化。

## [1.1.0] - 2026-12-28（候选版）

### 新增

- 新增 `doctor.py` A/B/C 运行环境分级与 `font_detection.py` 跨平台字体检测；fontconfig 不可用时仍可读取字体文件，并在构建、检查、体检间复用检测结论。
- 新增 `package.py`：校验发布元数据与许可/个人路径/图标，生成通用核心、Claude、WorkBuddy、ChatGPT/Codex 插件候选包、可复现 ZIP 和 SHA-256 清单。**仅构建本地候选包，不上传、不提交审核。**
- 新增 `references/compatibility.md`、平台候选包元数据与图标；README 增加环境分级、安装渠道和真实支持状态。
- 新增发布包回归测试，覆盖版本/元数据一致性、包结构、文件隔离、ZIP 可复现性和个人路径检查。

### 变更

- `SKILL.md` 迁移至 Agent Skills 规范推荐元数据：`license`、`compatibility`、`metadata`（版本与作者），顶层不再保留非标准 `version`；命令示例改为显式技能目录与工作目录，减少对 DSH 专有路径和 interpreter 的硬编码。
- `check_fonts.py` 复用跨平台检测，支持 `--font-dir`；缺少 fontconfig 且目录扫描未找到时，不再和“已安装”混为一谈。
- `build_docx.py` 字体预检支持所有平台，并增加 `--font-dir`；`--skip-font-check` 仅作人工确认后的排障手段。
- `package.py` 统一将核心文本输入与产物规范为 LF，正确解析 Windows CRLF 检出；新增跨换行构建一致性回归测试。
- 新增共享 `scripts/console.py`，让构建、校验、字体检查、体检与发布打包入口在 Windows 传统 cp1252 控制台下也能安全输出中文；新增对应 CLI 回归测试。
- CI 的六个组合保持 Ubuntu、Windows、macOS 与 Python 3.10/3.12 不变；macOS 3.12 保留 `macos-latest`（Apple Silicon），macOS 3.10 明确调度到 `macos-26-intel`，避免公共 arm64 runner 容量不足导致未启动即取消。

### 已知限制

- WorkBuddy、Claude、ChatGPT/Codex 仅完成候选包结构/元数据校验，尚未实机导入、提交审核或上架；Windows/Linux 尚未完成实机导入与真实渲染验收。
- 真实 Word/WPS 多页、表格跨页、附件/落款与奇偶页页码目视检查仍未完成；自动校验通过不替代渲染验收。
- 表格暂不支持合并单元格。

## [1.0.0] - 2026-12-27

### 新增

- 首次发布 `meeting-minutes-cn` 中文公文版式会议纪要 Skill。
- 建立从会议素材整理、事实确认、结构化 JSON 到确定性 DOCX 生成的完整流程。
- 支持五级自动编号、正文括号注释字体、表格、附件、落款和奇偶页页码。
- 提供字体检测、独立 DOCX 校验、27 项回归测试及完全虚构的示例。
- 补充版式规范、内容指南、数据规范和实现维护说明。

### 已知限制

- 自动校验不替代真实 Word 渲染；当前尚未完成真实 Word 多页及奇偶页页码的目视复核。
- 表格暂不支持合并单元格。
