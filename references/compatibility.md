# 平台兼容性与安装说明

本文档说明 `meeting-minutes-cn` 的渠道包、安装方式、验证程度与已知边界。最后核对日期：**2026-12-28**。平台界面与提交规则会变化，以下官方链接和菜单名称以该日公开文档为准；最终操作请以平台最新页面为准。

> [GitHub Release v2.0.2](https://github.com/MatthewTian2018/meeting-minutes-cn/releases/tag/v2.0.2) 提供 Claude、WorkBuddy 和 ChatGPT/Codex 三个含 Python 脚本的渠道包。已在 macOS 验证脚本、字体检测和示例输出。各平台的实际导入、审核与上架需单独确认。

## 一、发行包结构

仓库是唯一事实来源，`scripts/package.py` 根据 `packaging/release.json` 生成并校验以下产物（默认位于 `dist/`，已被 `.gitignore` 忽略）：

| 目录或 ZIP | 用途 | 关键结构 |
| --- | --- | --- |
| `dist/core/meeting-minutes-cn/` | 通用 Agent Skills 目录，可用于 DSH 或手动安装 | 根目录直接含 `SKILL.md`、`scripts/`、`references/` 等；通用元数据带 `license`、`compatibility`、`metadata` |
| `dist/claude/meeting-minutes-cn/` | Claude 文件夹安装或人工检查 | 与 Claude ZIP 内容一致；ZIP 根为 `meeting-minutes-cn/`，不是散落的文件 |
| `meeting-minutes-cn-<版本>-claude.zip` | Claude 自定义技能上传候选包 | 根目录为 `meeting-minutes-cn/SKILL.md`；可通过脚本目录调用本地 Python |
| `dist/workbuddy/meeting-minutes-cn/` | WorkBuddy 上传包解压后的检查目录 | 在通用正文之上重写 frontmatter，含中英文展示字段、案例、版本和作者 |
| `meeting-minutes-cn-<版本>-workbuddy.zip` | WorkBuddy“上传技能”候选包 | 根为 `meeting-minutes-cn/`；仅此渠道写入 WorkBuddy 扩展元数据 |
| `dist/chatgpt-plugin/` | ChatGPT/Codex 插件目录，可用于本地插件源测试 | 根为 `plugin.json`、`skills/meeting-minutes-cn/`、`assets/` 及许可/隐私文档 |
| `meeting-minutes-cn-<版本>-codex-plugin.zip` | 通用 Plugin Directory 提交候选包 | `plugin.json` 使用 Agent Plugins schema 1.0.0，OpenAI 展示信息位于 `extensions.com.openai.interface` |
| `release-manifest.json` | 三个 ZIP 的校验清单 | 记录文件名、ZIP 字节数、归档文件数和 SHA-256；不包含平台上架状态 |

公共核心文件（31 个运行时文件）在各包中保持一致；`tests/`、`packaging/`、`scripts/package.py`、缓存、渲染检查目录和用户 `output/` 不进入发行包。ZIP 使用固定时间戳与文件权限，在同一 Python/zlib 环境中重复构建应得到相同的 SHA-256；不同运行库版本不承诺逐字节相同，跨环境以实际清单与测试为准；清单位于 `dist/release-manifest.json`。

## 二、本机构建与验证

要求：Python ≥ 3.10；运行发布打包脚本本身只需要标准库。生成 DOCX 另需 `python-docx==1.2.0` 与规范字体。

```bash
python3 -m pip install -r requirements.txt

# 只校验元数据、版本、许可证、核心文件、图标尺寸与 WorkBuddy/plugin.json 字段
python3 scripts/package.py --check

# 生成三端 ZIP、可检查目录和 manifest（不连接任何平台）
python3 scripts/package.py --output-dir dist

# 回归测试（包含发布包结构、确定性、元数据与安全检查）
python3 -m unittest discover -s tests -v
```

哈希值用于确认“同一个 zip 被重复构建或传输后未改变”，不是平台签名或安全认证。发布渠道应重新运行本脚本，不能直接上传 GitHub 自动生成的源码 ZIP。

## 三、各平台安装方式

### 1. DeepSeek Harness（当前已验证路径）

- 将 `dist/core/meeting-minutes-cn/` 解压或复制到工作区的 `.dsh/skills/meeting-minutes-cn/`（本工作区已采用该位置）；当前会话中旧版 v1.0.0 已被识别为可用技能。
- 升级时替换技能文件夹并在新会话中复测；不要删除或覆盖用户自己的会议材料和 `output/`。
- 卸载时移除该技能文件夹并刷新技能目录。脚本没有常驻进程、系统服务或后台遥测。
- 升级后请在新会话中确认已加载 v2.0.2，并检查示例纪要的三行标题和末尾的记录、审核、参会、主送、抄送五段。

### 2. WorkBuddy

- 桌面端安装入口：**技能板块 → 添加技能 → 上传技能**，选择 `meeting-minutes-cn-<版本>-workbuddy.zip`。若希望进入公开技能市场，还需要通过 WorkBuddy 开放平台提交并审核，本仓库没有代为提交。
- WorkBuddy 渠道包按公开规范生成了 `name`、`display_name`、`display_name_en`、`description`、`description_zh`、`description_en`、`version`、`author`，以及可选 `examples_zh` / `examples_en`。这些字段只存在于 WorkBuddy 变体，不污染通用 `SKILL.md`。
- **验证程度：仅文档与结构兼容。** 尚未在 WorkBuddy 桌面端实际导入，未提交开放平台，未在 Windows/WPS 实机运行。能否使用本地 Python、是否需要宿主预装字体和依赖、渲染器是否可用，以用户实际环境与 `doctor.py` 结果为准。
- 官方依据：[WorkBuddy 技能市场与上传](https://www.workbuddy.cn/docs/workbuddy/From-Beginner-to-Expert-Guide/Function-Description/Skills-Market)、[WorkBuddy 开放平台技能规范](https://open.workbuddy.cn/docs/skill)。

### 3. Claude

- Claude Code 可把 `dist/claude/meeting-minutes-cn/` 放到个人技能目录 `~/.claude/skills/meeting-minutes-cn/` 或项目级 `.claude/skills/meeting-minutes-cn/`（按宿主支持情况选择）。
- Claude 应用/桌面端需要开启相应的代码执行或技能能力，再在技能设置中上传 `meeting-minutes-cn-<版本>-claude.zip`，并在技能列表中启用。ZIP 的根必须是 `meeting-minutes-cn/` 文件夹，不能把 `SKILL.md` 直接放在压缩包根目录。
- **验证程度：仅遵循公开 Skill 目录/元数据约定。** 尚未在 Claude 实际导入，也没有验证 Claude 托管容器是否预装 `python-docx`。即使能够读取 Skill，缺依赖或五款字体时只能完成起草/结构化输出，不能宣称生成了合规正式件；所需依赖必须在运行容器中预装。
- 官方依据：[How to create custom skills](https://support.claude.com/en/articles/12512198-how-to-create-custom-skills)、[Use skills in Claude](https://support.claude.com/en/articles/12512180-use-skills-in-claude)、[Agent Skills specification](https://agentskills.io/specification)。

### 4. ChatGPT / Codex

- 本渠道提供的是包含单个 Skill 的 **skills-only 插件**：`plugin.json` 位于插件根，技能位于 `skills/meeting-minutes-cn/`，图标与许可/隐私文档随包。没有 MCP 服务、应用连接或钩子。
- 本地 Codex 可先按官方 Skills 指引安装/指向 `dist/core/meeting-minutes-cn`，或把 `dist/chatgpt-plugin/` 作为本地插件源进行验证；面向 ChatGPT/Codex 用户公开分发时，需要把 `meeting-minutes-cn-<版本>-codex-plugin.zip` 提交到通用 Plugin Directory 并经过审核，本仓库没有代为提交。
- **验证程度：仅结构与元数据符合公开插件文档。** 尚未在 Codex 本地插件源或 ChatGPT 中安装，未做公有插件审核。ChatGPT 网页端通常没有本机五款字体；纯网页环境应回退到 A 级交付（确认稿/JSON），不要承诺可直接生成符合版式的 DOCX。
- 官方依据：[OpenAI Skills](https://developers.openai.com/codex/skills)、[插件打包](https://developers.openai.com/plugins/build/plugins)、[插件提交](https://developers.openai.com/plugins/deploy/submission)。

## 四、支持矩阵（按真实验证状态）

| 能力 | macOS（本机） | Windows | Linux | Claude/WorkBuddy 托管端 |
| --- | --- | --- | --- | --- |
| 识别/触发技能 | DSH v1.0.0 已在会话中识别，v2.0.2 需刷新后复测 | 未实机验证 | 未实机验证 | 仅验证包结构 |
| 起草纪要、事实确认、JSON 输出 | 通过 | 文本流程不依赖操作系统 | 文本流程不依赖操作系统 | 只要模型可执行 SKILL 即可，不依赖本地字体 |
| 生成 DOCX 与独立校验 | 134 项测试通过，含 v1/v2 示例构建、三行标题、“关于”禁用、文末五项校验与复盘生成 | 自动化测试覆盖 pathlib、CRLF 检出后的打包一致性与 cp1252 控制台输出；未实机验证，运行结果以仓库 Actions 为准 | 自动化测试覆盖；未实机验证，运行结果以仓库 Actions 为准 | 取决于宿主 Python、`python-docx`、字体与本地执行能力 |
| 五款字体检测 | 已用 fontconfig 和直接扫描字体文件两条路径验证 | 已实现 Windows 字体目录扫描与单元测试用例；未实机验证 | 已实现 Linux/fontconfig 与目录扫描；未实机验证 | 需以目标环境 `doctor.py` 为准 |
| Word/WPS 渲染验收 | Quick Look 仅首页；真实 Word 多页/奇偶页码目视未完成 | 未实机验证 | 未实机验证 | 多数无渲染器或规范字体 |
| 平台上传/上架 | 不适用 | 未导入、未提交 | 未导入、未提交 | WorkBuddy/Claude/ChatGPT 均为候选包 |

`doctor.py` 在运行环境中给出动态结论，比上表更重要：**A 级**可起草与 JSON；**B 级**可运行部分脚本但缺字体/检测/渲染，要列出缺口；**C 级**才具备本机完整生成与渲染验收条件。自动校验通过也不等于人工查看过真实分页。

持续集成矩阵中的两个 macOS 组合（Python 3.10 与 3.12）使用 GitHub 官方 Intel 标签 `macos-26-intel`，以避开公共 arm64 runner 容量不足造成任务未启动即被取消；Apple Silicon（arm64）macOS 由本机测试补充。GitHub 的 runner 标签与容量会变化，以仓库工作流和 Actions 实际结果为准。

## 五、字体、依赖与渲染边界

- 五款规范字体是：方正小标宋简体、黑体、楷体_GB2312、仿宋_GB2312、宋体。**字体不随仓库或任何发行包分发**；用户须自行合法安装并确认授权。缺少任何一款时生成器会阻断，不会静默替换成系统字体。
- 检测顺序：fontconfig（若可用）→ 平台标准字体目录与用户传入的 `--font-dir` → 直接读取 OpenType/TrueType/TTC 的 family/full/PostScript name 字段。覆盖常见本地字体，但个别厂商别名、未安装字体、云字体或受保护字体可能无法识别；无法检测时不要当成“齐全”。
- 依赖仅列在 `requirements.txt`（验证版本为 `python-docx==1.2.0`）；没有字体文件、OCR、转写、联网上传或电子签章能力。宿主如果没有网络/包管理权限，需由其管理员预装依赖。
- 当前视觉验收范围仍是 v1.0.0 的完全虚构示例首页：标题、正文层级、表格边框、附件与落款可见；Quick Look 不显示真实分页页脚。此前尝试自动化 Word 导出未取得可检查的多页 PDF，因此表格跨页、附件/落款分页与奇偶页页脚的真实渲染仍是**未完成的实机验收项**。脚本校验覆盖了结构、字体属性、显式边框及 PAGE 域方向，但不能代替目标 Word/WPS 中的查看。
- 字体检测与 Office 自动导出曾在 macOS 上测试；其他系统以此仓库的自动化测试结果和用户实机为准，不把“代码写了跨平台分支”写成“Windows/WPS 已实测”。

## 六、升级、卸载与数据

- **升级**：备份用户自己的 `output/` 与 JSON，把新的完整技能文件夹替换旧版（或重新上传新版本 ZIP），在新会话中触发并运行 `doctor.py`。不要在原包上零散覆盖脚本。
- **卸载**：从宿主的技能/插件目录删除 `meeting-minutes-cn`；如曾安装到 Claude/WorkBuddy/ChatGPT，则分别在平台技能或插件列表中删除。ZIP 和本地 `dist/` 可按需删除。
- **隐私**：Skill 脚本只读本地文件、在本地写 DOCX/JSON，不发起网络请求、不上传会议材料、不包含遥测；实际模型上下文的处理与留存由所用宿主 Agent 平台决定，见 `PRIVACY.md`。
- **条款与许可**：代码和文档采用 Apache License 2.0（见 `LICENSE`）。无担保、不承诺纪要内容真实准确或符合特定单位的保密/档案要求；自动校验不等于人工审批或法律意见。字体许可需另行遵守。

## 七、各平台上线前的验证建议

1. 在真实 WorkBuddy、Claude、Codex 环境分别做导入、触发和产物测试，记录版本、操作系统、解释器、字体与结果；
2. 用目标 Word/WPS（至少 Windows + WPS 或 Word）完成多页、表格跨页、附件/落款、奇偶页页码的目视验收；
3. 取得实际的跨平台 CI 运行结果后再更新支持矩阵；
4. 各平台的审核与 GitHub Release 分开进行。打包脚本只生成本地文件。

官方资料访问日期：2026-12-28。平台规则变化时，先更新本文档与 `packaging/release.json`/打包脚本，再做发布。
