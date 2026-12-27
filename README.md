# meeting-minutes-cn

把会议录音转写、速记、议程或零散笔记整理成**中文公文版式会议纪要**，并生成经过独立校验的 `.docx`。内容编制与 Word 版式分离：先提取事实、起草并取得用户确认；再由确定性脚本从结构化 JSON 生成，随后做独立版式和内容校验，最后按可用环境进行渲染检查。

- 仓库：<https://github.com/MatthewTian2018/meeting-minutes-cn>
- 许可证：Apache License 2.0（见 [LICENSE](LICENSE)）
- 当前版本：1.1.0 候选版（各平台真实导入与上架状态见[兼容性说明](references/compatibility.md)）
- 适用范围：中文正式会议纪要；**不包含**逐字转写、红头文件/OA 流转、电子印章或扫描签名

## 核心特点

- **事实约束**：区分已确认事实、解释性措辞与素材缺口；不把“讨论过/建议”升级为“会议决定”。
- **先确认再生成**：默认先提交完整拟稿和待确认清单；没有明确确认时构建器拒绝写正式文件。
- **确定性版式**：五级自动编号、正文括号注释、表格、附件、落款、奇偶页页码；不依赖手工空格或隐藏字符排版。
- **独立校验**：逐元素核对 JSON 与 DOCX，并检查页面、段落、字体、表格、页脚和附件结构。
- **跨平台运行检查**：`doctor.py` 输出 A/B/C 能力分级；字体检测支持 fontconfig 与直接读取字体文件，不再只依赖 `fc-list`。
- **多端发布包**：同一份核心源码由脚本生成 Claude、WorkBuddy、ChatGPT/Codex 插件候选包，不混写各平台的 frontmatter。

## 环境能力分级

| 等级 | 条件 | 能做什么 | 交付时应说明 |
| --- | --- | --- | --- |
| **A** | 只有模型文本能力，缺 Python 或 `python-docx` | 可起草、确认和输出结构化 JSON；不能执行脚本时不要伪造 DOCX/校验结果 | 未生成 Word，给出缺口 |
| **B** | 能运行 Python，但缺规范字体、无法确认字体或没有 Office 渲染器 | 可继续起草；字体齐全时可构建并自动校验，但缺少最终渲染验收 | 哪些已校验、哪些没有完成，不能声称“合规正式件已验收” |
| **C** | Python + `python-docx` + 五款规范字体 + 检测到可用 Office 渲染器 | 可生成、校验并做渲染目视检查 | 说明实际检查的页面/文件范围 |

```bash
python3 scripts/doctor.py
```

A/B 两级的退出码为 2，这是“能力尚未满足正式生成条件”，不是程序崩溃。`doctor.py` 只做本地只读检查，不写文件、不联网、不上传。

## 目录

```text
meeting-minutes-cn/
├── SKILL.md                          # Agent 触发说明与完整工作流
├── README.md
├── CHANGELOG.md
├── LICENSE / PRIVACY.md / TERMS.md
├── requirements.txt
├── .github/workflows/tests.yml       # 三系统 × Python 3.10/3.12 测试矩阵
├── examples/
│   ├── fictional-meeting.json        # 完全虚构的演示素材
│   ├── fictional-meeting.docx        # 可重建的演示产物
│   └── fictional-meeting-preview.png # v1.0.0 首页 Quick Look 预览
├── references/
│   ├── format-spec.md                # 版式契约
│   ├── content-guide.md              # 内容编辑与确认方法
│   ├── data-schema.md                # JSON 结构与退出码
│   ├── implementation-notes.md       # 维护说明
│   └── compatibility.md              # 各平台安装、支持程度与已知边界
├── scripts/
│   ├── build_docx.py                 # 从 JSON 生成 DOCX
│   ├── validate_docx.py              # 独立版式与内容校验
│   ├── check_fonts.py                # 五款字体检查
│   ├── font_detection.py             # 跨平台字体发现
│   ├── doctor.py                     # A/B/C 环境体检
│   └── package.py                    # 元数据校验与三端候选包构建
├── packaging/
│   ├── release.json                  # 版本、作者、许可、平台元数据
│   └── assets/icon-*.png             # 候选包图标
├── tests/
│   ├── test_meeting_minutes.py
│   └── test_packaging.py
└── dist/                             # 本地生成，默认不提交版本库
```

## 快速开始

要求：Python ≥ 3.10（推荐 3.12）；生成 DOCX 需 `python-docx==1.2.0`（见 `requirements.txt`）。发布打包脚本本身只用 Python 标准库。

```bash
# 0. 查看当前环境是 A/B/C 哪一级
python3 scripts/doctor.py

# 1. 安装生成依赖（如宿主已有可用环境可跳过）
python3 -m pip install -r requirements.txt

# 2. 检查五款规范字体：0 全部找到，1 有缺失，2 无法自动确认
python3 scripts/check_fonts.py

# 3. 用户确认后生成（无 --confirm 不写文件；输出目录须事先存在）
mkdir -p output
python3 scripts/build_docx.py \
  --input examples/fictional-meeting.json \
  --output output/fictional-meeting.docx --confirm

# 4. 独立校验版式与内容一致性
python3 scripts/validate_docx.py \
  --docx output/fictional-meeting.docx \
  --input examples/fictional-meeting.json

# 5. 回归测试
python3 -m unittest discover -s tests -v
```

若某个字体在自定义目录，可给 `check_fonts.py`、`build_docx.py` 同时传 `--font-dir /your/fonts`（可重复）。如果默认 `python3` 不能 `import docx`，请改用宿主已有的 Python/虚拟环境；技能目录和你自己的材料目录可能是两个位置，详细命令示例见 [SKILL.md](SKILL.md)。

## 安装到不同平台

| 平台 | 使用哪个产物 | 安装摘要 | 当前验证程度 |
| --- | --- | --- | --- |
| **DeepSeek Harness** | `dist/core/meeting-minutes-cn/` | 复制到工作区 `.dsh/skills/meeting-minutes-cn/`，刷新技能目录 | v1.0.0 已在当前会话识别；v1.1.0 脚本与元数据本机测试，需刷新后复测 |
| **Claude** | `meeting-minutes-cn-<版本>-claude.zip` 或 `dist/claude/` | Claude Code 可放 `~/.claude/skills/` 或项目 `.claude/skills/`；Claude 应用在技能/插件设置中上传 ZIP 后在技能列表启用（需相应代码执行能力） | **仅结构兼容，未实机导入** |
| **WorkBuddy** | `meeting-minutes-cn-<版本>-workbuddy.zip` | **技能 → 添加技能 → 上传技能**；进入市场还需在开放平台提交审核 | **仅结构兼容，未导入/未上架** |
| **ChatGPT / Codex** | `meeting-minutes-cn-<版本>-codex-plugin.zip` 或 `dist/chatgpt-plugin/` | 本地可按官方 Skills/插件市场文档测试；公开分发需向通用 Plugin Directory 提交审核 | **仅结构与元数据兼容，未实机安装/未上架** |

> 以上是渠道包而非“一个 ZIP 通吃所有平台”。WorkBuddy 需要的 display_name、description_zh/en 等字段只由发布脚本写入 WorkBuddy 变体；通用核心只在 frontmatter 中保留 `name`、`description`、`license`、`compatibility`、`metadata`。完整说明、包结构、升级/卸载和支持矩阵见 [references/compatibility.md](references/compatibility.md)。

### 构建并校验候选包

```bash
python3 scripts/package.py --check              # 只校验，不写包
python3 scripts/package.py --output-dir dist    # 生成三端 ZIP、可检查目录、manifest
```

脚本会检查版本/许可证/作者一致性、核心文件是否齐全、图标尺寸、是否混入 `output/`、缓存或个人路径、ZIP 内目录层级与 CRC；ZIP 使用固定时间戳和权限，同一 Python/zlib 环境中重复构建可复现，不同运行库版本不承诺逐字节相同。产物包括：

- `dist/claude/meeting-minutes-cn/` 与 `meeting-minutes-cn-1.1.0-claude.zip`
- `dist/workbuddy/meeting-minutes-cn/` 与 `meeting-minutes-cn-1.1.0-workbuddy.zip`
- `dist/chatgpt-plugin/` 与 `meeting-minutes-cn-1.1.0-codex-plugin.zip`
- `dist/release-manifest.json`（三个 ZIP 的大小、文件数、SHA-256）

脚本**不连接、不上传、不提交任何平台**。

## 端到端用法

对 Agent 说：**“把这些会议材料整理成正式会议纪要，并按行文格式要求生成 Word。”**

Agent 会按 [SKILL.md](SKILL.md)：

1. 用 `doctor.py` 判断环境能力；
2. 读取转写/笔记，区分已确认事实、解释与猜测，建立事实台账；
3. 在对话中提交完整拟稿、待确认清单与删改说明；
4. 等用户明确确认后写入结构化 JSON；
5. 检查字体、构建 DOCX、运行独立校验；
6. 有渲染器时做目视检查，最后如实交付 DOCX、JSON、校验结果与未完成事项。

用户修改内容时，让 Agent 改 JSON 并生成新版本，不要只手工改 Word 后继续声称与 JSON 一致。

## 版式规则摘要

- A4，上下 37 mm、左右 28 mm、页脚距底 25 mm；普通段落固定行距 28.5 磅，表格单倍行距。
- 标题：二号（22 pt）方正小标宋简体，居中。
- 一级 `一、`：三号（16 pt）黑体；二级 `（一）`：三号楷体_GB2312；三级 `1.`：三号仿宋_GB2312 加粗；四级 `（1）`、五级 `①`：三号仿宋_GB2312 不加粗。编号自动生成。
- 正文：三号仿宋_GB2312，首行缩进 2 字符；正文中的全/半角括号注释自动改为楷体_GB2312 10.5 pt。
- 表题：黑体 14 pt 居中；表头：仿宋_GB2312 12 pt 加粗居中、跨页重复；表格文字：仿宋_GB2312 12 pt，可按列设置左/中/右对齐，单元格支持多段。
- 附件：`附件：1.xxx` 自动编号，第一条缩进 2 字符，其余缩进 5 字符；在正文后、落款前。
- 落款：可选单位 + 必填成文日期（`YYYY年M月D日`），居中，位于最后。
- 页码：宋体 14 pt；奇数页右对齐右空一字，偶数页左对齐左空一字；Word `PAGE` 域，显示 `— 1 —`。

完整规范（包括原始格式要求的对应关系和工程约定）见 [references/format-spec.md](references/format-spec.md)。

## 字体要求

五款必需字体：**方正小标宋简体、黑体、楷体_GB2312、仿宋_GB2312、宋体**。字体文件**不随技能分发**，请自行确认合法安装与授权。

- `check_fonts.py` 优先用 fontconfig；不可用时直接读取系统字体目录及额外 `--font-dir` 中 OpenType/TrueType/TTC 的 name 表。
- 检测不可用或未找到时不会假装齐全；生成器仍把规范字体名写入 DOCX，但目标电脑必须实际安装这些字体，渲染时若出现替代字体或方框，应修复字体/渲染环境而非静默改字体交付。
- 缺字体时构建器阻断；`--skip-font-check` 仅用于已人工确认字体存在或非最终排障。
- 已在 macOS 验证两条检测路径；Windows/Linux 分支已实现并纳入测试配置，但未完成真实平台验收。

## 校验范围与限制

`validate_docx.py` 自动检查：

- ZIP/DOCX 可读、单节 A4 页面与全部页边距/页脚距离；
- 奇偶页脚、PAGE 域结构、宋体四号、方向与外侧空一字；
- 每个实际文本 run 的字体、字号、加粗，以及固定行距、首行缩进、段距对齐；
- 自动编号与层级连续性、正文括号注释拆分；
- 表格数量、表题/表头/数据、表头重复与居中加粗、显式六边边框、固定布局、网格/单元格列宽、多段和列对齐；
- 附件编号与缩进、落款格式与位置；
- 传入 `--input` 时与确认用 JSON 逐元素比对。

它不能证明实际分页页数、目标电脑已装字体、Word 更新 PAGE 域后的页码、孤行寡行或视觉溢出。**最终仍须用 Word/WPS 渲染预览验收**，并在交付时如实说明实际检查范围。

## 当前验证记录

- 单元测试：**57 项全部通过**（34 项核心测试 + 23 项发布包/元数据/安全/可复现性测试）；在 macOS 与 Python 3.12.14 运行，其中包含用 CRLF 模拟 Windows 检出、验证跨换行打包结果一致，以及强制 cp1252 控制台编码运行打包 CLI 的回归测试。
- 环境：macOS，Python 3.12.14 + `python-docx==1.2.0`；`doctor.py` 为 C 级；fontconfig 与无 fontconfig 直接扫描两条路径均验证；缺依赖解释器被正确判为 A 级。
- 字体：本机已安装五款规范字体；示例构建与结构/版式校验通过。
- 发布包：`package.py --check` 通过（21 个核心文件）；三端候选 ZIP、可检查目录与 `release-manifest.json` 已本地生成，ZIP CRC、元数据隔离、不可变哈希与重复构建均经测试。**仍只是候选包，未上传平台。**
- CI：工作流覆盖 Ubuntu/macOS/Windows 与 Python 3.10/3.12 共六个组合，每次推送自动执行测试、元数据校验、候选包构建和产物上传，运行结果见仓库 Actions 页面。macOS Python 3.12 使用 Apple Silicon 的 `macos-latest`，Python 3.10 明确使用 Intel 的 `macos-26-intel`，避免公共 arm64 runner 容量不足导致任务未启动即被取消。v1.1.0 推送验证中暴露的 Windows CRLF 检出与 cp1252 控制台输出兼容问题，已通过规范化输入/产物换行和命令行输出 UTF-8 守卫修复，并加入回归测试；自动化结果不等同于真实 Windows 字体或 Word/WPS 渲染验收。
- 渲染：v1.0.0 的完全虚构示例仅做了 macOS Quick Look **首页**目视检查（见 `examples/fictional-meeting-preview.png`），它不显示真实分页页脚；此前的 Word 自动导出尝试超时，**真实 Word/WPS 多页、表格跨页、附件/落款与奇偶页页码验收仍未完成**。
- 平台：DSH 已识别旧版技能；WorkBuddy、Claude、ChatGPT/Codex 仅生成并校验了候选包，**尚未实机导入、未提交审核、未上架**。
- 示例声明：“星海科技有限公司”等均为完全虚构，只作结构和流程演示。

## 常见问题

**为什么生成器拒绝“一、工作安排”？** 标题编号由构建器自动加，手写会双编号，改成“工作安排”。

**为什么日期报错？** 只接受 `YYYY年M月D日`，如 `2026年12月25日`；不接收 `2026-12-25`。

**能合并单元格吗？** 当前不支持；请改为更简单表结构或附件。单元格内可用 `\n` 换行成多段，最多 8 列、200 行。

**我改了 Word，能直接交付吗？** 旧 JSON 不再对应新 DOCX；应同步改 JSON 后重建，或明确只对 DOCX 做版式校验且不再声称内容一致。

**需要自定义行距怎么办？** 用户明确要求时生成传 `--line-spacing 26`（20—36），校验传相同值。其他版式不开放命令行修改，需同步更新规范、构建器和校验器。

**为什么没有直接生成正式 Word？** 见 `doctor.py` 与 [references/compatibility.md](references/compatibility.md)：缺依赖、五款字体或渲染器时，技能宁可按能力降级或说明缺口，也不伪造合规产物。

## 许可证、隐私与条款

- [LICENSE](LICENSE)：Apache License 2.0，允许使用、修改和再分发，须保留声明与许可文本；不提供担保，也不授予字体授权。
- [PRIVACY.md](PRIVACY.md)：脚本本地运行，不采集或上传会议内容；实际模型处理由宿主平台按自身规则进行。
- [TERMS.md](TERMS.md)：不保证生成内容适合特定单位、行业或档案要求；不提供法律意见，不生成真实签章，使用前务必人工核验。
