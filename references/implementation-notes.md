# 实现与维护说明

面向维护本 skill 的开发者；普通使用时只需 `SKILL.md` 和 `data-schema.md`。本 skill 参考了本地旧版 `meeting_minutes_writing_inspur` 的工作流思路，但重新实现了数据契约、排版构建和独立校验，避免把文案生成与版式输出混在一个不可复现的脚本里。

## 1. 设计决策

1. **内容生成与排版生成分离。** 助手负责理解素材、和用户确认；Python 脚本只接收用户确认过的结构化 JSON，做确定性排版。这样可以逐字核对、重复生成，并能单独定位是内容事实问题还是版式代码问题。
2. **不把排版参数暴露为 JSON 样式字段。** 字体、字号、加粗、缩进、编号、页脚是规范而不是每份文档自由发挥的属性；唯一开放的版式参数是用户明确提出的固定行距（命令行）。减少样式漂移和注入风险。
3. **构建前确认闸门。** `build_docx.py` 对缺 `--confirm` 返回退出码 3，且先校验 JSON 再检查确认。它是防误操作和提醒流程的闸门，不是安全边界——助手仍必须遵守 SKILL.md 的确认流程，不能把它当作授权系统。
4. **独立校验器不复用构建逻辑。** `validate_docx.py` 用 OOXML / `python-docx` 读回产物，按角色重新检查页面、字体、字号、加粗、缩进、行距、编号、表格、附件、落款、页脚和（给定输入 JSON 时）逐元素内容一致；不能调用 `build_docx` 的“预期值”来掩盖构建器错误。
5. **自动校验不替代渲染。** 页面分页、字体实际替换、域更新后数字、表格是否视觉溢出只能通过 Word/Office 渲染或人工查看确认。脚本把结构可证明的事实和不可证明的部分分开报告。
6. **不覆盖已有输出是默认行为。** 修改稿件应另存版本。`--force` 需要用户明确授权，只在确认旧版可替换时使用。

## 2. 文件职责

- `scripts/build_docx.py`
  - 常量：五款字体、页面尺寸/边距、固定行距与字号、角色到 Word 样式名映射等；
  - `normalize_document` / `load_input`：JSON 无重复键解析、字段白名单、块限制、编号防重复、附件/落款位置、占位符拒绝、NFC/空白规范化；
  - `create_document` 创建 A4 节、样式和页脚，按块写内容。`_apply_paragraph_format` 设置对齐、缩进、行距和段距。`split_comment_segments` 拆分正文括号注释。`_add_table` 设置列宽、边框和跨页表头。`_add_attachments` 和 `_add_signature` 处理附件和落款，最后由 `_add_closing` 写入文末五项。
  - `check_required_fonts`：调用共享的跨平台字体发现，可用时用 fontconfig 隔离缓存，否则扫描标准字体目录与 `--font-dir` 中的字体文件；检测不可用或缺失时阻断正式构建；
  - `build_docx`：输入校验、字体/行距/输出保护、临时文件生成后 `os.replace` 原子落位；
  - `main`：只把 `InputError` 映射为退出码 2、`BuildError` 映射为 4；提醒未确认返回 3。
- `scripts/validate_docx.py`
  - 校验 DOCX 包结构（zip、XML 可读、必需部件）；
  - 校验节与页脚（A4、边距、页脚距离、奇偶页脚、PAGE 域、左右位置/一字空格）；
  - 校验样式定义与每个段落的实际 run 属性，确保 Word 实际用到的字体字号缩进行距不是只写在未引用的样式里；
  - 校验自动编号连续性、层级、五级标题规则、正文括号注释 run 分割；
  - 校验表格数量、表题、表头重复/居中/加粗、显式六边边框及线宽、唯一固定布局、表格居中、网格列宽之和等于版心宽度、每格宽度与网格一致、正文对齐、单元格多段；
  - 校验附件格式与缩进、落款居中/顺序/日期格式；
  - 给定 `--input` 时从 JSON 重新规范化预期并逐元素比对正文/表格/附件/落款/标题，比只检查“看起来像”更严格；
  - 输出 `OK`/错误列表与统计摘要，退出码约定见 README。
- `scripts/font_detection.py`：读取 OpenType/TrueType/TTC 的 name 表，优先 fontconfig，补充标准目录与 `--font-dir` 扫描；返回五款字体的发现状态、方法/路径和检测可用性，不做静默替换。
- `scripts/check_fonts.py`：独立检查五款字体，供工作流在生成前调用；退出码 0 全在，1 缺字，2 无法检测，`--skip` 人工跳过。
- `scripts/doctor.py`：只读检查 Python、`python-docx`、五款字体与渲染器线索，输出 A/B/C 分级；A/B 返回 2；不写文件、不联网、不上传。
- `scripts/console.py`：所有命令行入口共用；在可重配置的 stdout/stderr 上主动切换为 UTF-8，避免 Windows 传统 cp1252 控制台因中文提示触发 `UnicodeEncodeError`，同时保留不可重配置流。
- `scripts/package.py`：发布校验与候选包构建。校验 SKILL 元数据、版本/作者/许可、图标尺寸、文本个人路径和核心文件清单；生成 `dist/core/`、`dist/claude/`、`dist/workbuddy/`、`dist/chatgpt-plugin/`、三个确定性 ZIP 与 `release-manifest.json`。只负责本地构建，不执行上传、提交审核或 Release。
- `packaging/release.json` 与 `packaging/assets/`：发布元数据与 48/128/256/512 px 图标的唯一配置来源；WorkBuddy 扩展字段仅由打包器注入其变体，不回写通用 `SKILL.md`。
- `references/compatibility.md`：各平台产物、安装方式、官方依据、真实验证矩阵、字体/渲染边界和发布前待办；平台状态变化时先更新此文件与测试。
- `tests/test_meeting_minutes.py`：stdlib `unittest`，不依赖 pytest。失败信息定位到输入路径或 DOCX 角色；覆盖内容、构建、校验与字体检测分支。
- `tests/test_packaging.py`：使用临时目录验证版本/作者/许可/名称/长度/图标/个人路径等失败路径、各渠道包内容、核心文件完整性、WorkBuddy 字段隔离、插件引用、ZIP 安全与重复构建哈希一致。
- `examples/fictional-meeting.json`：**完全虚构**的示例素材（星海科技有限公司、林岚等均为虚构），只用于演示层级、正文括号、表格、附件和落款，不得当作真实会议事实模板粘贴。对应 DOCX 是示例产物。

## 3. 不变量与实现细节

- 字体常量为五款规范名称；`REQUIRED_FONTS` 的每个名称必须与规范一致，不能简写。中文 run 用 `w:eastAsia` 指定字体，同时设置 ascii/hAnsi 以覆盖西文和数字。
- `DEFAULT_LINE_SPACING_PT = 28.5`；twips 换算 `round(pt * 20)`。正文及其他正文级角色用 `WD_LINE_SPACING.EXACTLY`；表格文字用单倍行距。校验器允许传入 `--line-spacing`，默认 28.5，范围 20—36。
- 首行缩进以字符数为准：`w:firstLineChars="200"` 另加等效磅值兜底；附件第一条 2 字符、其余 5 字符。校验器容忍 XML 属性四舍五入差异（按 1—2 twips 或字符属性优先）；不要让手工空格伪装缩进。
- 编号队列 `counters` 长度 5，遇上层标题重置更深层；跳级报错，`h5` 上限 20，其他 99。显示编号的匹配需允许半角空格/全角空白，测试应覆盖自动编号与内容对应。
- 括号注释：正文中中文或 ASCII 括号按栈/正则配对拆 run，整体用楷体_GB2312 10.5，不加粗；括号外的仿宋三号 16。孤立未闭合括号按普通仿宋处理；标题内括号不拆分。校验器必须按相同规则重组 run，否则无法核对输入文本。
- 表格列宽由 `_column_widths_twips(columns, rows)` 按内容显示宽度比例分配：每列取表头与所有数据行（按 `\n` 分行的各行）的最大显示宽度，权重 `min(36, max(7, 宽度))`，按权重占比分配版心 8731 twips，整数余数补给最后一列。表头 `w:tblHeader` 设置在行 trPr 上，每个数据行 `w:cantSplit`；`_set_table_borders` 在 `tblPr` 中按 schema 顺序写入六边 `tblBorders`（single、sz=4、space=0、auto），并保留 `Table Grid` 样式以提高查看器兼容性；表头水平居中并加粗；正文列按 `alignments`（缺省 left）。单元格内 `\n` 拆多段，每段清空缩进/固定行距（表格单倍）。空行/空段在输入时报错。
- 页脚打开 `odd_and_even_pages_header_footer = True`，奇数页 footer 右对齐、右空一字；偶数页 even_page_footer 左对齐、左空一字；PAGE 域包含 `begin`、`instrText`（` PAGE \* Arabic \* MERGEFORMAT `）、`separate`、缓存结果 `1`、`end`，前后 em dash 空格。校验器检查方向、缩进字符、宋体四号、域结构完整。
- 日期只接受 `YYYY年M月D日`（允许输入前导零，规范化时去零），校验真实日历日期与 1900—2999。附件和落款各至多一个，按此顺序置于 `body` 末尾，正文至少有一个普通段和一个 h1。
- `closing` 独立于 `body`。旧稿尾部已有的记录、审核、参会、主送、抄送段落由 `_normalize_closing` 归入对应字段。五项使用 `MM Closing` 样式和 28 磅固定行距，首段段前 56 磅。校验器独立检查文末顺序和格式，有源文件时再比对每项内容。
- 占位符集合在构建器常量中；扩展时同步测试和文档，避免把合法中文“待研究的事项”等误判（当前正则主要匹配括号标记和独立英文词，不匹配普通词语中的“待”）。
- 输出默认不覆盖；临时文件与目标同目录以确保 `os.replace` 原子；写失败清理临时文件。写权限/磁盘错误由调用层呈现。
- 示例 DOCX 是可重建产物，不靠手工 Word 编辑；修改构建器后应重新构建并复核 JSON 一致性和渲染。

## 4. 参考旧版 skill 的借鉴与规避

旧版做对的基础：先理解材料再写纪要、生成前确认、强调真实性、DOCX 交付以及不编造信息。本实现保留这些原则，并作出以下工程改进：

- **真实闸门与分隔阶段**：旧版的“确认”主要依赖自然语言提示；本版提供 `--confirm` 退出码闸门和可复查 JSON，防止直接跳到正式件。
- **固定可验证的输入契约**：本版用有上限、无未知字段、拒绝重复键和明显占位符的 JSON 规范，避免模型输出无法稳定渲染的任意字段/样式。
- **独立校验**：旧版没有独立读回校验；本版检查 OOXML 实际结构及逐元素内容一致性，同时明确其不证明分页/字体实际显示。
- **减少危险的 Word 自动化**：本版不通过 Word GUI/AppleScript 宏操纵用户文档，不修改系统字体设置；只用 python-docx 生成文件、用外置渲染检查。这样可重复、可测试，也不容易在用户机器上留下不可控副作用。
- **可移植依赖**：核心只需要 Python + python-docx；fontconfig 是可选加速/发现来源，缺它时直接读取字体文件，不再把 `fc-list` 当硬依赖。字体缺失或检测不可用会明确提示，不把本机缓存路径/个人路径写死到脚本。

## 5. 修改流程与回归测试

### 开发环境

- Python ≥ 3.10，推荐 3.12；`python-docx == 1.2.0`（已在 1.2.0 测试）；`fc-list` 来自 fontconfig，可用时优先使用，但缺省时仍能扫描标准字体目录与 `--font-dir`。
- 排版所需五款字体不随仓库分发，必须由运行环境自行合法安装。标准目录因操作系统而异；检测给出的是当前环境结论，不是字体授权。
- 在 skill 根目录运行：

```bash
python3 scripts/doctor.py
python3 scripts/check_fonts.py
python3 -m unittest discover -s tests -v
python3 scripts/build_docx.py --input examples/fictional-meeting.json \
  --output examples/fictional-meeting.docx --confirm --force --skip-font-check
python3 scripts/validate_docx.py --docx examples/fictional-meeting.docx \
  --input examples/fictional-meeting.json
python3 scripts/package.py --check
python3 scripts/package.py --output-dir dist
```

`--skip-font-check` 只用于人工已确认字体存在、或生成可重建的仓库内示例等非最终排障场景；不能在字体缺失/不可确认时用它伪造正式交付条件。正式交付前应运行 `check_fonts.py` 并目视检查；在本机装有五款字体的环境中，步骤示例应移除跳过参数并验证默认路径。

### 新增/修改规范时

1. 先改 `references/format-spec.md` 和本文，说明来源与影响。
2. 同步修改 `build_docx.py` 常量/写逻辑与 `validate_docx.py` 校验逻辑；校验器不要导构建器内部函数作为唯一判断。
3. 更新 `tests/test_meeting_minutes.py`：加正向用例、边界值、负向用例和篡改检测用例。
4. 重新生成示例，运行全套 unittest、校验器和渲染目视检查；在交付说明中写明覆盖变化和未覆盖限制。
5. 涉及版本、描述、平台元数据或发行范围时，同步更新 `packaging/release.json`、`SKILL.md`、`CHANGELOG.md`、`references/compatibility.md` 与 `tests/test_packaging.py`，运行 `package.py --check` 并检查生成包；**不要为通过校验而改真实支持状态或谎报平台实测。**

### 常见维护陷阱

- 只改样式定义但不改每个 run 的字体/字号：Word 可能显示旧值，校验器以实际 run 为准会报错。
- 让正文正文强制固定行距却漏改表格单元格：校验器会报表格行距不符；表格应保持单倍行距。
- 在标题文本中保留编号后又自动加编号：输入应被拒绝；不要靠校验器“看起来像编号就放过”。
- 将正文括号注释仅按第一个正则匹配处理嵌套/多段：使用栈或等价算法，并用测试覆盖。
- 用户改了 DOCX 却继续用旧 JSON 校验：内容一致性必失败；应同步更新 JSON 或明确只做版式检查，不能悄悄忽略正文差异。
- 误把“自动校验通过”宣传为“已在所有 Word 版本/打印机上完全一致”：保持说明边界。
- 在通用 `SKILL.md` frontmatter 中加入 WorkBuddy 专有字段：会污染其他平台的 Agent Skill 元数据；保持单源 SKILL 规范，渠道变体由打包器生成。
- 把 `dist/`、用户 `output/`、`.render-check/`、`__pycache__`、字体或个人绝对路径带进发布包：`package.py` 会阻断或排除这些内容；提交前仍应检查 `git status`。
- 将打包器脚本本身当作“已完成平台提交”：它没有网络上传、审核或 Release 逻辑，也没有真实平台导入的证明。

## 6. 发布与平台适配

- **单一事实来源**：仓库根目录即通用 Agent Skills 源，`SKILL.md` 本体保留规范字段；前端展示信息、图标文件映射、作者、许可与平台差异配置在 `packaging/release.json`。
- **Python 运行核心**是本 Skill 的真实能力，不伪装成纯网页技能：暂不提供 MCP 服务、HTTP 应用连接、联网字体检测或远程上传；无 Python 的托管环境应如实按 A 级交付，不能只凭压缩包结构宣称“可直接出合规 Word”。
- **渠道包**：
  - `dist/core/meeting-minutes-cn/`：通用 Agent Skills（含 SKILL 指导、脚本、参考、示例与许可）；DSH 已验证安装位置，其他平台按宿主规范。
  - `dist/claude/meeting-minutes-cn/` 与 `...-claude.zip`：ZIP 根保持同名文件夹，供 Claude 技能上传/目录安装；未实机导入。
  - `dist/workbuddy/meeting-minutes-cn/` 与 `...-workbuddy.zip`：仅该变体替换 frontmatter 的 WorkBuddy 展示字段；上传入口与开放平台审核以目标页面为准，未实机导入、未上架。
  - `dist/chatgpt-plugin/` 与 `...-codex-plugin.zip`：根为 `plugin.json`、`skills/meeting-minutes-cn/`、`assets/`、README/LICENSE/PRIVACY/TERMS；无服务连接。Plan 对齐 Agent Plugins schema 1.0.0 与 OpenAI `extensions.com.openai.interface`；未在 Codex 本地源或 ChatGPT 真机测试、未提交审核。
- **版本与哈希**：`release.json`、通用 SKILL 的 `metadata.version/author`、WorkBuddy 变体、插件 `plugin.json`、ZIP 名、`release-manifest.json` 必须一致。本轮仅准备 v2.0.0 候选版本和本地包，不自动推送 Git 或平台发布；测试的最终计数、平台支持状态与真实验收记录以仓库文档和运行结果为准。

## 7. 2.0.0：纪要 + 复盘一次成稿

- **v2 分派**：`build_docx.normalize_document` 遇到整数 `schema_version: 2` 时调用 `normalize_v2_document`，把 `next_steps` 用 `review.actions` 原位展开成一个 `h1` 和若干 `paragraph` 后交给原 v1 校验（`_normalize_v1`），返回 v1 形状、`schema_version` 为 1 的纪要。展开会让后续块的下标后移，所以 `_relabel` 把 v1 报错里的下标映射回模型写的块。`create_document` 会对输入再归一化一次，所以归一化结果必须幂等；`validate_docx` 通过 `load_input` 自动支持 v2，排版与校验规则没有分叉。
- **`review_schema.py` 不导入 `build_docx`**：后者导入前者来展开下一步计划，反向导入会循环。文本清洗规则（NFC、去首尾空白、拒绝控制字符）在两处各写一份，修改时要同步。
- **闭环率由脚本覆盖**：模型给的“决策闭环率”只作参考，`build_review.finalize_review` 用 `compute_closure` 的结果覆盖，并在 stdout 提示。这样同一份事实每次得分一致，评分不随模型措辞漂移；其余四维要求 `score + 扣分合计 = 20`，且每处扣分必须挂能在素材文件中找到的编号。
- **证据编号**：`prep_transcript.py` 输出的 `P###` 与模型写的 `N/M/U` 编号文件，是 `build_review.py --sources` 的唯一依据来源；只有以编号开头的行才算证据行，标题、空行和缩进行都会被忽略。
- **清洗安全边界**：填充词只在句首或标点后、且后接逗号（短语类）时删除；同一汉字连续 3 次以上才压缩，避免误删“看看”“谢谢”和否定词。扩充词表时必须同步补测试（`tests/test_prep_transcript.py`）。
- **复盘 DOCX**：普通商务排版，不检查字体；表格显式写六边边框（部分查看器会忽略样式中的边框）；下一步行动与纪要一样逐条成文（另加交付物、所属议题），其中“待明确”字样加浅黄底纹（`FFF2CC`）；页眉固定为“内部资料 仅供本人参考 不对外分发”。
