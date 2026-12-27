# meeting-minutes-cn

把会议材料整理成中文公文版式会议纪要并生成 `.docx` 的 agent skill。内容编制和 Word 版式分离：先由助手提取事实、起草并让用户确认；再用确定性脚本从 JSON 生成，最后由独立校验器与渲染检查验收。

## 目录

```text
meeting-minutes-cn/
├── SKILL.md                          # 给 agent 的触发说明与端到端流程
├── README.md
├── CHANGELOG.md                      # 版本变更与已知限制
├── requirements.txt
├── examples/
│   ├── fictional-meeting.json        # 完全虚构的演示素材
│   ├── fictional-meeting.docx        # 可重建的演示产物
│   └── fictional-meeting-preview.png # 首页 Quick Look 预览
├── references/
│   ├── format-spec.md                # 版式契约
│   ├── content-guide.md              # 内容编辑与确认方法
│   ├── data-schema.md                # JSON 结构与退出码
│   └── implementation-notes.md       # 维护说明
├── scripts/
│   ├── build_docx.py
│   ├── validate_docx.py
│   └── check_fonts.py
└── tests/
    └── test_meeting_minutes.py
```

## 快速开始

要求：Python ≥ 3.10（推荐 3.12）、`python-docx`（建议 1.2.0）；运行环境有 `fc-list`（fontconfig）时可自动检查字体。

```bash
python3 -m pip install -r requirements.txt

# 1. 检查五款规范字体（需要 fc-list；退出码 0 全在，1 缺失，2 无法自动确认）
python3 scripts/check_fonts.py

# 2. 用户确认后生成（无 --confirm 不会写文件）
python3 scripts/build_docx.py \
  --input examples/fictional-meeting.json \
  --output output/fictional-meeting.docx --confirm

# 3. 独立校验版式 + 内容一致性
python3 scripts/validate_docx.py \
  --docx output/fictional-meeting.docx \
  --input examples/fictional-meeting.json

# 4. 回归测试
python3 -m unittest discover -s tests -v
```

`output/` 目录需要事先存在（除当前已提供的示例外，构建器不会自动创建目录）。

## 端到端用法

对 agent 说：**“把这些会议材料整理成正式会议纪要，并按行文格式要求生成 Word。”**

agent 会按 `SKILL.md`：

1. 读取转写/笔记，区分已确认事实、解释和猜测；
2. 在对话中提交完整拟稿、待确认清单与删改说明；
3. 等用户确认后写入 JSON；
4. 检查字体、构建 DOCX、运行独立校验；
5. 用可用的 Office 渲染环境目视检查，最后交付 DOCX、JSON 与校验结果。

用户修改内容时，让 agent 改 JSON 并生成新版本，不要只手工改 Word 后继续声称与 JSON 一致。

## 版式规则摘要

- A4，上下 37 mm、左右 28 mm、页脚距底 25 mm；固定行距 28.5 磅（普通段落）；表格单倍行距。
- 标题：二号（22 pt）方正小标宋简体，居中。
- 一级 `一、`：三号（16 pt）黑体；二级 `（一）`：三号楷体_GB2312；三级 `1.`：三号仿宋_GB2312 加粗；四级 `（1）`、五级 `①`：三号仿宋_GB2312 不加粗。编号自动生成。
- 正文：三号仿宋_GB2312，首行缩进 2 字符；正文中的全/半角括号注释自动改为楷体_GB2312 10.5 pt。
- 表题：黑体 14 pt 居中；表头：仿宋_GB2312 12 pt 加粗居中、跨页重复；表格文字：仿宋_GB2312 12 pt，可按列设置左/中/右对齐，单元格支持多段。
- 附件：`附件：1.xxx` 自动编号，第一条缩进 2 字符，其余缩进 5 字符；在正文后、落款前。
- 落款：可选单位 + 必填成文日期（`YYYY年M月D日`），居中，位于最后。
- 页码：宋体 14 pt；奇数页右对齐右空一字，偶数页左对齐左空一字；Word `PAGE` 域，显示 `— 1 —`。

完整规范（包括原始格式要求的对应关系和本 skill 的工程约定）见 `references/format-spec.md`。

## 字体要求

必须安装的五款字体：**方正小标宋简体、黑体、楷体_GB2312、仿宋_GB2312、宋体**。

`check_fonts.py` 通过 fontconfig 检查；如果机器没有 `fc-list`，退出码 2 表示无法自动确认。生成器仍把规范字体名写入 DOCX，但必须人工确认打开文件的电脑安装了这些字体。渲染时若出现替代字体或方框，先检查字体安装与渲染环境，不要悄悄改用其他字体交付。缺字体时构建器会阻断生成；`--skip-font-check` 只用于人工确认字体存在或非最终排障。

## 校验范围

`validate_docx.py` 自动检查：

- ZIP/DOCX 包可读、单节 A4 页面与所有页边距/页脚距离；
- 奇偶页脚、PAGE 域结构、宋体四号、方向与外侧空一字；
- 每个实际文本 run 的字体、字号、加粗，以及固定行距、首行缩进、段距对齐；
- 自动编号与层级连续性、正文括号注释拆分成楷体小字的规则；
- 表格数量、表题/表头/数据、表头重复与居中加粗、显式六边边框、固定布局、表格居中、网格与单元格列宽、单元格多段、列对齐；
- 附件编号与缩进、落款格式与位置；
- 提供 `--input` 时与确认用的 JSON 逐元素比对标题、正文、表格和落款。

它不能证明：实际分页页数、打开文件的电脑确实安装了字体、Word 更新 PAGE 域后的真实页码、孤行寡行与视觉溢出。最终仍须用 Word/Office 渲染预览检查；交付时如实说明已检查的范围。

## 当前环境的测试与渲染记录

- 自动测试：27 项 unittest 通过（见测试文件；修改后请重跑）。
- 示例 `fictional-meeting.docx` 在 **完全虚构** 的“星海科技有限公司”场景下生成，仅作结构展示，不代表真实会议或用户素材。
- 字体：本机已安装五款规范字体（2026-12-27 检查）；运行 `check_fonts.py` 退出码 0。
- 渲染：2026-12-27 用 macOS Quick Look 查看首页预览（即 `examples/fictional-meeting-preview.png`），可见标题、层级、括号注释、显式表格边框、附件与落款；Quick Look 不显示真实分页页脚。尝试用本机 Word 自动导出 PDF 时 AppleEvent 超时，未取得多页 PDF，因此未完成真实 Word 分页/奇偶页脚目视验证；结构与字体/页码方向已由自动校验覆盖。交付真实文档时仍应在目标 Word 中目视复核。

## 常见问题

**为什么生成器拒绝“一、工作安排”？** 标题编号由构建器自动加，手写会双编号。把标题改为“工作安排”。

**为什么日期报错？** 日期只接受 `YYYY年M月D日` 形式，如 `2026年12月25日`；`2026-12-25` 会被拒绝，这是有意避免歧义。

**表格能合并单元格吗？** 当前不支持；请转为更简单的表结构或改用附件。单元格内可用 `\n` 换行成多段，最多 8 列、200 行。

**我改了 Word，能直接交付吗？** 可以人工评估，但旧 JSON 不再对应新 DOCX；要让 agent 同步修改 JSON 并重新生成、校验，或明确只对 DOCX 做版式校验且不再声称内容一致。

**需要自定义行距怎么办？** 用户明确要求时：生成加 `--line-spacing 26`（20—36），校验也传相同值。其他版式不开放命令行修改，应由维护者同步更新规范、构建器和校验器。
