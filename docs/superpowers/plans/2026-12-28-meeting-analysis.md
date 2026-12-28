# 会议纪要 + 会议复盘（2.0.0）实施计划

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 让 skill 从“逐字稿 + 手写笔记”一次产出可分发的公文版会议纪要和仅供本人的会议复盘（倒推定位、角色分层、要件、五维评分），并显著降低 token 消耗。

**Architecture:** 新增三个脚本：`prep_transcript.py` 清洗、压缩逐字稿并给段落编号；`review_schema.py` 是纯函数模块，负责复盘数据校验、任务表展开和闭环率计算；`build_review.py` 做证据核对，生成复盘 DOCX 和对话摘要。`build_docx.py` 接受 v2 JSON：把 `minutes` 中的 `actions_table` 展开成普通表格后，沿用现有 v1 归一化，排版与校验逻辑不变。SKILL.md 精简为 SOP，分析方法放进按需读取的 `references/analysis-guide.md`。

**Tech Stack:** Python ≥3.10（stdlib）、python-docx 1.2.0、unittest。

**Spec:** `docs/superpowers/specs/2026-12-28-meeting-analysis-design.md`（执行者必须同时阅读）

## Global Constraints

- 运行依赖只允许 Python 标准库 + `python-docx==1.2.0`；不新增依赖。
- CI 矩阵 ubuntu-latest / macos-26-intel / windows-latest × Python 3.10 / 3.12 全部通过：`python -m unittest discover -s tests -v`、`python scripts/package.py --check`、`python scripts/package.py --output-dir dist`。
- 每个新 CLI 的 `main()` 第一行调用 `console.configure_console()`；在 `PYTHONIOENCODING=cp1252`、`PYTHONUTF8=0` 下运行不得报编码错误。
- v1 JSON（`examples/fictional-meeting.json`）继续可构建、可校验，现有测试除第 3 任务明确修改的一处外不得改动断言。
- 证据编号正则：`^[PNMU]\d{2,4}$`；素材文件中以编号开头的行才算证据行：`^([PNMU]\d{2,4})\b\s*(.*)$`。
- 不确定的字段统一写 `待明确`（字面值），它必须能通过构建器的占位符检查。
- 复盘 DOCX 页眉固定文字：`内部资料 仅供本人参考 不对外分发`。
- 版本号 `2.0.0`（SKILL.md `metadata.version`、`packaging/release.json`、CHANGELOG 标题三处一致）。
- 示例素材必须完全虚构；新示例文件名只用 ASCII。
- SKILL.md 正文（frontmatter 之后）UTF-8 字节数 ≤ 7168。

## Review Focus

1. Windows 导出的逐字稿（UTF-8 BOM、GB18030 编码、CRLF 换行）应与 UTF-8/LF 文件解析出完全相同的段落。测试：Task 1 `test_encodings_and_crlf_parse_identically`。
2. 说话人标签用全角冒号或半角冒号、“说话人 1”带空格时，应被识别为同一格式、同一说话人。测试：Task 1 `test_colon_variants_and_spaced_speaker_labels`。
3. 笔记、补充材料文件里夹着空行、标题行、缩进行时，`load_sources` 只收录编号行，不报错，也不把标题当证据。测试：Task 4 `test_load_sources_ignores_non_id_lines`。
4. 任务表中责任方或时限为 `待明确` 时，纪要应能正常构建，并通过 `validate_docx` 逐元素校验。测试：Task 3 `test_unspecified_cells_build_and_validate`。
5. “只要纪要”模式下写了 `actions_table`，但 `review.actions` 缺失或为空时，应给出指明原因的错误，而不是 KeyError。测试：Task 3 `test_actions_table_without_actions_is_clear_error`。

---

## 文件结构

| 文件 | 职责 |
| --- | --- |
| Create `scripts/prep_transcript.py` | 逐字稿解析、清洗、合并、编号、统计头；CLI |
| Create `scripts/review_schema.py` | 复盘枚举常量、`normalize_review`、`normalize_gaps`、`actions_table_block`、`compute_closure`、`total_and_grade`；不导入 `build_docx` |
| Modify `scripts/build_docx.py` | 抽出 `read_json`；新增 `normalize_v2_document`；`normalize_document` 按版本分派；`--confirm` 文案 |
| Create `scripts/build_review.py` | `load_sources`、`load_review_document`、`check_evidence`、`finalize_review`、`render_review_docx`、`summary_lines`、`build_review`；CLI |
| Create `references/analysis-guide.md` | 定位、分层、要件、评分口径（模型第 1—4 步读取） |
| Modify `SKILL.md`、`references/content-guide.md`、`references/data-schema.md`、`references/implementation-notes.md`、`README.md`、`CHANGELOG.md`、`packaging/release.json`、`scripts/package.py` | 文档与发布 |
| Create `examples/fictional-transcript.txt`、`fictional-notes.txt`、`fictional-transcript-cleaned.txt`、`fictional-meeting-v2.json`、`fictional-meeting-v2.docx`、`fictional-meeting-v2-review.docx` | 端到端示例 |
| Create `tests/test_prep_transcript.py`、`tests/test_review_schema.py`、`tests/test_build_review.py`；Modify `tests/test_meeting_minutes.py`、`tests/test_packaging.py` | 测试 |

测试文件沿用现有写法：`ROOT = Path(__file__).resolve().parents[1]`、`sys.path.insert(0, str(ROOT / "scripts"))`，只用 unittest。

---

### Task 1: 逐字稿预处理 `prep_transcript.py`

**Files:**
- Create: `scripts/prep_transcript.py`
- Test: `tests/test_prep_transcript.py`

**Interfaces:**
- Produces:
  - `@dataclass Utterance: speaker: str; start: int | None  # 秒; text: str`
  - `read_text_any(path: Path) -> str`：依次尝试 `utf-8-sig`、`gb18030`；都失败抛 `PrepError`。读入后把 `\r\n`、`\r` 统一为 `\n`。
  - `parse_transcript(text: str) -> list[Utterance]`
  - `clean_text(text: str) -> str`
  - `merge_consecutive(utts: list[Utterance]) -> list[Utterance]`
  - `render(paragraphs: list[Utterance], stats: dict) -> str`
  - `compute_stats(raw_text: str, paragraphs: list[Utterance]) -> dict`：键为 `raw_chars`、`clean_chars`、`duration_min`（`int | None`）、`speakers`（`list[tuple[str, int]]`，按占比降序，值为 `round(该说话人字数*100/总字数)`）；`duration_min` 在至少有 2 个时间戳时为 `round((最大start-最小start)/60)`，否则为 `None`
  - `prep_transcript(input_path, output_path, *, force: bool = False) -> dict`：返回 stats；输出已存在且未 force 时抛 `PrepError`，并设 `code=4`
  - `class PrepError(Exception)`：带属性 `code: int`（2 或 4）
  - `main(argv: list[str] | None = None) -> int`：参数 `--input`、`--output`、`--force`；退出码 0/2/4
- 输出格式（Task 4 的 `load_sources` 和 Task 5 的示例依赖它）：
  ```text
  # 清洗稿：<输入文件名>
  # 原始字数：<raw_chars>；清洗后字数：<clean_chars>；压缩：<百分比>%
  # 时长：约 <n> 分钟          （无时间戳时为：# 时长：未知）
  # 说话人：<k> 人；发言占比：张三 42%、李四 30%
  # 格式：P### [时:分] 说话人：内容
  P001 [00:01] 张三：……
  ```
  段落编号宽度：总段数 ≤999 时用 3 位，否则用 4 位。时间写成 `[HH:MM]`，即“小时:分钟”；无时间戳的段落省略方括号部分。“字数”指非空白字符数，`raw_chars` 统计原文全部文本。

**解析规则**（按多数决选择格式）：

- SRT：存在 `-->` 行，时间分隔符为 `,`。VTT：首行为 `WEBVTT`，时间分隔符为 `.`，正文中的 `<v 名字>` 是说话人。这两种格式的正文若以 `名字：` 开头，取作说话人，否则说话人为 `?`。
- 行内格式，冒号同时接受 `：` 和 `:`：
  - B `[ts] 名字：正文`
  - C `名字 ts：正文`
  - D `名字：正文`，名字为 1—12 个非空白字符
- 标题行格式 A：`名字 ts` 单独成行，其后的行是正文，直到下一个标题行。
- `ts` 为 `\d{1,2}:\d{2}(:\d{2})?`；两段式按“分:秒”解释。
- 对 A、B、C、D 分别统计匹配的非空行数，取最多者。D 必须匹配至少 50% 的非空行才能被选中。在选中的行内格式下，不匹配的行并入上一条发言。
- 以上都不成立时，按空行分段，说话人记为 `?`。
- 说话人名去掉首尾空白，并把连续空白压成单个空格：“说话人 1”保持原样，“说话人  1”压成“说话人 1”。

**清洗规则**（`clean_text`，这是规定的算法）：

1. 在句首或标点后，删除独立出现的叹词 `(嗯+|呃+|啊+|哦+|唔+)` 及其后紧跟的标点或空白。
2. 在句首或标点后，删除后面紧跟 `，` 或 `,` 的短语填充词：`那个`、`这个`、`就是说`、`就是`、`然后呢`、`对对对`、`对对`；连同那个逗号一起删除。
3. 同一个汉字连续出现 3 次及以上时压成 1 次：`([一-鿿])\1{2,}` → `\1`。
4. 压缩连续空白，去掉首尾空白。清洗后为空的发言整条丢弃。

`merge_consecutive`：相邻的同一说话人合并，文本用单个空格连接，`start` 取第一条的时间。

- [ ] **Step 1: 写失败测试**（`tests/test_prep_transcript.py`）

```python
def test_clean_text_removes_fillers_but_keeps_meaning(self):
    self.assertEqual(p.clean_text("嗯，我们下周上线。"), "我们下周上线。")
    self.assertEqual(p.clean_text("那个，预算是 120 万。"), "预算是 120 万。")
    self.assertEqual(p.clean_text("那个方案不行。"), "那个方案不行。")
    self.assertEqual(p.clean_text("不不不，不能延期。"), "不，不能延期。")
    self.assertEqual(p.clean_text("看看再说，谢谢。"), "看看再说，谢谢。")
    self.assertEqual(p.clean_text("这个不行啊。"), "这个不行啊。")
    self.assertEqual(p.clean_text("嗯。"), "")

def test_header_line_format_a_and_merge(self):
    text = "张三 00:01:23\n嗯，先说进度。\n张三 00:01:40\n测试还没完。\n李四 00:02:05\n我补充一下。\n张三 00:03:00\n好。"
    paras = p.merge_consecutive(p.parse_transcript(text))
    self.assertEqual([u.speaker for u in paras], ["张三", "李四", "张三"])
    self.assertEqual(paras[0].start, 83)

def test_inline_formats_b_c_d(self):
    for text in ("[00:01:23] 张三：开始。\n[00:02:00] 李四：好。",
                 "张三 00:01:23：开始。\n李四 00:02:00：好。",
                 "张三：开始。\n李四：好。"):
        paras = p.parse_transcript(text)
        self.assertEqual([u.speaker for u in paras], ["张三", "李四"])

def test_srt_vtt_and_fallback(self):
    srt = "1\n00:00:01,000 --> 00:00:03,000\n张三：开始\n\n2\n00:00:04,000 --> 00:00:06,000\n继续\n"
    self.assertEqual([u.speaker for u in p.parse_transcript(srt)], ["张三", "?"])
    vtt = "WEBVTT\n\n00:00:01.000 --> 00:00:03.000\n<v 李四>好的\n"
    self.assertEqual(p.parse_transcript(vtt)[0].speaker, "李四")
    plain = "第一段。\n\n第二段。"
    self.assertEqual([u.speaker for u in p.parse_transcript(plain)], ["?", "?"])

def test_colon_variants_and_spaced_speaker_labels(self):          # Review Focus 2
    text = "说话人 1：开始。\n说话人 2:收到。\n说话人  1：继续。"
    paras = p.parse_transcript(text)
    self.assertEqual([u.speaker for u in paras], ["说话人 1", "说话人 2", "说话人 1"])

def test_encodings_and_crlf_parse_identically(self):             # Review Focus 1
    text = "张三：开始。\n李四：好。\n"
    # 分别写 utf-8、utf-8-sig、gb18030、CRLF 四个文件，read_text_any + parse_transcript 结果相等

def test_render_ids_timestamps_and_stats_header(self):
    # 渲染 2 段（一段有 start=3725，一段 None）：
    # 第 1 行以 "# 清洗稿：" 开头；含 "P001 [01:02] 张三："；含 "P002 李四："
    # 1000 段时编号为 P0001

def test_cli_exit_codes_and_force(self):
    # 空文件 → 2；正常 → 0 且输出存在；再跑不带 --force → 4；带 --force → 0

def test_cli_output_works_with_legacy_windows_encoding(self):
    # subprocess 方式，参照 tests/test_packaging.py 同名测试；stdout 含 "清洗完成"
```

- [ ] **Step 2: 运行测试，确认失败**

运行：`python -m unittest tests.test_prep_transcript -v`
预期：ERROR，提示 `ModuleNotFoundError: No module named 'prep_transcript'`

- [ ] **Step 3: 按上面的 Interfaces 和规则实现 `scripts/prep_transcript.py`**

CLI 成功时打印：`✅ 清洗完成：<输出路径>`，以及 `原始 <raw> 字 → <clean> 字（压缩 <x>%），<k> 位说话人`。

- [ ] **Step 4: 运行测试，确认通过**

运行：`python -m unittest tests.test_prep_transcript -v`，预期全部 OK；再运行 `python -m unittest discover -s tests`，确认没有其他测试回归。

- [ ] **Step 5: 提交**

```bash
git add scripts/prep_transcript.py tests/test_prep_transcript.py
git commit -m "feat: add transcript cleaner with paragraph evidence IDs"
```

---

### Task 2: 复盘数据模型 `review_schema.py`

**Files:**
- Create: `scripts/review_schema.py`
- Test: `tests/test_review_schema.py`

**Interfaces:**
- Produces（常量的取值与顺序是规定好的，不能改）：
  ```python
  MEETING_TYPES = ("决策会", "协调会", "汇报会", "研讨会", "例会", "复盘会")
  TIERS = ("决策层", "管理层", "执行层", "外部")
  BASIS = ("明示", "推断")
  IMPORTANCE = ("重点", "一般")
  DISAGREEMENT_STATUS = ("已裁决", "搁置", "待上报", "待进一步论证")
  STRENGTHS = ("决定", "审议通过", "原则同意", "要求", "听取", "讨论未定")
  CLOSING_STRENGTHS = ("决定", "审议通过", "原则同意", "要求")
  DIMENSIONS = ("目标明确度", "讨论聚焦度", "决策闭环率", "拍板/共识", "时间效率")
  CLOSURE_DIMENSION = "决策闭环率"
  GRADES = ((90, "A", "优秀"), (75, "B", "良好"), (60, "C", "合格"), (0, "D", "低效"))
  UNSPECIFIED = "待明确"
  EVIDENCE_ID_RE = re.compile(r"^[PNMU]\d{2,4}$")
  ACTION_TABLE_COLUMNS = ("序号", "工作事项", "责任单位", "配合单位", "完成时限")
  ```
  - `normalize_review(raw: Any, *, full: bool) -> tuple[dict | None, list[str]]`
    - `full=True` 时要求设计文档第 7 节示例中的全部键：`meeting`、`participants`、`tier_focus`、`topics`、`actions`、`condensed`、`scores`、`verdict`、`suggestions`。
    - `full=False` 时 `raw` 只能是 `{"actions": [...]}`。
    - 任何层级出现未知键都报错。字符串去首尾空白后必须非空，只有 `actions[].support`、`actions[].deliverable` 允许空串。
    - `meeting.date`、`meeting.duration_min`（非负整数）可为 `null`。
    - 证据列表在 full 模式必须非空且每项匹配 `EVIDENCE_ID_RE`；partial 模式可为空，但每项仍须匹配。
    - `actions[].topic` 为整数或 `null`；full 模式下整数必须是合法的 `topics` 下标。
    - `disagreements[].status == "已裁决"` 时 `resolved_by` 必须是非空字符串，其他状态可为 `null`。
    - `scores` 必须恰好 5 条，按 `DIMENSIONS` 顺序排列；`score` 为 0—20 的整数；`deductions[].points` 为 ≥1 的整数。除 `CLOSURE_DIMENSION` 外，必须满足 `score + Σpoints == 20`。
    - `suggestions` 为 1—3 条。
    - 错误路径写法如 `review.topics[0].decisions[1].strength`。
  - `normalize_gaps(raw: Any) -> tuple[list[dict], list[str]]`：缺省或 `None` 视为 `[]`；每项必须且只能有 `item`、`impact`、`suggest` 三个非空字符串。
  - `actions_table_block(title: str, actions: list[dict]) -> dict`：返回 v1 `table` 块（未归一化的原始 dict）。
    - 行：`[str(i), task, owner, support or "—", due]`，i 从 1 开始。
    - 所有 `support` 都为空时去掉“配合单位”列及对应单元格。
    - `alignments`：5 列为 `["center","left","center","center","center"]`，去掉配合单位列后为 `["center","left","center","center"]`。
  - `compute_closure(review: dict) -> dict`：返回 `{"score": int, "closed": int, "denominator": int, "deductions": [{"points": int, "reason": str, "evidence": list[str]}], "note": str | None}`
  - `total_and_grade(scores: list[dict]) -> tuple[int, str, str]`：返回 `(总分, 字母, 中文等级)`

**`compute_closure` 算法**（设计文档 8 节，下面是规定好的整数运算）：

```text
counted = [t for t in topics if not (t.decisions and all(d.strength == "听取" for d in t.decisions))]
den = len(counted)
if den == 0: return score=20, closed=0, deductions=[], note="无需形成结论的议题，本项记满分"
对每个 counted 议题 t（下标 i）：
  acts = [a for a in actions if a.topic == i]
  problems = []
  if meeting.type != "研讨会" and not any(d.strength in CLOSING_STRENGTHS for d in t.decisions): problems.append("缺少正式结论")
  if not acts: problems.append("缺少行动项")
  for a in acts: 缺 owner/due（值为 "待明确"）→ problems.append(f"行动项「{a.task}」缺责任方") / 缺时限 / "缺责任方和时限"
  闭环 ⇔ problems 为空
score = (closed * 40 + den) // (2 * den)        # 四舍五入（half-up）
missing = 20 - score；不闭环议题数 n；base, extra = divmod(missing, n)
第 k 个不闭环议题 points = base + (1 if k < extra else 0)
reason = f"议题「{t.title}」：" + "；".join(problems)；evidence = t.evidence
```

- [ ] **Step 1: 写失败测试**（`tests/test_review_schema.py`）

在测试文件里定义 `full_review()` 工厂函数，返回一份合法的完整复盘：2 个议题，两个都有“决定”结论，且各有一条写全的行动项；会议类型为“决策会”；`scores` 合法。

```python
def test_full_review_normalizes(self):
    r, errs = rs.normalize_review(full_review(), full=True)
    self.assertEqual(errs, []); self.assertEqual(len(r["topics"]), 2)

def test_enum_unknown_key_and_evidence_errors(self):
    # meeting.type="闲聊会" → 错误含 "review.meeting.type"
    # topics[0] 加 "x":1 → 含 "未知字段"
    # topics[0].evidence=["X1"] → 含 "evidence"
    # full 模式 topics[0].evidence=[] → 含 "evidence"

def test_score_sum_rule_skips_closure_dimension(self):
    # 目标明确度 score=16, deductions 合计 3 → 错误含 "目标明确度"
    # 决策闭环率 score=7, deductions=[] → 无错误

def test_resolved_disagreement_requires_resolver(self): ...

def test_partial_mode_actions_only(self):
    r, errs = rs.normalize_review({"actions": [{"task": "整理清单", "owner": "待明确", "support": "",
        "due": "待明确", "deliverable": "", "topic": None, "evidence": []}]}, full=False)
    self.assertEqual(errs, [])
    _, errs = rs.normalize_review({"actions": [], "verdict": "x"}, full=False)
    self.assertTrue(errs)

def test_actions_table_block_columns_and_dash(self):
    acts = [{"task": "甲", "owner": "A部", "support": "B部", "due": "1月9日前"},
            {"task": "乙", "owner": "待明确", "support": "", "due": "待明确"}]
    t = rs.actions_table_block("任务分工表", acts)
    self.assertEqual(t["columns"], ["序号", "工作事项", "责任单位", "配合单位", "完成时限"])
    self.assertEqual(t["rows"][1], ["2", "乙", "待明确", "—", "待明确"])
    t2 = rs.actions_table_block("任务分工表", [dict(acts[1])])
    self.assertEqual(t2["columns"], ["序号", "工作事项", "责任单位", "完成时限"])
    self.assertEqual(t2["alignments"], ["center", "left", "center", "center"])

def test_closure_all_closed_and_partial(self):
    self.assertEqual(rs.compute_closure(full_review())["score"], 20)
    r = full_review(); r["actions"][1]["due"] = "待明确"
    c = rs.compute_closure(r)
    self.assertEqual((c["closed"], c["denominator"], c["score"]), (1, 2, 10))
    self.assertEqual(c["deductions"][0]["points"], 10)
    self.assertIn("缺时限", c["deductions"][0]["reason"])

def test_closure_rounding_and_point_split(self):
    # 3 个议题全不闭环 → score 0，points == [7, 7, 6]
    # 3 个议题闭环 2 → score 13（(2*40+3)//6 = 13）

def test_closure_excludes_briefing_and_handles_zero_denominator(self):
    # 唯一议题 decisions 全为 "听取" → score 20, denominator 0, note 非空

def test_closure_research_meeting_ignores_strength(self):
    # meeting.type="研讨会"，议题 decisions=[]，有一条写全的行动项 → closed == 1

def test_total_and_grade_boundaries(self):
    # 总分 90→A 优秀；89→B；75→B；74→C；60→C；59→D
```

- [ ] **Step 2: 运行测试，确认失败**

运行：`python -m unittest tests.test_review_schema -v`，预期为 `ModuleNotFoundError`。

- [ ] **Step 3: 按 Interfaces 实现 `scripts/review_schema.py`**

文本清洗采用和 `build_docx._clean_single_line` 相同的规则：NFC 规范化、去首尾空白、拒绝控制字符。但不导入 `build_docx`，在本模块内写一个精简版即可，以免循环导入。

- [ ] **Step 4: 运行测试，确认通过**

运行：`python -m unittest tests.test_review_schema -v`，预期 OK。

- [ ] **Step 5: 提交**

```bash
git add scripts/review_schema.py tests/test_review_schema.py
git commit -m "feat: add review data model and deterministic closure scoring"
```

---

### Task 3: 构建器支持 JSON v2

**Files:**
- Modify: `scripts/build_docx.py`
- Modify: `tests/test_meeting_minutes.py`
- Modify: `references/data-schema.md`（补第 10 节 “v2 结构与 actions_table”，内容取自设计文档第 7 节）

**Interfaces:**
- Consumes: `review_schema.normalize_review`、`normalize_gaps`、`actions_table_block`
- Produces:
  - `SCHEMA_VERSION_V2 = 2`
  - `read_json(path: str | Path) -> Any`：从 `load_input` 中抽出读取、BOM、重复键、语法错误处理，错误仍抛 `InputError`。
  - `normalize_v2_document(data: dict) -> tuple[dict | None, list[str]]`：返回 `{"minutes": {"schema_version": 2, "title", "body"}, "review": dict | None, "gaps": list}`。
    - 顶层只允许 `schema_version`、`minutes`、`review`、`gaps`。
    - `review` 缺省时为 `None`。`review` 的键恰好是 `{"actions"}` 时用 `full=False` 校验，否则用 `full=True`。
    - `minutes.body` 中 `type == "actions_table"` 的块最多一个，只允许 `type`、`title` 字段，用 `actions_table_block` 原位替换后，再交给 v1 块校验逻辑。
    - minutes 部分的错误加前缀 `minutes.`。
  - `normalize_document(data)`：`schema_version == 2` 时返回 `normalize_v2_document` 的 `minutes` 部分；`schema_version` 缺省或为 1 时走原逻辑；其他值报错，错误文字为 `schema_version：仅支持整数 1 或 2`。
  - `load_input` 签名不变。`validate_docx` 通过它自动支持 v2，无需修改。
  - `--confirm` 的 help 改为：`确认已完成阻断检查（素材无矛盾、关键结论无冲突），允许正式生成`。退出码 3 的提示改为：`未生成文件：请先完成阻断检查（会议名称/日期是否矛盾、关键结论是否冲突），确认无误后追加 --confirm。`

- [ ] **Step 1: 写失败测试**（在 `tests/test_meeting_minutes.py` 新增 `class V2InputTests`）

```python
def v2_doc() -> dict:  # minutes 含 h1、paragraph、actions_table；review 为 actions-only
    ...

def test_v2_expands_actions_table(self):
    n, errs = b.normalize_document(v2_doc())
    self.assertEqual(errs, [])
    table = next(x for x in n["body"] if x["type"] == "table")
    self.assertEqual(table["columns"][0], "序号")

def test_v2_full_review_and_gaps_pass_through(self): ...   # normalize_v2_document 返回 review、gaps

def test_actions_table_without_actions_is_clear_error(self):   # Review Focus 5
    d = v2_doc(); del d["review"]
    self.assertInvalid(d, "actions_table")
    d = v2_doc(); d["review"]["actions"] = []
    self.assertInvalid(d, "actions_table")

def test_two_actions_tables_and_unknown_top_key_rejected(self): ...

def test_unspecified_cells_build_and_validate(self):             # Review Focus 4
    # actions 中 owner/due 为 "待明确"；build_docx(skip_font_check=True) 后
    # v.validate_docx(out, input_path=src)["ok"] 为 True

def test_v2_cli_confirm_message(self):
    # 不带 --confirm → 退出码 3，stderr 含 "阻断检查"
```

修改现有的 `test_unsupported_schema_version`：把 `data["schema_version"] = 2` 改为 `= 3`，其余断言不变。

- [ ] **Step 2: 运行测试，确认失败**

运行：`python -m unittest tests.test_meeting_minutes.V2InputTests -v`，预期为 FAIL 或 ERROR。

- [ ] **Step 3: 按 Interfaces 修改 `scripts/build_docx.py`，并更新 `references/data-schema.md`**

- [ ] **Step 4: 运行测试，确认通过**

运行：`python -m unittest discover -s tests -v`，预期全部 OK，现有 v1 测试也全部通过。

- [ ] **Step 5: 提交**

```bash
git add scripts/build_docx.py tests/test_meeting_minutes.py references/data-schema.md
git commit -m "feat: accept v2 JSON with generated task table in minutes builder"
```

---

### Task 4: 复盘生成 `build_review.py`

**Files:**
- Create: `scripts/build_review.py`
- Test: `tests/test_build_review.py`

**Interfaces:**
- Consumes：`build_docx.read_json`、`build_docx.normalize_v2_document`、`build_docx.InputError`、`review_schema.*`、`console.configure_console`
- Produces:
  - `class ReviewError(Exception)`：带属性 `code: int`（2 或 4）和 `errors: list[str]`
  - `load_sources(paths: list[Path]) -> dict[str, str]`：读取时复用 `prep_transcript.read_text_any`。读取失败时把 `PrepError` 转成 `ReviewError(code=2)`；只收录匹配 `^([PNMU]\d{2,4})\b\s*(.*)$` 的行，值为去掉时间戳 `[HH:MM]` 后的正文。编号在多个文件中重复时报错（code 2）。
  - `load_review_document(path) -> dict`：调用 `read_json` 和 `normalize_v2_document`。以下情况抛 `ReviewError(code=2)`：v1 输入，提示“build_review 需要 schema_version 2”；`review` 缺失或为 actions-only，提示“复盘需要完整 review”。
  - `check_evidence(review: dict, sources: dict[str, str]) -> list[str]`：遍历 meeting、participants、topics、disagreements、decisions、actions、condensed、scores.deductions 下的全部 `evidence`；编号不存在时报 `"<路径>：编号 <ID> 在素材文件中不存在"`。
  - `finalize_review(review: dict, sources: dict[str, str]) -> dict`：返回一份深拷贝。
    - 用 `compute_closure` 的结果覆盖 `CLOSURE_DIMENSION` 的 `score` 和 `deductions`。
    - 加入 `total`、`grade`、`grade_label`、`closure_note`、`closure_overridden: bool`（模型原值与计算值不同时为 True）、`notes_only: bool`（sources 中没有任何 `P` 编号时为 True）。
  - `render_review_docx(doc: dict, sources: dict[str, str], output: Path) -> None`：普通商务排版，不检查字体。
    - 节标题依次为：`一、总评`、`二、会议定位`、`三、参会角色与关注点`、`四、重点、共识与分歧`、`五、下一步行动与闭环检查`、`六、评分明细`、`七、改进建议`、`八、附录`。
    - 每节的内容按设计文档 9.2。
    - 页眉为 Global Constraints 中的固定文字。
    - 至少 3 张表：角色、行动项、评分。行动项表中值为 `待明确` 的单元格加底色 `w:shd w:fill="FFF2CC"`。
    - `notes_only` 时，总评段落后追加 `仅依据笔记，评分可信度较低`。
  - `only_in_notes` 为 True 的议题，标题后追加 `（仅见于笔记）`；分歧逐条写出立场持有人与处理状态，`已裁决` 的写明裁决人。
    - 附录的依据摘录格式为 `<ID>：<正文前 60 字>`，按各编号在素材中出现的顺序排列。
    - 标题字体为黑体，正文为宋体，通过 eastAsia 字体设置。
  - `summary_lines(doc: dict, output: Path) -> list[str]`：格式固定，最多 15 行：
    ```text
    【会议复盘】<meeting.name>｜<meeting.type>｜总分 <total>/100（<grade> <grade_label>）
    总评：<verdict>
    仅依据笔记，评分可信度较低                         （仅 notes_only 时出现）
    关键结论：
    <n>. <topic.title>：<该议题第一条 decision.text>     （最多 3 条：先“重点”后“一般”，跳过 decisions 为空的议题）
    行动项：共 <N> 项，其中 <K> 项责任方或时限待明确
    待补充：<gap1>；<gap2>；<gap3>（共 <G> 项）            （没有 gaps 时为：待补充：无）
    复盘文件：<output>
    ```
  - `build_review(input_path, source_paths: list, output_path, *, force: bool = False) -> list[str]`：返回 `summary_lines`。
    - 写文件采用与 `build_docx.build_docx` 相同的“临时文件 + `os.replace`”原子写法。
    - 后缀不是 `.docx`、目录不存在、文件已存在且未 force 时，抛 `ReviewError(code=4)`。
  - `main(argv)`：参数 `--input`、`--sources`（`nargs="+"`）、`--output`、`--force`。
    - 退出码 0、2、4。
    - 成功时把 summary 逐行打印到 stdout。
    - `closure_overridden` 为 True 时，在 stdout 额外打印 `提示：决策闭环率已按行动项重新计算`；这一行不计入 15 行限制。

- [ ] **Step 1: 写失败测试**（`tests/test_build_review.py`）

在临时目录中写入清洗稿 `P001`—`P006` 和笔记 `N01`—`N02`，再写一份引用这些编号的完整 v2 JSON。可以从 Task 2 测试里的 `full_review()` 改造，作为测试夹具。

```python
def test_load_sources_ignores_non_id_lines(self):                 # Review Focus 3
    # 笔记文件含 "# 标题"、空行、"  缩进说明"、"N01 已定 3 月上线"
    self.assertEqual(br.load_sources([notes]), {"N01": "已定 3 月上线"})

def test_load_sources_strips_timestamp_and_rejects_duplicate_ids(self): ...

def test_missing_evidence_id_is_reported(self):
    # topics[0].evidence=["P099"] → build_review 抛 ReviewError，code==2，错误含 "P099"

def test_v1_and_partial_review_rejected(self): ...

def test_closure_override_total_and_grade(self):
    # JSON 中决策闭环率写 20，但一条行动项 due="待明确" → finalize 后该维度 10，closure_overridden True
    # total == 其余四维之和 + 10

def test_notes_only_flag(self):
    # 只传笔记文件（JSON 证据只引用 N 编号）→ notes_only True，summary 含 "仅依据笔记"

def test_docx_structure_header_tables_and_shading(self):
    # Document(out)：页眉文字 == 固定文字；八个节标题依次出现；len(doc.tables) >= 3
    # 行动项表中 "待明确" 单元格 tcPr/shd 的 fill == "FFF2CC"

def test_summary_lines_format_and_limit(self):
    lines = br.build_review(src, [cleaned, notes], out)
    self.assertTrue(lines[0].startswith("【会议复盘】"))
    self.assertLessEqual(len(lines), 15)
    self.assertTrue(any(l.startswith("行动项：共 ") for l in lines))

def test_cli_exit_codes(self):
    # 正常 0；再次运行不带 --force 为 4；坏 JSON 为 2

def test_cli_output_works_with_legacy_windows_encoding(self): ...
```

- [ ] **Step 2: 运行测试，确认失败**

运行：`python -m unittest tests.test_build_review -v`，预期为 `ModuleNotFoundError`。

- [ ] **Step 3: 按 Interfaces 实现 `scripts/build_review.py`**

- [ ] **Step 4: 运行测试，确认通过**

运行：`python -m unittest discover -s tests -v`，预期全部 OK。

- [ ] **Step 5: 提交**

```bash
git add scripts/build_review.py tests/test_build_review.py
git commit -m "feat: add internal review report builder with evidence checks"
```

---

### Task 5: 端到端虚构示例

**Files:**
- Create: `examples/fictional-transcript.txt`、`examples/fictional-notes.txt`、`examples/fictional-transcript-cleaned.txt`、`examples/fictional-meeting-v2.json`、`examples/fictional-meeting-v2.docx`、`examples/fictional-meeting-v2-review.docx`
- Modify: `tests/test_meeting_minutes.py`（新增 `class ExamplePipelineTests`）

**Interfaces:**
- Consumes：Task 1—4 的 CLI 与函数

**示例内容要求**（虚构公司“星海科技”，内容延续现有示例的风格）：

- 一场约 60 分钟的决策会；逐字稿采用格式 A（`名字 HH:MM:SS` 标题行）。
- 参会 4 人：总经理（决策层）、两位部门负责人（管理层）、一位专员（执行层）。
- 素材中必须包含：
  - 足够多的填充词，保证压缩率 ≥20%；
  - 一段跑题讨论；
  - 一处分歧，最终由总经理裁决；
  - 一项缺时限的任务；
  - 一条只出现在笔记里的结论。
- 笔记文件按 `N01`… 逐行编号。
- `fictional-meeting-v2.json` 由执行者人工撰写，必须是完整的 v2，并含 `actions_table` 和至少 1 条 `gaps`。

- [ ] **Step 1: 写失败测试**

```python
def test_example_transcript_compresses_at_least_20_percent(self):
    stats = p.compute_stats(raw, p.merge_consecutive(p.parse_transcript(raw)))
    self.assertLessEqual(stats["clean_chars"], stats["raw_chars"] * 0.8)

def test_example_cleaned_file_is_current(self):
    # 在临时目录重新运行 prep_transcript，结果与 examples/fictional-transcript-cleaned.txt 逐字相同（换行统一为 LF 后比较）

def test_example_v2_builds_validates_and_reviews(self):
    # build_docx(skip_font_check=True) + validate_docx(ok) + build_review 成功
    # summary 中总分行存在
```

- [ ] **Step 2: 运行测试，确认失败**

运行：`python -m unittest tests.test_meeting_minutes.ExamplePipelineTests -v`，预期因示例文件缺失而 ERROR。

- [ ] **Step 3: 编写示例素材，并用脚本生成产物**

```bash
python scripts/prep_transcript.py --input examples/fictional-transcript.txt --output examples/fictional-transcript-cleaned.txt --force
python scripts/build_docx.py --input examples/fictional-meeting-v2.json --output examples/fictional-meeting-v2.docx --confirm --skip-font-check --force
python scripts/validate_docx.py --docx examples/fictional-meeting-v2.docx --input examples/fictional-meeting-v2.json
python scripts/build_review.py --input examples/fictional-meeting-v2.json --sources examples/fictional-transcript-cleaned.txt examples/fictional-notes.txt --output examples/fictional-meeting-v2-review.docx --force
```

预期：四条命令的退出码都是 0。`validate_docx` 输出“校验通过”字样，以现有输出为准。

- [ ] **Step 4: 运行测试，确认通过**

运行：`python -m unittest discover -s tests -v`，预期全部 OK。

- [ ] **Step 5: 提交**

```bash
git add examples/fictional-transcript.txt examples/fictional-notes.txt examples/fictional-transcript-cleaned.txt examples/fictional-meeting-v2.json examples/fictional-meeting-v2.docx examples/fictional-meeting-v2-review.docx tests/test_meeting_minutes.py
git commit -m "docs: add fictional transcript-to-review example"
```

---

### Task 6: SKILL.md 重写、分析指南、文档与发布元数据

**Files:**
- Modify: `SKILL.md`、`references/content-guide.md`、`references/implementation-notes.md`、`README.md`、`CHANGELOG.md`、`packaging/release.json`、`scripts/package.py`、`tests/test_packaging.py`
- Create: `references/analysis-guide.md`

**Interfaces:**
- `package.CORE_FILES` 追加以下 10 项（总数从 21 变为 31）：
  `references/analysis-guide.md`、`scripts/prep_transcript.py`、`scripts/review_schema.py`、`scripts/build_review.py`、`examples/fictional-transcript.txt`、`examples/fictional-notes.txt`、`examples/fictional-transcript-cleaned.txt`、`examples/fictional-meeting-v2.json`、`examples/fictional-meeting-v2.docx`、`examples/fictional-meeting-v2-review.docx`

**内容要求：**

- `SKILL.md`
  - frontmatter：`description` 加入逐字稿、手写笔记、会议复盘、会议评分等触发词，SKIP 项保留，不超过 1024 字符；`metadata.version: "2.0.0"`；`compatibility` 不超过 500 字符。
  - 正文按设计文档第 6 节写，依次为：运行模式、硬规则（原 7 条中“先确认再生成”改为“只在第 7 步两类情况先问”，其余保留）、第 0—8 步（每步 2—5 行，带命令）、按需读取索引、A/B/C 交付措辞（压缩为一张小表）。
  - 必须覆盖：手写笔记照片的识读与 `〔?〕` 标注、M/U 编号文件、说话人匿名时的处理、逐字稿超出上下文时先问用户是否分段、不回显逐字稿原文。
  - 删除版式速查表和目录树，`format-spec.md` 与 README 中已有这些内容。
- `references/analysis-guide.md`：设计文档第 6 节第 1—4 步的完整方法，以及第 8 节的评分口径，并为每个维度给一个“扣分写法示例”。
- `content-guide.md`：删除第 6 节“提交用户确认的格式”和第 7 节中关于确认的叙述，其余保留；文首注明“分析方法见 analysis-guide.md”。
- `README.md`：在核心特点中加入两份产物、逐字稿清洗、会议评分；快速开始改为新的四条命令；目录树加入新文件。
- `implementation-notes.md`：记录 v2 的分派方式、`review_schema` 不导入 `build_docx` 的原因、闭环率由脚本覆盖的原因。
- `CHANGELOG.md`：新增 `## [2.0.0] - 2026-12-28`，分为“新增 / 变更（含破坏性：默认不再先确认）/ 已知限制”三部分。
- `release.json`：`version` 改为 `2.0.0`。WorkBuddy 和 OpenAI 的描述与示例中涉及“先给我确认稿 / confirmation draft first”的内容，改为“从逐字稿和手写笔记生成纪要与复盘”的表述。

- [ ] **Step 1: 修改 `tests/test_packaging.py`，并新增 SKILL 体积测试**

```python
self.assertEqual(config["version"], "2.0.0")
self.assertEqual(len(pkg.CORE_FILES), 31)
self.assertIn("scripts/build_review.py", pkg.CORE_FILES)

def test_skill_body_stays_within_token_budget(self):
    text = (ROOT / "SKILL.md").read_text(encoding="utf-8")
    body = text.split("\n---\n", 1)[1]
    self.assertLessEqual(len(body.encode("utf-8")), 7168)
```

- [ ] **Step 2: 运行测试，确认失败**

运行：`python -m unittest tests.test_packaging -v`，预期因版本、数量、体积断言而 FAIL。

- [ ] **Step 3: 按内容要求修改全部文档、`release.json` 与 `CORE_FILES`**

- [ ] **Step 4: 运行完整验证**

依次运行：
1. `python -m unittest discover -s tests -v`，预期全部 OK；
2. `python scripts/package.py --check`，预期显示“发布元数据校验通过”；
3. `python scripts/package.py --output-dir dist`，预期退出码 0。

- [ ] **Step 5: 提交**

```bash
git add SKILL.md references/analysis-guide.md references/content-guide.md references/implementation-notes.md README.md CHANGELOG.md packaging/release.json scripts/package.py tests/test_packaging.py
git commit -m "feat!: rewrite skill SOP for one-pass minutes and review (2.0.0)"
```

---

### Task 7: 验收试跑（不改代码）

**Files:** 无新增文件，结果写进交付说明。

- [ ] **Step 1:** 在临时工作目录放入 `examples/fictional-transcript.txt` 与 `examples/fictional-notes.txt`。派出一个全新的子代理，只告诉它技能目录路径和一句请求：“把这次会议的逐字稿和笔记整理成纪要和复盘”。这样跑 2 次，每次都在全新的空目录中进行。
- [ ] **Step 2:** 逐项核对验收标准，并记录结果：
  - 两次都没有中途提问，都产出了两份 DOCX，`validate_docx` 均通过；
  - 两次总分相差 ≤5 分，等级相同；
  - 对话中没有出现纪要全文。
- [ ] **Step 3:** 若有不达标项，回到对应任务修改 SKILL.md 或 `analysis-guide.md` 的措辞，再重跑本任务；如果需要改代码，按 TDD 补测试后再改。全部达标后，把两次的总分、等级和摘要记入最终交付说明。
