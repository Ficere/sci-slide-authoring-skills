# `slide_plan.json` Schema 与语义

写在工作目录 `/app/work/slide_plan.json`。`build_deck.py`、`validate.py`、`finalize.py` 只读它
（以及 workorder/抽取结果），不读你的自然语言旁白。**先读 workorder，再写 plan。**

## 顶层

```json
{
  "meta": {
    "case_id": "CASE-001",
    "mode": "generate",                      // generate | edit（与 workorder 一致）
    "target_slide_count": 8,
    "audience": "lab meeting / funding reviewers",
    "duration_min": 10,
    "language": "en",                        // zh | en | bilingual
    "template": "/input/artifacts/target-template.pptx",
    "base_deck": null,                       // 编辑模式填 /input/artifacts/starting-deck.pptx
    "globals": {"page_numbers": true, "footer_text": ""},
    "allow_numbers": [{"value": "80", "reason": "0.82 rounded? 仅在有出处时使用"}],
    "exceptions": [{"code": "ASSUMPTION", "severity": "info", "message": "workorder 未写页数，按 8 页"}]
  },
  "slides": [ ... ]
}
```

`meta.template` / `meta.base_deck` 缺省时用 workorder 的路径。`allow_numbers` 是**最后手段**：
列出的数字会跳过源语料匹配，但 validation 会 `P11b_allow_numbers` warning 并有记录；不要用它
绕过编造数字。

## slides 条目

| 字段 | 类型 | 说明 |
|---|---|---|
| `role` | string | `title`、`question`、`background`、`methods`、`results`、`figure`、`table`、`discussion`、`limitations`、`conclusion`、`references`、`outline`、`section`、`acknowledgements`、`other` |
| `title` | string | ≤140 字符；中文标题约 30 字内；写「主张」而不是「主题」 |
| `subtitle` | string | 标题页副标题（受众/场合/一句话问题） |
| `bullets` | list | 字符串或 `{text, level?, bold?, refs?}`；建议 ≤5 条、每条 ≤120 字符；硬上限 7 条 / 220 字符 |
| `notes` | string | 讲稿（非标题/章节页必填）；1–3 句，含转场/受众提醒；不写材料外数字 |
| `visual` | object | `{kind: "figure"\|"table"\|"image"\|"none", source: "Fig. 1", caption: "...", image: "/input/...png", rows: [[...]]}` |
| `source_refs` | list | 本页来源定位；内容页必填（编辑模式 `keep` 可免） |
| `numbers` | list | 本页出现的数字（校验用；不能替代对文本的逐数字检查） |
| `quotes` | list | 逐字引文（≥12 字符，必须出现在 `work/corpus.txt`），用于证明精确引用 |
| `time_min` | number | 该页讲解时间；所有页合计≈`duration_min` |
| `layout` | string/int | 可选；模板版式名（或其子串）或索引；不写则按 role 自动匹配 |
| `op` | string | 生成模式默认 `new`；编辑模式 `keep`/`replace`/`insert`/`delete` |
| `source_slide` | int | 编辑模式：起始稿 1-based 页号；`keep`/`replace` 必填；`insert` 省略 |
| `change_reason` | string | 编辑模式建议填：为什么保留/改写/新增/删除 |

## 版式匹配（`build_deck.py`）

- `title` → 同时有标题+副标题占位符的版式（优先名含 "Title Slide"）；
- `section`/`outline`/`acknowledgements` → 只有标题的版式（优先 "Section Header"）；
- 内容类（`background`/`methods`/`results`/`figure`/`limitations`/`conclusion`/`references`）→
  标题+正文占位符的版式（优先 "Title and Content"，其次 "Two Content"）；
- `layout` 显式指定时按名字（精确→子串→索引）查找；不存在则回退自动匹配（validation 会
  检查最终 slide 的 layout 是否属于模板/起始稿）。

## 生成 vs 编辑语义

**生成（generate）**
- 打开 `target-template.pptx`；`keep_template_slides=false`（默认）时移除模板预置示例页，
  然后按 `slides` 顺序用模板版式新建。
- 标题→标题占位符；有副标题→副标题占位符；`bullets`→正文占位符（没有则文本框）；
  `visual.image`→等比图片（有要点时正文占位符缩到 52% 宽，图片放右侧）；`visual.rows`→可编辑表格；
  只有 caption 时→底部图注；`notes`→备注；自动页码/页脚。

**编辑（edit）**
- 打开 `base_deck`；`slides` 是**最终页序**。
- 有 `source_slide`：复用该页的 slide XML（保留版式、母版、图表/图片等非文字形状）。
  - `keep`：不改内容（可更新 `notes` 与 `change_reason`）；
  - `replace`：只重写标题/副标题/正文（`bullets: []` 清空正文）；未提供的字段保持原样。
- 无 `source_slide`：`insert`/`new`，用匹配版式新建并放到该位置。
- 未被任何条目引用的起始稿页会被删除（`build_report.dropped_base_slides`）并写入 change log；
  每个 `source_slide` 只能引用一次。
- 删除页、插入页、改写页都要在 `change_reason` 写明受众/时长/叙事理由。

## 来源定位写法（validation 解析器）

| 写法 | 解析 |
|---|---|
| `P12`、`S1#P12` | `structure.json` 的段落 P12（`S1#` 前缀可选） |
| `Fig. 2`、`Figure 2`、`Table 1` | `captions.json` 中存在的图/表注 label |
| `R3`、`[3]` | `references.json` 的 id 或 label |
| `§Methods`、`Methods` | 章节标题（唯一/子串匹配） |
| `S1 p.3`、`S1` | 来源文件（可选页码不能超过 pages） |
| 逐字片段（≥12 字符） | 必须在 `corpus.txt` 中逐字存在（空白归一化） |

一条也不满足 → `P10_evidence_refs` fail。图 `visual.source` 必须对应真实 caption，否则
`P12_visuals` fail。`visual.image` 不存在/无 `rows` 时不 fail，但会 warning 并记
`FIGURE_OR_TABLE_ASSET_UNAVAILABLE`。

## 数字规则（`P11_numbers`）

- 页面文本（标题、副标题、要点）里的每个数字 token 必须能在 `corpus.txt` 或 `facts.json`
  的数字集合里找到（忽略空白/千分位/尾随零差异）；否则 fail 并列出上下文。
- 结构性数字放行：`Fig. 2`/`Table 1`/`Section 3`/`Step`/`Ref`/`[n]`/`p.`/`page`/`min`/
  `图`/`表`，且图/表号必须真实存在；标题开头 `3.` 之类的编号放行；`allow_numbers` 放行但 warning。
- `p = 0.003`、`n = 48`、`0.82` 等只要源里有即可；不要写源里没有的百分比/四舍五入结果。
- 备注不参与数字校验，但**不要**在备注里引入材料外数字；讲稿只复述页面上的事实。

## 完整示例（生成模式，节选）

```json
{
  "meta": {"case_id": "CASE-001", "mode": "generate", "target_slide_count": 4,
           "audience": "lab meeting", "duration_min": 4, "language": "en",
           "template": "/input/artifacts/target-template.pptx"},
  "slides": [
    {"role": "title", "title": "Sleep and Memory Consolidation",
     "subtitle": "Randomized crossover study", "notes": "Open with the question.",
     "source_refs": ["P1"], "time_min": 0.5},
    {"role": "background", "title": "Why sleep matters for recall",
     "bullets": [{"text": "Prior samples were small.", "refs": ["P4"]}],
     "notes": "One sentence on the gap.", "source_refs": ["P4"], "time_min": 1.0},
    {"role": "results", "title": "Sleep was associated with higher recall",
     "bullets": [{"text": "Recall 0.82 after sleep vs 0.71 after wake.", "refs": ["P6"]}],
     "numbers": ["0.82", "0.71"], "notes": "Read means before the p value.",
     "source_refs": ["P6"], "time_min": 1.5},
    {"role": "conclusion", "title": "Larger multi-site studies are needed",
     "bullets": [{"text": "Sleep was associated with higher recall in this sample.", "refs": ["P8"]}],
     "notes": "Close on the claim boundary.", "source_refs": ["P8"], "time_min": 1.0}
  ]
}
```

## 完整示例（编辑模式，节选）

```json
{
  "meta": {"case_id": "CASE-002", "mode": "edit", "target_slide_count": 3,
           "base_deck": "/input/artifacts/starting-deck.pptx", "duration_min": 3},
  "slides": [
    {"source_slide": 1, "op": "keep", "role": "title",
     "change_reason": "title slide kept unchanged"},
    {"source_slide": 2, "op": "replace", "role": "results", "title": "What the data show",
     "bullets": [{"text": "Recall 0.82 after sleep vs 0.71 after wake.", "refs": ["P6"]}],
     "notes": "Lead with the effect size.", "source_refs": ["P6"], "time_min": 1.5,
     "change_reason": "retitled and condensed for reviewers"},
    {"source_slide": 5, "op": "replace", "role": "limitations",
     "title": "Limitations and claim boundary",
     "bullets": [{"text": "Small single-site sample.", "refs": ["P10"]}],
     "notes": "State limits plainly.", "source_refs": ["P10"], "time_min": 1.5,
     "change_reason": "limitations rewritten for reviewers"}
  ]
}
```

起始稿第 3、4 页未引用 → 会被删除并记入 `dropped_base_slides` 与 change log。
