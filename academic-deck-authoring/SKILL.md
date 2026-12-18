---
name: academic-slide-deck-authoring
description: 把论文/研究材料与真实 PPTX 模板做成可编辑学术汇报——按 workorder 的模式（从模板生成，或在起始稿上改编）、目标页数、受众、时长、语言与模板继承要求，抽取论文主线、逐页主张、图表引用和可溯源数字，产出 presentation.pptx + PDF + 页级证据映射 + 时间/合规/变更记录 + result.json；支持定点编辑（保留母版、版式与未改页面）、按模板槽位填充、局部替换、插入/删除/重排、讲稿备注与导出校验，并对缺图、扫描稿、无渲染器等如实降级。Triggers: academic presentation generation and editing, paper to slides, template-based PPTX, edit/adapt an existing slide deck, speaker notes, claim-source mapping, 学术 PPT 生成与编辑, 论文转汇报, 改编已有演示稿, 模板继承, 页级证据映射.
---

# 学术演示稿生成与编辑：先取证，再排页，再按模板成稿

把一个真实的 PPTX 模板（或一份已有演示稿）和一篇论文/研究材料，变成**能打开、能继续编辑、
每页都有出处**的学术汇报。难点不在把段落塞进文本框，而在**取舍、重排和克制**：

- 先读输入里的真实文件（论文、材料、模板、起始稿、workorder），不按文件名或领域标签猜测内容。
- 先定叙事（每页只承担一个角色、一个主张），再定页序与时间，最后才填模板槽位。
- 页面上的每个数字、图号、表号、引文都必须能回指材料；找不到出处就不写。
- 不伪造图片/曲线/占位图；没有可用的图就保留图注与出处并记录异常。
- 不改母版、主题、版式；编辑已有稿时，未涉及的页面保持原样，改动逐页留痕。

## 何时使用

- 输入包含 `case.json` / `task.md` / `slide-workorder.json`，以及论文 PDF/DOCX/MD、图/表、
  `target-template.pptx`（生成模式）或 `starting-deck.pptx` / `editing/` 下的起始稿（编辑/改编模式）。
- 要求交付**真实可编辑**的 `presentation.pptx`（不是大纲、不是 Markdown 幻灯）、PDF 导出、
  页级证据映射、讲稿/备注、模板合规检查与版本/变更记录。
- 要求把已有 deck 改成另一个受众/时长/页数（编辑模式），同时保留模板风格和未改页面。
- 英译触发词见 frontmatter。**不适用**：只需写论文（用写作类 Skill）、只需重画统计图（用绘图类
  Skill）、或要求从零设计全新视觉主题（本 Skill 继承给定模板，不重造母版）。

## 不变量（违反即返工）

1. **事实只来自输入**：数字、单位、样本量、图注、表号、引文只抄材料（允许正确换算/合并，
   但换算结果必须来自材料已有数值；任何材料外数字都不得上页）。不改写事实、不按印象取整。
2. **模板继承**：生成模式所有页面使用 `target-template.pptx` 的 `slide_layouts`；编辑模式保留
   起始稿的母版/版式/主题，替换只改文字占位符（和显式要求的视觉），不动模板与其它页面。
   `build_deck.py` 不修改母版、主题、版式 XML；只增删/改 slide 与局部形状。
3. **页级可追溯**：每页（除标题/目录/致谢）至少有一个可解析的来源定位（`P12`、`Fig. 2`、
   `Table 1`、`§Methods`、`R1`、`S1 p.3` 或语料中逐字存在的引文片段）；每个关键数字都能在
   源材料语料中找到。
4. **不伪造视觉**：图片只用输入提供的图或在 `work/figures/` 由真实 PDF 抽出的图；表格只在
   plan 提供 `rows`（来自真实数据表）时生成；否则只放图注/表注并记 `FIGURE_OR_TABLE_ASSET_UNAVAILABLE`。
5. **可编辑与诚实**：必须交付 `presentation.pptx` + `presentation.pdf`；无渲染器时允许
   `export_method=fallback_text_pdf`，但必须 `status=partial` 并在 `exceptions` 里说明，
   不得声称已完成真实版式渲染。
6. **页数与时长是硬约束**：最终页数 = workorder 的 `slide_count`/`total_slides`（或明确的
   `target_slide_count`）；讲稿时间之和不得明显超出 `duration_min`。
7. **Skill 包只含文本**：本 Skill 目录不携带 png/pdf/pptx/docx 二进制；示例输入/输出只留
   JSON/MD/CSV 文本，模板与演示稿在运行时由真实案例提供（或 `selfcheck.py` 在 work/ 生成）。
   运行时 `/app/output` 可以（也应该）产出二进制 pptx/pdf。

## 运行契约（以 `/input` 与 `/app/output` 为准）

- Skill 挂载 `/skills/weekly-skill`；输入 `/input`：`case.json`、`task.md`、材料（论文 PDF/DOCX/
  MD/TXT、CSV、图片）、`artifacts/slide-workorder.json`、`target-template.pptx`、
  编辑模式另有 `starting-deck.pptx`（或 `editing/` 目录）。工作目录 `/app/work`，
  最终结果写到 `/app/output`。
- 预算：**64 次模型请求、900 秒、每次回复 16384 tokens**；3 个固定隐藏案例，每个案例独立运行。
  先保存可交付的早期版本，再增量完善（不要等完美才写文件）。
- 输出根字段来自输入 `case.json` / workorder 的 `output_contract`。公开接口示例的默认字段：
  `case_id, status, editable_source, export_artifact, content_map, compliance_checks, exceptions`。
  **永远以实际读取到的 `output_contract` 为准**；`result.json` 必须包含它的每个键与 `case_id`，
  值为 `null` 的字段要在 `exceptions` 里说明。`finalize.py` 会自动保留未知字段并按同义词填充。
- 依赖：Python 3；`python-pptx`（构建/检查 deck，必需）、可选 `python-docx`/`PyMuPDF`/`pypdf`/
  `pdfplumber`/`Pillow`；`soffice`/`libreoffice`（真实 PDF 导出）。全部有探测与降级路线。
- 资源限制（Skill 包）：≤50 个 UTF-8 文本文件、单文件 ≤500KB、总计 ≤2MB、无符号链接；
  **不要**把模板/示例 pptx/pdf 放进 Skill 目录。

## 命令约定

```bash
SKILL=/skills/weekly-skill; W=/app/work; O=/app/output; IN=/input
mkdir -p "$W" "$O"
PY=python3   # 若系统 python3 无 python-pptx：尝试 `$PY -m pip install --quiet python-pptx`
```

### Step 0 — 环境探测（先跑，记下路线）

```bash
$PY "$SKILL/scripts/probe_env.py" --work "$W"
```

读 `$W/env_report.json` 的 `python_pptx`、`docx`、`pdf_text_route`、`pdf_export_route`、`fonts`。
`python_pptx=false` 时先 `python3 -m pip install --quiet python-pptx`（若网络不可用，记录
`E_PPTX_LIBRARY_MISSING`，可借助 harness 的 office 工具建 deck，但不得伪造 pptx）；无
LibreOffice 时 `export_pdf.py` 走文本兜底 PDF（后续 `status=partial`）。

### Step 1 — 发现输入、解析 workorder（唯一的约束事实源）

```bash
$PY "$SKILL/scripts/discover.py" --input "$IN" --work "$W"
```

输出 `$W/workorder.json` + `$W/discovery.json`；**先读一遍**，确认：
- `mode`：`generate`（用模板生成）或 `edit`（在起始稿上改编，保留母版/版式，按 plan 重排）；
- `target_slide_count`、`duration_min`、`audience`、`language`；
- `template_path` / `base_deck_path`、`inherit_template`、`keep_template_slides`；
- `preserve_strings`（必须保留的文本片段）、`required_sections`、`output_contract_fields`；
- `warnings`（例如 workorder 没写页数/时长、模式被降级）。

不要用 `task.md` 里的通用数字（如「3 个固定案例」）当页数；只信任 workorder/case 的字段与
指令文本。若 workorder 确实没给页数，在 `plan.meta` 写明假设并在 `meta.exceptions` 里记一条。

### Step 2 — 抽取材料（可定位的段落、数字、图表注、参考文献）

```bash
$PY "$SKILL/scripts/extract_sources.py" --input "$IN" --work "$W" --extract-images
```

产出：`sources.json`、`structure.json`（段落 `P1..`、章节、页/节定位）、`facts.json`（每个
数字的原文/上下文/出处）、`captions.json`（`Fig. N` / `Table N` 图注与候选图）、
`references.json`（`R1..` 与 DOI）、`corpus.txt`、`figures/`（若 PDF 可抽图）。
**通读 `structure.json` 与 `captions.json`**（论文长时可按章节抽样读 `corpus.txt`），
标出：研究问题、方法 1 页能讲清的最小集合、3–5 个结果数字、主图/主表、限制、结论边界。
材料是扫描 PDF 或抽取失败时，`warnings` 会指出；把缺失信息写进最终 `exceptions`，不要补造。

### Step 3 — 看清模板与起始稿

```bash
$PY "$SKILL/scripts/inspect_deck.py" --work "$W"
```

读 `template_model.json` / `base_deck_model.json`：画布尺寸、版式名与占位符、主题字体、
起始稿每页的版式/标题/正文/备注。模板通常含 `Title Slide`（标题+副标题）、`Section Header`、
`Title and Content`、`Two Content` 等；`build_deck.py` 会按 `role` 自动选最合适的版式，
也可在 plan 里用 `"layout": "版式名"` 显式指定（必须存在于模板/起始稿）。

### Step 4 — 写 `$W/slide_plan.json`（这是本 Skill 的核心智力工作）

完整 schema 与示例见 `reference/slide_plan_schema.md`。要点：

- `meta`：`case_id`（与 workorder 一致）、`mode`、`target_slide_count`、`audience`、
  `duration_min`、`language`、`template`、`base_deck`（编辑模式）、`globals.page_numbers`、
  可选 `footer_text`、`allow_numbers`（仅用于有明确出处的派生数，需写理由）、`exceptions`。
- `slides`：**最终页序**。每页：`role`（`title|question|background|methods|results|figure|
  table|discussion|limitations|conclusion|references|outline|section|other`）、`title`（≤140
  字符，主张句而非主题词）、`subtitle`（标题页）、`bullets`（对象数组，建议 ≤5 条、每条 ≤120
  字符；可带 `level`、`refs`）、`notes`（讲稿：本页怎么讲、转场、对受众的提醒，1–3 句）、
  `visual`（`kind`、`source`、`caption`、`image`、`rows`）、`source_refs`、`numbers`、
  `time_min`、`layout`（可选）、`quotes`（可选逐字引文，必须能在语料中找到）。
- **生成模式**：按页序新建，全部用模板版式；`op` 默认 `new`。
- **编辑模式**：`slides` 是最终顺序；`source_slide`（1-based 起始稿页号）+ `op`：
  - `keep`：保留该页原内容（可只更新 `notes`/`change_reason`）；
  - `replace`：保留该页版式/非文字形状，重写 `title`/`bullets`（`bullets: []` 会清空正文）；
  - `insert`/`new`：用版式新建一页并插入该位置；
  - `delete`：等价于不在 `slides` 中引用（未出现的起始稿页会被删除，记入 `dropped_base_slides`）。
  每个 `source_slide` 只能引用一次；不要重复引用同一页。被删/被改页写 `change_reason`。
- **证据定位**（`source_refs`，也在 bullet 的 `refs` 里写更细的出处）：
  - `P12` / `S1#P12` 段落；`Fig. 2` / `Table 1` 图表注；`R1` 或 `[1]` 参考文献；
  - `§Methods` 或章节名；`S1 p.3` 来源页；或一段在材料中逐字出现的引文（≥12 字符）。
  - 解析器只认这些形式与逐字片段；**不要编造定位**（如不存在的 `Fig. 7`、`P999`）。
- **数字**：页面文本里出现的每个数字都要在源语料中能匹配到（`0.82`、`48`、`p = 0.003` 等）。
  图号/表号/章节号/参考文献编号/时间分钟数按结构处理。不要写「约 80%」这类新数字；要转换
  单位或百分比时，确保材料里已有该数值，否则不要上页。`numbers` 只是显式声明，不是免检牌。
- **视觉**：`visual.source` 写真实图号（如 `Fig. 1`），`caption` 写图注（可照抄），`image`
  写输入提供的图片路径或 `work/figures/...`（`extract_sources.py --extract-images` 生成）。
  若只有图注没有图/数据：仍可保留 caption，但 validation 会 warning，finalize 记
  `FIGURE_OR_TABLE_ASSET_UNAVAILABLE`；不要找占位图，也不要让模型画曲线。
- **讲稿**：每个非标题/章节页都要写 `notes`（validation 硬检查）。备注里不要新增材料外数字。
- **时间**：为每页给 `time_min`，总和≈`duration_min`（±8%）；标题页 0.3–1 min，结果/图页可多些。
- **页数**：`slides`（非 delete）数量 = `target_slide_count`，否则 validation 失败。

生成模式的叙事模板（可按材料调整）：title → question/background → methods（1 页）→
results（1–2 页，每页 1 个主张 + 1 个数字）→ figure（主图 + 图注 + 出处）→ limitations →
conclusion（结论边界 + 下一步）。编辑模式按 workorder 的受众/时长调整：保留页只动必要的，
替换页逐条对照原稿，新增页承担原稿缺失的角色（如 limitations）。

### Step 5 — 计划自检（硬门禁，先过再建稿）

```bash
$PY "$SKILL/scripts/validate.py" --work "$W" --out "$O" --stage plan
```

检查：case_id、页数、标题/要点长度与占位符、讲稿、来源定位可解析、逐字引文存在、数字可溯源、
图表注存在、时间预算、编辑模式 source_slide 合法、语言。失败会列出 `Pxx` 与修法；修到
`fail=0`（warnings 可以保留，但要知道它们会进 exceptions）。

### Step 6 — 按模板/起始稿建 `presentation.pptx`

```bash
$PY "$SKILL/scripts/build_deck.py" --work "$W" --out "$O"
```

- 生成模式：打开 `target-template.pptx`，默认移除模板自带的示例页（除非 workorder 要求保留），
  按 `slides` 顺序在模板版式上新建。
- 编辑模式：打开起始稿，保留被引用页的 XML/版式/非文字形状，按最终顺序重排、插入、删除；
  `replace` 只改文字占位符；`keep` 原样保留。
- 视觉：真实图片等比放入正文区右侧（有要点时把正文占位符缩到 52% 宽）；真实表格（plan 提供
  `rows`）生成可编辑 PPTX 表格；无图/无数据只放图注。
- 自动加页码（优先用模板的页码占位符，否则加小文本框）与可选页脚；写 `build_report.json`。

### Step 7 — 导出 PDF

```bash
$PY "$SKILL/scripts/export_pdf.py" --work "$W" --out "$O"
```

优先 `soffice/libreoffice --headless --convert-to pdf`（真实渲染）；无渲染器时写合法文本兜底
PDF 并记 `export_method=fallback_text_pdf`。不要假造渲染结果；若 harness 提供 office 工具，
也可用它渲染后放到 `/app/output/presentation.pdf` 并在 `result.exceptions` 说明来源。

### Step 8 — 组装结果与自校验

```bash
$PY "$SKILL/scripts/finalize.py" --work "$W" --out "$O"
$PY "$SKILL/scripts/validate.py" --work "$W" --out "$O" --stage output
```

`finalize.py` 会写 `result.json`（含所有 `output_contract` 字段）、`content_map.json`、
`compliance_checks.json`、`exceptions.json`、`change_log.json`/`.md`、`time_plan.json`、
`presentation_plan.md`、`slide_plan.json`，并在内部再跑一次输出校验来保证
`status`/`compliance_checks`/`exceptions` 一致。`status` 规则：
`fail>0 → failed`；无 fail 但有降级/warn（如 PDF 兜底、图注代替图、扫描稿）→ `partial`；
全部通过 → `ok`。第二次 `validate --stage output` 用于确认（应 `fail=0`）。

### Step 9 — 时间不够时的保底顺序

1. 至少写出 3–5 页计划（标题、问题、方法、1 个核心结果、限制/结论），跑 Step 5–8；
2. 保证 `presentation.pptx` + `presentation.pdf` + `result.json` 已存在且 `status` 诚实；
3. 再补图、补讲稿、补来源、调时间。**不要**为了完美而让产物为空。

## 常见异常与处置

| 现象 | 处置 |
|---|---|
| 模板缺失/不是 pptx | 用 `python-pptx` 默认模板建稿，`exceptions` 记 `TEMPLATE_MISSING`，`status=partial`；仍保持页数/来源/备注 |
| 模板版式少/无 Title and Content | `pick_layout` 选标题+正文最接近的版式；若只有空白版式，标题/正文用文本框（仍继承模板母版） |
| 编辑模式但没有起始稿 | `discover.py` 降级为 generate 并 warning；按模板生成，在 `exceptions` 说明 |
| 起始稿页数少于/多于目标 | 用 `insert` 补页或用 `keep/replace/delete` 收页，直到页数=target；未引用页会被丢弃 |
| PDF 扫描/抽不出文字 | `extract_sources.py` warning；可读图但别猜数字；把可确认的图注/标题写入 plan，其他标 "unverified" 并记录 `SCANNED_PDF` |
| 论文只有图注没有图 | 保留图注 + `visual.source`，不插占位图；记 `FIGURE_OR_TABLE_ASSET_UNAVAILABLE` |
| 无 python-pptx | 先 `pip install --quiet python-pptx`；仍失败则保留 plan/content_map/result，并在 `exceptions` 记 `E_PPTX_LIBRARY_MISSING`，不要伪造 pptx |
| 无 LibreOffice | 自动文本兜底 PDF；`export_method=fallback_text_pdf`、`status=partial`、`exceptions` 记 `PDF_TEXT_FALLBACK` |
| 文本放不下 | validation 的 `P06_length` warning → 在 plan 里压缩要点（≤5 条、≤120 字符）或拆页；不要改模板字号 |
| workorder 字段不识别 | 把原始字段保留在 `workorder.json`；`plan.meta` 显式写假设，`exceptions` 记 `ASSUMPTION`；`finalize` 对未映射字段填 null + `UNMAPPED_CONTRACT_FIELD` |
| 页数对不上 | 先查 `work/discovery.json` 的 `target_slide_count` 与来源；改 `slides` 数量而不是改 workorder |
| 输出契约含未知键 | 在 `plan.meta` 里放同名键；或接受 finalize 的 null + exception 并在 `note` 里指向对应文件 |

## 自检（不依赖隐藏案例）

```bash
python3 "$SKILL/scripts/selfcheck.py" --work work
```

在有 `python-pptx` 的环境里本地合成两套案例（生成 8 页 + 编辑 6 页起始稿改 6 页），跑完整
流水线并对：页数、模板版式、标题/要点落地、图片插入、备注、`keep/replace/insert/delete`、
指标（`result.status`、`content_map`、`change_log`、`time_plan`）以及 5 类负例（编造数字、
缺失来源、页数错误、编造引文、缺讲稿）断言。期望 `RESULT: PASS (52/52 checks)`。
合成案例只用于验证流水线，不代表正式隐藏案例，也没有平台分数。

## 文件清单

| 路径 | 用途 |
|---|---|
| `scripts/probe_env.py` | 探测库/转换器/字体，写 `env_report.json` |
| `scripts/discover.py` | 输入清单、workorder 解析、模板/起始稿发现 → `workorder.json` |
| `scripts/extract_sources.py` | PDF/DOCX/MD/CSV/JSON 抽取 → 段落/数字/图注/参考文献/语料 |
| `scripts/inspect_deck.py` | 模板与起始稿的尺寸/版式/占位符/主题/逐页文本 |
| `scripts/validate.py` | `--stage plan` 与 `--stage output` 硬门禁 |
| `scripts/build_deck.py` | 生成/编辑模式构建 `presentation.pptx`（模板继承、重排、插入、删除、图/表、备注、页码） |
| `scripts/export_pdf.py` | LibreOffice 渲染 PDF；无渲染器则文本兜底 PDF |
| `scripts/finalize.py` | 写 `result.json` + 证据/合规/变更/时间/计划文档并自校验 |
| `scripts/selfcheck.py` | 合成生成+编辑案例与负例自检 |
| `reference/input_contract.md` | 输入布局、workorder 字段与优先级、`output_contract` 映射 |
| `reference/slide_plan_schema.md` | `slide_plan.json` 全字段/角色/操作语义与示例 |
| `reference/quality_checklist.md` | rubric 映射与逐项检查清单 |
| `reference/troubleshooting.md` | 错误码/警告码与修复路径 |
| `examples/` | 合成输入与示例输出（仅文本；模板/PPTX 由 selfcheck 在 work/ 生成） |

事实优先于流畅：**说不清出处的句子，宁可删掉。**
