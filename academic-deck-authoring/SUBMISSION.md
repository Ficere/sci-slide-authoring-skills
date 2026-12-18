# 提交说明 — 学术 PPT 生成与编辑（academic-slide-deck-authoring）

GitHub：https://github.com/Ficere/sci-slide-authoring-skills/tree/main/academic-deck-authoring

## 好任务：为什么值得做

科研人员重复把同一篇论文/同一份研究材料「翻译」成幻灯片：组会、开题/中期、答辩、项目评审、
基金申请。难点不是复制段落，而是**取舍与重排**：哪些结果单独占一页、方法压到几条、图 3 和
图 4 谁先出现、10 分钟讲几页、给评审看什么。现有 Agent 的失败很集中：整段塞框、数字抄错或
按印象取整、图注与图上标注对不上、放占位图或凭空画曲线、覆盖模板字体配色、改一页改坏母版
和后面所有页、导出后版式塌/字被替换、多轮修改说不清哪版是交付版、也回不到上一版。

这道题要求交付一个**能被 Agent 调用、在 3 个固定隐藏案例上运行**的 Skill：读真实论文/材料、
真实 PPTX 模板与 workorder（模式、页数、受众、时长、语言、模板继承、来源保留），产出可编辑
演示稿、真实导出件、页级证据映射/讲稿/变更记录与 `result.json`。它的价值在于把「能打开」
变成「讲得清、查得到、改得动、可回退」。

## 好作品：Skill 怎么用

**输入**：`/input/case.json`、`task.md`、材料（PDF/DOCX/MD/CSV/图片）、
`artifacts/slide-workorder.json`、`target-template.pptx`；编辑/改编模式另有起始稿
`starting-deck.pptx`（或 `editing/` 目录）。
**输出**（`/app/output`）：`presentation.pptx`（可编辑、继承模板/起始稿）、`presentation.pdf`、
`result.json`（含全部 `output_contract` 字段 + `case_id`）、`content_map.json`、
`compliance_checks.json`、`exceptions.json`、`change_log.json`/`.md`、`time_plan.json`、
`presentation_plan.md`、`slide_plan.json`。

**关键流程**（命令可直接复制，默认路径 `/input`、`/app/work`、`/app/output`）：

```bash
SKILL=/skills/weekly-skill; W=/app/work; O=/app/output; IN=/input
python3 "$SKILL/scripts/probe_env.py" --work "$W"
python3 "$SKILL/scripts/discover.py" --input "$IN" --work "$W"       # 解析 workorder：mode/页数/时长/受众/模板/起始稿/契约
python3 "$SKILL/scripts/extract_sources.py" --input "$IN" --work "$W" --extract-images
python3 "$SKILL/scripts/inspect_deck.py" --work "$W"                 # 模板版式/占位符/主题/起始稿逐页
# 阅读 work/structure.json、captions.json、template_model.json 后写 work/slide_plan.json
python3 "$SKILL/scripts/validate.py" --work "$W" --out "$O" --stage plan
python3 "$SKILL/scripts/build_deck.py" --work "$W" --out "$O"
python3 "$SKILL/scripts/export_pdf.py" --work "$W" --out "$O"
python3 "$SKILL/scripts/finalize.py" --work "$W" --out "$O"
python3 "$SKILL/scripts/validate.py" --work "$W" --out "$O" --stage output
```

**核心设计**

1. **先取证再排页**：`extract_sources.py` 把材料切成可定位段落 `P1..`、数字事实 `F1..`
   （含上下文/页/节）、图注 `Fig. N`/`Table N`、参考文献 `R1..`，并建 `corpus.txt`。
   `slide_plan.json` 的每页写清 `role/title/bullets/notes/visual/source_refs/numbers/time_min`；
   每个要点可单独带 `refs`。标题写主张句而非主题词；一页一个主张；主图页配真实图注。
2. **生成/编辑双模式**：`discover.py` 归一并解析 workorder（显式字段 > case.json > 指令文本 >
   默认；不会把 task.md 通用数字当页数）。生成模式在模板版式上新建（默认移除模板示例页）；
   编辑模式打开起始稿，`slides` 是最终页序，`source_slide + op` 支持
   `keep`（原样保留，可更新备注）、`replace`（保留版式/非文字形状，只改文字占位符）、
   `insert/new`（按模板版式插入）、未引用页自动删除并记入 `dropped_base_slides` 与 change log。
3. **硬门禁防编造**：`validate.py` 的 P01–P15 / O01–O15 检查页数、字段、标题/要点长度、
   讲稿必填、来源定位可解析（`P12`/`Fig. 2`/`Table 1`/`R1`/`§Methods`/`S1 p.3`/逐字引文）、
   **每个数字必须出现在源语料**、图/表号必须对应真实 caption、逐字引文必须存在、时间预算、
   编辑页号合法性、语言；输出阶段再用 python-pptx 打开 deck 比对页数/标题/要点/备注/版式/
   画布尺寸/图片数，核对 `result.json` 契约字段与 `status` 诚实性。不生成假图/假曲线/占位图。
4. **不要二进制进 Skill 包**：`outputs/` 只含 `.md/.py/.json/.txt/.csv`（examples 也只含文本）；
   模板、PPTX、PNG 只在运行时由真实案例提供或 selfcheck 在 `work/` 生成。
5. **降级如实记录**：无图/无表数据 → 只放 caption 并记 `FIGURE_OR_TABLE_ASSET_UNAVAILABLE`；
   扫描 PDF → warning/`SCANNED_PDF`；无 LibreOffice → 文本兜底 PDF、`export_method=
   fallback_text_pdf`、`status=partial`、`exceptions` 记 `PDF_TEXT_FALLBACK`；无 python-pptx
   → 明确报错并保留计划/证据产物，不伪造 pptx。
6. **省请求的保底路径**：预算 64 请求 / 900 秒；SKILL 明确「时间不够先交 3–5 页可交付版本
   （标题/问题/方法/核心结果/限制），再补图与讲稿」，避免空产物。

**适用条件/边界**：需要真实 PPTX 模板或起始稿；不做统计绘图算法、不做论文精读/润色、不做
PPT 软件；不重造母版/主题/版式；不联网；不编造数据或分数。详见 `SKILL.md` 与 `reference/`。

## 好效果：本地验证与对照证据

**验证方式**：`scripts/selfcheck.py --work work` 在本地合成两套案例（生成 8 页 + 起始稿 6 页
改编为 6 页评审版），真实运行 `probe → discover → extract → inspect → validate plan →
build → export → finalize → validate output`，并做 5 类负例（编造数字、缺失来源、页数错误、
编造引文、缺讲稿）。最终输出：

```
RESULT: PASS (52/52 checks)
```

**生成模式（合成，8 页 / 10 分钟 / 模板 11 版式）**
- `presentation.pptx` 8 页，全部使用模板版式（Title Slide ×1 + Title and Content ×7），画布
  7.5×10 in；模板自带的 1 页示例被移除并记录；每页有讲稿；`Fig. 1` 真实图片插入图页；
  9 个页面数字（48、8、0.82、0.71、0.003 等）全部溯源到论文；`content_map` 8 条；
  `time_plan` 合计 10.0 min；`result.json` 含 10 个契约字段（含非默认 `slide_plan/time_plan/
  change_log`）；无 LibreOffice 时 PDF 为文本兜底，`status=partial` 并记录 `PDF_TEXT_FALLBACK`。
- 负例：加入源里没有的 `0.97` → `P11_numbers` fail；清空来源 → `P10_evidence_refs` fail；
  删一页 → `P03_slide_count` fail；编造引文 → `P10` fail；删讲稿 → `P05_notes` fail。
- 若降级 PDF 兜底被删但状态仍写 `ok` → 输出校验 `O11_status` fail（自检断言）。

**编辑模式（合成，6 页起始稿 → 6 页基金评审版 / 6 分钟）**
- 第 1 页 `keep`（标题页原文保留）；第 2/3/4/5 页 `replace`（背景、方法、结果重写；结果页
  加真实 `Fig. 1`）；第 5 页后 `insert` 新「Limitations and what we do not claim」页；第 6 页
  （References）未引用而删除并记入 `dropped_base_slides=[6]` 与 change log；
  `change_log.entries` ops 顺序 `keep, replace, replace, replace, insert, replace`；
  母版/版式/画布尺寸保持起始稿不变；6 页全部有讲稿。
- 自检断言 52 项全部通过（含上述编辑语义）。

**与基础 Agent 的对照（设计口径，非平台分数）**
- 同一 workorder、同一材料、同一校验口径下，基础 Agent 常见问题（大段抄摘要、数字抄错/
  取整、无来源、占位图、丢讲稿、改坏模板）会分别触发 P04/P10/P11/P12/O05/O06 等 hard fail；
  本 Skill 把这些问题前移到计划阶段拦截，并把每个数字/图注/引文的可解析出处写进
  `content_map` 与 `compliance_checks`，作者可逐页复核。
- 编辑模式用 `source_slide + op` 定点修改并保留未涉及页面/母版，`change_log` 逐页记录
  from→to 与理由，支持回到起始稿重跑；减少重排与复核轮次。
- 本地**没有**平台隐藏案例分数，也**没有**编造对照分数；上面的 52/52 是合成案例的流水线
  与门禁自检。真实质量/增益由平台在 3 个固定案例 × 3 次重复上评定；本包提供可复跑流程、
  可复算校验与完整记录，便于复核。

**本地可复现**
```bash
cd batch/harbor_sweep/ppt-6ad93034
python3 outputs/scripts/selfcheck.py --work work   # macOS 上使用带 python-pptx 的 Python
```

**已知限制**
- 隐藏案例不可见；workorder/case.json 字段可能与本 Skill 的归一化假设不同（`discover.py`
  会给出 `warnings`，`finalize.py` 对未知契约键填 null + exception，可在 `plan.meta` 补充）。
- 版式自动匹配依赖模板含标题/正文占位符；极简模板（只有空白版式）会退回文本框（仍继承母版）。
- PDF 导出依赖 LibreOffice；无渲染器时是合法文本兜底，不代表真实版式效果（`status=partial`）。
- 图片抽取依赖 PyMuPDF/输入自带图片；扫描 PDF 无 OCR，缺字/缺图会明确记录而非猜测。
- 讲稿不做逐句数字校验（模板说明要求不新增材料外数字，由 Agent 遵守）。
- `selfcheck` 在本机用文本兜底 PDF；带 LibreOffice 的环境会得到真实渲染 PDF。
