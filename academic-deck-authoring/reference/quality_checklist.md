# 质量检查清单（对照 rubric）

评分维度（题目原题 100 分 + GitHub 公开链接 5 分）：实际效果 40（完成度 15、正确性 15、
完整性 5、可核验性 5）、使用增益 25、创新增益 15、可靠体验 10、生态贡献 10。本 Skill 把
可本地验证的部分做成硬检查（`validate.py`），其余靠流程与记录支撑。

## A. 实际效果 40

| 检查点 | 本 Skill 落点 | 自检证据 |
|---|---|---|
| 任务完成度：按 workorder 交付可打开的演示稿、页数、页序、每页叙事角色、讲稿、导出件 | `discover.py` 解析 workorder；`build_deck.py` 按页序建/改/删/排；`O01–O05` 校验 pptx、页数、标题/要点落地、备注；`export_pdf.py` 产 PDF | selfcheck：8/8 页、6/6 页、备注齐全、PDF 合法 |
| 正确性：页面数字/图注/引用编号与论文一致，无编造/取整 | `extract_sources.py` 建数字语料与图注表；`P10` 来源可解析、逐字引文存在；`P11` 数字必须在语料中；`P12` 图/表号必须存在；不生成假图/假曲线（`O07`） | selfcheck 负例：编造 `0.97`、编造引文、缺失来源全部被拒 |
| 完整性：论文主线、页结构、图表引用、讲解逻辑、模板约束、导出渲染六类 | 生成模板建议页序 + 角色枚举；`P07/P08/P12`；`inspect_deck.py` 核模板；`O06` 核版式/尺寸继承；`O08` 核 PDF | 合成案例：Title Slide + Title and Content + 图页 + limitations + conclusion |
| 可核验性：源文件、页级金标准、导出件、逐页 diff、日志和版本记录 | `content_map.json`（每页 claims→refs、visual 出处、版式）；`change_log.json/.md`（每页 op/原页号/原题/新题/理由）；`build_report.json`（版式、ops、警告、sha）；`time_plan.json`；`exceptions.json`；`result.json` | 自检断言 `content_map` 8 条、`change_log` ops 顺序与去页记录 |

## B. 使用增益 25

- **质量增益**：先取证再排页；每页一个主张 + 可溯源数字；主图页带真实图注与出处；限制/结论
  边界单独成页；讲稿含转场与受众提示。基础 Agent 常见的「摘要段落整段塞进框」「数字抄错」
  「占位图」被硬门禁拦住。
- **效率增益**：`probe → discover → extract → inspect → plan → validate → build → export →
  finalize` 一条命令链；模板版式自动匹配、编辑稿按 `source_slide` 复用，不必重排整份 deck；
  一次校验就指出前 8 条问题与修法，减少导出复查轮次。
- **增益可验证性**：同一 workorder 下基础 Agent 与本 Skill 的产物用同一 `validate.py` 口径
  打分（P01–P15 / O01–O15）；`selfcheck.py` 用合成案例证明流水线可复跑；`change_log` 让
  作者能逐页复核人工修改量。本地没有隐藏案例分数，**不编造平台分数**。

## C. 创新增益 15

- **新增能力**：`slide_plan.json` 的页级主张/证据/时间/版式模型；`source_slide` + `op` 的
  keep/replace/insert/delete 定点编辑语义（保留母版/版式/非文字形状）；数字—图注—引文
  三方溯源校验；编辑模式未引用页自动删除并留痕。
- **方法改进**：workorder 归一化（模式/页数/时长/受众/合约字段）→ 抽取（段落/数字/图注/
  参考文献）→ 计划（角色/时间/证据）→ 构建（模板槽位/局部替换/重排）→ 校验（硬门禁）→
  组装（content_map/change_log/compliance/exceptions）→ 自校验反馈环。
- **创新边界**：不是 PPT 软件、不做统计绘图算法、不做论文精读/润色；与通用「LLM 直接生成
  Markdown 幻灯」相比，本 Skill 交真实可编辑 PPTX、继承模板、保留逐页证据并能在原稿上
  做可回退的局部修改。相对模板填充工具，它多了证据门禁、时间预算、编辑追溯与降级记录。

## D. 可靠体验 10

- 触发与易用：frontmatter 中英文触发词；Step 0–9 命令可直接复制；异常表覆盖缺模板、无起始稿、
  扫描稿、缺图、无 python-pptx、无 LibreOffice、文本放不下、页数不符、未知契约字段。
- 稳定性：只用标准库 + python-pptx；不联网；构建失败保留已写产物的最佳版本；`finalize.py`
  自校验并诚实设置 `status`；重复运行结果确定（无时间戳）。
- 异常处理：`discover.py` 模式降级并 warning；`build_deck.py` 无图/无表时 caption-only；
  `export_pdf.py` 文本兜底且 `status=partial`；`validate.py` 给出精确修法。

## E. 生态贡献 10

- 文档：本 Skill + `input_contract.md` + `slide_plan_schema.md` + 本清单 + `troubleshooting.md`。
- 可复用：脚本可独立运行（`--input/--work/--out` 可改）；`selfcheck.py` 生成合成模板/
  起始稿/论文/数据并回归 52 项；`examples/` 提供合成输入与示例输出（仅文本）。
- 分享：公开 GitHub 仓库（见 `GITHUB_URL.txt`），目录内即本作品；模板与二进制示例不在包内，
  需要真实案例或 selfcheck 在 work/ 生成。

## 逐项检查表（交付前打勾）

- [ ] `workorder.json` 的 mode/页数/时长/受众/语言与原始 workorder 一致（不是 task.md 的通用数字）。
- [ ] `slides` 数量 = 目标页数；编辑模式下没有重复 `source_slide`；解释每个 `keep/replace/insert`。
- [ ] 每页标题是主张；要点 ≤5 条、每条 ≤120 字符（硬上限 7 / 220）。
- [ ] 每个内容页有 `source_refs`；每个数字在 `corpus.txt` 中存在；没有 `allow_numbers` 兜底。
- [ ] 图/表 `source` 与真实 caption 一致；无图时只放图注并接受 `FIGURE_OR_TABLE_ASSET_UNAVAILABLE`。
- [ ] 每个非标题/章节页有 `notes`；讲稿不新增材料外数字。
- [ ] `time_plan` 总和≈`duration_min`（±8%）；超时先压要点或调时间，不删页数。
- [ ] `validate --stage plan` fail=0；`finalize` 后 `validate --stage output` fail=0。
- [ ] `result.json` 含 `output_contract` 全部键 + case_id；`status` 与 `exceptions` 一致
      （PDF 兜底/缺图/扫描稿 → partial 并记录）。
- [ ] 输出目录有 `presentation.pptx`（能打开、页数正确、版式继承）与 `presentation.pdf`（%PDF 开头）。
- [ ] 若使用模板：版式全部来自模板；起始稿的母版/主题/画布尺寸未变；`build_report` 记录版式。
- [ ] Skill 包内无 png/pdf/pptx/docx 等二进制（仅 .md/.py/.json/.txt/.csv/.yaml/.yml/.svg）。
