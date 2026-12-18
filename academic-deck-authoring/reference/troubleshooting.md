# 错误码 / 警告码与修复

## 脚本返回码

| 脚本 | 返回码 | 含义 |
|---|---|---|
| `probe_env.py` | 0 | 总是成功；看 `env_report.json` |
| `discover.py` | 0 | 写 `workorder.json`；warnings 列出降级/缺失 |
| `extract_sources.py` | 0 / 2 | 2 = 没有任何段落（检查输入/PDF 抽取路线） |
| `build_deck.py` | 0 / 2 / 3 | 2 = plan 缺失/起始稿/页号错误；3 = 无 python-pptx |
| `export_pdf.py` | 0 / 2 / 4 | 2 = deck 缺失；4 = `--no-fallback` 且转换失败 |
| `validate.py` | 0 / 2 | 2 = 有 fail；stdout 列出 `Pxx/Oxx` 与修法 |
| `finalize.py` | 0 / 2 | 2 = 最终 `status=failed`（仍有产物可检查） |

## 校验项（`validate.py`）

### 计划阶段 P01–P15

| id | 失败原因 | 修复 |
|---|---|---|
| P01_plan_present | 无 `work/slide_plan.json` 或无 `slides` | 按 `reference/slide_plan_schema.md` 写 plan |
| P02_case_id | plan.meta.case_id ≠ workorder.case_id | 改成 workorder 的 `case_id` |
| P03_slide_count | 非 delete 页数 ≠ `target_slide_count` | 增/删 `slides` 条目或合并要点；不要改 workorder |
| P04_plan_schema | 缺 role/title、TODO/TBD、>7 要点、单条 >220 字符 | 补字段；拆页；压短到 ≤120 字符 |
| P05_notes | 内容页无 `notes` | 每页写 1–3 句讲稿（标题/章节页可免） |
| P06_length（warn） | 标题 >140、要点 >150 或备注 >1500 | 压短；拆页 |
| P07_roles（warn） | 第一页不是 title | 把标题页放到最前 |
| P08_required_sections | workorder 要求的词不在页面/备注中 | 把该词写进对应页标题/要点（自然融入，不硬塞） |
| P09_preserve_strings | `must_keep/must_include` 的文本不在幻灯片中 | 原文保留到对应页 |
| P10_evidence_refs | 来源定位解析失败 / 缺 `source_refs` / `quotes` 不在语料 | 用 P 编号、`Fig. N`、`Table N`、`R#`、`§章节` 或逐字片段；先看 `structure.json` 的真实 id |
| P11_numbers | 页面数字不在语料；或 `numbers` 里声明的数字不存在 | 改成源里的数字；去掉推算/取整；确认不是 `sleep.` 被误判（已修复 `p.` 边界） |
| P11b_allow_numbers（warn） | 用了 `meta.allow_numbers` | 尽量去掉；确有出处的派生数要在 exceptions 说明 |
| P12_visuals | `visual.source` 的图/表号不存在 | 改成真实 caption（`captions.json`） |
| P12_visuals（warn） | 图/表没有可用 image/rows → 只放图注 | 提供真实图片/数据行；否则保留 caption 并接受 exception |
| P13_time | 时间之和 > 时长×1.08；或无 `time_min` | 调 `time_min`；使总和≈`duration_min` |
| P14_edit_sources | `source_slide` 越界/重复/无起始稿页 | 起始稿页号 1..N；每页最多引用一次 |
| P15_language（warn） | workorder 要 zh 但 CJK 很少 | 用目标语言写标题/要点/讲稿 |

### 输出阶段 O01–O15

| id | 失败原因 | 修复 |
|---|---|---|
| O01_deck_exists | 无 `presentation.pptx` 或不是合法 zip/缺 `presentation.xml` | 重跑 `build_deck.py` |
| O02_deck_opens | python-pptx 打不开 | 检查构建错误；不要手改 zip |
| O03_slide_count | deck 页数 ≠ 目标 | 重新对 plan 计数；重跑 build |
| O04_content | deck 标题/要点与 plan 不一致 | 不要手改 pptx 而不同步 plan；重跑 build |
| O05_notes | deck 某些内容页无备注 | 在 plan 补 notes 并重跑 build |
| O06_template | slide layout 不在模板/起始稿中，或画布尺寸变了 | 不要新建版式/改尺寸；用模板版式名；重跑 build |
| O06b_template（warn） | 生成模式没有模板模型 | 确认 workorder 提供了模板；无模板时记录 |
| O07_visuals | deck 图片数 > plan 授权图片数 | 不要手插占位图；把图片路径写进 plan.visual.image |
| O08_pdf | 无 PDF / 不是 `%PDF`（或 fallback warn） | 重跑 `export_pdf.py`；无 LibreOffice 时接受 fallback + partial |
| O09_result | `result.json` 缺字段 | 重跑 `finalize.py`；看 `UNMAPPED_CONTRACT_FIELD` |
| O10_case_id | result.case_id 不一致 | 检查 workorder 与 plan.meta.case_id |
| O11_status | fallback PDF 但 status=ok，或 status 非 ok/partial/failed | 重跑 finalize（会按降级自动设 partial） |
| O12_artifacts | 声明的 editable_source/export_artifact 不存在 | 确认文件名 `presentation.pptx`/`presentation.pdf` 在 `/app/output` |
| O13_content_map | content_map 为空 | 重跑 finalize；确认 plan 有 slides |
| O14_compliance | compliance_checks 为空 | 重跑 finalize（内部会校验） |
| O15_exceptions | exceptions 不是 list | 重跑 finalize；不要手工写非列表 |

## 异常码（`exceptions.json` / `result.exceptions`）

| code | 触发 | 处置 |
|---|---|---|
| `PDF_TEXT_FALLBACK` | 无 LibreOffice/unoconv，PDF 为文本兜底 | `status=partial`；用 PowerPoint/LibreOffice 打开 pptx 检查版式；安装 soffice 后重跑 |
| `TEMPLATE_MISSING` | 模板不存在或不是 pptx | 用默认模板建稿并记录；尽量用真实模板 |
| `TEMPLATE_SLIDES_REMOVED` | 生成模式移除了模板自带示例页 | info；若 workorder 要求保留则 `keep_template_slides=true` |
| `FIGURE_OR_TABLE_ASSET_UNAVAILABLE` | 图/表无 image/rows，只放 caption | 提供真实图/数据；或保留 caption + 说明 |
| `SCANNED_PDF` | PDF 每页文字过少 | 人工核对或 OCR 后重跑；不要把猜测当事实 |
| `SOURCE_EXTRACTION_WARNING` | 某源文件抽取失败/为空 | 检查文件；在 exceptions 说明缺了哪份 |
| `TEXT_OVERFLOW_RISK` | 标题/要点过长 | 压短或拆页 |
| `ALLOWED_NUMBER` | 用了 `allow_numbers` | 删掉或写清出处/推导 |
| `VISUAL_CAPTION_ONLY` | 图/表只有 caption | 同 `FIGURE_OR_TABLE_ASSET_UNAVAILABLE` |
| `TIME_BUDGET_WARN` | 时间过短/未分配 | 调 `time_min` |
| `LANGUAGE_WARN` | 语言与 workorder 不符 | 改为目标语言 |
| `SLIDE_COUNT_UNSPECIFIED` | workorder 没写页数 | 在 `meta.exceptions` 写假设；交付合理页数 |
| `UNMAPPED_CONTRACT_FIELD` | `output_contract` 有未知键 | 在 `plan.meta` 加同名键或接受 null 并说明 |
| `ARTIFACT_MISSING` | 缺 pptx 或 pdf | 重跑 build/export/finalize |
| `E_PPTX_LIBRARY_MISSING`（脚本 stderr） | 无 python-pptx | `python3 -m pip install --quiet python-pptx`；仍失败用 harness office 工具且如实记录 |
| `E_BASE_DECK_MISSING` | 编辑模式找不到起始稿 | 改 generate 模式或修正 workorder 路径 |
| `E_BAD_SOURCE_SLIDE` / `E_DUPLICATE_SOURCE_SLIDE` | 编辑 plan 的 source_slide 越界/重复 | 修正页号；每页只引用一次 |

## 常见现象

- **把 task.md 的「3 个固定案例」当成 3 页**：discover 只从 workorder/case 指令取页数；若仍然
  不对，手动检查 `work/discovery.json` 的 `target_slide_count` 与 `slide_count_source`。
- **模板有示例页导致页数多出来**：生成模式默认移除；若 workorder 要求保留，设
  `meta.keep_template_slides=true` 并自行把示例页算进页数。
- **图片没有插入**：确认 `visual.image` 是绝对路径且文件存在；PDF 抽图需 `extract_sources.py
  --extract-images` 且环境有 PyMuPDF；否则把输入里的图片路径填进 plan。
- **PDF 只有文字没有版式**：环境无 LibreOffice；这是诚实的兜底，`status=partial`。不要声称
  已完成渲染；如果 harness 有 office 工具，可把真实渲染的 PDF 放到 `/app/output/presentation.pdf`。
- **表格乱码/太宽**：plan 的 `rows` 用短文本；列数 ≤5、行数 ≤8；超宽时拆页或改用要点。
