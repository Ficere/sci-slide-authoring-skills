# 输入契约与 workorder 解析

## 运行时布局（以实际读取为准）

```
/input/
  case.json                     # case_id、task_instruction、output_contract（dict 或 list）
  task.md                       # 通用题面；不要用其中的示例数字当页数/时长
  material.json / 其它材料       # 论文 PDF/DOCX/MD/TXT、CSV/TSV、JSON、图、表格
  artifacts/
    slide-workorder.json        # 本案例的硬约束（模式、页数、时长、受众、语言、模板、起始稿）
    target-template.pptx        # 真实母版/版式模板
    editing/starting-deck.pptx  # 或 artifacts/starting-deck.pptx（编辑/改编模式）
/app/work/                      # 中间产物（可写）
/app/output/                    # 最终交付（可写）
```

`discover.py` 会递归查找 `*workorder*.json`、`case.json` 与 `.pptx`，不依赖上图的固定目录名：
- 模板：文件名含 `template` 的 pptx，或 workorder 里 `template*` / `master*` 字段指定的路径；
- 起始稿：文件名/路径含 `starting`、`base-deck`、`adaptation`、`source-deck`、`to-edit`
  或位于 `editing/` 下，或 `base_deck` / `starting_deck` 字段指定；
- 显式路径既支持绝对路径也支持相对 `/input` 的路径。

## workorder 字段（`discover.py` 归一化后）

| 归一化键 | 来源字段（任意层级，大小写不敏感） | 说明 |
|---|---|---|
| `mode` | `mode` / `operation` / `task_type` / `intent` / `action`；或指令文本 | `generate` 或 `edit`；显式字段优先；若只有起始稿+编辑措辞则为 edit；edit 但缺起始稿会降级 generate 并 warning |
| `target_slide_count` | `slide_count` / `total_slides` / `target_slide_count` / `num_slides` / `pages`；指令文本 `N slides/pages` / `共 N 页` | 最终 deck 必须正好这么多页（非 delete 条目数） |
| `duration_min` | `duration_min` / `minutes` / `time_limit_min` / `duration`；指令 `N min/分钟` | 演讲时长；各页 `time_min` 之和不应超过约 108% |
| `audience` | `audience` / `target_audience` / `listeners`；指令 `audience: ...` | 写进标题页/讲稿与 plan.meta |
| `language` | `language` / `lang` / `locale`；指令含中文→zh；`bilingual`→bilingual | 默认 en |
| `template_path` | workorder 中 `.pptx` 路径或发现逻辑 | 生成模式建页模板；编辑模式用于核对版式 |
| `base_deck_path` | `base_deck` / `starting_deck` 等或发现逻辑 | 编辑模式起始稿 |
| `inherit_template` | `template_inheritance` / `inherit_master` / `preserve_template` | 默认 true |
| `keep_template_slides` | `keep_template_slides` / `retain_template_slides` | 默认 false（生成模式清掉模板示例页） |
| `preserve_rules` | `source_preservation` / `preserve` / `fact_policy` | 原文保留规则，写入 plan 与 compliance 说明 |
| `preserve_strings` | `must_keep` / `must_preserve` / `required_text` / `must_include`（list） | 这些文本片段必须出现在最终幻灯片文本中 |
| `required_sections` | `required_sections` / `must_cover` / `required_slides` / `sections` / `topics` | 这些词必须出现在幻灯片或备注里 |
| `output_contract_fields` | `output_contract`（dict 键或 list） | `result.json` 必须包含的根字段；默认 7 个公开字段 |

**优先级**：显式 workorder 字段 > case.json 同名字段 > 指令文本正则 > 默认值。
不要把 `task.md` 通用描述（如「3 个固定案例」「5 个方向」）解析成页数/时长。

## 输出契约（`/app/output/result.json`）

默认公开字段（来自 `resources/example-input.json` 的 `output_contract`）：

| 字段 | 本 Skill 的值 |
|---|---|
| `case_id` | 原样保留 workorder/case.json 的 case_id |
| `status` | `ok` / `partial` / `failed`（按实际降级与校验结果） |
| `editable_source` | `presentation.pptx` |
| `export_artifact` | `presentation.pdf` |
| `content_map` | 列表：每页 role/title/claims（含 refs）/visual/来源/版式；另写 `content_map.json` |
| `compliance_checks` | 校验项列表（id/check/status/detail）；另写 `compliance_checks.json` |
| `exceptions` | 降级/缺口/人工确认项列表；另写 `exceptions.json` |

`finalize.py` 的同义词映射（大小写不敏感）：
`presentation|deck|editable_presentation|pptx|slide_deck` → editable_source；
`pdf|export|rendered_pdf|export_pdf|pdf_export` → export_artifact；
`slide_plan|plan` → `slide_plan.json`；`presentation_plan` → `presentation_plan.md`；
`evidence_map|claim_source_map|sources|source_map|provenance` → content_map；
`change_log|changes|version_records|revision_log` → change_log；
`time_plan|timing|timing_plan|time_budget` → time_plan；
`compliance|checks|validation|constraint_checks` → compliance_checks；
`uncertainty|limitations|issues|degradations` → exceptions；
`speaker_notes|notes` → 每页备注列表；`export_report|render_check` → 导出报告；
`template|template_path` → 模板相对路径；`base_deck` → 起始稿相对路径。
其他键：先查 `plan.meta[key]`，再查 `slide_count/audience/duration_min/language`，否则设为
`null` 并记 `UNMAPPED_CONTRACT_FIELD`（可在 `plan.meta` 放同名键自行补齐）。

## 记录要求

每页至少保留：承担角色、主张（标题/要点）、讲稿、来源定位；编辑模式还要保留：原页号、
操作（keep/replace/insert/delete）、变更理由；产物保留：源 pptx、PDF、构建报告、异常清单。
