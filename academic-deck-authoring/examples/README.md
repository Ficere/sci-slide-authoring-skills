# Examples（仅为合成示例，不是正式隐藏案例）

本目录只含**文本**文件：Skill 包不允许携带 png/pdf/pptx/docx 二进制。真实模板
（`target-template.pptx`）、起始稿（`starting-deck.pptx`）、论文 DOCX、数据 CSV 与 PNG 图
由 `scripts/selfcheck.py` 在 `work/_selfcheck/` 里现场生成，用来跑通完整流水线。

## synthetic_case/ — 合成输入

- `case.json`：`case_id=SYN-GEN-001`，`output_contract` 字段列表（含 `slide_plan`、`time_plan`、
  `change_log` 等非默认键）。
- `artifacts/slide-workorder.json`：生成模式、8 页、10 分钟、英文、模板路径、`must_include:
  ["limitations"]`。
- `paper.md`：虚构的睡眠—记忆交叉研究（48 人、0.82 vs 0.71、p = 0.003、8 周、Fig. 1、Table 1、
  两条参考文献）。仅用于验证流水线，不冒充真实论文。
- `artifacts/data.csv`：与论文一致的两行结果表。

运行 `selfcheck.py` 时还会在 work 里生成 `paper.docx`、`figure1.png`、`target-template.pptx`
（含 1 个应被移除的示例页）与 `starting-deck.pptx`（6 页起始稿）。

## example_output/ — 上述合成案例的演示输出（生成模式）

| 文件 | 说明 |
|---|---|
| `slide_plan.json` | 8 页计划（title/background/question/methods/results/figure/limitations/conclusion），每页带 `source_refs`、`numbers`、`notes`、`time_min` |
| `content_map.json` | 每页 claims→refs、visual 出处、所用模板版式 |
| `compliance_checks.json` | `validate.py` 的计划+输出检查结果（合成环境无 LibreOffice，PDF 为文本兜底，状态 partial） |
| `exceptions.json` | `PDF_TEXT_FALLBACK`、`TEMPLATE_SLIDES_REMOVED` 等降级记录 |
| `change_log.json` / `.md` | 每页操作/理由记录（生成模式为 new；编辑模式的 keep/replace/insert/delete 示例见 selfcheck 的 edit 分支） |
| `time_plan.json` | 每页时间分配（合计 10.0 min） |
| `presentation_plan.md` | 人类可读的逐页计划（角色、要点、讲稿、来源） |
| `result.json` | 含全部 output_contract 字段 + case_id 的最终结果（`editable_source`/`export_artifact` 指向运行时生成的 pptx/pdf，本目录不放二进制） |

本地复现：

```bash
python3 scripts/selfcheck.py --work work
# 期望：RESULT: PASS (52/52 checks)
# 产物：work/_selfcheck/gen/output/presentation.pptx 与 presentation.pdf
#       work/_selfcheck/edit/output/presentation.pptx（起始稿改编）
```

备注：示例中的 `status=partial` 是因为本机没有 LibreOffice，`export_pdf.py` 用了文本兜底 PDF；
在带 `soffice` 的正式环境会走真实渲染，`status` 视其它降级而定。合成案例的自检分数不代表
平台隐藏案例得分。
