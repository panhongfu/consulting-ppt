## Krohne 专家访谈 10 页 benchmark

这组测试题用于检验本地产线能否把同一份 `KROHNE` 专家访谈材料，从当前 5 页基准扩展成更接近真实咨询汇报节奏的 10 页 deck。

- 源材料：`../source/科隆(KROHNE)电磁流量计专家访谈纪要.docx`
- 视觉参考：`../reference/睿工业模板.pptx`
- 目标：验证经营状态、产品结构、配置定价、价格机制、渠道治理、行业方向、机会判断、竞争格局与总结建议，是否能被拆成更完整的页面序列

这组 benchmark 当前先固化：

- `analysis/slide_story.json`
- `analysis/analysis_report.md`
- `analysis/prompt_selection_audit.md`

后续可继续补齐真实任务目录级产物，例如 `prompt_selection_plan.json`、`direct_build_prompt_manifest.json`、`build_deck.py` 和交付样例。
