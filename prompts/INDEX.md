# 本地 Prompt 库索引

这是 `paopao-ppt-local-zh` 当前副本里真正可用、且已经保留在本地的 prompt 模板索引。

这不是原版完整的远端 prompt 库清单，而是当前副本实际随仓库携带的本地模板集合。

## 当前可用模板

| 文件 | 版式名 | 适用场景 |
|------|--------|----------|
| `02D_flow_diagram_with_detail_panels.md` | `flow_diagram_with_detail_panels` | 上部讲流程 / 价值链，下部用两个细节面板补竞争格局、规模或战略含义 |
| `04C_comparison_table_with_summary.md` | `comparison_table_with_summary` | 多个竞争者 / 方案做宽表对比，并在下方提炼战略分组结论 |
| `05A_pain_point_cards.md` | `pain_point_cards` | 并列展示 3 个结构性痛点 / 风险，并为后续方案页铺垫 |
| `07A_executive_summary_scr.md` | `executive_summary_scr` | 用 Situation / Complication / Resolution 做整份 deck 的执行摘要 |
| `14D_headline_metrics_with_charts.md` | `headline_metrics_with_charts` | 用 headline KPI + 趋势图做高管 dashboard 页面 |

## 使用提醒

- `LAYOUT_NAME:`、`WHEN_TO_USE:`、`TITLE:`、`BOTTOM:`、`Source:`、`DESIGN:` 这些标签是产线约定的一部分，保留英文标签名是为了兼容脚本解析。
- 模板正文说明已经尽量改成中文，但内部结构标签名不建议随意改动。
- 真正驱动 build 的不是这个索引本身，而是 `plan-prompts` 选中的模板和后续锁定出来的 `direct_build_packet_XX.md`。
- 如果后面继续补更多本地模板，应同步更新这个索引，而不是再放回一个 97 项但实际并不存在的远端总表。
