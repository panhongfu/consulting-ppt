# 本地提示模板索引

这是 `paopao-ppt-local-zh` 当前副本里真正可用、且已经保留在本地的提示模板索引。

这不是原版完整的远端提示模板库清单，而是当前副本实际随仓库携带的本地模板集合。

## 当前可用模板

| 文件 | 版式名 | 适用场景 |
|------|--------|----------|
| `02D_flow_diagram_with_detail_panels.md` | `flow_diagram_with_detail_panels` | 上部讲流程 / 价值链，下部用两个细节面板补竞争格局、规模或战略含义 |
| `04C_comparison_table_with_summary.md` | `comparison_table_with_summary` | 多个竞争者 / 方案做宽表对比，并在下方提炼战略分组结论 |
| `05A_pain_point_cards.md` | `thesis_risk_action_summary` | 用主判断三段论 + 风险栏 + 动作卡，把机会判断或总结建议收束成一页 |
| `07A_executive_summary_scr.md` | `executive_summary_scr` | 用情境 / 冲突 / 解决三段式做整份演示稿的执行摘要 |
| `09A_recommendation_roadmap.md` | `recommendation_roadmap` | 用行动主线 + 条件说明 + 判断栏，收束成一页总结建议或实施路径 |
| `14D_headline_metrics_with_charts.md` | `headline_metrics_with_charts` | 用头部 KPI + 趋势图做高管仪表盘页面 |
| `16A_pricing_status_table.md` | `pricing_status_table` | 用顶部价格状态卡 + 中部宽表，把定价、折扣、渠道层级或产品分层讲清楚 |

## 使用提醒

- `LAYOUT_NAME:`、`WHEN_TO_USE:`、`TITLE:`、`BOTTOM:`、`Source:`、`DESIGN:` 这些标签是产线约定的一部分，保留英文标签名是为了兼容脚本解析。
- 模板正文说明已经尽量改成中文，但内部结构标签名不建议随意改动。
- 真正驱动构建的不是这个索引本身，而是 `plan-prompts` 选中的模板和后续锁定出来的 `direct_build_packet_XX.md`。
- 如果后面继续补更多本地模板，应同步更新这个索引，而不是再放回一个 97 项但实际并不存在的远端总表。
