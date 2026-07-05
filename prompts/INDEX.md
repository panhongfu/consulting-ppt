# 本地提示模板索引

这是 `paopao-ppt-local-zh` 当前副本里真正可用、且已经保留在本地的提示模板索引。

这不是原版完整的远端提示模板库清单，而是当前副本实际随仓库携带的本地模板集合。

## 当前可用模板

| 文件 | 版式名 | 适用场景 |
|------|--------|----------|
| `01F_dual_column_comparison.md` | `dual_column_comparison` | 左右镜像式对比两种路径 / 方案 / 行业 / 状态，并在底部收束优先判断 |
| `02D_flow_diagram_with_detail_panels.md` | `flow_diagram_with_detail_panels` | 上部讲流程 / 价值链，下部用两个细节面板补竞争格局、规模或战略含义 |
| `03B_market_driver_rail.md` | `market_driver_rail` | 左侧主证据 + 右侧编号驱动栏，适合市场总览、增长驱动、机会判断 |
| `04C_comparison_table_with_summary.md` | `comparison_table_with_summary` | 多个竞争者 / 方案做宽表对比，并在下方提炼战略分组结论 |
| `05A_pain_point_cards.md` | `thesis_risk_action_summary` | 用主判断三段论 + 风险栏 + 动作卡，把机会判断或总结建议收束成一页 |
| `05B_landscape_zone_grid.md` | `landscape_zone_grid` | 三栏竞争地图：范围轴、画像分布、格局分区 |
| `05C_three_growth_engines.md` | `three_growth_engines` | 三列增长引擎 / 战略支柱页，适合底盘+新增量+放大器结构 |
| `05D_application_priority_cards.md` | `application_priority_cards` | 3-4 个应用场景 / 研究方向并列展示，并明确优先级与下一步动作 |
| `06E_strategic_options_quadrant.md` | `strategic_options_quadrant` | 2x2 选项矩阵 + 右侧决策栏，适合优先级、原型、进入路径选择 |
| `07A_executive_summary_scr.md` | `executive_summary_scr` | 用情境 / 冲突 / 解决三段式做整份演示稿的执行摘要 |
| `07B_value_chain_layer_map.md` | `value_chain_layer_map` | 用分层价值链 + 角色说明 + 右侧判断讲清产业链、利润层与切入点 |
| `09A_recommendation_roadmap.md` | `recommendation_roadmap` | 用行动主线 + 条件说明 + 判断栏，收束成一页总结建议或实施路径 |
| `10B_policy_timeline_impact.md` | `policy_timeline_impact` | 用时间轴 / 阶段带 + 影响说明讲清政策变化、监管节点或行业演进 |
| `11F_decomposition_sizing_bridge.md` | `decomposition_sizing_bridge` | 用桥接/瀑布/拆解结构讲清市场 sizing、收入池、利润池或增量机会测算 |
| `12A_definition_classification_pyramid.md` | `definition_classification_pyramid` | 用定义区 + 分层模型 + 分类说明统一口径并建立理解框架 |
| `14D_headline_metrics_with_charts.md` | `headline_metrics_with_charts` | 用头部 KPI + 趋势图做高管仪表盘页面 |
| `14E_company_overview_dashboard.md` | `company_overview_dashboard` | 主体画像 + KPI + 双图 + 右侧能力卡的高密度公司综述页 |
| `14F_supply_demand_dashboard.md` | `supply_demand_dashboard` | 供需双证据 + 机会卡的 dashboard 页面 |
| `14G_single_chart_insight_rail.md` | `single_chart_insight_rail` | 用单主图 + 右侧判断栏 + 底部证据层做单图洞察页 |
| `14H_dual_chart_synthesis_dashboard.md` | `dual_chart_synthesis_dashboard` | 用两张互补图表 + 综合解读带支撑同一结论 |
| `15A_company_performance_board.md` | `company_performance_board` | 用 KPI + 趋势图 + 解读卡讲清公司业绩变化及其经营逻辑 |
| `16A_pricing_status_table.md` | `pricing_status_table` | 用顶部价格状态卡 + 中部宽表，把定价、折扣、渠道层级或产品分层讲清楚 |
| `16B_company_entry_map.md` | `company_entry_map` | 按角色或链条位置把入口公司分组，适合检索入口地图和玩家分层页 |
| `16C_expert_role_map.md` | `expert_role_map` | 把专家画像拆成角色卡，明确“为什么问”与“怎么找” |
| `17A_cover_title_statement.md` | `cover_title_statement` | 研究类封面 / 开场页，交代主题、用途、边界与阅读预期 |
| `17B_agenda_pathway_overview.md` | `agenda_pathway_overview` | 路径式目录页，把整份 deck 压成 4-6 个阅读模块并说明顺序 |
| `19A_center_framework_satellite.md` | `center_framework_satellite` | 用中心框架 + 外围卫星说明 + 底部判断讲清机制、能力协同或转型操作系统 |
| `20A_procurement_decision_sheet.md` | `procurement_decision_sheet` | 站在采购/决策视角整理筛选标准、风险点和下一步动作的高管判断页 |

## 使用提醒

- `LAYOUT_NAME:`、`WHEN_TO_USE:`、`TITLE:`、`BOTTOM:`、`Source:`、`DESIGN:` 这些标签是产线约定的一部分，保留英文标签名是为了兼容脚本解析。
- 模板正文说明已经尽量改成中文，但内部结构标签名不建议随意改动。
- 真正驱动构建的不是这个索引本身，而是 `plan-prompts` 选中的模板和后续锁定出来的 `direct_build_packet_XX.md`。
- 如果后面继续补更多本地模板，应同步更新这个索引，而不是再放回一个 97 项但实际并不存在的远端总表。
