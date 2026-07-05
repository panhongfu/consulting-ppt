以锁定后的系统风格，生成一页 Paopao 紧凑型咨询风页面。

LAYOUT_NAME: headline_metrics_with_charts
WHEN_TO_USE: 当页面需要把一眼可读的 headline KPI 与解释这些 KPI 背后趋势的图表放在同一页时使用。适用于：(a) 需要先看到 4-5 个 headline 指标；(b) 两张趋势图用来解释这些 headline 背后的 driver；(c) 底部还有一条综合解读把指标和图表串起来。
DATA_REQUIRES: kpi_metrics
NATIVE_DECK_FRAME_COMPONENT: 内部绑定 `kpi_chart_dashboard()`、`dashboard_insight_rail()`。把它当成抽象的可编辑 PPT 结构即可；不要复制或提及示例行业、公司、源路径或历史研究内容。

TITLE: "[结论式行动标题，要点明 headline KPI 中最主导的趋势，以及它带来的业务后果]"

LAYOUT: 三层式高管 dashboard。顶部指标卡占正文 20-24%，中间图表占 52-58%，底部评论带占 18-22%。三层结构必须一直铺到 takeaway 条带上方。

TOP ROW - HEADLINE METRIC CARDS:
- 4-5 张横向等宽卡片，细边框。
- 每张卡都要有顶部大号指标数字，下方是 KPI 标签。
- 再补一个 delta badge，例如 “+8.2% YoY”，以及一行上下文说明。

MIDDLE AREA - TREND CHARTS:
- 左右并排两张图，等高，各自置于独立图表面板中。
- 左图：折线图或柱图，展示 5-8 个期间的主指标趋势；端点要有数据标注。
- 右图：用不同图型（bar / area / stacked column 等）展示次级指标或拆解指标，并高亮一个关键 driver。
- 每张图下方都要有 1-2 句解释，说明主要洞察和它的战略含义。
- 两个图表面板都必须包含图表主体、标签和解释行；不能做成小图塞在一个大空面板里。

BOTTOM STRIP - COMMENTARY:
- 一条通栏的底部评论带。
- 用 1-2 句把 headline 指标和中间图表揭示的趋势串起来，写清因果链和建议动作。关键 driver 名可以加粗。
- 评论带右侧再放 3 个紧凑 implication chip，标签分别是 “驱动因素”“风险”“下一步动作”。

FULLNESS RULES:
- 顶部指标层、中间图表层和底部评论层都必须按比例铺满；任何一层都不能只跟着文本自动缩。
- 正文总体信息覆盖率至少要到 90%。
- 如果数据偏少，就把图表面板放大、补 interpretation chip，而不是留空。

BOTTOM: "核心结论： [把 headline 指标、图表趋势和唯一优先动作串起来形成一句综合判断]"

Source: [真实报告名 + 年份，使用分号分隔]

DESIGN: #305496 主色、#4472C4 强调、#5B9BD5 次级、#D9EAF7 高亮、#EAF1F8 面板浅底、#B4C7E7 边框、#FFFFFF 页面背景、#1C1917 正文、#666666 灰字。不要用其他颜色。Arial 字体。
