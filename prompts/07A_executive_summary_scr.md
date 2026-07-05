以锁定后的系统风格，生成一页 Paopao 紧凑型咨询风页面。

LAYOUT_NAME: executive_summary_scr
WHEN_TO_USE: 当页面需要用经典的 Situation-Complication-Resolution 叙事结构来框定整份 deck 的核心论点时使用。适用于：(a) 受众在进入分析前需要先获得上下文；(b) 叙事弧线比单一数据点更重要；(c) 这页要能作为整份 deck 的独立摘要页。
DATA_REQUIRES: market_data

TITLE: "[结论式行动标题，最好带关键数字或一个反直觉判断，直接框定 resolution]"

LAYOUT: 三段横向带状结构，从上到下填满标题下方到 takeaway 条带上方的全部正文。虽然是叙事页，但每一段都必须有结构化视觉元素，不能变成长段文字。

NATIVE_DECK_FRAME_COMPONENT: 内部绑定 `scr_dashboard_thesis_rail()`。把它当成抽象的可编辑 PPT 结构即可；不要复制或提及示例行业、公司、源路径或历史研究内容。

BAND 1 - SITUATION:
- 左侧粗体 section label 写 “SITUATION”。
- 用 2-3 句建立背景：市场规模、当前现状、关键事实。必须带具体数字和点名实体。
- 右侧再补一个事实胶囊行，放 2 个紧凑 KPI pill，呼应 situation 的核心证据。

BAND 2 - COMPLICATION:
- 左侧粗体 section label 写 “COMPLICATION”。
- 用 2-3 句描述促使行动发生的 tension、威胁或变化。
- 横向放 2 个关键指标大卡片，每个都有大数字和 1 句标签，突出推动 complication 的核心证据。
- 两个指标卡之间要用一条细的因果连接线或箭头串起来。

BAND 3 - RESOLUTION:
- 左侧粗体 section label 写 “RESOLUTION”。
- 用 1-2 句框定建议回应。
- 再横向放 3-4 张行动卡片，每张卡都要有标题条和 2-3 条动作 bullet。
- 行动卡必须等高，并且写出 owner / timeframe / expected result。

FULLNESS RULES:
- 三段大致各占正文三分之一，并且各自撑满自己的高度。
- 不要把几行小字垂直居中放在一大块空白里。
- 如果叙事内容偏短，就增大 KPI pill、做密一点的行动卡、补 section divider，而不是留空。

BOTTOM: "核心结论： [把 situation 的背景、complication 的紧迫性和 resolution 的建议路径串成一句综合判断]"

Source: [真实报告名 + 年份，使用分号分隔]

DESIGN: #305496 主色、#4472C4 强调、#5B9BD5 次级、#D9EAF7 高亮、#EAF1F8 面板浅底、#B4C7E7 边框、#FFFFFF 页面背景、#1C1917 正文、#666666 灰字。不要用其他颜色。Arial 字体。
