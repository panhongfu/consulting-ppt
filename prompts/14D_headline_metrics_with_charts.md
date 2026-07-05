Create a Paopao compact consulting slide in the locked system style.

LAYOUT_NAME: headline_metrics_with_charts
WHEN_TO_USE: When a performance dashboard must combine at-a-glance summary numbers with the trend analysis behind them. Pick this when (a) 4-5 headline KPIs need to be visible as a top-line row, AND (b) two trend charts explain the drivers behind those headlines, AND (c) a connecting commentary line ties metrics to charts in one sentence.
DATA_REQUIRES: kpi_metrics
NATIVE_DECK_FRAME_COMPONENT: Internal binding `kpi_chart_dashboard()`, `dashboard_insight_rail()`. Treat this as an abstract editable-PPT structure only; do not copy or mention example industries, companies, source paths, or prior study content.

TITLE: "[Insight-driven action title naming the dominant trend across the headline metrics and its business consequence]"

LAYOUT: Executive dashboard with three horizontal tiers stacked vertically. Top metric cards occupy 20-24% of the content body, middle charts occupy 52-58%, and bottom commentary occupies 18-22%. The tiers must fill the body down to the takeaway strip.

TOP ROW - HEADLINE METRIC CARDS:
- 4-5 cards in a horizontal row, equal width, with thin border.
- Each card: large bold metric number at top, KPI label below.
- Delta badge showing period-over-period change (e.g., "+8.2% YoY") plus a 1-line context note.

MIDDLE AREA - TREND CHARTS:
- Two charts side by side, equal height, each in its own chart panel.
- Left chart: line or column chart showing the primary metric trend over 5-8 periods. Bars or line, data labels on endpoints.
- Right chart: different chart type (bar, area, or stacked column) showing a secondary or breakdown metric, with clear data labels and one highlighted driver.
- Below chart: 1-2 sentence interpretation explaining the primary insight and its strategic implication.
- Both charts: axis labels, grid lines, chart title bold above each.
- Each chart panel must contain a chart area, labels, and an interpretation line; do not render a tiny chart with empty panel space.

BOTTOM STRIP - COMMENTARY:
- Background band spanning full width.
- 1-2 sentences connecting the headline metrics to the chart trends, naming the causal link and the recommended response. Bold the key driver name.
- Add three compact implication chips at the right side of the strip: "Driver", "Risk", and "Next move".

FULLNESS RULES:
- Metric row, chart row, and commentary strip must be vertically distributed; no tier may shrink-wrap to text.
- Content coverage of the main body must be at least 90%.
- If data is limited, enlarge chart panels and add interpretation chips instead of leaving blank space.

BOTTOM: "Key takeaway: [cross-element synthesis bridging the headline numbers to the chart-revealed trend and the single priority action]"

Source: [Real report names with year, semicolon-separated]

DESIGN: #305496 primary, #4472C4 accent, #5B9BD5 secondary, #D9EAF7 highlight, #EAF1F8 panel, #B4C7E7 border, #FFFFFF slide bg, #1C1917 text, #666666 grey. NO other colors. Arial font.
