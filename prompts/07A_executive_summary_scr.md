Create a Paopao compact consulting slide in the locked system style.

LAYOUT_NAME: executive_summary_scr
WHEN_TO_USE: When the slide must frame the deck's central argument using the classic Situation-Complication-Resolution narrative structure. Pick this when (a) the audience needs context before diving into analysis, AND (b) the narrative arc matters more than individual data points, AND (c) the slide serves as a stand-alone summary of the entire deck.
DATA_REQUIRES: market_data

TITLE: "[Insight-driven action title with key number or contrarian claim framing the resolution]"

LAYOUT: Three horizontal bands stacked vertically, filling the full content body from title to takeaway strip. Pure narrative structure, no charts, but every band must contain structured visual elements rather than plain paragraphs.

NATIVE_DECK_FRAME_COMPONENT: Internal binding `scr_dashboard_thesis_rail()`. Treat this as an abstract editable-PPT structure only; do not copy or mention example industries, companies, source paths, or prior study content.

BAND 1 - SITUATION:
- Bold section label "SITUATION", left-aligned.
- 2-3 sentences establishing context: market size, current state, key facts. Specific numbers and named entities required.
- Add a right-aligned fact capsule row with 2 compact KPI pills pulled from the situation evidence.

BAND 2 - COMPLICATION:
- Bold section label "COMPLICATION", left-aligned.
- 2-3 sentences describing the tension, threat, or change that demands action.
- 2 key metric callout boxes inline: each with large bold number and 1-line label. These highlight the most critical data points driving the complication.
- Include a thin cause-to-effect connector line or arrow row linking the two metric callouts.

BAND 3 - RESOLUTION:
- Bold section label "RESOLUTION", left-aligned.
- 1-2 sentences framing the proposed response.
- 3-4 action cards in a horizontal row: each card with header bar and 2-3 bullet action items.
- Action cards must have equal height and include owner/timeframe/result fields.

FULLNESS RULES:
- Each band occupies roughly one third of the content body and stretches to its assigned height.
- Do not vertically center small text blocks inside large empty bands.
- If the narrative is short, use larger KPI pills, denser action cards, and section dividers to fill the space.

BOTTOM: "Key takeaway: [cross-element synthesis linking the situation's context to the complication's urgency and the resolution's recommended path]"

Source: [Real report names with year, semicolon-separated]

DESIGN: #305496 primary, #4472C4 accent, #5B9BD5 secondary, #D9EAF7 highlight, #EAF1F8 panel, #B4C7E7 border, #FFFFFF slide bg, #1C1917 text, #666666 grey. NO other colors. Arial font.
