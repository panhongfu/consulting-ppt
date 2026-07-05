Create a Paopao compact consulting slide in the locked system style.

LAYOUT_NAME: pain_point_cards
WHEN_TO_USE: When (a) 3 distinct structural pain points, risks, or problems must be presented at equal hierarchical weight, (b) each pain point requires quantified evidence and named entities, and (c) the slide sets up a subsequent "solution" or "opportunity" section.
DATA_REQUIRES: named_drivers

TITLE: "[Insight-driven action title naming the number of pain points, the most severe one, and the aggregate impact]"

LAYOUT: Three equal-width columns side by side, each containing one pain point card. The three cards must fill the content body from below the title to the takeaway strip. This is NOT a plain text-card layout. Each card must have a visible data hierarchy and a small visual anchor.

CARD STRUCTURE (repeated for each of 3 cards):
- Top header row: pain point name in bold + a large KPI pill on the right.
- Visual anchor: a compact 3-step signal strip or mini-bar row immediately under the header. Use divs only. It should visualize severity / growth / gap using #305496, #4472C4, #5B9BD5, and #D9EAF7. Never leave the top half of the card empty.
- Evidence block: 3 grouped bullets max. Each bullet has a bold lead-in and one data point. Avoid paragraph dumps.
- Implication block: light-blue #EAF1F8 box with one sentence explaining why this matters. Keep it inside the card body above the global takeaway area.
- Optional action cue: one short phrase inside the implication block only when space permits. Do not add a separate bottom-pinned action line.
- Source annotation in #666666 may appear as a compact note inside the card body only if it does not compete with the global source line.

CARD DENSITY RULES:
- The card body must start near the top, not vertically centered.
- Each card must contain at least 4 visible blocks: header, visual anchor, evidence, and implication.
- Do not create three large white boxes with only bullets. That is a failed slide.
- If evidence is limited, use larger KPI pills and stronger visual strips rather than leaving blank space.
- Cards must have equal height and stretch vertically; content coverage of each card should be at least 90%.
- Do not create any card-level footer that competes with the global takeaway/source strip.

BOTTOM: "Key takeaway: [cross-element synthesis connecting the three pain points to a single structural root cause and action priority]"

Source: [Real report names with year, semicolon-separated]

DESIGN: #305496 primary, #4472C4 accent, #5B9BD5 secondary, #D9EAF7 highlight, #EAF1F8 panel, #B4C7E7 border, #FFFFFF slide bg, #1C1917 text, #666666 grey. NO other colors. Arial font.
