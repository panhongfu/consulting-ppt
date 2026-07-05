# Direct PPTX Construction Guide

Build direct editable PPTX. Import `deck_frame`, write one Python script, run it once.

Before writing `build_deck.py`, run:

```bash
python3 <plugin-root>/scripts/paopao_run.py prepare-direct-build-packets --task-dir <task-dir>
```

Then read only:

- `qa/direct_build_prompt_packets/direct_build_packet_XX.md` — the locked per-slide build prompt packet
- `qa/direct_build_prompt_manifest.json` — packet hashes and provenance

Do not read `SYSTEM_PROMPT.md`, raw prompt templates, source files, or analysis files during build. They are already locked into the packet.

## Goal Function (the ONE rule)

**Content must fill the fixed canvas — not more, not less.**

- Whitespace = unfinished. Bump font size, line-height, padding, or add info.
- Overflow/overlap = unfinished. Trim text, shrink font one step, reduce items.
- Richness must come from argument structure and evidence density, not decoration.
- Default MBB style: square corners, thin rules, bordered exhibit containers, deep-blue header/takeaway bars, no shadows, no broad pale-blue card fills.
- White fill is only the substrate. A bordered region must contain structure: header, divider, chart/table, evidence rows, or icon+text blocks. Empty white boxes are unfinished.

## Workflow

```
1. Read source → form editorial judgment (storyline, not summary)
2. Select prompt/layout patterns per slide (run plan-prompts)
3. Prepare direct build packets from SYSTEM_PROMPT + selected full local prompt templates + analysis context
4. Write build script from direct_build_packet_XX.md only → import deck_frame → bind packet hashes → run → get PPTX
5. Co work pixel QA: render actual PPTX images → read every image → fix visible layout defects → rerender
6. Record PowerPoint review with per-slide evidence → deliver
```

The build step reads locked direct build packets only. Each packet already contains the system wrapper, selected full local prompt template, analysis context, and deck_frame output contract.

## Native Layout Variants

Paopao tracks layout diversity through native layout variants, not reference
images. Run:

```bash
python3 <plugin-root>/scripts/paopao_run.py layout-variants --brief
```

`layout-variants --brief` separates prompt inventory from executable native
capacity. Do not call prompt-template count "native capacity." A variant only
counts as a native mold when the deck_frame component accepts `variant=` and
changes geometry. During `plan-prompts`, each slide records:

- `layout_variant_id` — the selected page-level native variant
- `layout_signature` — the visible composition signature
- `native_component` — the preferred deck_frame component, or
  `dense_exhibit_mosaic` for template-specific native fallback layouts
- `native_component_variants` — executable subvariants only when the component
  supports `variant=`
- `selected_component_variant` — the concrete subvariant chosen for this slide
  when a variant-aware native component backs the selected template

For decks of 25 pages or fewer, `plan-prompts` enforces no-repeat selection:
selected template, layout signature, native component, and true layout
signature cannot repeat. If there are not enough unique layouts, the selector
stops before build instead of generating a repeated deck. Use these fields to
keep longer decks diverse as well. Do not collapse distinct variants into the
same generic dashboard, equal-card grid, or matrix simply because that is easier
to code. If a component fits, use it; if the selected variant is
template-specific, execute it through `dense_exhibit_mosaic()` so the slide
still has a primary exhibit, secondary evidence layer, and readout.

For components that accept `variant=`, pass
`selected_component_variant["variant"]` directly into the component call. This
is a real layout switch, not a label. Current variant-aware components include
`complex_argument_exhibit()`, `dense_exhibit_mosaic()`, `kpi_chart_dashboard()`,
`dashboard_insight_rail()`, `evaluation_matrix_summary()`,
`archetype_matrix_decision_rail()`, `value_chain_layer_map()`,
`waterfall_opportunity_bridge()`, `market_bubble_opportunity_map()`, and
`maturity_stage_landscape()`.

## Build Script Pattern

```python
import sys; sys.path.insert(0, "<path-to-scripts>")
from deck_frame import *
from pathlib import Path
import hashlib, json

TASK = Path("<task-dir>")
PACKETS = [(TASK / "qa" / "direct_build_prompt_packets" / f"direct_build_packet_{i:02d}.md").read_text(encoding="utf-8") for i in range(1, N + 1)]
PACKET_MANIFEST = json.loads((TASK / "qa" / "direct_build_prompt_manifest.json").read_text(encoding="utf-8"))

prs = new_deck()
set_ui_language("zh")  # Use "en" for English decks. "auto" infers from chrome text.
NAVS = ["Overview", "Topic A", "Topic B", "Summary"]

# ── Slide 1 ──
sl = new_slide(prs)
chrome(sl, NAVS, 0,
       "Insight-driven title: name the conclusion, not the topic",
       "Cross-element synthesis, not restating the title",
       "Source: Report (2026)")

# Content goes in MAIN band only (use main_region(); current default y: 1.46 → 6.38)
# Use region calculators for positioning:
left, right = split_lr(0.52)
# ... fill left region ...
# ... fill right region (e.g., equal-height cards) ...

prs.save("output/deck.pptx")
```

`build_deck.py` must bind the packet hashes recorded in `qa/direct_build_prompt_manifest.json`. Direct PPTX checks fail if the manifest is missing, stale, or if build_deck.py reads forbidden inputs instead of packets.

## Region Calculators (formula positioning)

```python
# Full main band
x, y, w, h = main_region()

# Left/right split
(lx,ly,lw,lh), (rx,ry,rw,rh) = split_lr(ratio=0.52, gap=0.2)

# N equal rows (fills main band vertically)
rows = equal_rows(4, gap=0.12)         # [(y, h), (y, h), ...]

# N equal columns
cols = equal_cols(3, gap=0.14)         # [(x, w), (x, w), ...]

# 2×2 grid
cells = grid(2, 2, gap=0.2)           # cells[row][col] = (x, y, w, h)

# Custom region (any calculator accepts a region= override)
_, _, rw, rh = right
card_rows = equal_rows(4, gap=0.12, region=right)
```

## Available Helpers

| Helper | What it draws | Key args |
|--------|--------------|----------|
| `box()` | Rectangle | fill, bcolor, rounded |
| `txt()` | Text box with runs | runs=[(text,pt,color,bold),...] |
| `oval()` | Circle | d=diameter |
| `set_ui_language()` | Generated UI label language | "zh", "en", or "auto" |
| `chrome()` | Page skeleton | nav_labels, active, title, takeaway, source |
| `panel()` | Card with header bar | header, bullet_runs |
| `add_table()` | Native PPT table | headers, rows, col_widths |
| `add_chart()` | Native chart + Excel | categories, series_list, chart_type |
| `add_flow()` | Chevron process flow | stages, highlight index |
| `metric_strip()` | KPI/evidence strip | items=[(label,value,note),...] |
| `evidence_bar()` | Secondary proof band | items=[(head,body),...] |
| `note_band()` | Method/risk note | text |
| `complex_argument_exhibit()` | Asymmetric high-complexity argument exhibit: thesis, proof layers, mechanism/evidence body, decision rail | thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart, variant |
| `dense_exhibit_mosaic()` | Full-blood fallback: primary exhibit + secondary evidence + decision/readout | metrics, chart, table_headers, table_rows, insight_cards, evidence_items, readout_items, variant |
| `kpi_chart_dashboard()` | KPI strip + bounded chart panels + insight cards | metrics, charts, insight_cards, evidence_items, variant |
| `dashboard_insight_rail()` | KPI/chart dashboard with right thesis/action rail | metrics, charts, rail_items, evidence_items, variant |
| `implementation_agenda_grid()` | Stage-column agenda grid with row headers and watchpoints | stages, rows, summary_items |
| `evaluation_matrix_summary()` | Scored comparison matrix with legend and summary cards | columns, rows, summaries, legend, variant |
| `market_bubble_opportunity_map()` | Growth/profit/size bubble opportunity map with readout rail | bubbles, x_axis, y_axis, callouts |
| `maturity_stage_landscape()` | Market/value-pool maturity stage map | stages, rows, stage_metrics, summary_items |
| `driver_decomposition_tree()` | Revenue/cost/mechanism driver tree with bottom insight cards | root, branches, insight_cards |
| `value_chain_layer_map()` | Layered value-chain map with players, economics, flows, and readouts | layers, flows, summary_items |
| `waterfall_opportunity_bridge()` | Editable waterfall/bridge with bottom opportunity or variance cards | start, steps, opportunities |
| `archetype_matrix_decision_rail()` | 2x2 archetype/options matrix with axes, legend, and decision rail | quadrants, axis labels, decision text |
| `scr_dashboard_thesis_rail()` | Situation/Complication/Resolution dashboard with right thesis rail | situation, complication, resolution, thesis |
| `fit()` | Pass-through (no enforcement) | text |

`fit()` is a no-op pass-through. Character budgets have been removed. Use editorial judgment for text length — let the goal function (fill the canvas, not more, not less) guide content sizing.

## Font Size Scale (pt)

| Element | Baseline | Sparse content |
|---------|----------|----------------|
| Title | 22 | 24–26 |
| Section head | 15 | 16–18 |
| Body | 11 | 12–14 |
| Small / label | 9.5–10 | 11 |
| Nav | 12.5 | fixed |
| Takeaway | 13 | fixed |
| Source | 9.5 | fixed |

## Fill-Up Strategy (when content is sparse)

Default placement rule: body content should use the full `main_region()` vertically. The last body module should sit close to the takeaway band, with no large blank lane between正文 and takeaway. Use `grid()`, `equal_rows()`, `equal_cols()`, and `split_lr()` against the full remaining region; avoid hand-written short regions that only occupy the upper half of the slide.

Priority order — stop as soon as the main band reads as evenly filled:

1. Add evidence first: `metric_strip()`, `evidence_bar()`, native chart/table, or a short note band.
2. Increase information density inside cards: add proof, example, implication, or caveat.
3. Bump font size one step (body 11→13, section 15→17).
4. Increase line-height (1.05→1.2), space_after (4→8), padding, or card height.
5. Reduce columns (4→3) to make each wider.

Do not treat empty framed space as acceptable. A border is not content. Sparse slides should be enriched before PowerPoint is opened. Tall cards should distribute header, body proof, and implication text vertically instead of parking one short sentence near the top.

## Shrink Strategy (when content overflows)

1. Edit the copy to keep only the strongest evidence and implication
2. Shrink font one step (body 11→10, section 15→13)
3. Reduce items (5 bullets → 3 strongest)
4. Never go below: title 18pt, body 9pt, section 12pt

## Layout Patterns

Use these as argument structures, not decorative templates. Prefer exhibit logic
such as chart + implication, SCR + forecast table, comparison matrix, driver
tree, value bridge, ranked table, or diagnostic-to-action mapping. Avoid
artistic sweeping arrows, oversized number bubbles, floating rounded cards, and
large pale-blue panel backgrounds.

**Cards (vertical stack)**
```python
rows = equal_rows(4, gap=0.12)
for i, (y, h) in enumerate(rows):
    box(sl, LM, y, CW, h, fill=C_WHITE, bcolor=C_BORDER, bw=1.0, rounded=False)
    txt(sl, LM+0.25, y+0.12, CW-0.5, 0.3,
        [[(head, F_SECTION, C_PRIMARY, True)]])
    txt(sl, LM+0.25, y+0.45, CW-0.5, h-0.55,
        [[(body, F_BODY, C_TEXT, False)]])
```

**2×2 quadrant with panels**
```python
cells = grid(2, 2, gap=0.24)
for r in range(2):
    for c in range(2):
        x, y, w, h = cells[r][c]
        panel(sl, x, y, w, h, headers[r*2+c], bullet_data[r*2+c])
```

**Archetype matrix + decision rail**
Use this for 2x2 options, scenario, archetype, or prioritization pages where
the audience needs a visible decision, not just four equal boxes.

```python
archetype_matrix_decision_rail(
    sl,
    quadrants=[
        {"title": "A. AI Toy Platform",
         "subtitle": "AI + community | high intensity, low overlap",
         "priority": "primary",
         "bullets": ["LLM + edge-compute raises emotional engagement",
                     "Fastest capital pool with five deals in 2025",
                     "Suitable for companion-toy native plays"],
         "footer_label": "Watch", "footer_text": "Haivivi +969%; Fuzozo +4,359%"},
        # three more quadrants...
    ],
    x_axis=("Low", "Head-to-head exposure", "High"),
    y_axis=("Low", "Capital / tech intensity", "High"),
    decision_title="Decision",
    decision_body="Fund AI toy platforms first; pair with vertical IP for moat."
)
```

Do not rebuild this pattern with generic `grid()` cards unless the slide has no
decision rail, axes, legend, or priority markers.

**SCR dashboard + thesis rail**
Use this for executive summary pages that need a bounded
Situation/Complication/Resolution structure with evidence blocks.

```python
scr_dashboard_thesis_rail(
    sl,
    situation={
        "bullets": ["China trendy-toy market reaches RMB 82.5B in 2025E",
                    "Growth is underpinned by Gen-Z emotional consumption"],
        "chart": {"title": "Market base (RMB bn)",
                  "categories": ["2025E", "2030E"],
                  "values": [82.5, 213.3],
                  "label_fmt": "0.0"},
        "metrics": [("CAGR", "18.7%", "2025E-2030E")]
    },
    complication={
        "engines": [("AI toys", "75% China AI-toy CAGR"),
                    ("Globalization", "+12x Pop Mart overseas YoY")],
        "risks": [("Single-IP dependency", "many licenses run 1-3 years"),
                  ("Homogenization", "similar products and price points")]
    },
    resolution={
        "steps": [("Back AI toys", "Target the smart-companion demand pool"),
                  ("Back globalization", "Use China cost base for DTC export")]
    },
    thesis={
        "title": "Thesis",
        "items": [("Base is attractive", ""),
                  ("Two engines drive upside", ""),
                  ("Underwrite every bet", "Concentration and sameness define risk")]
    }
)
```

This is a native PPTX component. Pixel QA still decides whether the result is
commercially acceptable.

**KPI chart dashboard**
Use this for KPI dashboard pages: metric strip, bounded chart
panels, interpretation cards, and optional evidence band.

```python
kpi_chart_dashboard(
    sl,
    metrics=[
        ("Sales area", "8.81 bn sqm", "-8.7% YoY"),
        ("Sales value", "RMB 8.39 tn", "-12.6% YoY"),
        ("Inventory", "766.32 mn sqm", "+1.6% YoY"),
        ("New starts", "-66%", "supply actively shrinking"),
    ],
    charts=[
        {"title": "Sales growth moved back to decline",
         "categories": ["2024", "2025", "2026"],
         "series": [("Sales area YoY", [-18, -9, -15]),
                    ("Sales value YoY", [-16, -13, -20])],
         "chart_type": "line",
         "note": "Value weakness persisted despite narrower area decline."},
        {"title": "Inventory remains elevated",
         "categories": ["Sales area", "For sale", "New starts"],
         "series": [("Billion sqm", [8.8, 7.7, 5.8])],
         "chart_type": "column",
         "note": "Supply is shrinking, but clearing remains incomplete."},
    ],
    insight_cards=[
        {"title": "What moved", "bullets": ["Policy pulse faded after 2024", "Volume stayed below peak"]},
        {"title": "What matters", "bullets": ["Inventory is still high", "Price pressure remains visible"]},
        {"title": "What to do", "bullets": ["Plan slower volume", "Keep pricing discipline"]},
    ],
    evidence_items=[("Read", "Bottoming is fragile, not self-sustaining.")]
)
```

**Dashboard with insight rail**
Use this when the dashboard needs a strong thesis/action/risk rail on the
right, rather than a bottom-only commentary strip.

```python
dashboard_insight_rail(
    sl,
    metrics=[
        ("Revenue", "RMB 72.5B", "+18% YoY"),
        ("Margin", "55.3%", "+2.1ppt"),
        ("Stores", "13.1K", "+30% YoY"),
    ],
    charts=[
        {"title": "Revenue keeps compounding",
         "categories": ["2020", "2021", "2022", "2023", "2024"],
         "series": [("Revenue", [19, 21, 31, 47, 72])],
         "chart_type": "column",
         "note": "Growth is still broad-based."},
    ],
    rail_title="Thesis",
    rail_items=[
        ("Base is attractive", "Growth and margin remain investable."),
        ("Watch execution", "Channel scaling must not dilute store quality."),
        ("Next move", "Prioritize formats with repeatable unit economics."),
    ],
    evidence_items=[("Read", "The right rail carries the decision logic.")]
)
```

**Implementation agenda grid**
Use this for process, roadmap, rollout, and agenda pages where a bounded matrix
is more reliable than loose chevrons or radial loops.

```python
implementation_agenda_grid(
    sl,
    stages=[
        {"label": "1", "title": "Diagnose"},
        {"label": "2", "title": "Prioritize"},
        {"label": "3", "title": "Pilot"},
        {"label": "4", "title": "Scale"},
    ],
    rows=[
        {"label": "Metric", "items": ["Baseline gap", "Ranked pool", "Pilot KPI", "Scaled KPI"]},
        {"label": "Action", "items": ["Extract evidence", "Pick 2-3 bets", "Test operating model", "Codify playbook"]},
        {"label": "Risk", "items": ["Thin evidence", "Over-selection", "No owner", "Weak governance"]},
    ],
    summary_items=[
        ("Decision", "Sequence only the initiatives with proof-backed upside."),
        ("Guardrail", "Avoid a generic process slide without owner, metric, or risk row."),
    ]
)
```

**Evaluation matrix summary**
Use this for option comparison, cross-tab, assessment matrix, vendor scoring,
or competitive benchmark pages.

```python
evaluation_matrix_summary(
    sl,
    columns=["Option", "Growth", "Moat", "Execution", "Risk"],
    rows=[
        {"label": "AI platform",
         "note": "Highest upside",
         "cells": [
             {"status": "strong", "value": "High", "note": "Fastest demand pool"},
             {"status": "medium", "value": "Mixed", "note": "Moat still forming"},
             {"status": "medium", "value": "Build", "note": "Needs model ops"},
             {"status": "weak", "value": "High", "note": "Concentration risk"},
         ]},
        {"label": "Channel aggregator",
         "note": "Scale path",
         "cells": [
             {"status": "medium", "value": "Mid", "note": "Traffic-led"},
             {"status": "weak", "value": "Low", "note": "Overlap highest"},
             {"status": "strong", "value": "Ready", "note": "Retail playbook"},
             {"status": "medium", "value": "Manage", "note": "Merchandising risk"},
         ]},
    ],
    summaries=[
        {"metric": "1st", "title": "Prioritize AI platform", "body": "Best upside, but requires underwriting concentration risk."},
        {"metric": "Hedge", "title": "Pair with vertical IP", "body": "Adds moat and lowers head-to-head exposure."},
    ],
)
```

**Market bubble opportunity map**
Use this when segments must be compared by growth, profit, attractiveness, or
market size. It is a native editable replacement for pasted bubble charts.

```python
market_bubble_opportunity_map(
    sl,
    bubbles=[
        {"label": "Battery recycling", "x": 34.1, "y": 30, "size": 10, "note": "2030 size", "priority": "high"},
        {"label": "Financial services", "x": 10.4, "y": 13, "size": 14, "note": "scale pool", "priority": "core"},
        {"label": "Mobility", "x": 9.3, "y": 10, "size": 4, "note": "data-led", "priority": "watch"},
    ],
    x_axis=("Low", "Market growth", "High"),
    y_axis=("Low", "Profit growth", "High"),
    callouts=[
        ("Prioritize early high-growth pools", "Recycling and usage services sit in the highest-growth lane."),
        ("Keep financial services", "Scale and profit pool remain attractive despite mid-stage maturity."),
    ],
)
```

**Maturity stage landscape**
Use this for maturity maps where stages contain segments, representative
players, or entry logic. Prefer it over loose timelines when exact dates are
not the core argument.

```python
maturity_stage_landscape(
    sl,
    stages=[
        {"key": "early", "label": "Initial", "title": "Early pools"},
        {"key": "growth", "label": "Growth", "title": "Scaling pools"},
        {"key": "late", "label": "Late", "title": "Mature pools"},
    ],
    stage_metrics={"early": "CAGR 13.5%", "growth": "CAGR 10.2%", "late": "CAGR 7.6%"},
    rows=[
        {"label": "Value pools", "items": ["Refurbish/recycle; usage", "Aftermarket; finance; mobility", "Production; parts"]},
        {"label": "Entry logic", "items": ["Pilot partnerships", "Partner or invest", "Improve core capabilities"]},
        {"label": "Risk", "items": ["Regulatory and resource risk", "Customer acquisition risk", "Margin pressure"]},
    ],
    summary_items=[("Readout", "Use maturity to choose entry mode, not just market size.")]
)
```

**Driver decomposition tree**
Use this for revenue, cost, margin, or mechanism decomposition pages. Prefer it
over loose node diagrams because it preserves bounded structure,
branch evidence, and bottom implication cards.

```python
driver_decomposition_tree(
    sl,
    root={"label": "2030 revenue pool", "value": "RMB 4.8T", "note": "+8.1% CAGR"},
    branches=[
        {"title": "Volume expansion", "value": "+2.1T", "note": "EV adoption + replacement cycle",
         "priority": "core",
         "children": [("New energy", "55% penetration"), ("Exports", "RMB 640B pool")]},
        {"title": "Price / mix", "value": "+0.9T", "note": "premiumization and software attach",
         "priority": "high",
         "children": [("Smart cabin", "+14% attach"), ("ADAS", "+22% attach")]},
        {"title": "Aftermarket", "value": "+0.6T", "note": "fleet aging expands service demand",
         "priority": "watch",
         "children": [("Maintenance", "higher retention"), ("Parts", "channel shift")]},
    ],
    insight_cards=[
        {"title": "Largest lever", "body": "Volume remains the base, but mix explains the margin gap."},
        {"title": "Risk", "body": "Price competition can erase mix gains if brands lack moat."},
        {"title": "Action", "body": "Sequence entry around segments with attach-rate evidence."},
    ],
)
```

**Value-chain layer map**
Use this for industry-chain pages where the argument is who captures value at
each layer. Prefer it over chevrons when margin, cost, or player economics are
available.

```python
value_chain_layer_map(
    sl,
    layers=[
        {"label": "Downstream", "title": "Customer access", "metric": "35% gross margin",
         "players": [{"name": "OEM DTC", "role": "pricing control"},
                     {"name": "Dealers", "role": "inventory risk"},
                     {"name": "Platforms", "role": "lead traffic"}]},
        {"label": "Midstream", "title": "Services / software", "metric": "+18% CAGR",
         "players": [{"name": "Insurance", "role": "renewal pool"},
                     {"name": "Finance", "role": "credit spread"},
                     {"name": "ADAS", "role": "subscription attach"}]},
        {"label": "Upstream", "title": "Parts / supply", "metric": "scale advantage",
         "players": [{"name": "Battery", "role": "cost curve"},
                     {"name": "Components", "role": "localization"},
                     {"name": "Logistics", "role": "delivery SLA"}]},
    ],
    flows=["Demand signal | data + traffic", "Cost signal | parts + service capacity"],
    summary_items=[
        ("Readout", "Value capture moves toward customer access and software attach."),
        ("Implication", "Entrants need a layer choice, not a generic full-chain story."),
    ],
)
```

**Waterfall opportunity bridge**
Use this for P&L bridges, cost breakdowns, and initiative impact walks. It keeps
the bridge editable while adding a dense bottom evidence strip.

```python
waterfall_opportunity_bridge(
    sl,
    start={"label": "2025 baseline", "value": 120, "value_label": "RMB 120B"},
    steps=[
        {"label": "EV volume", "value": 42, "value_label": "+42"},
        {"label": "Software attach", "value": 18, "value_label": "+18"},
        {"label": "Price pressure", "value": -16, "value_label": "-16"},
        {"label": "Channel cost", "value": -9, "value_label": "-9"},
    ],
    opportunities=[
        {"title": "Upside concentration", "bullets": ["Volume and software explain most of the bridge."]},
        {"title": "Margin watch", "bullets": ["Price pressure offsets 27% of gross uplift."]},
        {"title": "Execution", "bullets": ["Protect channel cost before scaling acquisition spend."]},
    ],
)
```

**Table + annotation box**
```python
add_table(sl, LM, MAIN[0], CW, 2.5,
          ["Dim", "Option A", "Option B", "Option C"],
          data_rows, col_widths=[2.0, 3.4, 3.4, 3.4])
box(sl, LM, MAIN[0]+2.7, CW, 1.7, fill=C_WHITE, bcolor=C_BORDER, rounded=False)
txt(sl, LM+0.2, MAIN[0]+2.8, CW-0.4, 1.5, annotation_runs)
```

**Chevron process flow + support strip**
```python
add_flow(sl, [("STEP 1","Define","Detail..."), ...],
         highlight=2, arrow_ratio=0.55)
# Support strip below
sy = MAIN[0] + MAIN_H * 0.6
box(sl, LM, sy, CW, MAIN_H*0.38, fill=C_WHITE, bcolor=C_BORDER, rounded=False)
```

**Left diagram + right cards (split)**
```python
left, right = split_lr(0.52)
# Custom content in left region
box(sl, *left[:2], left[2], left[3], fill=C_WHITE, bcolor=C_BORDER, rounded=False)
# Equal cards in right region
card_rows = equal_rows(4, gap=0.12, region=right)
```

## Palette Quick Reference

```
#305496  C_PRIMARY   deep blue — nav bar, takeaway, panel headers, emphasis
#4472C4  C_ACCENT    consulting blue — chart bars, KPI numbers
#5B9BD5  C_SECOND    soft blue — secondary series, subtle emphasis
#D9EAF7  C_HIGH      local highlight only — small tag, one selected cell
#EAF1F8  C_PANEL     tiny local tint only — icon tile or rare table header
#B4C7E7  C_BORDER    thin border — card outlines, dividers, grid lines
#FFFFFF  C_WHITE     white — slide bg, card bg (dominant color)
#1C1917  C_TEXT      warm black — titles, body text
#666666  C_GREY      grey — source, captions, axis labels
```

White can dominate as the exhibit substrate, but it must be organized by borders,
headers, dividers, charts, tables, and evidence text. Deep blue only for
nav/header/takeaway/focal bars.
Pale blue should not become the default panel background.

## QA Checklist (Co work pixel loop)

```bash
python3 plugins/paopao-codex-plugin/scripts/paopao_run.py render-pptx-previews \
  --task-dir output/<task-name> \
  --pptx output/<task-name>/pptx/deck.pptx
python3 plugins/paopao-codex-plugin/scripts/paopao_run.py check \
  --task-dir output/<task-name> \
  --stage pptx \
  --pptx output/<task-name>/pptx/deck.pptx
open output/<task-name>/pptx/deck.pptx
```

Check each page for:
- [ ] Element overlap or bleeding
- [ ] Text overflow (cut off, running outside box)
- [ ] Large whitespace (main band < 85% filled)
- [ ] Thin content (few proof points, no secondary info, no visual anchor)
- [ ] Spacing inconsistency (gaps not uniform)
- [ ] Content covering takeaway/source
- [ ] Missing or invisible elements
- [ ] Placeholder text or low contrast

Record the result in `qa/powerpoint_review.json` with unique evidence for each
slide. The review must set `pixel_review_completed: true`,
`reviewed_all_slides: true`, `revision_rounds_completed >= 1`, and concrete
per-slide findings. The manifest records image paths and hashes automatically;
the reviewer does not need to copy hashes into the review.

Run low-cost structural/text checks before opening PowerPoint, but do not treat
them as visual QA. Actual rendered JPGs are the delivery gate. Fix by adjusting
content/font (goal function), not by moving coordinates. At least one
review/rerender round must be recorded. If still sparse → add proof or secondary
information; if still crowded → trim content.
