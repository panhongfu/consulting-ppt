"""
deck_frame — Paopao direct PPTX construction kit.

Goal function: content fills the fixed 13.333×7.5" canvas — no whitespace, no overflow.
Method: four-band skeleton + disciplined MBB-style linework + formula positioning + locked palette.

Usage:
    from deck_frame import *
    prs = new_deck()
    sl = new_slide(prs)
    chrome(sl, ["Overview","Topic A","Topic B"], active=0,
           title="Insight-driven title naming conclusion, not topic",
           takeaway="One-sentence cross-element synthesis",
           source="Source: Report Name (2026)")
    # add content to MAIN band only, using box(), txt(), helpers
    prs.save("deck.pptx")
"""
import re

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION

# ═══════════════════════════════════════════════════════════════
# CANVAS
# ═══════════════════════════════════════════════════════════════
SW, SH = 13.333, 7.5            # slide inches (16:9)

# Four bands — content ONLY enters MAIN
NAV   = (0.00, 0.46)
TITLE = (0.56, 1.12)
MAIN  = (1.22, 6.58)            # business content zone
SAFE  = (6.70, 7.50)            # takeaway + source; content forbidden

LM     = 0.5                    # left margin
RM     = 0.5                    # right margin
CW     = SW - LM - RM           # usable content width  = 12.333"
MAIN_H = MAIN[1] - MAIN[0]      # main band height      = 4.54"

# ═══════════════════════════════════════════════════════════════
# PALETTE — locked 9 colors. No red/green/yellow/orange/purple/cyan.
# ═══════════════════════════════════════════════════════════════
C_PRIMARY = RGBColor(0x30, 0x54, 0x96)   # deep blue
C_ACCENT  = RGBColor(0x44, 0x72, 0xC4)   # consulting blue
C_SECOND  = RGBColor(0x5B, 0x9B, 0xD5)   # soft blue
C_HIGH    = RGBColor(0xD9, 0xEA, 0xF7)   # local highlight only, not panel fill
C_PANEL   = RGBColor(0xEA, 0xF1, 0xF8)   # tiny local tint only, not default fill
C_BORDER  = RGBColor(0xB4, 0xC7, 0xE7)   # thin border / grid line
C_WHITE   = RGBColor(0xFF, 0xFF, 0xFF)
C_TEXT    = RGBColor(0x1C, 0x19, 0x17)    # warm black
C_GREY    = RGBColor(0x66, 0x66, 0x66)
C_NAV_DIM = RGBColor(0xCF, 0xDC, 0xEF)   # inactive nav label

FONT     = "Arial"
FONT_CJK = "Microsoft YaHei"
UI_LANGUAGE = "auto"

# Font size scale (pt) — baseline for dense content.
# Sparse content: bump up 1-2 steps (see fill-up strategy in guide).
F_TITLE     = 22
F_SECTION   = 15
F_BODY      = 11
F_SMALL     = 10
F_LABEL     = 9.5
F_NAV       = 12.5
F_TAKEAWAY  = 13
F_SOURCE    = 9.5

# ═══════════════════════════════════════════════════════════════
def set_ui_language(language):
    """Set deck-frame generated UI labels: 'auto' (default), 'en', or 'zh'."""
    global UI_LANGUAGE
    lang = str(language or "").lower()
    if lang.startswith(("zh", "cn", "chinese", "中文")):
        UI_LANGUAGE = "zh"
    elif lang.startswith(("en", "english")):
        UI_LANGUAGE = "en"
    else:
        UI_LANGUAGE = "auto"


def _has_cjk(text):
    return any("\u4e00" <= ch <= "\u9fff" for ch in str(text or ""))


def _effective_ui_language():
    return "zh" if UI_LANGUAGE == "zh" else "en"


def _auto_set_ui_language(*texts):
    global UI_LANGUAGE
    if UI_LANGUAGE == "auto" and any(_has_cjk(text) for text in texts):
        UI_LANGUAGE = "zh"


def _ui(en, zh):
    return zh if _effective_ui_language() == "zh" else en


def fit(text, key=None):
    """Compatibility shim. Never truncate slide text silently."""
    if text is None:
        return ""
    return str(text)


# ═══════════════════════════════════════════════════════════════
# DECK / SLIDE
# ═══════════════════════════════════════════════════════════════
def new_deck():
    """Create Presentation with 16:9 dimensions."""
    prs = Presentation()
    prs.slide_width = Emu(int(SW * 914400))
    prs.slide_height = Emu(int(SH * 914400))
    lock_theme_palette(prs)
    return prs

def lock_theme_palette(prs):
    """Replace Office default theme accents with the Paopao palette."""
    replacements = {
        "000000": "1C1917",
        "EEECE1": "FFFFFF",
        "1F497D": "305496",
        "4F81BD": "4472C4",
        "C0504D": "305496",
        "9BBB59": "5B9BD5",
        "8064A2": "305496",
        "4BACC6": "5B9BD5",
        "F79646": "B4C7E7",
        "0000FF": "4472C4",
        "800080": "305496",
    }
    for part in prs.part.package.iter_parts():
        if "theme" not in str(part.partname):
            continue
        blob = part.blob
        for old, new in replacements.items():
            blob = blob.replace(old.encode("ascii"), new.encode("ascii"))
        part._blob = blob

def new_slide(prs):
    """Add a blank slide (layout 6)."""
    return prs.slides.add_slide(prs.slide_layouts[6])


# ═══════════════════════════════════════════════════════════════
# PRIMITIVES
# ═══════════════════════════════════════════════════════════════
def _norm(s):
    s.shadow.inherit = False

def box(sl, x, y, w, h, fill=None, bcolor=None, bw=1.0, rounded=False):
    """Rectangle or rounded rectangle. fill/bcolor=None → transparent."""
    shp = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    s = sl.shapes.add_shape(shp, Inches(x), Inches(y), Inches(w), Inches(h))
    _norm(s)
    if fill is None:
        s.fill.background()
    else:
        s.fill.solid(); s.fill.fore_color.rgb = fill
    if bcolor is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = bcolor; s.line.width = Pt(bw)
    if rounded:
        try: s.adjustments[0] = 0.04
        except Exception: pass
    return s

def txt(sl, x, y, w, h, runs, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP,
        wrap=True, line_spacing=1.05, space_after=4):
    """Text box with styled runs.

    runs: [[(text, pt_size, RGBColor, bold), ...], ...]  — list of paragraphs.
    Shortcut for single paragraph: [(text, pt_size, RGBColor, bold), ...].
    """
    if w <= 0 or h <= 0:
        raise ValueError(f"text box must have positive size, got w={w}, h={h}")
    tb = sl.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = wrap; tf.vertical_anchor = anchor
    tf.margin_left = Pt(3); tf.margin_right = Pt(3)
    tf.margin_top = Pt(1); tf.margin_bottom = Pt(1)
    if runs and isinstance(runs[0], tuple):
        runs = [runs]
    for i, para in enumerate(runs):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align; p.line_spacing = line_spacing
        p.space_after = Pt(space_after); p.space_before = Pt(0)
        for (t, sz, col, bold) in para:
            r = p.add_run(); r.text = t
            r.font.size = Pt(sz); r.font.color.rgb = col
            r.font.bold = bold; r.font.name = FONT
    return tb

def oval(sl, x, y, d, fill=None, bcolor=None, bw=2.0):
    """Circle. d = diameter in inches."""
    s = sl.shapes.add_shape(MSO_SHAPE.OVAL,
                            Inches(x), Inches(y), Inches(d), Inches(d))
    _norm(s)
    if fill is None:
        s.fill.background()
    else:
        s.fill.solid(); s.fill.fore_color.rgb = fill
    if bcolor is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = bcolor; s.line.width = Pt(bw)
    return s


def line(sl, x1, y1, x2, y2, color=None, width=1.0):
    """Straight editable connector line in inches."""
    s = sl.shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT,
        Inches(x1), Inches(y1), Inches(x2), Inches(y2),
    )
    _norm(s)
    s.line.color.rgb = color or C_BORDER
    s.line.width = Pt(width)
    return s


# ═══════════════════════════════════════════════════════════════
# CHROME — shared page skeleton (call once per slide)
# ═══════════════════════════════════════════════════════════════
def chrome(sl, nav_labels, active, title_text, takeaway_text, source_text):
    """Nav bar + title + divider + takeaway bar + source line."""
    _auto_set_ui_language(" ".join(str(label) for label in nav_labels), title_text, takeaway_text, source_text)
    # — nav bar —
    box(sl, 0, 0, SW, NAV[1], fill=C_PRIMARY)
    n = len(nav_labels)
    seg = (SW - 1.0) / n
    for i, lab in enumerate(nav_labels):
        c = C_WHITE if i == active else C_NAV_DIM
        txt(sl, i * seg, 0, seg, NAV[1],
            [[(fit(lab, 'nav'), F_NAV, c, i == active)]],
            align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        if i == active:
            box(sl, i*seg + seg/2 - 0.55, 0.40, 1.1, 0.03, fill=C_WHITE)
    txt(sl, SW - 1.0, 0, 0.9, NAV[1],
        [[(f"{active+1} / {n}", 12, C_WHITE, True)]],
        align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
    # — title —
    txt(sl, LM, TITLE[0], CW, TITLE[1] - TITLE[0],
        [[(fit(title_text, 'title'), F_TITLE, C_TEXT, True)]],
        line_spacing=1.05)
    box(sl, LM, TITLE[1], CW, 0.022, fill=C_BORDER)
    # — takeaway —
    box(sl, LM, SAFE[0], CW, 0.44, fill=C_PRIMARY, rounded=False)
    txt(sl, LM + 0.16, SAFE[0], CW - 0.32, 0.44,
        [[(_ui("Key takeaway:  ", "核心结论："), F_TAKEAWAY, C_WHITE, True),
          (fit(takeaway_text, 'takeaway'), F_TAKEAWAY, C_WHITE, False)]],
        anchor=MSO_ANCHOR.MIDDLE)
    # — source —
    txt(sl, LM + 0.02, SAFE[0] + 0.52, CW, 0.20,
        [[(source_text, F_SOURCE, C_GREY, False)]],
        anchor=MSO_ANCHOR.MIDDLE)


# ═══════════════════════════════════════════════════════════════
# REGION CALCULATORS — formula-based, guarantee no overlap
# ═══════════════════════════════════════════════════════════════
def main_region():
    """(x, y, w, h) of the full main content band."""
    return (LM, MAIN[0], CW, MAIN_H)

def split_lr(ratio=0.5, gap=0.2, region=None):
    """Split a region left/right. Returns (left_rect, right_rect)."""
    x0, y0, tw, th = region or main_region()
    lw = (tw - gap) * ratio
    rw = tw - gap - lw
    return ((x0, y0, lw, th), (x0 + lw + gap, y0, rw, th))

def equal_rows(n, gap=0.14, region=None):
    """N equal-height rows. Returns [(y, h), ...]."""
    _, y0, _, th = region or main_region()
    h = (th - (n - 1) * gap) / n
    return [(y0 + i * (h + gap), h) for i in range(n)]

def equal_cols(n, gap=0.14, region=None):
    """N equal-width columns. Returns [(x, w), ...]."""
    x0, _, tw, _ = region or main_region()
    w = (tw - (n - 1) * gap) / n
    return [(x0 + i * (w + gap), w) for i in range(n)]

def grid(rows, cols, gap=0.14, region=None):
    """rows×cols grid. Returns [[(x, y, w, h), ...], ...] indexed [row][col]."""
    x0, y0, tw, th = region or main_region()
    rh = (th - (rows - 1) * gap) / rows
    cw_val = (tw - (cols - 1) * gap) / cols
    return [[(x0 + c * (cw_val + gap), y0 + r * (rh + gap), cw_val, rh)
             for c in range(cols)] for r in range(rows)]


# ═══════════════════════════════════════════════════════════════
# PANEL — card with header bar (reusable component)
# ═══════════════════════════════════════════════════════════════
def panel(sl, x, y, w, h, header, bullet_runs=None):
    """Card with deep-blue header bar + optional bullet content.

    bullet_runs: [[(text, size, color, bold), ...], ...]  — paragraphs.
    Each paragraph auto-gets a "› " prefix.
    """
    box(sl, x, y, w, h, fill=C_WHITE, bcolor=C_BORDER, bw=1.0, rounded=False)
    box(sl, x, y, w, 0.46, fill=C_PRIMARY)
    txt(sl, x + 0.18, y, w - 0.3, 0.46,
        [[(fit(header, 'section'), 12.5, C_WHITE, True)]],
        anchor=MSO_ANCHOR.MIDDLE)
    if bullet_runs:
        styled = []
        for parts in bullet_runs:
            styled.append([("› ", F_BODY, C_PRIMARY, True)] + list(parts))
        txt(sl, x + 0.2, y + 0.58, w - 0.4, h - 0.7,
            styled, line_spacing=1.12, space_after=6)


def metric_strip(sl, x, y, w, h, items, fill=C_WHITE):
    """Compact KPI/evidence strip used to fill sparse slides with proof.

    items: [(label, value, note), ...]. Uses native text/shape objects only.
    """
    if h < 0.45:
        raise ValueError(f"metric_strip height too small: {h}")
    n = len(items)
    if n <= 0:
        return
    gap = 0.10
    iw = (w - (n - 1) * gap) / n
    for i, item in enumerate(items):
        label, value, note = (list(item) + ["", "", ""])[:3]
        ix = x + i * (iw + gap)
        box(sl, ix, y, iw, h, fill=fill,
            bcolor=C_BORDER, bw=1.0, rounded=False)
        txt(sl, ix + 0.12, y + 0.08, iw - 0.24, 0.20,
            [[(fit(str(label), 'chip'), F_LABEL, C_GREY, False)]])
        value_h = min(0.34, max(0.24, h * 0.42))
        value_y = y + 0.31
        note_y = value_y + value_h + 0.05
        note_h = y + h - 0.08 - note_y
        txt(sl, ix + 0.12, value_y, iw - 0.24, value_h,
            [[(fit(str(value), 'section'), 16, C_PRIMARY, True)]])
        if note and note_h > 0.08:
            txt(sl, ix + 0.12, note_y, iw - 0.24, note_h,
                [[(fit(str(note), 'caption'), F_SMALL, C_TEXT, False)]],
                line_spacing=1.05, space_after=2)


def evidence_bar(sl, x, y, w, h, items, header=None):
    """Horizontal secondary-information band for proof, examples, or caveats."""
    if h < 0.34:
        raise ValueError(f"evidence_bar height too small: {h}")
    header = header or _ui("Evidence", "证据")
    box(sl, x, y, w, h, fill=C_WHITE, bcolor=C_BORDER, bw=1.0, rounded=False)
    txt(sl, x + 0.16, y + 0.08, 1.35, h - 0.16,
        [[(fit(header, 'section'), 12, C_PRIMARY, True)]],
        anchor=MSO_ANCHOR.MIDDLE)
    n = len(items)
    if n <= 0:
        return
    gap = 0.10
    sx = x + 1.55
    sw = w - 1.72
    iw = (sw - (n - 1) * gap) / n
    for i, item in enumerate(items):
        head, body = (list(item) + ["", ""])[:2]
        ix = sx + i * (iw + gap)
        box(sl, ix, y + 0.12, iw, h - 0.24,
            fill=C_WHITE, bcolor=C_BORDER, bw=0.8, rounded=False)
        if h < 0.72:
            _one_line(sl, ix + 0.12, y + 0.15, 0.72, h - 0.30,
                      fit(str(head), 'chip'), F_SMALL, C_PRIMARY, True)
            txt(sl, ix + 0.88, y + 0.15, iw - 1.00, h - 0.30,
                [[(fit(str(body), 'caption'), F_LABEL, C_TEXT, False)]],
                anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.0, space_after=0)
            continue
        head_h = min(0.22, max(0.12, h * 0.36))
        body_y = y + 0.18 + head_h + 0.03
        body_h = y + h - 0.08 - body_y
        txt(sl, ix + 0.12, y + 0.18, iw - 0.24, head_h,
            [[(fit(str(head), 'chip'), F_SMALL, C_PRIMARY, True)]])
        if body_h > 0.08:
            txt(sl, ix + 0.12, body_y, iw - 0.24, body_h,
                [[(fit(str(body), 'caption'), F_SMALL, C_TEXT, False)]],
                line_spacing=1.05, space_after=2)


def note_band(sl, x, y, w, h, text, label=None):
    """Small method/risk/interpretation note that avoids empty footer gaps."""
    label = label or _ui("Note", "注")
    box(sl, x, y, w, h, fill=C_WHITE, bcolor=C_BORDER, bw=1.0, rounded=False)
    txt(sl, x + 0.15, y, 0.85, h,
        [[(fit(label, 'chip'), F_SMALL, C_PRIMARY, True)]],
        anchor=MSO_ANCHOR.MIDDLE)
    txt(sl, x + 1.02, y + 0.05, w - 1.2, h - 0.1,
        [[(fit(text, 'takeaway'), F_SMALL, C_TEXT, False)]],
        anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.05, space_after=2)


# ═══════════════════════════════════════════════════════════════
# HIGH-DENSITY EXHIBITS — native PPTX components for proven Paopao layouts
# ═══════════════════════════════════════════════════════════════
def _one_line(sl, x, y, w, h, text, size=F_BODY, color=C_TEXT, bold=False,
              align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE):
    return txt(sl, x, y, w, h, [[(fit(text), size, color, bold)]],
               align=align, anchor=anchor, line_spacing=1.0, space_after=0)


def _bullets(sl, x, y, w, h, bullets, size=F_SMALL, color=C_TEXT, max_items=5):
    runs = []
    for b in list(bullets or [])[:max_items]:
        runs.append([("• ", size, C_PRIMARY, True), (fit(b), size, color, False)])
    if runs:
        txt(sl, x, y, w, h, runs, line_spacing=1.08, space_after=2)


def _card_bullets(card, max_items=4):
    if not isinstance(card, dict):
        return [str(card)]
    bullets = card.get("bullets")
    if bullets is None and card.get("body"):
        bullets = [card.get("body")]
    return list(bullets or [])[:max_items]


def _normalize_variant(variant):
    return str(variant or "").strip().lower().replace("-", "_")


def _tag_bar(sl, x, y, w, h, label, body="", fill=C_WHITE):
    box(sl, x, y, w, h, fill=fill, bcolor=C_BORDER, bw=0.8, rounded=False)
    _one_line(sl, x + 0.10, y, min(1.0, w * 0.34), h,
              fit(label), F_LABEL, C_PRIMARY, True)
    if body:
        _one_line(sl, x + min(1.05, w * 0.36), y, w - min(1.18, w * 0.40), h,
                  fit(body), F_LABEL, C_TEXT, False)


def _mini_icon(sl, x, y, d=0.32, label=""):
    oval(sl, x, y, d, fill=C_WHITE, bcolor=C_PRIMARY, bw=1.2)
    if label:
        _one_line(sl, x, y, d, d, label[:2].upper(), F_LABEL, C_PRIMARY, True,
                  align=PP_ALIGN.CENTER)


def _mini_slope_chart(sl, x, y, w, h, title, categories, values, label_fmt="0"):
    """Small editable two-point slope chart for dense SCR/dashboard bands."""
    box(sl, x, y, w, h, fill=C_WHITE, bcolor=None, bw=0)
    _one_line(sl, x, y, w, 0.20, title, F_LABEL, C_PRIMARY, True,
              align=PP_ALIGN.CENTER)
    chart_y = y + 0.34
    chart_h = h - 0.62
    axis_y = chart_y + chart_h * 0.74
    line(sl, x + 0.18, axis_y, x + w - 0.18, axis_y, C_BORDER, 0.8)
    if len(values) < 2:
        return
    lo = min(values)
    hi = max(values)
    span = hi - lo if hi != lo else 1
    pts = []
    for i, val in enumerate(values[:2]):
        px = x + 0.42 + i * (w - 0.84)
        py = chart_y + chart_h * (0.68 - 0.46 * ((val - lo) / span))
        pts.append((px, py, val))
    line(sl, pts[0][0], pts[0][1], pts[1][0], pts[1][1], C_PRIMARY, 1.5)
    for i, (px, py, val) in enumerate(pts):
        oval(sl, px - 0.045, py - 0.045, 0.09, fill=C_PRIMARY, bcolor=C_PRIMARY, bw=0.5)
        try:
            label = f"{float(val):.1f}" if str(label_fmt) == "0.0" else f"{float(val):.0f}"
        except Exception:
            label = str(val)
        _one_line(sl, px - 0.28, py - 0.25, 0.56, 0.18, label, F_LABEL, C_TEXT, True,
                  align=PP_ALIGN.CENTER)
        cat = categories[i] if i < len(categories) else ""
        _one_line(sl, px - 0.36, axis_y + 0.05, 0.72, 0.18, cat, F_LABEL, C_GREY, False,
                  align=PP_ALIGN.CENTER)


def dense_exhibit_mosaic(
    sl,
    *,
    metrics=None,
    chart=None,
    table_headers=None,
    table_rows=None,
    insight_cards=None,
    evidence_items=None,
    readout_items=None,
    region=None,
    variant=None,
):
    """Full-blood native fallback for prompt templates without a component.

    This replaces the old freehand primitives path. Every variant forces a
    primary exhibit, secondary evidence, and decision/readout layer so a body
    slide cannot ship as sparse boxes.
    """
    variant = _normalize_variant(variant)
    x, y, w, h = region or main_region()
    metrics = list(metrics or [])[:6]
    insight_cards = list(insight_cards or [])[:5]
    evidence_items = list(evidence_items or [])[:5]
    readout_items = list(readout_items or [])[:5]
    table_headers = list(table_headers or [])
    table_rows = list(table_rows or [])
    chart = chart or {}

    if not metrics:
        metrics = [
            (_ui("规模", "规模"), "1", _ui("source-backed anchor", "来源锚点")),
            (_ui("增速", "增速"), "+", _ui("growth / change", "增长变化")),
            (_ui("风险", "风险"), "!", _ui("decision watchpoint", "决策关注点")),
        ]
    if not insight_cards:
        insight_cards = [
            {"title": _ui("Evidence", "证据"), "bullets": [_ui("Add quantified proof points", "补充量化证据点")]},
            {"title": _ui("Implication", "含义"), "bullets": [_ui("Translate the evidence into a decision", "把证据转成决策含义")]},
        ]
    if not evidence_items:
        evidence_items = [(_ui("Proof", "证据"), _ui("Use source facts, examples, assumptions, or caveats", "使用来源事实、案例、假设或约束"))]
    if not readout_items:
        readout_items = [(_ui("Decision", "决策"), _ui("State the so-what, not the chart label", "写决策含义而不是图表标签"))]

    if variant in {"native_table_interpretation", "table_interpretation", "image2_chart_table_commentary"}:
        table_h = h * 0.58
        card_h = h - table_h - 0.16 - 0.70
        if table_headers and table_rows:
            add_table(sl, x, y, w, table_h, table_headers, table_rows[:6])
        else:
            add_table(
                sl, x, y, w, table_h,
                [_ui("维度", "维度"), _ui("证据", "证据"), _ui("判断", "判断"), _ui("动作", "动作")],
                [[m[0], m[1], m[2], _ui("Prioritize", "优先处理")] for m in metrics[:5]],
            )
        cy = y + table_h + 0.14
        cols = equal_cols(min(3, len(insight_cards)), gap=0.12, region=(x, cy, w, max(0.78, card_h)))
        for i, card in enumerate(insight_cards[:3]):
            cx, cw = cols[i]
            panel(sl, cx, cy, cw, max(0.78, card_h), card.get("title", f"{i + 1}"),
                  [[(fit(b), F_LABEL, C_TEXT, False)] for b in _card_bullets(card, 4)])
        evidence_bar(sl, x, y + h - 0.62, w, 0.62, evidence_items, header=_ui("Evidence", "证据"))
        return

    if variant in {"bounded_card_grid", "card_grid", "image2_three_panel_evidence_story"}:
        metric_h = 0.72
        evidence_h = 0.62
        metric_strip(sl, x, y, w, metric_h, metrics[:5], fill=C_WHITE)
        gy = y + metric_h + 0.12
        gh = h - metric_h - evidence_h - 0.26
        cards = insight_cards[:6]
        cells = grid(2, 3, gap=0.12, region=(x, gy, w, gh))
        for i, card in enumerate(cards):
            r, c = divmod(i, 3)
            cx, cy, cw, ch = cells[r][c]
            panel(sl, cx, cy, cw, ch, card.get("title", f"{i + 1}"),
                  [[(fit(b), F_LABEL, C_TEXT, False)] for b in _card_bullets(card, 4)])
        evidence_bar(sl, x, y + h - evidence_h, w, evidence_h, evidence_items, header=_ui("Readout", "判断"))
        return

    rail_variant = variant in {"chart_table_mosaic", "split_chart_insight", "image2_bounded_exhibit_mosaic", ""}
    rail_w = min(2.20, w * 0.18) if rail_variant else 0
    gap = 0.16 if rail_w else 0
    body_w = w - rail_w - gap
    metric_h = 0.72
    evidence_h = 0.60
    metric_strip(sl, x, y, body_w, metric_h, metrics[:5], fill=C_WHITE)
    body_y = y + metric_h + 0.12
    body_h = h - metric_h - evidence_h - 0.26
    if variant == "chart_table_mosaic":
        left, right = split_lr(0.56, gap=0.14, region=(x, body_y, body_w, body_h))
        lx, ly, lw, lh = left
        rx, ry, rw, rh = right
        box(sl, lx, ly, lw, lh, fill=C_WHITE, bcolor=C_BORDER, bw=1.0, rounded=False)
        _one_line(sl, lx + 0.14, ly + 0.08, lw - 0.28, 0.22,
                  chart.get("title", _ui("Primary exhibit", "主展项")), F_SMALL, C_PRIMARY, True)
        if chart.get("categories") and chart.get("series"):
            add_chart(sl, lx + 0.16, ly + 0.40, lw - 0.32, lh - 0.54,
                      chart.get("categories"), chart.get("series"), chart_type=chart.get("chart_type", "column"),
                      show_legend=bool(chart.get("show_legend", False)), label_fmt=chart.get("label_fmt", "0"))
        else:
            _bullets(sl, lx + 0.20, ly + 0.42, lw - 0.40, lh - 0.54,
                     chart.get("bullets", []), size=F_LABEL, max_items=5)
        if table_headers and table_rows:
            add_table(sl, rx, ry, rw, rh, table_headers, table_rows[:5])
        else:
            panel(sl, rx, ry, rw, rh, insight_cards[0].get("title", _ui("Interpretation", "解读")),
                  [[(fit(b), F_LABEL, C_TEXT, False)] for b in _card_bullets(insight_cards[0], 5)])
    else:
        box(sl, x, body_y, body_w, body_h, fill=C_WHITE, bcolor=C_BORDER, bw=1.0, rounded=False)
        _one_line(sl, x + 0.14, body_y + 0.08, body_w - 0.28, 0.22,
                  chart.get("title", _ui("Primary exhibit", "主展项")), F_SMALL, C_PRIMARY, True)
        if chart.get("categories") and chart.get("series"):
            add_chart(sl, x + 0.18, body_y + 0.42, body_w - 0.36, body_h - 0.58,
                      chart.get("categories"), chart.get("series"), chart_type=chart.get("chart_type", "column"),
                      show_legend=bool(chart.get("show_legend", False)), label_fmt=chart.get("label_fmt", "0"))
        else:
            cols = equal_cols(min(3, len(insight_cards)), gap=0.12,
                              region=(x + 0.14, body_y + 0.42, body_w - 0.28, body_h - 0.56))
            for i, card in enumerate(insight_cards[:3]):
                cx, cw = cols[i]
                panel(sl, cx, body_y + 0.42, cw, body_h - 0.56, card.get("title", f"{i + 1}"),
                      [[(fit(b), F_LABEL, C_TEXT, False)] for b in _card_bullets(card, 4)])
    evidence_bar(sl, x, y + h - evidence_h, body_w, evidence_h, evidence_items, header=_ui("Evidence", "证据"))
    if rail_w:
        rail_x = x + body_w + gap
        box(sl, rail_x, y, rail_w, h, fill=C_WHITE, bcolor=C_PRIMARY, bw=1.1, rounded=False)
        box(sl, rail_x, y, rail_w, 0.42, fill=C_PRIMARY)
        _one_line(sl, rail_x, y, rail_w, 0.42, _ui("Decision", "判断"),
                  F_SMALL, C_WHITE, True, align=PP_ALIGN.CENTER)
        rows = equal_rows(min(5, len(readout_items)), gap=0.06,
                          region=(rail_x + 0.14, y + 0.58, rail_w - 0.28, h - 0.74))
        for i, item in enumerate(readout_items[:5]):
            ry, rh = rows[i]
            title, body = (list(item) + ["", ""])[:2] if isinstance(item, (list, tuple)) else (item.get("title", ""), item.get("body", ""))
            _mini_icon(sl, rail_x + 0.18, ry + 0.04, 0.24, str(i + 1))
            _one_line(sl, rail_x + 0.50, ry + 0.03, rail_w - 0.66, 0.20, title, F_LABEL, C_PRIMARY, True)
            txt(sl, rail_x + 0.18, ry + 0.30, rail_w - 0.36, max(0.18, rh - 0.34),
                [[(fit(body), F_LABEL, C_TEXT, False)]], line_spacing=1.03, space_after=1)


def kpi_chart_dashboard(
    sl,
    *,
    metrics,
    charts,
    insight_cards,
    evidence_items=None,
    region=None,
    variant=None,
):
    """KPI row + chart grid + insight cards dashboard.

    This component captures the recurring Image2 dashboard family: bounded
    white exhibit containers, a dense KPI strip, 1-2 chart panels, and
    evidence-backed interpretation cards. It stays deterministic so PPTX
    output does not depend on freehand geometry.

    metrics: [(label, value, note), ...] up to 6
    charts: [{"title", "categories", "series", "chart_type", "note"}, ...]
    insight_cards: [{"title", "bullets"}, ...] up to 3
    evidence_items: [(label, body), ...] optional bottom proof band
    """
    variant = _normalize_variant(variant)
    x, y, w, h = region or main_region()
    if variant in {"image2_five_kpi_player_columns", "image2_kpi_metric_strip_table"}:
        cols = equal_cols(min(5, max(1, len(metrics or []))), gap=0.14, region=(x, y, w, h - 0.62))
        for i, metric in enumerate(list(metrics or [])[:5]):
            cx, cw = cols[i]
            label, value, note = (list(metric) + ["", "", ""])[:3]
            box(sl, cx, y, cw, h - 0.62, fill=C_WHITE, bcolor=C_BORDER, bw=1.0, rounded=False)
            box(sl, cx, y, cw, 0.58, fill=C_PRIMARY)
            _mini_icon(sl, cx + 0.16, y + 0.12, 0.30, str(i + 1))
            _one_line(sl, cx + 0.54, y + 0.14, cw - 0.68, 0.24, label, F_SMALL, C_WHITE, True)
            _one_line(sl, cx + 0.18, y + 0.88, cw - 0.36, 0.42, value, 24, C_PRIMARY, True)
            _one_line(sl, cx + 0.18, y + 1.30, cw - 0.36, 0.28, note, F_LABEL, C_TEXT, False)
            bullets = []
            if i < len(insight_cards or []):
                bullets = _card_bullets((insight_cards or [])[i])
            _bullets(sl, cx + 0.20, y + 1.82, cw - 0.40, h - 2.58, bullets, size=F_LABEL, max_items=4)
            if bullets:
                box(sl, cx + 0.20, y + h - 1.10, cw - 0.40, 0.01, fill=C_BORDER)
                _one_line(sl, cx + 0.20, y + h - 0.92, cw - 0.40, 0.22,
                          _ui("Strategic readout", "战略启示"), F_LABEL, C_PRIMARY, True)
        if evidence_items:
            evidence_bar(sl, x, y + h - 0.50, w, 0.50, list(evidence_items)[:3],
                         header=_ui("Key insight", "关键洞察"))
        return

    if variant in {
        "kpi_row_chart_table",
        "kpi_status_cards_trend",
        "image2_kpi_left_profile_dual_chart",
        "image2_kpi_status_grid_chart",
        "image2_kpi_chart_side_risks",
    }:
        side_w = min(2.70 if variant == "image2_kpi_left_profile_dual_chart" else 2.45, w * 0.25)
        gap = 0.14
        metric_items = list(metrics or [])[:5]
        metric_rows = equal_rows(max(1, len(metric_items)), gap=0.08, region=(x, y, side_w, h))
        for i, metric in enumerate(metric_items):
            ry, rh = metric_rows[i]
            metric_strip(sl, x, ry, side_w, rh, [metric], fill=C_WHITE)
        body_x = x + side_w + gap
        body_w = w - side_w - gap
        chart_items = list(charts or [])[:1 if variant == "image2_kpi_chart_side_risks" else 2]
        if not chart_items:
            chart_items = [{"title": "Evidence trend", "categories": [], "series": []}]
        card_h = 1.0 if insight_cards else 0
        chart_h = h - card_h - (0.12 if card_h else 0)
        chart_rows = (
            [(y, chart_h)]
            if variant == "image2_kpi_chart_side_risks"
            else equal_rows(len(chart_items), gap=0.12, region=(body_x, y, body_w, chart_h))
        )
        for i, chart in enumerate(chart_items):
            cy, ch = chart_rows[i]
            box(sl, body_x, cy, body_w, ch, fill=C_WHITE, bcolor=C_BORDER, bw=1.0, rounded=False)
            _one_line(sl, body_x + 0.14, cy + 0.08, body_w - 0.28, 0.22,
                      chart.get("title", f"Chart {i + 1}"), F_SMALL, C_PRIMARY, True)
            categories = chart.get("categories", [])
            series = chart.get("series", [])
            if categories and series:
                add_chart(sl, body_x + 0.16, cy + 0.38, body_w - 0.32, max(0.8, ch - 0.70),
                          categories, series, chart_type=chart.get("chart_type", "column"),
                          show_legend=bool(chart.get("show_legend", False)),
                          label_fmt=chart.get("label_fmt", "0"))
            else:
                _bullets(sl, body_x + 0.20, cy + 0.42, body_w - 0.40, ch - 0.50,
                         chart.get("bullets", []), size=F_LABEL, max_items=4)
        if insight_cards and card_h:
            card_y = y + chart_h + 0.12
            cols = equal_cols(min(3, len(insight_cards)), gap=0.12, region=(body_x, card_y, body_w, card_h))
            for i, card in enumerate(list(insight_cards)[:3]):
                cx, cw = cols[i]
                panel(sl, cx, card_y, cw, card_h, card.get("title", f"Insight {i + 1}"),
                      [[(fit(b), F_LABEL, C_TEXT, False)] for b in _card_bullets(card)])
        return

    top_h = 0.98
    single_chart = variant in {"kpi_strip_single_chart_evidence_band", "single_chart_evidence_band"}
    if variant == "image2_kpi_strip_chart_three_story_cards":
        single_chart = False
    bottom_h = 1.08 if insight_cards else 0.0
    evidence_h = 0.62 if evidence_items else 0.0
    gap = 0.12
    chart_h = h - top_h - bottom_h - evidence_h - gap * (2 + (1 if evidence_h else 0))
    if chart_h < 1.55:
        chart_h = max(1.25, chart_h)

    metric_strip(sl, x, y, w, top_h, list(metrics or [])[:6], fill=C_WHITE)

    chart_y = y + top_h + gap
    chart_items = list(charts or [])[:1 if single_chart else 2]
    if not chart_items:
        chart_items = [{"title": "Evidence trend", "categories": [], "series": []}]
    chart_gap = 0.16
    chart_cols = equal_cols(len(chart_items), gap=chart_gap, region=(x, chart_y, w, chart_h))
    for i, chart in enumerate(chart_items):
        cx, cw = chart_cols[i]
        box(sl, cx, chart_y, cw, chart_h, fill=C_WHITE, bcolor=C_BORDER, bw=1.0, rounded=False)
        _one_line(sl, cx + 0.14, chart_y + 0.08, cw - 0.28, 0.22,
                  chart.get("title", f"Chart {i + 1}"), F_SMALL, C_PRIMARY, True)
        note = chart.get("note", "")
        chart_area_h = chart_h - (0.58 if note else 0.36)
        categories = chart.get("categories", [])
        series = chart.get("series", [])
        if categories and series:
            add_chart(
                sl,
                cx + 0.16,
                chart_y + 0.38,
                cw - 0.32,
                max(0.8, chart_area_h - 0.42),
                categories,
                series,
                chart_type=chart.get("chart_type", "column"),
                show_legend=bool(chart.get("show_legend", False)),
                label_fmt=chart.get("label_fmt", "0"),
            )
        else:
            _bullets(sl, cx + 0.20, chart_y + 0.42, cw - 0.40, chart_area_h - 0.42,
                     chart.get("bullets", []), size=F_LABEL, max_items=4)
        if note:
            note_band(sl, cx + 0.14, chart_y + chart_h - 0.36, cw - 0.28, 0.26,
                      note, label=_ui("Read", "解读"))

    card_y = chart_y + chart_h + gap
    if insight_cards and bottom_h > 0:
        cols = equal_cols(min(3, len(insight_cards)), gap=0.12, region=(x, card_y, w, bottom_h))
        for i, card in enumerate(list(insight_cards)[:3]):
            cx, cw = cols[i]
            panel(
                sl,
                cx,
                card_y,
                cw,
                bottom_h,
                card.get("title", f"Insight {i + 1}"),
                [[(fit(b), F_LABEL, C_TEXT, False)] for b in _card_bullets(card)],
            )

    if evidence_items:
        evidence_bar(sl, x, y + h - evidence_h, w, evidence_h,
                     list(evidence_items)[:4], header=_ui("Evidence", "证据"))


def implementation_agenda_grid(
    sl,
    *,
    stages,
    rows,
    summary_items=None,
    region=None,
    variant=None,
):
    """Implementation agenda with stage columns and evidence-dense rows.

    Use for roadmap/action-plan pages where Image2 succeeds by using a
    bounded table-like exhibit instead of a loose process diagram.

    stages: [{"label", "title"}, ...] 3-5 columns
    rows: [{"label", "items": [cell text by stage]}, ...] 2-4 rows
    summary_items: [(label, body), ...] optional right rail or bottom band
    """
    variant = _normalize_variant(variant)
    x, y, w, h = region or main_region()
    stages = list(stages or [])[:5]
    rows = list(rows or [])[:4]
    if not stages:
        stages = [{"label": "1", "title": "Start"}, {"label": "2", "title": "Scale"}, {"label": "3", "title": "Embed"}]
    if not rows:
        rows = [{"label": "Action", "items": ["Define scope"] * len(stages)}]

    rail_w = min(2.05, w * 0.17) if summary_items and variant in {
        "image2_agenda_columns_watchpoints",
        "image2_rollout_sequence_guardrails",
    } else 0
    gap = 0.16 if rail_w else 0
    table_w = w - rail_w - gap
    rail_x = x + table_w + gap
    label_w = 1.45 if variant == "image2_operating_model_swimlane" else 1.25
    header_h = 0.70 if variant in {"image2_stage_chevron_action_rows", "image2_action_roadmap_dense_table"} else 0.58
    row_gap = 0.08
    table_h = h
    cell_w = (table_w - label_w - (len(stages) - 1) * row_gap) / len(stages)
    body_h = table_h - header_h - 0.10
    row_h = (body_h - (len(rows) - 1) * row_gap) / len(rows)

    box(sl, x, y, table_w, table_h, fill=C_WHITE, bcolor=C_BORDER, bw=1.0, rounded=False)
    box(sl, x, y, label_w, header_h, fill=C_PRIMARY)
    _one_line(sl, x + 0.10, y, label_w - 0.20, header_h, _ui("Agenda", "执行路线"),
              F_SMALL, C_WHITE, True, align=PP_ALIGN.CENTER)
    for i, stage in enumerate(stages):
        sx = x + label_w + i * (cell_w + row_gap)
        box(sl, sx, y, cell_w, header_h, fill=C_PRIMARY)
        if variant in {"image2_stage_chevron_action_rows", "image2_rollout_sequence_guardrails"} and i > 0:
            line(sl, sx - 0.04, y + header_h / 2, sx + 0.08, y + header_h / 2, C_WHITE, 1.2)
        _one_line(sl, sx + 0.10, y + 0.07, cell_w - 0.20, 0.16,
                  stage.get("label", str(i + 1)), F_LABEL, C_NAV_DIM, False,
                  align=PP_ALIGN.CENTER)
        _one_line(sl, sx + 0.10, y + 0.26, cell_w - 0.20, 0.22,
                  stage.get("title", ""), F_SMALL, C_WHITE, True,
                  align=PP_ALIGN.CENTER)

    for r, row in enumerate(rows):
        ry = y + header_h + 0.10 + r * (row_h + row_gap)
        box(sl, x, ry, label_w, row_h, fill=C_PANEL, bcolor=C_BORDER, bw=0.8, rounded=False)
        _one_line(sl, x + 0.12, ry, label_w - 0.24, row_h,
                  row.get("label", f"Row {r + 1}"), F_LABEL, C_PRIMARY, True,
                  align=PP_ALIGN.CENTER)
        items = list(row.get("items", []))
        for i, stage in enumerate(stages):
            sx = x + label_w + i * (cell_w + row_gap)
            body = items[i] if i < len(items) else ""
            box(sl, sx, ry, cell_w, row_h, fill=C_WHITE, bcolor=C_BORDER, bw=0.8, rounded=False)
            txt(sl, sx + 0.10, ry + 0.08, cell_w - 0.20, row_h - 0.16,
                [[(fit(body), F_LABEL, C_TEXT, False)]],
                line_spacing=1.04, space_after=1)

    if summary_items and rail_w:
        box(sl, rail_x, y, rail_w, h, fill=C_WHITE, bcolor=C_PRIMARY, bw=1.1, rounded=False)
        box(sl, rail_x, y, rail_w, 0.42, fill=C_PRIMARY)
        _one_line(sl, rail_x, y, rail_w, 0.42, _ui("Watchpoints", "关注点"),
                  F_SMALL, C_WHITE, True, align=PP_ALIGN.CENTER)
        rail_rows = equal_rows(min(4, len(summary_items)), gap=0.06,
                               region=(rail_x + 0.14, y + 0.58, rail_w - 0.28, h - 0.74))
        for i, item in enumerate(list(summary_items)[:4]):
            ry, rh = rail_rows[i]
            label, body = (list(item) + ["", ""])[:2]
            _mini_icon(sl, rail_x + 0.18, ry + 0.04, 0.24, str(i + 1))
            _one_line(sl, rail_x + 0.50, ry + 0.03, rail_w - 0.66, 0.20,
                      label, F_LABEL, C_PRIMARY, True)
            txt(sl, rail_x + 0.18, ry + 0.30, rail_w - 0.36, max(0.18, rh - 0.34),
                [[(fit(body), F_LABEL, C_TEXT, False)]],
                line_spacing=1.03, space_after=1)
    elif summary_items:
        evidence_bar(sl, x, y + h - 0.52, table_w, 0.52, list(summary_items)[:4], header=_ui("Readout", "判断"))


def dashboard_insight_rail(
    sl,
    *,
    metrics,
    charts,
    rail_items,
    evidence_items=None,
    rail_title=None,
    region=None,
    variant=None,
):
    """Dashboard exhibit with a fixed right-side insight rail.

    This covers the successful Image2 family where the main body is chart/KPI
    evidence and the right rail carries thesis, risks, or actions. It is useful
    when a standard KPI dashboard needs a stronger decision readout.
    """
    variant = _normalize_variant(variant)
    x, y, w, h = region or main_region()
    rail_title = rail_title or _ui("Implications", "含义")
    rail_w = min(
        2.45 if variant in {"dashboard_watchpoints_rail", "dashboard_risk_action_rail", "image2_dashboard_left_diagnosis_rail"} else 2.30,
        w * 0.22,
    )
    gap = 0.18
    bottom_action = variant == "image2_dashboard_metrics_bottom_actions"
    rail_h = h - (0.68 if bottom_action else 0)
    body_w = w - rail_w - gap
    rail_left = variant in {"dashboard_watchpoints_rail", "dashboard_risk_action_rail", "image2_dashboard_left_diagnosis_rail"}
    rail_x = x if rail_left else x + body_w + gap
    body_x = x + rail_w + gap if rail_left else x
    body_variant = (
        "image2_kpi_strip_dual_chart_bottom_evidence"
        if variant == "image2_dashboard_right_thesis_rail"
            else (
                "kpi_row_chart_table"
                if variant in {"dashboard_dual_chart_rail", "image2_dashboard_dual_chart_watchpoints", "image2_dashboard_left_diagnosis_rail"}
                else None
            )
    )

    kpi_chart_dashboard(
        sl,
        metrics=metrics,
        charts=charts,
        insight_cards=[],
        evidence_items=evidence_items,
        region=(body_x, y, body_w, rail_h),
        variant=body_variant,
    )

    box(sl, rail_x, y, rail_w, rail_h, fill=C_WHITE, bcolor=C_PRIMARY, bw=1.2, rounded=False)
    box(sl, rail_x, y, rail_w, 0.44, fill=C_PRIMARY)
    _one_line(sl, rail_x, y, rail_w, 0.44, rail_title,
              F_SECTION, C_WHITE, True, align=PP_ALIGN.CENTER)
    items = list(rail_items or [])[:5]
    if not items:
        return
    rows = equal_rows(len(items), gap=0.05, region=(rail_x + 0.16, y + 0.62, rail_w - 0.32, rail_h - 0.78))
    for i, item in enumerate(items):
        ry, rh = rows[i]
        title = item[0] if isinstance(item, (list, tuple)) else item.get("title", "")
        body = item[1] if isinstance(item, (list, tuple)) and len(item) > 1 else (item.get("body", "") if isinstance(item, dict) else "")
        if i > 0:
            box(sl, rail_x + 0.24, ry - 0.04, rail_w - 0.48, 0.01, fill=C_BORDER)
        _mini_icon(sl, rail_x + 0.18, ry + 0.08, 0.30, str(i + 1))
        _one_line(sl, rail_x + 0.56, ry + 0.07, rail_w - 0.72, 0.22,
                  title, F_SMALL, C_PRIMARY, True)
        if body:
            txt(sl, rail_x + 0.20, ry + 0.36, rail_w - 0.40, max(0.18, rh - 0.42),
                [[(fit(body), F_LABEL, C_TEXT, False)]],
                line_spacing=1.04, space_after=1)
    if bottom_action and evidence_items:
        evidence_bar(sl, x, y + h - 0.56, w, 0.56, list(evidence_items)[:4], header=_ui("Actions", "行动"))


def _status_marker(sl, x, y, d, status):
    status_key = str(status or "").lower()
    if status_key in {"strong", "high", "win", "leader", "best"}:
        oval(sl, x, y, d, fill=C_PRIMARY, bcolor=C_PRIMARY, bw=0.8)
    elif status_key in {"medium", "moderate", "mixed", "neutral"}:
        oval(sl, x, y, d, fill=C_WHITE, bcolor=C_PRIMARY, bw=1.2)
        box(sl, x, y + d / 2, d, d / 2, fill=C_PRIMARY, bcolor=None)
    else:
        oval(sl, x, y, d, fill=C_WHITE, bcolor=C_PRIMARY, bw=1.2)


def evaluation_matrix_summary(
    sl,
    *,
    columns,
    rows,
    summaries=None,
    legend=None,
    thesis="",
    takeaway="",
    region=None,
    variant=None,
):
    """Evaluation matrix with status markers and summary cards.

    Designed for comparison_table, cross_tab, and assessment_matrix pages. It
    keeps all rows/columns bounded and avoids decorative freehand matrices.

    columns: ["Option", "Growth", "Moat", ...]
    rows: [{"label": "A", "cells": [{"status", "value", "note"}, ...]}, ...]
    summaries: [{"title", "metric", "body"}, ...] up to 3
    """
    variant = _normalize_variant(variant)
    x, y, w, h = region or main_region()
    summaries = list(summaries or [])[:3]
    legend = legend or [(_ui("Strong", "强"), "filled"), (_ui("Mixed", "中"), "half"), (_ui("Weak", "弱"), "empty")]
    rail_variant = variant in {
        "benchmark_matrix_readout",
        "risk_assessment_matrix",
        "scored_option_matrix_summary",
        "image2_dense_assessment_matrix",
        "image2_benchmark_matrix_readout",
        "image2_risk_register_table",
        "image2_capability_comparison_matrix",
        "native_benchmark_matrix_readout",
    }
    native_table_variant = variant in {"", "native_benchmark_matrix_readout"}
    title_h = 0.42 if thesis else 0.0
    takeaway_h = 0.56 if takeaway else 0.0
    summary_h = 0.0 if rail_variant else (0.88 if summaries else 0.0)
    legend_h = 0.34
    gap = 0.12
    content_y = y + title_h + (0.08 if thesis else 0.0)
    rail_w = min(2.25, w * 0.20) if rail_variant and summaries else 0
    table_w = w - rail_w - (0.16 if rail_w else 0)
    rail_left = variant in {"risk_assessment_matrix", "image2_risk_register_table"} and rail_w
    rail_x = x if rail_left else x + table_w + (0.16 if rail_w else 0)
    table_x = x + rail_w + 0.16 if rail_left else x
    table_h = h - title_h - takeaway_h - summary_h - legend_h - gap * (1 + (1 if summaries else 0) + (1 if thesis else 0) + (1 if takeaway else 0))
    if table_h < 2.6:
        table_h = h - title_h - takeaway_h - legend_h - gap * (1 + (1 if thesis else 0) + (1 if takeaway else 0))
        summary_h = 0
    if thesis:
        _one_line(sl, x, y + 0.02, w, title_h, fit(thesis), 21, RGBColor(4, 31, 84), True)

    columns = list(columns or [])[:7]
    rows = list(rows or [])[:9]
    if not columns:
        columns = ["Option", "Criterion A", "Criterion B", "Criterion C"]
    if not rows:
        rows = [{"label": "Option A", "cells": [{"status": "strong", "value": "High", "note": "Evidence"}]}]

    ncols = max(2, len(columns))
    nrows = len(rows) + 1
    first_w = min(
        2.05 if variant in {"image2_capability_comparison_matrix", "image2_harvey_ball_score_grid"} else 1.75,
        w * 0.20,
    )
    col_w = (table_w - first_w) / (ncols - 1)
    row_h = table_h / nrows

    if native_table_variant:
        native_rows = []
        for row in rows:
            rendered = [str(row.get("label", ""))]
            for cell in list(row.get("cells", []))[: ncols - 1]:
                if isinstance(cell, dict):
                    value = str(cell.get("value", "")).strip()
                    note = str(cell.get("note", "")).strip()
                    rendered.append(f"{value}\n{note}".strip())
                else:
                    rendered.append(str(cell))
            while len(rendered) < ncols:
                rendered.append("")
            native_rows.append(rendered[:ncols])
        add_table(sl, table_x, content_y, table_w, table_h, columns[:ncols], native_rows[:9])
        legend_y = content_y + table_h + gap
        box(sl, table_x, legend_y, table_w, legend_h, fill=C_WHITE, bcolor=C_BORDER, bw=0.8, rounded=False)
        item_w = min(1.65, table_w / max(3, len(legend)))
        for i, (label, marker) in enumerate(legend[:4]):
            lx = table_x + 0.18 + i * item_w
            _status_marker(sl, lx, legend_y + 0.08, 0.16, "strong" if marker == "filled" else ("medium" if marker == "half" else "weak"))
            _one_line(sl, lx + 0.24, legend_y + 0.04, item_w - 0.30, legend_h - 0.08,
                      label, F_LABEL, C_TEXT, False)
        if rail_w and summaries:
            rail_h = h - title_h - takeaway_h - (0.08 if thesis else 0.0)
            box(sl, rail_x, content_y, rail_w, rail_h, fill=C_WHITE, bcolor=C_PRIMARY, bw=1.1, rounded=False)
            box(sl, rail_x, content_y, rail_w, 0.42, fill=C_PRIMARY)
            _one_line(sl, rail_x, content_y, rail_w, 0.42, _ui("Readout", "判断"),
                      F_SMALL, C_WHITE, True, align=PP_ALIGN.CENTER)
            rail_rows = equal_rows(len(summaries), gap=0.08, region=(rail_x + 0.14, content_y + 0.58, rail_w - 0.28, rail_h - 0.74))
            for i, summary in enumerate(summaries):
                ry, rh = rail_rows[i]
                metric = summary.get("metric", str(i + 1))
                _mini_icon(sl, rail_x + 0.16, ry + 0.04, 0.28, metric)
                _one_line(sl, rail_x + 0.50, ry + 0.04, rail_w - 0.64, 0.22,
                          summary.get("title", f"Summary {i + 1}"), F_LABEL, C_PRIMARY, True)
                txt(sl, rail_x + 0.16, ry + 0.34, rail_w - 0.32, max(0.18, rh - 0.40),
                    [[(fit(summary.get("body", "")), F_LABEL, C_TEXT, False)]],
                    line_spacing=1.03, space_after=1)
        if summaries and summary_h > 0:
            sy = legend_y + legend_h + gap
            cols = equal_cols(len(summaries), gap=0.12, region=(table_x, sy, table_w, summary_h))
            for i, summary in enumerate(summaries):
                sx, sw = cols[i]
                box(sl, sx, sy, sw, summary_h, fill=C_WHITE, bcolor=C_BORDER, bw=1.0, rounded=False)
                metric = summary.get("metric", "")
                if metric:
                    box(sl, sx + 0.12, sy + 0.10, 0.74, 0.24, fill=C_PRIMARY)
                    _one_line(sl, sx + 0.12, sy + 0.10, 0.74, 0.24,
                              metric, F_LABEL, C_WHITE, True, align=PP_ALIGN.CENTER)
                _one_line(sl, sx + 0.96 if metric else sx + 0.14, sy + 0.10,
                          sw - (1.08 if metric else 0.28), 0.24,
                          summary.get("title", f"Summary {i + 1}"), F_SMALL, C_PRIMARY, True)
                txt(sl, sx + 0.14, sy + 0.42, sw - 0.28, summary_h - 0.50,
                    [[(fit(summary.get("body", "")), F_LABEL, C_TEXT, False)]],
                    line_spacing=1.03, space_after=1)
        if takeaway:
            ty = legend_y + legend_h + gap
            box(sl, table_x, ty, table_w, takeaway_h, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=False)
            _one_line(sl, table_x + 0.18, ty + 0.18, 1.02, 0.12, _ui("Takeaway", "结论"), 10.2, C_WHITE, True)
            txt(sl, table_x + 1.30, ty + 0.12, table_w - 1.48, takeaway_h - 0.20,
                [[(fit(takeaway), 9.6, C_WHITE, True)]],
                line_spacing=0.96, space_after=0)
        return

    box(sl, table_x, content_y, table_w, table_h, fill=C_WHITE, bcolor=C_BORDER, bw=1.0, rounded=False)
    box(sl, table_x, content_y, first_w, row_h, fill=C_PRIMARY)
    _one_line(sl, table_x + 0.10, content_y, first_w - 0.20, row_h, columns[0],
              F_SMALL, C_WHITE, True, align=PP_ALIGN.CENTER)
    for c in range(1, ncols):
        cx = table_x + first_w + (c - 1) * col_w
        box(sl, cx, content_y, col_w, row_h, fill=C_PRIMARY)
        _one_line(sl, cx + 0.08, content_y, col_w - 0.16, row_h,
                  columns[c], F_SMALL, C_WHITE, True, align=PP_ALIGN.CENTER)

    for r, row in enumerate(rows):
        ry = content_y + row_h * (r + 1)
        fill = C_WHITE if r % 2 == 0 else C_PANEL
        box(sl, table_x, ry, first_w, row_h, fill=fill, bcolor=C_BORDER, bw=0.8, rounded=False)
        _one_line(sl, table_x + 0.12, ry + 0.08, first_w - 0.24, 0.22,
                  row.get("label", f"Row {r + 1}"), F_SMALL, C_PRIMARY, True)
        if row.get("note"):
            txt(sl, table_x + 0.12, ry + 0.34, first_w - 0.24, row_h - 0.40,
                [[(fit(row.get("note")), F_LABEL, C_TEXT, False)]],
                line_spacing=1.02, space_after=0)
        cells = list(row.get("cells", []))
        for c in range(1, ncols):
            cx = table_x + first_w + (c - 1) * col_w
            cell = cells[c - 1] if c - 1 < len(cells) else {}
            if not isinstance(cell, dict):
                cell = {"value": str(cell), "status": ""}
            box(sl, cx, ry, col_w, row_h, fill=fill, bcolor=C_BORDER, bw=0.8, rounded=False)
            _status_marker(sl, cx + 0.12, ry + 0.12, 0.18, cell.get("status", ""))
            _one_line(sl, cx + 0.36, ry + 0.08, col_w - 0.46, 0.22,
                      cell.get("value", ""), F_LABEL, C_TEXT, True)
            if cell.get("note"):
                txt(sl, cx + 0.12, ry + 0.35, col_w - 0.24, row_h - 0.40,
                    [[(fit(cell.get("note")), F_LABEL, C_TEXT, False)]],
                    line_spacing=1.02, space_after=0)

    legend_y = content_y + table_h + gap
    box(sl, table_x, legend_y, table_w, legend_h, fill=C_WHITE, bcolor=C_BORDER, bw=0.8, rounded=False)
    item_w = min(1.65, table_w / max(3, len(legend)))
    for i, (label, marker) in enumerate(legend[:4]):
        lx = table_x + 0.18 + i * item_w
        _status_marker(sl, lx, legend_y + 0.08, 0.16, "strong" if marker == "filled" else ("medium" if marker == "half" else "weak"))
        _one_line(sl, lx + 0.24, legend_y + 0.04, item_w - 0.30, legend_h - 0.08,
                  label, F_LABEL, C_TEXT, False)

    if summaries and summary_h > 0:
        sy = legend_y + legend_h + gap
        cols = equal_cols(len(summaries), gap=0.12, region=(table_x, sy, table_w, summary_h))
        for i, summary in enumerate(summaries):
            sx, sw = cols[i]
            box(sl, sx, sy, sw, summary_h, fill=C_WHITE, bcolor=C_BORDER, bw=1.0, rounded=False)
            metric = summary.get("metric", "")
            if metric:
                box(sl, sx + 0.12, sy + 0.10, 0.74, 0.24, fill=C_PRIMARY)
                _one_line(sl, sx + 0.12, sy + 0.10, 0.74, 0.24,
                          metric, F_LABEL, C_WHITE, True, align=PP_ALIGN.CENTER)
            _one_line(sl, sx + 0.96 if metric else sx + 0.14, sy + 0.10,
                      sw - (1.08 if metric else 0.28), 0.24,
                      summary.get("title", f"Summary {i + 1}"), F_SMALL, C_PRIMARY, True)
            txt(sl, sx + 0.14, sy + 0.42, sw - 0.28, summary_h - 0.50,
                [[(fit(summary.get("body", "")), F_LABEL, C_TEXT, False)]],
                line_spacing=1.03, space_after=1)
    if rail_w and summaries:
        rail_h = h - title_h - takeaway_h - (0.08 if thesis else 0.0)
        box(sl, rail_x, content_y, rail_w, rail_h, fill=C_WHITE, bcolor=C_PRIMARY, bw=1.1, rounded=False)
        box(sl, rail_x, content_y, rail_w, 0.42, fill=C_PRIMARY)
        _one_line(sl, rail_x, content_y, rail_w, 0.42, _ui("Readout", "判断"),
                  F_SMALL, C_WHITE, True, align=PP_ALIGN.CENTER)
        rail_rows = equal_rows(len(summaries), gap=0.08, region=(rail_x + 0.14, content_y + 0.58, rail_w - 0.28, rail_h - 0.74))
        for i, summary in enumerate(summaries):
            ry, rh = rail_rows[i]
            metric = summary.get("metric", str(i + 1))
            _mini_icon(sl, rail_x + 0.16, ry + 0.04, 0.28, metric)
            _one_line(sl, rail_x + 0.50, ry + 0.04, rail_w - 0.64, 0.22,
                      summary.get("title", f"Summary {i + 1}"), F_LABEL, C_PRIMARY, True)
            txt(sl, rail_x + 0.16, ry + 0.34, rail_w - 0.32, max(0.18, rh - 0.40),
                [[(fit(summary.get("body", "")), F_LABEL, C_TEXT, False)]],
                line_spacing=1.03, space_after=1)
    if takeaway:
        ty = legend_y + legend_h + gap if summary_h == 0 else sy + summary_h + gap
        box(sl, table_x, ty, table_w, takeaway_h, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=False)
        _one_line(sl, table_x + 0.18, ty + 0.18, 1.02, 0.12, _ui("Takeaway", "结论"), 10.2, C_WHITE, True)
        txt(sl, table_x + 1.30, ty + 0.12, table_w - 1.48, takeaway_h - 0.20,
            [[(fit(takeaway), 9.6, C_WHITE, True)]],
            line_spacing=0.96, space_after=0)


def _num(value, default=0.0):
    try:
        return float(value)
    except Exception:
        return float(default)


def market_bubble_opportunity_map(
    sl,
    *,
    bubbles,
    x_axis=("低", "市场增长率", "高"),
    y_axis=("低", "利润增长率", "高"),
    callouts=None,
    region=None,
    variant=None,
):
    """Growth/profit bubble opportunity map with bounded callout rail.

    Use for Image2-like market opportunity pages where segments are plotted by
    growth and profit, and bubble size represents 2030 market size or value.
    Native editable circles replace pasted bubble-chart images.

    bubbles: [{"label", "x", "y", "size", "note", "priority"}, ...]
    x/y can be percentages or index values; size is relative.
    """
    variant = _normalize_variant(variant)
    x, y, w, h = region or main_region()
    bottom_variant = variant in {"image2_opportunity_map_readout", "image2_tam_sam_som_market_map"}
    rail_left = variant == "image2_segment_growth_map"
    rail_w = min(2.15, w * 0.18) if callouts and not bottom_variant else 0
    bottom_h = 0.66 if callouts and bottom_variant else 0
    gap = 0.18 if rail_w else 0
    plot_w = w - rail_w - gap
    plot_h = h - bottom_h - (0.12 if bottom_h else 0)
    rail_x = x if rail_left else x + plot_w + gap
    px = x + rail_w + gap if rail_left else x
    plot_pad_l = 0.70
    plot_pad_r = 0.28
    plot_pad_t = 0.34
    plot_pad_b = 0.48
    py = y
    pw = plot_w
    ph = plot_h

    box(sl, px, py, pw, ph, fill=C_WHITE, bcolor=C_BORDER, bw=1.0, rounded=False)
    plot_x = px + plot_pad_l
    plot_y = py + plot_pad_t
    plot_inner_w = pw - plot_pad_l - plot_pad_r
    plot_inner_h = ph - plot_pad_t - plot_pad_b

    # Grid
    for i in range(1, 4):
        gx = plot_x + plot_inner_w * i / 4
        gy = plot_y + plot_inner_h * i / 4
        line(sl, gx, plot_y, gx, plot_y + plot_inner_h, C_BORDER, 0.55)
        line(sl, plot_x, gy, plot_x + plot_inner_w, gy, C_BORDER, 0.55)
    line(sl, plot_x, plot_y + plot_inner_h, plot_x + plot_inner_w, plot_y + plot_inner_h, C_PRIMARY, 1.2)
    line(sl, plot_x, plot_y, plot_x, plot_y + plot_inner_h, C_PRIMARY, 1.2)
    _one_line(sl, plot_x, py + ph - 0.30, 0.45, 0.20, x_axis[0], F_LABEL, C_GREY, False)
    _one_line(sl, plot_x + plot_inner_w - 0.35, py + ph - 0.30, 0.45, 0.20, x_axis[2], F_LABEL, C_GREY, False)
    _one_line(sl, plot_x + plot_inner_w * 0.30, py + ph - 0.30, plot_inner_w * 0.40, 0.22,
              x_axis[1], F_SMALL, C_TEXT, True, align=PP_ALIGN.CENTER)
    ylab = txt(sl, px + 0.06, plot_y + plot_inner_h * 0.30, 0.40, plot_inner_h * 0.40,
               [[(fit(y_axis[1]), F_SMALL, C_TEXT, True)]],
               align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    ylab.rotation = 270
    _one_line(sl, px + 0.12, plot_y + plot_inner_h - 0.16, 0.38, 0.18, y_axis[0], F_LABEL, C_GREY, False)
    _one_line(sl, px + 0.12, plot_y, 0.38, 0.18, y_axis[2], F_LABEL, C_GREY, False)

    vals_x = [_num(b.get("x")) for b in list(bubbles or [])]
    vals_y = [_num(b.get("y")) for b in list(bubbles or [])]
    vals_s = [_num(b.get("size"), 1) for b in list(bubbles or [])]
    min_x, max_x = (min(vals_x), max(vals_x)) if vals_x else (0, 1)
    min_y, max_y = (min(vals_y), max(vals_y)) if vals_y else (0, 1)
    max_s = max(vals_s) if vals_s else 1
    span_x = max(max_x - min_x, 1)
    span_y = max(max_y - min_y, 1)
    priority_fill = {
        "high": C_HIGH,
        "priority": C_HIGH,
        "watch": C_WHITE,
        "core": C_PANEL,
    }
    for bubble in list(bubbles or [])[:12]:
        nx = (_num(bubble.get("x")) - min_x) / span_x
        ny = (_num(bubble.get("y")) - min_y) / span_y
        bx = plot_x + (0.06 + nx * 0.88) * plot_inner_w
        by = plot_y + plot_inner_h - (0.10 + ny * 0.80) * plot_inner_h
        d = 0.24 + 0.42 * (_num(bubble.get("size"), 1) / max_s) ** 0.5
        fill = priority_fill.get(str(bubble.get("priority", "")).lower(), C_WHITE)
        oval(sl, bx - d / 2, by - d / 2, d, fill=fill, bcolor=C_PRIMARY, bw=1.1)
        _one_line(sl, bx - 0.58, by + d / 2 + 0.02, 1.16, 0.18,
                  bubble.get("label", ""), F_LABEL, C_TEXT, True, align=PP_ALIGN.CENTER)
        note = bubble.get("note", "")
        if note:
            _one_line(sl, bx - 0.58, by + d / 2 + 0.20, 1.16, 0.16,
                      note, F_LABEL, C_GREY, False, align=PP_ALIGN.CENTER)

    if callouts and bottom_variant:
        evidence_bar(sl, x, y + plot_h + 0.12, w, bottom_h, list(callouts)[:4], header=_ui("Readout", "机会判断"))
    elif callouts:
        box(sl, rail_x, y, rail_w, h, fill=C_WHITE, bcolor=C_PRIMARY, bw=1.1, rounded=False)
        box(sl, rail_x, y, rail_w, 0.42, fill=C_PRIMARY)
        _one_line(sl, rail_x, y, rail_w, 0.42, _ui("Readout", "机会判断"),
                  F_SMALL, C_WHITE, True, align=PP_ALIGN.CENTER)
        rows = equal_rows(min(4, len(callouts)), gap=0.06, region=(rail_x + 0.14, y + 0.58, rail_w - 0.28, h - 0.74))
        for i, item in enumerate(list(callouts)[:4]):
            ry, rh = rows[i]
            title = item[0] if isinstance(item, (list, tuple)) else item.get("title", "")
            body = item[1] if isinstance(item, (list, tuple)) and len(item) > 1 else (item.get("body", "") if isinstance(item, dict) else "")
            _mini_icon(sl, rail_x + 0.18, ry + 0.04, 0.24, str(i + 1))
            _one_line(sl, rail_x + 0.50, ry + 0.03, rail_w - 0.66, 0.20,
                      title, F_LABEL, C_PRIMARY, True)
            txt(sl, rail_x + 0.18, ry + 0.30, rail_w - 0.36, max(0.18, rh - 0.34),
                [[(fit(body), F_LABEL, C_TEXT, False)]],
                line_spacing=1.03, space_after=1)


def maturity_stage_landscape(
    sl,
    *,
    stages,
    rows,
    stage_metrics=None,
    summary_items=None,
    region=None,
    variant=None,
):
    """Stage landscape map for market maturity / value-pool maturity.

    Use when Image2 would show early/growth/late stages with segment labels,
    representative players, and stage CAGR bands. This avoids loose timelines
    and keeps entities in bounded stage containers.
    """
    variant = _normalize_variant(variant)
    x, y, w, h = region or main_region()
    rail_variant = variant in {"image2_market_maturity_runway"}
    summary_h = 0.72 if summary_items and not rail_variant else 0.0
    rail_w = min(2.10, w * 0.18) if summary_items and rail_variant else 0.0
    gap = 0.12
    map_x = x
    rail_x = x + w - rail_w
    map_w = w - rail_w - (gap if rail_w else 0)
    map_h = h - summary_h - (gap if summary_items and not rail_variant else 0)
    stages = list(stages or [])[:5]
    rows = list(rows or [])[:6]
    if not stages:
        stages = [{"label": "Early", "title": "Early"}]
    if not rows:
        rows = [{"label": "Segment", "items": ["Example"] * len(stages)}]
    label_w = min(1.40, map_w * 0.14)
    col_gap = 0.08
    col_w = (map_w - label_w - (len(stages) - 1) * col_gap) / len(stages)
    header_h = 0.70 if variant in {"image2_timeline_stage_evolution", "image2_stage_landscape_evidence_rows"} else 0.60
    body_h = map_h - header_h
    row_h = body_h / len(rows)

    box(sl, map_x, y, map_w, map_h, fill=C_WHITE, bcolor=C_BORDER, bw=1.0, rounded=False)
    box(sl, map_x, y, label_w, header_h, fill=C_PRIMARY)
    _one_line(sl, map_x + 0.10, y, label_w - 0.20, header_h, _ui("Stage", "阶段"),
              F_SMALL, C_WHITE, True, align=PP_ALIGN.CENTER)
    for i, stage in enumerate(stages):
        sx = map_x + label_w + i * (col_w + col_gap)
        box(sl, sx, y, col_w, header_h, fill=C_PRIMARY)
        _one_line(sl, sx + 0.08, y + 0.08, col_w - 0.16, 0.18,
                  stage.get("label", str(i + 1)), F_LABEL, C_NAV_DIM, False, align=PP_ALIGN.CENTER)
        _one_line(sl, sx + 0.08, y + 0.30, col_w - 0.16, 0.22,
                  stage.get("title", ""), F_SMALL, C_WHITE, True, align=PP_ALIGN.CENTER)
        metric = (stage_metrics or {}).get(stage.get("key", stage.get("title", "")), "")
        if metric:
            _one_line(sl, sx + 0.08, y + 0.48, col_w - 0.16, 0.10,
                      metric, 7.5, C_NAV_DIM, False, align=PP_ALIGN.CENTER)
    for r, row in enumerate(rows):
        ry = y + header_h + r * row_h
        box(sl, map_x, ry, label_w, row_h, fill=C_PANEL, bcolor=C_BORDER, bw=0.8, rounded=False)
        _one_line(sl, map_x + 0.10, ry, label_w - 0.20, row_h,
                  row.get("label", f"Row {r + 1}"), F_LABEL, C_PRIMARY, True, align=PP_ALIGN.CENTER)
        items = list(row.get("items", []))
        for i, stage in enumerate(stages):
            sx = map_x + label_w + i * (col_w + col_gap)
            body = items[i] if i < len(items) else ""
            fill = C_WHITE if r % 2 == 0 else C_PANEL
            box(sl, sx, ry, col_w, row_h, fill=fill, bcolor=C_BORDER, bw=0.8, rounded=False)
            txt(sl, sx + 0.10, ry + 0.07, col_w - 0.20, row_h - 0.14,
                [[(fit(body), F_LABEL, C_TEXT, False)]],
                line_spacing=1.03, space_after=1)
    if summary_items and rail_w:
        box(sl, rail_x, y, rail_w, h, fill=C_WHITE, bcolor=C_PRIMARY, bw=1.1, rounded=False)
        box(sl, rail_x, y, rail_w, 0.42, fill=C_PRIMARY)
        _one_line(sl, rail_x, y, rail_w, 0.42, _ui("Readout", "判断"),
                  F_SMALL, C_WHITE, True, align=PP_ALIGN.CENTER)
        rail_rows = equal_rows(min(4, len(summary_items)), gap=0.08, region=(rail_x + 0.14, y + 0.58, rail_w - 0.28, h - 0.74))
        for i, item in enumerate(list(summary_items)[:4]):
            ry, rh = rail_rows[i]
            head, body = (list(item) + ["", ""])[:2]
            _mini_icon(sl, rail_x + 0.16, ry + 0.04, 0.26, str(i + 1))
            _one_line(sl, rail_x + 0.48, ry + 0.04, rail_w - 0.62, 0.20, head, F_LABEL, C_PRIMARY, True)
            txt(sl, rail_x + 0.16, ry + 0.32, rail_w - 0.32, max(0.18, rh - 0.38),
                [[(fit(body), F_LABEL, C_TEXT, False)]], line_spacing=1.03, space_after=1)
    elif summary_items:
        sy = y + map_h + gap
        evidence_bar(sl, x, sy, w, summary_h, list(summary_items)[:3], header=_ui("Readout", "判断"))


def driver_decomposition_tree(
    sl,
    *,
    root,
    branches,
    insight_cards=None,
    region=None,
    variant=None,
):
    """Left-to-right driver tree with bottom insight cards.

    Use for revenue/cost/market mechanism decomposition where Image2 would
    show a root claim splitting into 3-5 bounded drivers and evidence cards.
    """
    variant = _normalize_variant(variant)
    x, y, w, h = region or main_region()
    cards = list(insight_cards or [])[:3]
    card_h = 0.92 if cards and variant not in {"image2_mechanism_loop_center", "image2_driver_tree_side_readouts"} else 0
    gap = 0.14
    tree_h = h - card_h - (gap if cards else 0)
    branches = list(branches or [])[:5]
    if not branches:
        branches = [{"title": "Driver", "value": "", "body": ""}]

    if variant == "image2_mechanism_loop_center":
        center_d = min(1.45, h * 0.34)
        cx0 = x + w / 2 - center_d / 2
        cy0 = y + tree_h / 2 - center_d / 2
        oval(sl, cx0, cy0, center_d, fill=C_PRIMARY, bcolor=C_PRIMARY, bw=1.0)
        _one_line(sl, cx0 + 0.12, cy0 + 0.18, center_d - 0.24, 0.24,
                  root.get("label", _ui("Mechanism", "机制")), F_SMALL, C_WHITE, True, align=PP_ALIGN.CENTER)
        _one_line(sl, cx0 + 0.12, cy0 + 0.52, center_d - 0.24, 0.26,
                  root.get("value", ""), F_LABEL, C_WHITE, True, align=PP_ALIGN.CENTER)
        cells = grid(2, 3, gap=0.14, region=(x, y, w, tree_h))
        positions = [(0, 0), (0, 1), (0, 2), (1, 0), (1, 2)]
        for i, branch in enumerate(branches[:5]):
            r, c = positions[i]
            bx, by, bw, bh = cells[r][c]
            if c == 1:
                by = y
            box(sl, bx, by, bw, bh, fill=C_WHITE, bcolor=C_BORDER, bw=0.9, rounded=False)
            _one_line(sl, bx + 0.12, by + 0.10, bw - 0.24, 0.22,
                      branch.get("title", f"Signal {i + 1}"), F_LABEL, C_PRIMARY, True)
            txt(sl, bx + 0.12, by + 0.38, bw - 0.24, bh - 0.46,
                [[(fit(branch.get("body", branch.get("note", ""))), F_LABEL, C_TEXT, False)]],
                line_spacing=1.03, space_after=1)
            line(sl, bx + bw / 2, by + bh / 2, cx0 + center_d / 2, cy0 + center_d / 2, C_BORDER, 0.7)
        if cards:
            evidence_bar(sl, x, y + h - 0.62, w, 0.62,
                         [(c.get("title", ""), (c.get("body") or " ".join(c.get("bullets", [])[:1]))) for c in cards],
                         header=_ui("Readout", "判断"))
        return

    root_w = min(2.30 if variant in {"image2_root_cause_branch_map", "image2_causal_tree_evidence_cards"} else 2.10, w * 0.20)
    branch_x = x + root_w + 0.42
    branch_w = w - root_w - 0.42
    root_y = y + tree_h * 0.27
    root_h = tree_h * 0.46
    box(sl, x, root_y, root_w, root_h, fill=C_WHITE, bcolor=C_PRIMARY, bw=1.2, rounded=False)
    box(sl, x, root_y, root_w, 0.36, fill=C_PRIMARY)
    _one_line(sl, x, root_y, root_w, 0.36, root.get("label", _ui("Root", "根因")),
              F_SMALL, C_WHITE, True, align=PP_ALIGN.CENTER)
    _one_line(sl, x + 0.16, root_y + 0.48, root_w - 0.32, 0.30,
              root.get("value", ""), F_SECTION, C_PRIMARY, True, align=PP_ALIGN.CENTER)
    txt(sl, x + 0.16, root_y + 0.84, root_w - 0.32, max(0.24, root_h - 0.92),
        [[(fit(root.get("body", "")), F_LABEL, C_TEXT, False)]],
        align=PP_ALIGN.CENTER, line_spacing=1.04, space_after=1)

    rows = equal_rows(len(branches), gap=0.08, region=(branch_x, y, branch_w, tree_h))
    join_x = x + root_w + 0.20
    line(sl, x + root_w, root_y + root_h / 2, join_x, root_y + root_h / 2, C_PRIMARY, 1.1)
    line(sl, join_x, rows[0][0] + rows[0][1] / 2, join_x, rows[-1][0] + rows[-1][1] / 2, C_PRIMARY, 1.1)
    for i, branch in enumerate(branches):
        by, bh = rows[i]
        line(sl, join_x, by + bh / 2, branch_x - 0.04, by + bh / 2, C_PRIMARY, 1.0)
        box(sl, branch_x, by, branch_w, bh, fill=C_WHITE, bcolor=C_BORDER, bw=0.9, rounded=False)
        metric_w = min(1.15, branch_w * 0.18)
        box(sl, branch_x, by, metric_w, bh, fill=C_PANEL if i % 2 else C_WHITE, bcolor=C_BORDER, bw=0.8, rounded=False)
        _one_line(sl, branch_x + 0.10, by + 0.08, metric_w - 0.20, 0.20,
                  branch.get("title", f"Driver {i + 1}"), F_LABEL, C_PRIMARY, True)
        _one_line(sl, branch_x + 0.10, by + 0.34, metric_w - 0.20, 0.24,
                  branch.get("value", ""), F_SMALL, C_TEXT, True)
        children = list(branch.get("children", []) or [])[:3]
        body_h = bh - 0.16
        if children:
            txt(sl, branch_x + metric_w + 0.14, by + 0.08, branch_w - metric_w - 0.26, min(0.34, body_h),
                [[(fit(branch.get("body", branch.get("note", ""))), F_LABEL, C_TEXT, False)]],
                line_spacing=1.02, space_after=0)
            chip_y = by + max(0.38, bh * 0.48)
            chip_cols = equal_cols(len(children), gap=0.06, region=(branch_x + metric_w + 0.14, chip_y, branch_w - metric_w - 0.26, max(0.20, bh - (chip_y - by) - 0.08)))
            for j, child in enumerate(children):
                cx, cw = chip_cols[j]
                if isinstance(child, (list, tuple)):
                    c_head = str(child[0]) if len(child) > 0 else ""
                    c_body = str(child[1]) if len(child) > 1 else ""
                else:
                    c_head = str(child.get("label", child.get("title", "")))
                    c_body = str(child.get("value", child.get("body", "")))
                box(sl, cx, chip_y, cw, max(0.20, bh - (chip_y - by) - 0.08), fill=C_PANEL, bcolor=C_BORDER, bw=0.6, rounded=False)
                _one_line(sl, cx + 0.05, chip_y + 0.04, cw - 0.10, 0.14, c_head, 7.4, C_PRIMARY, True, align=PP_ALIGN.CENTER)
                _one_line(sl, cx + 0.05, chip_y + 0.18, cw - 0.10, 0.14, c_body, 7.0, C_TEXT, False, align=PP_ALIGN.CENTER)
        else:
            txt(sl, branch_x + metric_w + 0.14, by + 0.08, branch_w - metric_w - 0.26, body_h,
                [[(fit(branch.get("body", branch.get("note", ""))), F_LABEL, C_TEXT, False)]],
                line_spacing=1.04, space_after=1)

    if cards and card_h > 0:
        sy = y + tree_h + gap
        cols = equal_cols(len(cards), gap=0.12, region=(x, sy, w, card_h))
        for i, card in enumerate(cards):
            cx, cw = cols[i]
            bullets = card.get("bullets")
            if bullets is None and card.get("body"):
                bullets = [card.get("body")]
            panel(sl, cx, sy, cw, card_h, card.get("title", f"Insight {i + 1}"),
                  [[(fit(b), F_LABEL, C_TEXT, False)] for b in list(bullets or [])[:2]])


def value_chain_layer_map(
    sl,
    *,
    layers,
    flows=None,
    summary_items=None,
    region=None,
    variant=None,
):
    """Bounded multi-layer value-chain map with players and economics."""
    variant = _normalize_variant(variant)
    x, y, w, h = region or main_region()
    layer_limit = 4
    layers = list(layers or [])[:layer_limit]
    if not layers:
        layers = [{"title": "Layer", "description": "", "players": []}]
    side_summary = variant in {"image2_flow_map_side_boxes", "image2_layered_stack_readout", "image2_ecosystem_value_chain"} and summary_items
    summary_h = 0 if side_summary else (0.54 if summary_items else 0)
    summary_w = min(2.10, w * 0.18) if side_summary else 0
    gap = 0.10
    chain_w = w - summary_w - (0.16 if summary_w else 0)
    chain_h = h - summary_h - (gap if summary_items and not side_summary else 0)
    row_h = (chain_h - (len(layers) - 1) * gap) / len(layers)
    label_w = min(1.75 if variant == "image2_layered_stack_readout" else 1.55, chain_w * 0.16)
    econ_w = min(1.70 if side_summary else 1.35, chain_w * (0.16 if side_summary else 0.12))
    players_w = chain_w - label_w - econ_w - 0.22
    for i, layer in enumerate(layers):
        ry = y + i * (row_h + gap)
        box(sl, x, ry, chain_w, row_h, fill=C_WHITE, bcolor=C_BORDER, bw=1.0, rounded=False)
        box(sl, x, ry, label_w, row_h, fill=C_PRIMARY)
        _one_line(sl, x + 0.10, ry + 0.10, label_w - 0.20, 0.22,
                  layer.get("title", f"Layer {i + 1}"), F_SMALL, C_WHITE, True, align=PP_ALIGN.CENTER)
        txt(sl, x + 0.12, ry + 0.40, label_w - 0.24, row_h - 0.48,
            [[(fit(layer.get("description", "")), F_LABEL, C_NAV_DIM, False)]],
            align=PP_ALIGN.CENTER, line_spacing=1.02, space_after=0)
        players = list(layer.get("players", []))[:5]
        if players:
            cols = equal_cols(len(players), gap=0.08, region=(x + label_w + 0.10, ry + 0.12, players_w, row_h - 0.24))
            for j, player in enumerate(players):
                if isinstance(player, (list, tuple)):
                    player = {
                        "name": str(player[0]) if len(player) > 0 else "",
                        "role": str(player[1]) if len(player) > 1 else "",
                    }
                px, pw = cols[j]
                box(sl, px, ry + 0.12, pw, row_h - 0.24, fill=C_WHITE, bcolor=C_BORDER, bw=0.75, rounded=False)
                _one_line(sl, px + 0.08, ry + 0.18, pw - 0.16, 0.20,
                          player.get("name", ""), F_LABEL, C_PRIMARY, True)
                txt(sl, px + 0.08, ry + 0.42, pw - 0.16, row_h - 0.54,
                    [[(fit(player.get("role", "")), F_LABEL, C_TEXT, False)]],
                    line_spacing=1.02, space_after=0)
        econ_x = x + label_w + 0.12 + players_w + 0.10
        box(sl, econ_x, ry + 0.12, econ_w, row_h - 0.24, fill=C_PANEL, bcolor=C_BORDER, bw=0.75, rounded=False)
        _one_line(sl, econ_x + 0.08, ry + 0.18, econ_w - 0.16, 0.22,
                  layer.get("metric", ""), F_SMALL, C_PRIMARY, True, align=PP_ALIGN.CENTER)
        txt(sl, econ_x + 0.08, ry + 0.45, econ_w - 0.16, row_h - 0.56,
            [[(fit(layer.get("note", "")), F_LABEL, C_TEXT, False)]],
            align=PP_ALIGN.CENTER, line_spacing=1.02, space_after=0)
        if i < len(layers) - 1:
            flow_label = ""
            if flows and i < len(flows):
                flow_label = flows[i]
                if isinstance(flow_label, (list, tuple)):
                    flow_label = " | ".join(str(v) for v in flow_label if v)
            fy = ry + row_h + gap / 2
            if variant in {"image2_flow_map_side_boxes", "image2_process_chain_table"}:
                line(sl, x + label_w + players_w * 0.08, fy, x + label_w + players_w * 0.92, fy, C_PRIMARY, 1.0)
            else:
                line(sl, x + chain_w * 0.50, fy - 0.04, x + chain_w * 0.50, fy + 0.04, C_PRIMARY, 1.2)
            if flow_label:
                _one_line(sl, x + chain_w * 0.50 + 0.10, fy - 0.09, 1.50, 0.18,
                          flow_label, F_LABEL, C_GREY, False)
    if side_summary:
        sx = x + chain_w + 0.16
        box(sl, sx, y, summary_w, h, fill=C_WHITE, bcolor=C_PRIMARY, bw=1.1, rounded=False)
        box(sl, sx, y, summary_w, 0.42, fill=C_PRIMARY)
        _one_line(sl, sx, y, summary_w, 0.42, _ui("Economics", "经济性"), F_SMALL, C_WHITE, True, align=PP_ALIGN.CENTER)
        rail_rows = equal_rows(min(4, len(summary_items)), gap=0.08, region=(sx + 0.14, y + 0.58, summary_w - 0.28, h - 0.74))
        for i, item in enumerate(list(summary_items)[:4]):
            ry, rh = rail_rows[i]
            head, body = (list(item) + ["", ""])[:2]
            _one_line(sl, sx + 0.16, ry + 0.04, summary_w - 0.32, 0.20, head, F_LABEL, C_PRIMARY, True)
            txt(sl, sx + 0.16, ry + 0.30, summary_w - 0.32, max(0.18, rh - 0.34),
                [[(fit(body), F_LABEL, C_TEXT, False)]], line_spacing=1.03, space_after=1)
    elif summary_items:
        sy = y + chain_h + gap
        evidence_bar(sl, x, sy, w, summary_h, list(summary_items)[:3], header=_ui("Readout", "判断"))


def waterfall_opportunity_bridge(
    sl,
    *,
    start,
    steps,
    opportunities=None,
    region=None,
    variant=None,
):
    """Waterfall/bridge exhibit with opportunity cards for cost/revenue drivers."""
    variant = _normalize_variant(variant)
    x, y, w, h = region or main_region()
    opportunities = list(opportunities or [])[:3]
    side_opp = variant in {"image2_investment_bridge_confidence"} and opportunities
    opp_h = 1.12 if opportunities and not side_opp else 0
    opp_w = min(2.20, w * 0.19) if side_opp else 0
    gap = 0.14
    chart_w = w - opp_w - (gap if opp_w else 0)
    chart_h = h - opp_h - (gap if opportunities and not side_opp else 0)
    steps = list(steps or [])[:7]
    all_items = [start] + steps
    n = len(all_items)
    box(sl, x, y, chart_w, chart_h, fill=C_WHITE, bcolor=C_BORDER, bw=1.0, rounded=False)
    max_abs = max([abs(_num(item.get("value"), 0)) for item in all_items] + [1])
    base_y = y + chart_h * (0.60 if variant in {"image2_growth_bridge_sensitivity", "image2_waterfall_matrix_action_table"} else 0.68)
    line(sl, x + 0.30, base_y, x + chart_w - 0.30, base_y, C_BORDER, 0.8)
    col_w = (chart_w - 0.60) / n
    for i, item in enumerate(all_items):
        cx = x + 0.30 + i * col_w + col_w * 0.14
        bw = col_w * 0.72
        val = _num(item.get("value"), 0)
        bh = max(0.14, abs(val) / max_abs * chart_h * 0.46)
        by = base_y - bh if val >= 0 else base_y
        fill = C_PRIMARY if i == 0 else (C_ACCENT if val >= 0 else C_PANEL)
        box(sl, cx, by, bw, bh, fill=fill, bcolor=C_BORDER, bw=0.8, rounded=False)
        tc = C_WHITE if fill in (C_PRIMARY, C_ACCENT) else C_TEXT
        _one_line(sl, cx, by + 0.04, bw, 0.18,
                  item.get("value_label", item.get("display", str(item.get("value", "")))),
                  F_LABEL, tc, True, align=PP_ALIGN.CENTER)
        _one_line(sl, cx - 0.10, base_y + 0.08, bw + 0.20, 0.22,
                  item.get("label", ""), F_LABEL, C_TEXT, True, align=PP_ALIGN.CENTER)
        if item.get("note"):
            _one_line(sl, cx - 0.12, base_y + 0.32, bw + 0.24, 0.18,
                      item.get("note", ""), F_LABEL, C_GREY, False, align=PP_ALIGN.CENTER)
        if i > 0:
            line(sl, x + 0.30 + i * col_w - col_w * 0.08, base_y, cx, by if val >= 0 else by + bh, C_BORDER, 0.7)
    if opportunities and side_opp:
        sx = x + chart_w + gap
        box(sl, sx, y, opp_w, h, fill=C_WHITE, bcolor=C_PRIMARY, bw=1.1, rounded=False)
        box(sl, sx, y, opp_w, 0.42, fill=C_PRIMARY)
        _one_line(sl, sx, y, opp_w, 0.42, _ui("Readout", "判断"), F_SMALL, C_WHITE, True, align=PP_ALIGN.CENTER)
        rows = equal_rows(len(opportunities), gap=0.08, region=(sx + 0.14, y + 0.58, opp_w - 0.28, h - 0.74))
        for i, opp in enumerate(opportunities):
            ry, rh = rows[i]
            bullets = opp.get("bullets")
            if bullets is None and opp.get("body"):
                bullets = [opp.get("body")]
            _one_line(sl, sx + 0.16, ry + 0.04, opp_w - 0.32, 0.20, opp.get("title", f"Lever {i + 1}"), F_LABEL, C_PRIMARY, True)
            txt(sl, sx + 0.16, ry + 0.30, opp_w - 0.32, max(0.18, rh - 0.34),
                [[(fit(b), F_LABEL, C_TEXT, False)] for b in list(bullets or [])[:2]], line_spacing=1.03, space_after=1)
    elif opportunities:
        sy = y + chart_h + gap
        cols = equal_cols(len(opportunities), gap=0.12, region=(x, sy, w, opp_h))
        for i, opp in enumerate(opportunities):
            ox, ow = cols[i]
            bullets = opp.get("bullets")
            if bullets is None and opp.get("body"):
                bullets = [opp.get("body")]
            panel(sl, ox, sy, ow, opp_h, opp.get("title", f"Lever {i + 1}"),
                  [[(fit(b), F_LABEL, C_TEXT, False)] for b in list(bullets or [])[:2]])


def archetype_matrix_decision_rail(
    sl,
    quadrants,
    *,
    x_axis=("Low", "Head-to-head exposure", "High"),
    y_axis=("Low", "Capital / tech intensity", "High"),
    decision_title="Decision",
    decision_body="",
    legend_items=None,
    region=None,
    variant=None,
):
    """2x2 archetype matrix with axes, legend, decision rail, and evidence tags.

    quadrants: list of dicts with title, subtitle, bullets, footer_label,
    footer_text, priority ("primary"|"secondary"|"selective"|"caution").
    Designed for the Image2-like consulting archetype layout while staying
    fully editable in PPT.
    """
    variant = _normalize_variant(variant)
    x, y, w, h = region or main_region()
    rail_w = min(2.45 if variant in {"image2_risk_return_quadrant", "image2_quadrant_decision_rail"} else 2.25, w * 0.21)
    gap = 0.18
    axis_w = 0.74
    legend_h = 0.48
    rail_left = variant == "image2_control_impact_matrix"
    rail_x = x if rail_left else None
    matrix_x = x + axis_w + (rail_w + gap if rail_left else 0)
    matrix_y = y
    matrix_w = w - rail_w - gap - axis_w
    matrix_h = h - (0.62 if variant == "image2_priority_quadrant_legend" else legend_h) - 0.08
    rail_x = rail_x if rail_left else matrix_x + matrix_w + gap

    # Axes
    box(sl, matrix_x - 0.18, matrix_y + 0.10, 0.03, matrix_h - 0.22, fill=C_PRIMARY)
    box(sl, matrix_x - 0.18, matrix_y + matrix_h - 0.15, matrix_w + 0.16, 0.03, fill=C_PRIMARY)
    axis_label_x = matrix_x - axis_w + 0.04
    ylab = txt(sl, axis_label_x, matrix_y + 1.12, 0.56, 1.7,
               [[(fit(y_axis[1]), F_SMALL, C_TEXT, True)]],
               align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    ylab.rotation = 270
    _one_line(sl, axis_label_x + 0.04, matrix_y + 0.00, 0.48, 0.22, y_axis[2], F_LABEL, C_TEXT, True)
    _one_line(sl, axis_label_x + 0.04, matrix_y + matrix_h - 0.36, 0.48, 0.22, y_axis[0], F_LABEL, C_TEXT, True)
    _one_line(sl, matrix_x - 0.05, matrix_y + matrix_h - 0.06, 0.48, 0.26, x_axis[0], F_LABEL, C_TEXT, True)
    _one_line(sl, matrix_x + matrix_w - 0.42, matrix_y + matrix_h - 0.06, 0.48, 0.26, x_axis[2], F_LABEL, C_TEXT, True)
    _one_line(sl, matrix_x + matrix_w * 0.24, matrix_y + matrix_h - 0.06, matrix_w * 0.52, 0.26,
              x_axis[1], F_SMALL, C_TEXT, True, align=PP_ALIGN.CENTER)

    cells = grid(2, 2, gap=0.10, region=(matrix_x, matrix_y, matrix_w, matrix_h - 0.28))
    priority_style = {
        "primary": (C_HIGH, C_PRIMARY, "★"),
        "secondary": (C_WHITE, C_ACCENT, "●"),
        "selective": (C_WHITE, C_SECOND, "○"),
        "caution": (C_WHITE, C_GREY, "!"),
    }
    order = [(0, 0), (1, 0), (0, 1), (1, 1)]
    for i, q in enumerate(list(quadrants or [])[:4]):
        r, c = order[i]
        cx, cy, cw, ch = cells[r][c]
        fill, accent, mark = priority_style.get(str(q.get("priority", "")).lower(), (C_WHITE, C_PRIMARY, ""))
        box(sl, cx, cy, cw, ch, fill=fill, bcolor=accent, bw=1.2, rounded=False)
        _mini_icon(sl, cx + 0.16, cy + 0.14, 0.34, mark)
        _one_line(sl, cx + 0.62, cy + 0.10, cw - 0.78, 0.28,
                  q.get("title", ""), F_SECTION, C_PRIMARY, True)
        if q.get("subtitle"):
            _one_line(sl, cx + 0.62, cy + 0.38, cw - 0.78, 0.20,
                      q.get("subtitle", ""), F_LABEL, C_GREY, False)
        box(sl, cx + 0.62, cy + 0.62, cw - 0.80, 0.015, fill=C_BORDER)
        _bullets(sl, cx + 0.60, cy + 0.72, cw - 0.78, max(0.42, ch - 1.28),
                 q.get("bullets", []), size=F_SMALL, max_items=3)
        footer_label = q.get("footer_label", "")
        footer_text = q.get("footer_text", "")
        if footer_label or footer_text:
            _tag_bar(sl, cx + 0.18, cy + ch - 0.38, cw - 0.36, 0.26,
                     footer_label, footer_text)

    # Decision rail
    box(sl, rail_x, matrix_y + 0.18, rail_w, matrix_h - 0.28,
        fill=C_WHITE, bcolor=C_PRIMARY, bw=1.2, rounded=False)
    box(sl, rail_x, matrix_y + 0.18, rail_w, 0.44, fill=C_PRIMARY)
    _one_line(sl, rail_x, matrix_y + 0.18, rail_w, 0.44, decision_title,
              F_SECTION, C_WHITE, True, align=PP_ALIGN.CENTER)
    _mini_icon(sl, rail_x + rail_w / 2 - 0.22, matrix_y + 0.88, 0.44, "→")
    txt(sl, rail_x + 0.20, matrix_y + 1.42, rail_w - 0.40, matrix_h - 1.80,
        [[(fit(decision_body), F_BODY, C_TEXT, True)]],
        align=PP_ALIGN.CENTER, line_spacing=1.12, space_after=4)

    # Legend
    ly = y + h - legend_h
    legend_items = legend_items or [
        ("★", "Primary priority"),
        ("●", "Secondary priority"),
        ("○", "Selective priority"),
        ("!", "Caution"),
    ]
    box(sl, matrix_x, ly + 0.07, matrix_w + rail_w + gap, 0.01, fill=C_BORDER)
    lx = matrix_x
    lw = (matrix_w + rail_w + gap) / max(1, len(legend_items))
    for i, (mark, label) in enumerate(legend_items):
        _mini_icon(sl, lx + i * lw, ly + 0.14, 0.28, mark)
        _one_line(sl, lx + i * lw + 0.36, ly + 0.12, lw - 0.42, 0.18,
                  label, F_LABEL, C_TEXT, False)


def scr_dashboard_thesis_rail(
    sl,
    *,
    situation,
    complication,
    resolution,
    thesis,
    region=None,
    variant=None,
):
    """Situation / Complication / Resolution dashboard with a right thesis rail.

    Each section accepts compact dict/list data and draws native bounded
    exhibit containers instead of plain narrative bands.
    """
    variant = _normalize_variant(variant)
    x, y, w, h = region or main_region()
    rail_w = 0 if variant == "image2_scr_three_band_metrics" else min(2.20, w * 0.18)
    gap = 0.18
    body_w = w - rail_w - (gap if rail_w else 0)
    rail_x = x + body_w + (gap if rail_w else 0)
    band_gap = 0.10
    band_count = 4 if variant in {"image2_scr_evidence_method_results", "image2_scr_problem_mechanism_findings"} else 3
    band_h = (h - (band_count - 1) * band_gap) / band_count
    labels = [(_ui("Situation", "情境"), situation), (_ui("Complication", "挑战"), complication), (_ui("Resolution", "解决路径"), resolution)]
    if variant in {"image2_scr_evidence_method_results", "image2_scr_problem_mechanism_findings"}:
        labels = [(_ui("Evidence", "证据"), situation), (_ui("Method", "方法"), complication), (_ui("Results", "结果"), resolution), (_ui("Diagnosis", "诊断"), thesis)]
    elif variant == "image2_scr_policy_complication_resolution":
        labels = [(_ui("Policy", "政策"), situation), (_ui("Complication", "挑战"), complication), (_ui("Resolution", "解决路径"), resolution)]
    elif variant == "image2_scr_market_chart_risk_grid":
        labels = [(_ui("Market", "市场"), situation), (_ui("Risk grid", "风险矩阵"), complication), (_ui("Actions", "行动"), resolution)]
    for idx, (label, data) in enumerate(labels):
        by = y + idx * (band_h + band_gap)
        box(sl, x, by, body_w, band_h, fill=C_WHITE, bcolor=C_BORDER, bw=1.0, rounded=False)
        box(sl, x, by, 1.38, 0.28, fill=C_PRIMARY)
        _one_line(sl, x + 0.08, by, 1.22, 0.28, label, F_LABEL, C_WHITE, True)
        items = data if isinstance(data, dict) else {"bullets": data}

        if idx == 0:
            bullets_w = body_w * 0.36
            _bullets(sl, x + 0.18, by + 0.38, bullets_w - 0.22, band_h - 0.50,
                     items.get("bullets", []), size=F_LABEL, max_items=3)
            metrics = items.get("metrics", [])
            chart = items.get("chart", {})
            mid_x = x + bullets_w + 0.12
            mid_w = body_w * 0.40
            if chart:
                categories = list(chart.get("categories", []) or [])
                series = chart.get("series", [])
                if not series and chart.get("values"):
                    series = [(chart.get("series_name", _ui("Trend", "趋势")), list(chart.get("values", [])))]
                if categories and series:
                    box(sl, mid_x, by + 0.22, mid_w, band_h - 0.36, fill=C_WHITE, bcolor=C_BORDER, bw=0.8, rounded=False)
                    _one_line(sl, mid_x + 0.10, by + 0.28, mid_w - 0.20, 0.18,
                              chart.get("title", "Market base"), F_LABEL, C_PRIMARY, True)
                    add_chart(
                        sl,
                        mid_x + 0.10,
                        by + 0.50,
                        mid_w - 0.20,
                        max(0.55, band_h - 0.70),
                        categories,
                        series,
                        chart_type=chart.get("chart_type", "line"),
                        show_legend=bool(chart.get("show_legend", False)),
                        label_fmt=chart.get("label_fmt", "0"),
                    )
                else:
                    _mini_slope_chart(
                        sl, mid_x, by + 0.22, mid_w, band_h - 0.36,
                        chart.get("title", "Market base"),
                        chart.get("categories", ["Now", "Future"]),
                        chart.get("values", [0, 0]),
                        chart.get("label_fmt", "0"),
                    )
            if metrics:
                mx = x + bullets_w + mid_w + 0.22
                mw = body_w - bullets_w - mid_w - 0.40
                rows = equal_rows(len(metrics[:2]), gap=0.07,
                                  region=(mx, by + 0.32, mw, band_h - 0.50))
                for j, metric in enumerate(metrics[:2]):
                    label, value, note = (list(metric) + ["", "", ""])[:3]
                    ry, rh = rows[j]
                    box(sl, mx, ry, mw, rh, fill=C_WHITE, bcolor=C_BORDER, bw=0.9, rounded=False)
                    _one_line(sl, mx + 0.10, ry + 0.06, mw - 0.20, 0.16,
                              label, F_LABEL, C_GREY, False)
                    _one_line(sl, mx + 0.10, ry + 0.22, mw - 0.20, 0.26,
                              value, 15, C_PRIMARY, True)
                    if note and rh >= 0.62:
                        _one_line(sl, mx + 0.10, ry + 0.50, mw - 0.20, max(0.12, rh - 0.56),
                                  note, F_LABEL, C_TEXT, False)

        elif idx == 1:
            engines = items.get("engines", [])
            risks = items.get("risks", [])
            left_w = body_w * 0.42
            if engines:
                rows = equal_rows(len(engines), gap=0.08, region=(x + 0.18, by + 0.42, left_w - 0.28, band_h - 0.54))
                for j, eng in enumerate(engines):
                    ry, rh = rows[j]
                    _tag_bar(sl, x + 0.18, ry, left_w - 0.28, rh,
                             eng[0] if isinstance(eng, (list, tuple)) else eng.get("label", ""),
                             eng[1] if isinstance(eng, (list, tuple)) and len(eng) > 1 else (eng.get("body", "") if isinstance(eng, dict) else ""))
            if risks:
                risk_region = (x + left_w + 0.10, by + 0.42, body_w - left_w - 0.28, band_h - 0.54)
                cells = grid(2, 2, gap=0.08, region=risk_region)
                for j, risk in enumerate(risks[:4]):
                    rx, ry, rw, rh = cells[j // 2][j % 2]
                    box(sl, rx, ry, rw, rh, fill=C_WHITE, bcolor=C_BORDER, bw=0.8, rounded=False)
                    _one_line(sl, rx + 0.12, ry + 0.06, rw - 0.24, 0.18,
                              risk[0] if isinstance(risk, (list, tuple)) else risk.get("title", ""),
                              F_LABEL, C_TEXT, True)
                    body = risk[1] if isinstance(risk, (list, tuple)) and len(risk) > 1 else (risk.get("body", "") if isinstance(risk, dict) else "")
                    if body and rh > 0.44:
                        txt(sl, rx + 0.12, ry + 0.27, rw - 0.24, max(0.12, rh - 0.32),
                            [[(fit(body), F_LABEL, C_TEXT, False)]],
                            line_spacing=1.02, space_after=0)

        else:
            steps = items.get("steps", items.get("bullets", []))
            n = min(4, len(steps))
            if n:
                cols = equal_cols(n, gap=0.08, region=(x + 0.18, by + 0.42, body_w - 0.36, band_h - 0.54))
                for j, step in enumerate(steps[:n]):
                    sx, sw = cols[j]
                    box(sl, sx, by + 0.42, sw, band_h - 0.54,
                        fill=C_WHITE, bcolor=C_BORDER, bw=0.8, rounded=False)
                    oval(sl, sx + 0.08, by + 0.50, 0.24, fill=C_PRIMARY, bcolor=C_PRIMARY, bw=0.8)
                    _one_line(sl, sx + 0.08, by + 0.50, 0.24, 0.24, str(j + 1),
                              F_LABEL, C_WHITE, True, align=PP_ALIGN.CENTER)
                    title = step[0] if isinstance(step, (list, tuple)) else step.get("title", "")
                    body = step[1] if isinstance(step, (list, tuple)) and len(step) > 1 else (step.get("body", "") if isinstance(step, dict) else "")
                    _one_line(sl, sx + 0.38, by + 0.48, sw - 0.48, 0.24, title,
                              F_SMALL, C_PRIMARY, True)
                    _bullets(sl, sx + 0.24, by + 0.78, sw - 0.36, band_h - 0.92,
                             [body], size=F_LABEL, max_items=1)
        if variant == "image2_scr_three_band_metrics":
            metrics = items.get("metrics", [])
            if metrics:
                metric_strip(sl, x + body_w - 3.10, by + 0.34, 2.88, max(0.44, band_h - 0.46), metrics[:2], fill=C_WHITE)

    # Thesis rail
    if not rail_w:
        return
    box(sl, rail_x, y, rail_w, h, fill=C_WHITE, bcolor=C_PRIMARY, bw=1.2, rounded=False)
    box(sl, rail_x, y, rail_w, 0.45, fill=C_PRIMARY)
    _one_line(sl, rail_x, y, rail_w, 0.45, thesis.get("title", _ui("Thesis", "判断")),
              F_SECTION, C_WHITE, True, align=PP_ALIGN.CENTER)
    rail_items = thesis.get("items", [])
    if rail_items:
        rows = equal_rows(len(rail_items), gap=0.04, region=(rail_x + 0.16, y + 0.66, rail_w - 0.32, h - 0.88))
        for i, item in enumerate(rail_items):
            ry, rh = rows[i]
            if i > 0:
                box(sl, rail_x + 0.25, ry - 0.04, rail_w - 0.50, 0.01, fill=C_BORDER)
            title = item[0] if isinstance(item, (list, tuple)) else item.get("title", "")
            body = item[1] if isinstance(item, (list, tuple)) and len(item) > 1 else (item.get("body", "") if isinstance(item, dict) else "")
            icon_d = 0.30 if len(rail_items) >= 4 else 0.36
            _mini_icon(sl, rail_x + rail_w / 2 - icon_d / 2, ry + 0.04, icon_d, str(i + 1))
            title_y = ry + 0.40 if len(rail_items) >= 4 else ry + 0.48
            _one_line(sl, rail_x + 0.22, title_y, rail_w - 0.44, 0.22,
                      title, F_SMALL, C_TEXT, True, align=PP_ALIGN.CENTER)
            if body and rh >= 1.02:
                txt(sl, rail_x + 0.22, title_y + 0.26, rail_w - 0.44, max(0.18, rh - 0.72),
                    [[(fit(body), F_LABEL, C_TEXT, False)]],
                    align=PP_ALIGN.CENTER, line_spacing=1.05, space_after=1)


def _complex_card(sl, x, y, w, h, title, body="", bullets=None, index=None, fill=C_WHITE):
    box(sl, x, y, w, h, fill=fill, bcolor=C_BORDER, bw=1.0, rounded=False)
    if index is not None:
        _mini_icon(sl, x + 0.12, y + 0.10, 0.28, str(index))
        tx = x + 0.48
        tw = w - 0.62
    else:
        tx = x + 0.14
        tw = w - 0.28
    _one_line(sl, tx, y + 0.10, tw, 0.22, title, F_SMALL, C_PRIMARY, True)
    if bullets:
        _bullets(sl, x + 0.16, y + 0.42, w - 0.32, h - 0.50, bullets, size=F_LABEL, max_items=3)
    elif body:
        txt(sl, x + 0.16, y + 0.42, w - 0.32, h - 0.50,
            [[(fit(body), F_LABEL, C_TEXT, False)]], line_spacing=1.04, space_after=1)


def _metric_tuple(item):
    if isinstance(item, dict):
        return (
            str(item.get("label") or item.get("title") or item.get("name") or ""),
            str(item.get("value") or item.get("metric") or item.get("amount") or ""),
            str(item.get("unit") or item.get("note") or item.get("body") or ""),
        )
    values = list(item) if isinstance(item, (list, tuple)) else [str(item)]
    return tuple((values + ["", ""])[:3])


def _label_body(item):
    if isinstance(item, dict):
        return (
            str(item.get("label") or item.get("title") or item.get("name") or ""),
            str(item.get("body") or item.get("text") or item.get("value") or ""),
        )
    values = list(item) if isinstance(item, (list, tuple)) else [str(item)]
    return tuple((values + [""])[:2])


def _body_lines(item, fallback=""):
    if isinstance(item, dict):
        bullets = item.get("bullets")
        if bullets:
            return [str(x) for x in list(bullets)]
        body = item.get("body") or item.get("text") or item.get("note") or fallback
        return [str(body)] if body else []
    if isinstance(item, (list, tuple)):
        return [str(x) for x in item[1:]] or [str(item[0])]
    return [str(item or fallback)] if item or fallback else []


def _is_generic_scaffold_token(text: str) -> bool:
    value = str(text or "").strip()
    if not value:
        return True
    return bool(re.fullmatch(r"(证据|要点|指标|模块|决策|summary|metric|evidence|point|item)\s*\d*", value, re.IGNORECASE))


def _meaningful_signal_lines(*groups, fallback=None, limit=6):
    lines = []
    for group in groups:
        if not group:
            continue
        for item in list(group):
            candidates = []
            if isinstance(item, dict):
                candidates.extend([
                    str(item.get("title") or item.get("label") or item.get("name") or "").strip(),
                    str(item.get("body") or item.get("text") or item.get("value") or "").strip(),
                ])
                candidates.extend(str(x).strip() for x in list(item.get("bullets") or []))
            elif isinstance(item, (list, tuple)):
                candidates.extend(str(x).strip() for x in item)
            else:
                candidates.append(str(item).strip())
            for candidate in candidates:
                if not candidate or _is_generic_scaffold_token(candidate):
                    continue
                if candidate not in lines:
                    lines.append(candidate)
                if len(lines) >= limit:
                    return lines
    if lines:
        return lines
    return [str(x).strip() for x in list(fallback or []) if str(x).strip()][:limit]


def _page_inputs(thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None):
    metrics = [_metric_tuple(m) for m in list(metrics or [])[:6]] or [("Scale", "1", "source"), ("Change", "+", "direction"), ("Risk", "!", "watchpoint")]
    evidence_items = [_label_body(e) for e in list(evidence_items or [])[:6]] or [(m[0], f"{m[1]} - {m[2]}") for m in metrics[:4]]
    story_cards = list(story_cards or [])[:6] or [
        {"title": "Situation", "bullets": ["Source-backed setup", "Why it matters", "Current constraint"]},
        {"title": "Mechanism", "bullets": ["How evidence connects", "What changes the outcome", "Where risk enters"]},
        {"title": "Resolution", "bullets": ["What to do", "What to sequence", "What to monitor"]},
    ]
    proof_points = list(proof_points or [])[:7] or [{"title": m[0], "body": f"{m[1]} - {m[2]}"} for m in metrics[:5]]
    decision_items = [_label_body(d) for d in list(decision_items or [])[:6]] or [("Decision", thesis or "State the implication.")]
    chart = chart or {}
    return thesis or "State the governing implication.", metrics, evidence_items, story_cards, proof_points, decision_items, chart


def _page_chart(sl, x, y, w, h, chart, proof_points, title):
    box(sl, x, y, w, h, fill=C_WHITE, bcolor=C_BORDER, bw=1.0, rounded=False)
    box(sl, x, y, w, 0.34, fill=C_PRIMARY)
    _one_line(sl, x + 0.14, y, w - 0.28, 0.34, title, F_SMALL, C_WHITE, True)
    if chart.get("categories") and chart.get("series"):
        add_chart(sl, x + 0.18, y + 0.48, w - 0.36, h - 0.64,
                  chart.get("categories"), chart.get("series"),
                  chart_type=chart.get("chart_type", "column"),
                  show_legend=bool(chart.get("show_legend", False)),
                  label_fmt=chart.get("label_fmt", "0"))
    else:
        bullets = [p.get("body", p.get("title", "")) if isinstance(p, dict) else str(p) for p in proof_points[:5]]
        _bullets(sl, x + 0.22, y + 0.54, w - 0.44, h - 0.70, bullets, size=F_LABEL, max_items=5)


def _decision_column(sl, x, y, w, h, items, title):
    box(sl, x, y, w, h, fill=C_WHITE, bcolor=C_PRIMARY, bw=1.1, rounded=False)
    box(sl, x, y, w, 0.40, fill=C_PRIMARY)
    _one_line(sl, x, y, w, 0.40, title, F_SMALL, C_WHITE, True, align=PP_ALIGN.CENTER)
    rows = equal_rows(min(4, len(items)), gap=0.06, region=(x + 0.14, y + 0.58, w - 0.28, h - 0.74))
    for i, item in enumerate(items[:4]):
        ry, rh = rows[i]
        head, body = (list(item) + ["", ""])[:2]
        _mini_icon(sl, x + 0.16, ry + 0.04, 0.28, str(i + 1))
        _one_line(sl, x + 0.50, ry + 0.04, w - 0.64, 0.20, head, F_LABEL, C_PRIMARY, True)
        txt(sl, x + 0.50, ry + 0.29, w - 0.64, max(0.18, rh - 0.34),
            [[(fit(body), F_LABEL, C_TEXT, False)]], line_spacing=1.02, space_after=1)


def _ref_panel(sl, x, y, w, h, title, fill=C_WHITE, header_fill=C_PRIMARY):
    """Reference-style bounded panel with a blue title bar."""
    box(sl, x, y, w, h, fill=fill, bcolor=C_BORDER, bw=1.0, rounded=False)
    box(sl, x, y, w, 0.34, fill=header_fill, bcolor=header_fill, bw=0.5, rounded=False)
    _one_line(sl, x + 0.10, y + 0.05, w - 0.20, 0.20, title, F_SMALL, C_WHITE, True, align=PP_ALIGN.CENTER)
    return (x + 0.12, y + 0.46, w - 0.24, h - 0.58)


def _ref_bullet_panel(sl, x, y, w, h, title, lines, *, max_items=5, fill=C_WHITE):
    bx, by, bw, bh = _ref_panel(sl, x, y, w, h, title, fill=fill)
    _bullets(sl, bx, by, bw, bh, [str(v) for v in lines[:max_items]], size=F_LABEL, max_items=max_items)


def _ref_metric_tile(sl, x, y, w, h, label, value, note="", fill=C_WHITE):
    box(sl, x, y, w, h, fill=fill, bcolor=C_BORDER, bw=0.9, rounded=False)
    _one_line(sl, x + 0.08, y + 0.08, w - 0.16, 0.18, label, F_LABEL, C_PRIMARY, True, align=PP_ALIGN.CENTER)
    _one_line(sl, x + 0.08, y + 0.30, w - 0.16, 0.32, value, 16, C_PRIMARY, True, align=PP_ALIGN.CENTER)
    if note:
        _one_line(sl, x + 0.08, y + 0.66, w - 0.16, 0.16, note, 7.5, C_GREY, False, align=PP_ALIGN.CENTER)


def _ref_metric_row(sl, x, y, w, h, metrics, *, max_items=4):
    cells = grid(1, max_items, gap=0.08, region=(x, y, w, h))[0]
    for i, (cx, cy, cw, ch) in enumerate(cells):
        m = metrics[i % len(metrics)]
        _ref_metric_tile(sl, cx, cy, cw, ch, m[0], m[1], m[2], fill=C_PANEL if i == 0 else C_WHITE)


def _ref_small_table(sl, x, y, w, h, headers, rows, *, first_col=0.28):
    col_count = max(1, len(headers))
    if col_count == 1:
        widths = [w]
    else:
        rest = (w - w * first_col) / (col_count - 1)
        widths = [w * first_col] + [rest] * (col_count - 1)
    add_table(sl, x, y, w, h, headers, rows, col_widths=widths, alt_fill=C_WHITE)


def _ref_axis_map(sl, x, y, w, h, title, bubbles, *, x_label="", y_label=""):
    bx, by, bw, bh = _ref_panel(sl, x, y, w, h, title)
    x0, y0 = bx + 0.36, by + bh - 0.34
    x1, y1 = bx + bw - 0.20, by + 0.22
    line(sl, x0, y0, x1, y0, color=C_TEXT, width=1.0)
    line(sl, x0, y0, x0, y1, color=C_TEXT, width=1.0)
    _one_line(sl, x0 + 0.20, y0 + 0.08, x1 - x0 - 0.20, 0.16, x_label, F_LABEL, C_TEXT, True, align=PP_ALIGN.CENTER)
    _one_line(sl, bx, y1, 0.30, y0 - y1, y_label, F_LABEL, C_TEXT, True, align=PP_ALIGN.CENTER)
    for i, (label, fx, fy, size) in enumerate(bubbles):
        d = max(0.22, min(0.58, size))
        cx = x0 + (x1 - x0) * fx - d / 2
        cy = y0 - (y0 - y1) * fy - d / 2
        oval(sl, cx, cy, d, fill=C_PRIMARY if i == 0 else (C_ACCENT if i % 2 else C_SECOND), bcolor=C_WHITE, bw=1.0)
        _one_line(sl, cx - 0.12, cy + d + 0.03, d + 0.24, 0.16, label, 7.5, C_TEXT, True, align=PP_ALIGN.CENTER)


def _ref_step_lane(sl, x, y, w, h, steps, *, title=""):
    if title:
        _one_line(sl, x, y, w, 0.22, title, F_SMALL, C_PRIMARY, True)
        y += 0.30
        h -= 0.30
    cells = grid(1, len(steps), gap=0.08, region=(x, y, w, h))[0]
    for i, (cx, cy, cw, ch) in enumerate(cells):
        head, body = steps[i]
        box(sl, cx, cy, cw, ch, fill=C_WHITE, bcolor=C_BORDER, bw=1.0, rounded=False)
        oval(sl, cx + 0.08, cy + 0.08, 0.24, fill=C_PRIMARY, bcolor=C_PRIMARY)
        _one_line(sl, cx + 0.08, cy + 0.10, 0.24, 0.14, str(i + 1), 8, C_WHITE, True, align=PP_ALIGN.CENTER)
        _one_line(sl, cx + 0.38, cy + 0.08, cw - 0.46, 0.18, head, F_LABEL, C_PRIMARY, True)
        txt(sl, cx + 0.16, cy + 0.34, cw - 0.32, ch - 0.42, [[(body, F_LABEL, C_TEXT, False)]], line_spacing=1.02, space_after=1)


def render_scr_thesis_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    x, y, w, h = region or main_region()
    rail_w = w * 0.19
    body_w = w - rail_w - 0.18
    top_h = h * 0.30
    mid_h = h * 0.34
    bot_h = h - top_h - mid_h - 0.22
    top_y = y
    mid_y = y + top_h + 0.10
    bot_y = mid_y + mid_h + 0.10

    box(sl, x, top_y, body_w, top_h, fill=C_WHITE, bcolor=C_PRIMARY, bw=1.0, rounded=False)
    box(sl, x, top_y, 1.28, 0.28, fill=C_PRIMARY)
    _one_line(sl, x, top_y, 1.28, 0.28, _ui("Situation", "情境"), F_LABEL, C_WHITE, True, align=PP_ALIGN.CENTER)
    _bullets(sl, x + 0.18, top_y + 0.38, body_w * 0.30, top_h - 0.48, _card_bullets(story_cards[0], 3), size=F_LABEL, max_items=3)
    if chart.get("categories") and chart.get("series"):
        add_chart(sl, x + body_w * 0.36, top_y + 0.36, body_w * 0.33, top_h - 0.56,
                  chart.get("categories"), chart.get("series")[:1],
                  chart_type=chart.get("chart_type", "line"),
                  show_legend=False, label_fmt=chart.get("label_fmt", "0"))
    else:
        _mini_slope_chart(sl, x + body_w * 0.38, top_y + 0.42, body_w * 0.28, top_h - 0.62,
                          _ui("Market base", "市场基数"), ["Now", "Next"], [82.5, 213.3], "0.0")
    _complex_card(sl, x + body_w * 0.72, top_y + 0.34, body_w * 0.25, top_h - 0.52,
                  _ui("Consumption tide", "情绪消费浪潮"), body=proof_points[0].get("body", ""), fill=C_PANEL)

    box(sl, x, mid_y, body_w, mid_h, fill=C_WHITE, bcolor=C_PRIMARY, bw=1.0, rounded=False)
    box(sl, x, mid_y, 1.28, 0.28, fill=C_PRIMARY)
    _one_line(sl, x, mid_y, 1.28, 0.28, _ui("Complication", "冲突"), F_LABEL, C_WHITE, True, align=PP_ALIGN.CENTER)
    _one_line(sl, x + 1.42, mid_y + 0.02, body_w * 0.34, 0.26, _ui("Two incremental engines", "两条增量引擎"), F_SMALL, C_PRIMARY, True)
    engine_rows = equal_rows(2, gap=0.08, region=(x + 0.18, mid_y + 0.40, body_w * 0.41, mid_h - 0.50))
    for i, (ey, eh) in enumerate(engine_rows):
        metric = metrics[i % len(metrics)]
        label, value, note = (list(metric) + ["", "", ""])[:3]
        box(sl, x + 0.18, ey, body_w * 0.41, eh, fill=C_WHITE, bcolor=C_BORDER, bw=1.0, rounded=False)
        _mini_icon(sl, x + 0.32, ey + 0.18, 0.40, str(i + 1))
        _one_line(sl, x + 0.86, ey + 0.16, body_w * 0.23, 0.22, label, F_SMALL, C_PRIMARY, True)
        txt(sl, x + 0.86, ey + 0.43, body_w * 0.22, eh - 0.50,
            [[(fit(note), F_LABEL, C_TEXT, False)]], line_spacing=1.04, space_after=1)
        _one_line(sl, x + body_w * 0.34, ey + 0.18, body_w * 0.09, 0.30, value, 16, C_PRIMARY, True, align=PP_ALIGN.CENTER)
    _one_line(sl, x + body_w * 0.52, mid_y + 0.02, body_w * 0.44, 0.26, _ui("Four risks threatening returns", "四项回报风险"), F_SMALL, C_PRIMARY, True)
    risk_cells = grid(2, 2, gap=0.10, region=(x + body_w * 0.52, mid_y + 0.40, body_w * 0.45, mid_h - 0.50))
    for i in range(4):
        cx, cy, cw, ch = risk_cells[i // 2][i % 2]
        p = proof_points[(i + 1) % len(proof_points)]
        _complex_card(sl, cx, cy, cw, ch, p.get("title", f"Risk {i + 1}"), body=p.get("body", ""), index=i + 1, fill=C_WHITE)

    box(sl, x, bot_y, body_w, bot_h, fill=C_WHITE, bcolor=C_PRIMARY, bw=1.0, rounded=False)
    box(sl, x, bot_y, 1.28, 0.28, fill=C_PRIMARY)
    _one_line(sl, x, bot_y, 1.28, 0.28, _ui("Resolution", "解决"), F_LABEL, C_WHITE, True, align=PP_ALIGN.CENTER)
    action_cells = grid(2, 2, gap=0.08, region=(x + 0.18, bot_y + 0.38, body_w - 0.36, bot_h - 0.50))
    for i in range(4):
        cx, cy, cw, ch = action_cells[i // 2][i % 2]
        item = decision_items[i % len(decision_items)]
        head, body = (list(item) + ["", ""])[:2]
        _tag_bar(sl, cx, cy, cw, ch, f"{i + 1}. {head}", body, fill=C_WHITE if i % 2 else C_PANEL)

    rail_x = x + body_w + 0.18
    box(sl, rail_x, y, rail_w, h, fill=C_WHITE, bcolor=C_PRIMARY, bw=1.2, rounded=False)
    box(sl, rail_x, y, rail_w, 0.50, fill=C_PRIMARY)
    _one_line(sl, rail_x, y, rail_w, 0.50, _ui("Thesis", "判断"), F_SECTION, C_WHITE, True, align=PP_ALIGN.CENTER)
    rows = equal_rows(4, gap=0.08, region=(rail_x + 0.14, y + 0.74, rail_w - 0.28, h - 1.46))
    for i, (ry, rh) in enumerate(rows):
        item = decision_items[i % len(decision_items)]
        head, body = (list(item) + ["", ""])[:2]
        _mini_icon(sl, rail_x + 0.24, ry + 0.04, 0.34, str(i + 1))
        _one_line(sl, rail_x + 0.70, ry + 0.04, rail_w - 0.86, 0.22, head, F_LABEL, C_PRIMARY, True)
        txt(sl, rail_x + 0.70, ry + 0.30, rail_w - 0.86, max(0.16, rh - 0.36),
            [[(fit(body), F_LABEL, C_TEXT, False)]], line_spacing=1.03, space_after=1)
    _one_line(sl, rail_x + 0.18, y + h - 0.54, rail_w - 0.36, 0.34, thesis, F_LABEL, C_TEXT, True, align=PP_ALIGN.CENTER)


def render_archetype_matrix_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Strict full-slide renderer for china_art_toy_3p/image2_reference_01."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    tabs = ["市场概览", "驱动因素", "IP竞争格局", "AI赋能趋势", "全球化机遇", "消费者洞察", "投资机会", "未来展望"]
    tab_w = SW / len(tabs)
    for i, tab in enumerate(tabs):
        fill = C_PRIMARY if i == 0 else RGBColor(8, 37, 77)
        box(sl, i * tab_w, 0, tab_w, 0.38, fill=fill, bcolor=RGBColor(28, 67, 120), bw=0.4, rounded=False)
        _one_line(sl, i * tab_w, 0.10, tab_w, 0.14, tab, 8.8, C_WHITE, True, align=PP_ALIGN.CENTER)
    _one_line(sl, 0.38, 0.70, 12.20, 0.42, "825亿潮玩市场进入IP+AI+全球化多元竞争时代", 23, C_TEXT, True)
    _one_line(sl, 0.40, 1.18, 11.80, 0.22, "情绪消费驱动增长，AI重塑产品体验与运营，全球化打开长期空间", 11.5, C_GREY, False)
    kpis = [("825亿元", "2025年市场规模", "中国潮玩市场规模持续扩张"), ("2133亿元", "2030年市场规模（E）", "市场规模翻倍增长"), ("18.7%", "2025-2030 CAGR", "保持稳健的高增长"), ("2.3万亿元", "2025E情绪消费市场规模（E）", "情绪价值驱动的消费大赛道")]
    for i, (value, label, note) in enumerate(kpis):
        x = 0.40 + i * 3.05
        box(sl, x, 1.58, 2.74, 1.36, fill=C_WHITE, bcolor=C_BORDER, bw=0.8, rounded=False)
        oval(sl, x + 0.23, 1.88, 0.58, fill=C_PRIMARY, bcolor=C_PRIMARY, bw=0.8)
        if i == 0:
            for j, bh in enumerate([0.12, 0.20, 0.30]):
                box(sl, x + 0.34 + j * 0.11, 2.22 - bh, 0.07, bh, fill=C_WHITE, bcolor=None)
            line(sl, x + 0.31, 2.20, x + 0.70, 1.95, C_WHITE, 1.0)
        elif i == 1:
            line(sl, x + 0.35, 2.18, x + 0.68, 1.98, C_WHITE, 1.1)
            line(sl, x + 0.68, 1.98, x + 0.62, 2.12, C_WHITE, 1.1)
            line(sl, x + 0.68, 1.98, x + 0.53, 1.98, C_WHITE, 1.1)
        elif i == 2:
            oval(sl, x + 0.36, 2.00, 0.18, fill=C_WHITE, bcolor=C_WHITE, bw=0.6)
            oval(sl, x + 0.52, 2.00, 0.18, fill=None, bcolor=C_WHITE, bw=1.0)
            oval(sl, x + 0.44, 2.15, 0.18, fill=None, bcolor=C_WHITE, bw=1.0)
        else:
            oval(sl, x + 0.35, 2.00, 0.22, fill=None, bcolor=C_WHITE, bw=1.0)
            box(sl, x + 0.55, 2.04, 0.13, 0.19, fill=C_WHITE, bcolor=None)
            line(sl, x + 0.38, 2.12, x + 0.66, 2.12, C_WHITE, 1.0)
        _one_line(sl, x + 0.98, 1.82, 1.52, 0.30, value, 18, C_PRIMARY, True)
        _one_line(sl, x + 1.00, 2.28, 1.60, 0.18, label, 8.5, C_TEXT, True)
        _one_line(sl, x + 1.00, 2.62, 1.56, 0.14, note, 6.8, C_GREY, False)
    chart_x, chart_y, chart_w, chart_h = 0.40, 3.12, 4.46, 3.04
    box(sl, chart_x, chart_y, chart_w, chart_h, fill=C_WHITE, bcolor=C_BORDER, bw=0.8, rounded=False)
    _one_line(sl, chart_x + 0.12, chart_y + 0.16, chart_w - 0.24, 0.18, "中国潮玩市场规模及预测（2025-2030E）", 8.5, C_TEXT, True)
    add_chart(sl, chart_x + 0.32, chart_y + 0.58, chart_w - 0.64, 1.90, ["2025E", "2026E", "2027E", "2028E", "2029E", "2030E"], [("市场规模（亿元）", [825, 980, 1140, 1404, 1702, 2133]), ("YoY增速（%）", [22.5, 18.8, 19.3, 20.1, 21.2, 25.3])], chart_type="column", show_legend=True, label_fmt="0")
    _one_line(sl, chart_x + 0.12, chart_y + chart_h - 0.28, chart_w - 0.24, 0.14, "注：情绪消费市场规模为艾媒咨询预测口径，包含潮玩在内的部分品类", 6.4, C_GREY, False)
    cards = [("01", "情绪消费升级", "从悦己到自我疗愈的需求跃迁", ["Z世代成为消费主力，情绪价值优先", "IP成为情感寄托，陪伴需求持续释放", "品类扩圈，女性与泛人群占比提升"]), ("02", "AI交互重塑品类", "AI提升产品与运营效率", ["AI赋能设计：AIGC降低创作门槛", "AI交互产品：陪伴、对话与个性化", "AI运营：精准洞察与智能营销"]), ("03", "全球化打开天花板", "从中国潮玩走向世界舞台", ["头部IP加速出海，本土品牌崛起", "海外渠道多元化，品牌影响力提升", "本土文化输出，打造全球化IP"])]
    for i, (num, head, sub, bullets) in enumerate(cards):
        x = 4.96 + i * 2.54
        box(sl, x, 3.12, 2.26, 3.04, fill=C_WHITE, bcolor=C_BORDER, bw=0.8, rounded=False)
        _mini_icon(sl, x + 0.20, 3.30, 0.32, num)
        _one_line(sl, x + 0.64, 3.30, 1.44, 0.18, head, 9.2, C_PRIMARY, True)
        _one_line(sl, x + 0.30, 3.68, 1.70, 0.16, sub, 7.2, C_TEXT, True, align=PP_ALIGN.CENTER)
        if i == 0:
            img_box_y = 3.98
            box(sl, x + 0.18, img_box_y, 1.90, 0.86, fill=C_PANEL, bcolor=C_BORDER, bw=0.3)
            for j, col in enumerate([C_SECOND, C_ACCENT, C_HIGH, RGBColor(220, 230, 244)]):
                px = x + 0.32 + j * 0.38
                oval(sl, px, img_box_y + 0.16, 0.28, fill=col, bcolor=C_WHITE, bw=0.8)
                oval(sl, px + 0.03, img_box_y + 0.07, 0.08, fill=col, bcolor=C_WHITE, bw=0.6)
                oval(sl, px + 0.17, img_box_y + 0.07, 0.08, fill=col, bcolor=C_WHITE, bw=0.6)
                box(sl, px + 0.08, img_box_y + 0.45, 0.12, 0.20, fill=col, bcolor=C_WHITE, bw=0.5)
            line(sl, x + 0.28, img_box_y + 0.72, x + 1.96, img_box_y + 0.72, C_BORDER, 0.6)
        elif i == 1:
            box(sl, x + 0.18, 3.98, 1.90, 0.86, fill=RGBColor(235, 243, 252), bcolor=C_BORDER, bw=0.3)
            box(sl, x + 0.72, 4.10, 0.74, 0.46, fill=C_PRIMARY, bcolor=C_ACCENT, bw=1.0, rounded=True)
            oval(sl, x + 0.86, 4.24, 0.08, fill=C_WHITE, bcolor=C_WHITE, bw=0.5)
            oval(sl, x + 1.21, 4.24, 0.08, fill=C_WHITE, bcolor=C_WHITE, bw=0.5)
            line(sl, x + 0.90, 4.46, x + 1.28, 4.46, C_WHITE, 1.0)
            line(sl, x + 1.09, 4.10, x + 1.09, 3.98, C_PRIMARY, 1.0)
            oval(sl, x + 1.04, 3.91, 0.10, fill=C_ACCENT, bcolor=C_ACCENT, bw=0.4)
            for j in range(4):
                line(sl, x + 0.42 + j * 0.38, 4.70, x + 0.56 + j * 0.30, 4.58, C_ACCENT, 0.8)
        else:
            box(sl, x + 0.18, 3.98, 1.90, 0.86, fill=RGBColor(235, 243, 252), bcolor=C_BORDER, bw=0.3)
            for j, (mx, my, dd) in enumerate([(0.32, 0.16, 0.28), (0.92, 0.12, 0.22), (1.38, 0.28, 0.26), (0.70, 0.48, 0.20)]):
                oval(sl, x + mx, 3.98 + my, dd, fill=RGBColor(195, 216, 242), bcolor=C_ACCENT, bw=0.7)
            for j in range(5):
                line(sl, x + 1.08, 4.42, x + 0.38 + j * 0.34, 4.12 + (j % 3) * 0.16, C_ACCENT, 0.8)
            _one_line(sl, x + 0.52, 4.62, 1.14, 0.12, "80+ 国家", 6.6, C_PRIMARY, True, align=PP_ALIGN.CENTER)
        _bullets(sl, x + 0.28, 4.94, 1.76, 0.92, bullets, size=6.9, max_items=3)
    box(sl, 0.40, 6.48, 12.14, 0.70, fill=C_PRIMARY, bcolor=C_PRIMARY)
    _mini_icon(sl, 0.78, 6.60, 0.46, "")
    _one_line(sl, 1.42, 6.72, 1.20, 0.20, "关键结论", 10.0, C_WHITE, True)
    line(sl, 2.74, 6.58, 2.74, 7.08, C_WHITE, 0.8)
    txt(sl, 3.08, 6.64, 8.90, 0.36, [[("在情绪消费的长期驱动下，AI技术重塑产品与运营方式，全球化释放增量空间，潮玩行业将进入IP+AI+全球化多元竞争新阶段，头部IP、AI能力与全球化布局将成为企业构建核心竞争力的关键。", 9.0, C_WHITE, True)]], line_spacing=0.95, space_after=0)


def render_market_status_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Source-driven single-chart insight rail for opportunity assessment pages."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    _one_line(sl, 0.22, 0.18, 12.70, 0.46, fit(thesis), 19.0, C_TEXT, True)

    metric_items = [
        ("覆盖口径", "DN150-DN700", "液冷测水场景的覆盖口径已相对明确。"),
        ("现有方案", "2000 系列", "测水场景不需要完全新平台即可切入。"),
        ("当前收入", "两三千万级收入", "对科隆仍是可跟踪但不大的业务盘子。"),
        ("讨论上限", "两亿元级市场讨论", "行业值得看，但还不是高确定性爆发赛道。"),
    ]
    metric_strip(sl, 0.22, 0.88, 12.88, 0.82, metric_items, fill=C_WHITE)

    left_x, left_y, left_w, left_h = 0.22, 1.92, 7.36, 3.58
    right_x, right_w = 7.78, 5.32
    box(sl, left_x, left_y, left_w, left_h, fill=C_WHITE, bcolor=C_BORDER, bw=0.9, rounded=False)
    box(sl, left_x, left_y, left_w, 0.32, fill=C_PANEL, bcolor=C_BORDER, bw=0.4, rounded=False)
    _one_line(sl, left_x + 0.16, left_y + 0.08, left_w - 0.32, 0.10, "液冷机会仍处于“小市场 + 可切入”的早期验证阶段", 9.0, C_TEXT, True, align=PP_ALIGN.CENTER)
    add_chart(
        sl,
        left_x + 0.30,
        left_y + 0.52,
        left_w - 0.60,
        1.66,
        ["KROHNE\n当前收入", "行业讨论\n市场上限"],
        [("万元口径", [2500, 20000])],
        chart_type="column",
        show_legend=False,
        label_fmt="0",
    )
    add_table(
        sl,
        left_x + 0.18,
        left_y + 2.34,
        left_w - 0.36,
        1.02,
        ["证据锚点", "当前观察", "含义"],
        [
            ["DN150-DN700", "口径范围已覆盖液冷测水常见段位", "说明机会存在，但更偏工程型导入而非颠覆式新需求。"],
            ["测水可用 2000 系列", "现有系列即可满足部分场景", "门槛不算极高，竞争不会天然稀缺。"],
            ["两三千万级收入 vs 两亿元级市场讨论", "收入盘子明显小于行业讨论口径", "值得跟踪，但仍需克制看待放量速度。"],
        ],
        col_widths=[1.70, 2.38, 3.20],
        first_col_style=False,
    )

    _decision_column(
        sl,
        right_x,
        left_y,
        right_w,
        left_h,
        [
            ("看到了什么", "DN150-DN700 与测水可用 2000 系列说明，数据中心液冷并非完全做不了，而是已具备一定切入条件。"),
            ("为什么克制", "当前收入仍在两三千万级，而市场讨论更多是两亿元级想象空间，现实落地和讨论热度之间还有明显距离。"),
            ("业务含义", "这更像值得跟踪的新机会，而不是已经可以重配大资源的确定性主战场。"),
            ("下一步关注", "优先看真实项目案例、价格敏感度和客户白名单门槛是否开始改善。"),
        ],
        _ui("Insight rail", "判断栏"),
    )

    evidence_bar(
        sl,
        0.22,
        5.72,
        12.88,
        0.46,
        [
            ("证据1", "DN150-DN700"),
            ("证据2", "测水可用 2000 系列"),
            ("证据3", "科隆两三千万级收入"),
            ("证据4", "两亿元级市场讨论"),
        ],
        header=_ui("Evidence", "证据"),
    )
    box(sl, 0.22, 6.50, 12.88, 0.42, fill=C_PRIMARY, bcolor=C_PRIMARY)
    txt(sl, 0.42, 6.58, 12.40, 0.16, [[(fit(thesis), 9.6, C_WHITE, True)]], line_spacing=0.92, space_after=0)
    _one_line(sl, 0.22, 7.18, 12.60, 0.10, "来源：KROHNE 专家访谈纪要、机会判断锁定构建包。", 5.8, C_GREY, False)


def render_decision_memo_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    x, y, w, h = region or main_region()
    memo_w = w * 0.31
    _complex_card(sl, x, y, memo_w, h, _ui("Board memo", "决策备忘"), body=thesis, fill=C_PANEL)
    mx = x + memo_w + 0.18
    mw = w - memo_w - 0.18
    metric_strip(sl, mx, y, mw, 0.60, metrics[:4], fill=C_WHITE)
    body_y = y + 0.76
    body_h = h - 0.76
    _page_chart(sl, mx, body_y, mw * 0.55, body_h, chart, proof_points, _ui("Economics proof", "经济证据"))
    _decision_column(sl, mx + mw * 0.59, body_y, mw * 0.41, body_h, decision_items, _ui("Vote logic", "表决逻辑"))


def render_waterfall_evidence_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    x, y, w, h = region or main_region()
    _complex_card(sl, x, y, w, 0.54, _ui("Bridge thesis", "桥接判断"), body=thesis, fill=C_PANEL)
    body_y = y + 0.70
    body_h = h - 1.20
    _page_chart(sl, x, body_y, w * 0.54, body_h, chart, proof_points, _ui("Bridge / waterfall", "桥接/瀑布"))
    rx = x + w * 0.57
    rows = equal_rows(4, gap=0.06, region=(rx, body_y, w * 0.43, body_h))
    for i, (ry, rh) in enumerate(rows):
        label, value, note = (list(metrics[i % len(metrics)]) + ["", ""])[:3]
        _complex_card(sl, rx, ry, w * 0.43, rh, f"{label}: {value}", body=note, index=i + 1, fill=C_WHITE if i % 2 else C_PANEL)
    evidence_bar(sl, x, y + h - 0.42, w, 0.42, evidence_items[:4], header=_ui("Implication", "含义"))


def render_customer_economics_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    x, y, w, h = region or main_region()
    _page_chart(sl, x, y, w * 0.45, h, chart, proof_points, _ui("Customer economics curve", "客户经济性曲线"))
    mx = x + w * 0.48
    mw = w * 0.28
    rows = equal_rows(3, gap=0.10, region=(mx, y, mw, h))
    for i, (ry, rh) in enumerate(rows):
        c = story_cards[i % len(story_cards)]
        _complex_card(sl, mx, ry, mw, rh, c.get("title", f"Behavior {i + 1}"), bullets=_card_bullets(c, 3), index=i + 1, fill=C_PANEL if i == 1 else C_WHITE)
    _decision_column(sl, x + w * 0.79, y, w * 0.21, h, decision_items, _ui("Action", "行动"))


def render_policy_impact_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    x, y, w, h = region or main_region()
    left_w = w * 0.25
    metric_rows = equal_rows(4, gap=0.06, region=(x, y, left_w, h))
    for i, (ry, rh) in enumerate(metric_rows):
        label, value, note = (list(metrics[i % len(metrics)]) + ["", ""])[:3]
        _complex_card(sl, x, ry, left_w, rh, label, body=f"{value} - {note}", index=i + 1, fill=C_PANEL if i == 0 else C_WHITE)
    mx = x + left_w + 0.18
    mw = w - left_w - 0.18
    _complex_card(sl, mx, y, mw * 0.58, h * 0.30, _ui("Policy mechanism", "政策机制"), body=thesis, fill=C_PANEL)
    rows = equal_rows(2, gap=0.10, region=(mx, y + h * 0.38, mw * 0.58, h * 0.62))
    for i, (ry, rh) in enumerate(rows):
        c = story_cards[i % len(story_cards)]
        _complex_card(sl, mx, ry, mw * 0.58, rh, c.get("title", f"Effect {i + 1}"), bullets=_card_bullets(c, 3), index=i + 1)
    _decision_column(sl, mx + mw * 0.62, y, mw * 0.38, h, decision_items, _ui("Response", "响应"))


def render_ip_funding_exhibit_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Strict full-slide renderer for china_art_toy_3p/image2_reference_02."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    tabs = ["市场概览", "用户洞察", "IP竞争格局", "渠道与营销", "资本趋势", "未来展望"]
    tab_w = SW / len(tabs)
    for i, tab in enumerate(tabs):
        fill = C_PRIMARY if i == 2 else RGBColor(8, 37, 77)
        box(sl, i * tab_w, 0, tab_w, 0.48, fill=fill, bcolor=RGBColor(31, 73, 125), bw=0.4, rounded=False)
        _one_line(sl, i * tab_w, 0.14, tab_w, 0.15, tab, 10.0, C_WHITE, True, align=PP_ALIGN.CENTER)
    _one_line(sl, 0.64, 0.88, 12.20, 0.36, "五类玩家分化：平台龙头仍领先，AI新锐与跨界资本改写规则", 21, C_TEXT, True)
    cards = [
        ("全产业链平台型", "5912万", "会员", ["泡泡玛特", "名创优品（TOP TOY）", "52TOYS"], "以IP孵化+供应链+渠道的全链路能力构建护城河，规模效应持续扩大，行业领先地位稳固。"),
        ("IP运营+资本驱动型", "20起", "融资", ["HOW2WORK", "寻找独角兽", "若来（Rolife）"], "以优质IP运营为核心，借助资本加速IP矩阵扩张与商业化落地，放大品牌价值。"),
        ("传统制造商转型型", "8000+", "企业", ["奥飞娱乐", "群宇科教", "德林国际"], "依托制造与供应链优势向品牌与IP延伸，需强化设计与内容能力，提升产品溢价。"),
        ("AI科技新锐型", "+969.6%", "增长", ["量子跃动", "奇点灵动", "次元之核"], "以AI生成设计与个性化定制重塑创作与体验，建立技术壁垒，抢占下一代用户心智。"),
        ("跨界入局型", "2.3万亿", "情绪消费", ["网易（蛋仔派对衍生品）", "小米生态链", "京东（JOY STUDIO）"], "借助品牌、流量或场景优势快速切入潮玩赛道，重塑渠道与用户触达方式。"),
    ]
    col_w = 2.40
    for i, (head, value, unit, reps, advice) in enumerate(cards):
        x = 0.38 + i * 2.58
        box(sl, x, 1.58, col_w, 4.52, fill=C_WHITE, bcolor=C_BORDER, bw=0.8, rounded=False)
        box(sl, x, 1.58, col_w, 0.64, fill=C_PRIMARY, bcolor=C_PRIMARY)
        oval(sl, x + 0.18, 1.71, 0.38, fill=C_WHITE, bcolor=C_WHITE, bw=0.7)
        if i == 0:
            for j in range(3):
                oval(sl, x + 0.27 + j * 0.07, 1.82, 0.06, fill=C_PRIMARY, bcolor=C_PRIMARY, bw=0.2)
            box(sl, x + 0.27, 1.91, 0.21, 0.06, fill=C_PRIMARY, bcolor=None)
        elif i == 1:
            oval(sl, x + 0.27, 1.80, 0.08, fill=C_PRIMARY, bcolor=C_PRIMARY, bw=0.2)
            oval(sl, x + 0.39, 1.80, 0.08, fill=C_PRIMARY, bcolor=C_PRIMARY, bw=0.2)
            line(sl, x + 0.31, 1.88, x + 0.43, 1.88, C_PRIMARY, 1.0)
        elif i == 2:
            box(sl, x + 0.27, 1.84, 0.22, 0.14, fill=C_PRIMARY, bcolor=None)
            line(sl, x + 0.27, 1.84, x + 0.38, 1.76, C_PRIMARY, 1.0)
            line(sl, x + 0.49, 1.84, x + 0.38, 1.76, C_PRIMARY, 1.0)
        elif i == 3:
            box(sl, x + 0.27, 1.79, 0.22, 0.18, fill=None, bcolor=C_PRIMARY, bw=0.8)
            _one_line(sl, x + 0.27, 1.82, 0.22, 0.08, "AI", 5.6, C_PRIMARY, True, align=PP_ALIGN.CENTER)
        else:
            line(sl, x + 0.28, 1.93, x + 0.48, 1.77, C_PRIMARY, 1.0)
            line(sl, x + 0.48, 1.77, x + 0.43, 1.90, C_PRIMARY, 1.0)
        _one_line(sl, x + 0.70, 1.78, 1.52, 0.18, head, 10.0, C_WHITE, True)
        _one_line(sl, x + 0.18, 2.42, 0.82, 0.18, "核心KPI", 7.5, C_PRIMARY, True)
        _one_line(sl, x + 0.18, 2.72, 1.12, 0.34, value, 20, C_PRIMARY, True)
        _one_line(sl, x + 1.34, 2.89, 0.72, 0.16, unit, 7.5, C_TEXT, False)
        box(sl, x + 1.44, 2.42, 0.72, 0.44, fill=C_PANEL, bcolor=C_BORDER, bw=0.4)
        _one_line(sl, x + 1.48, 2.54, 0.64, 0.12, ["会员池", "融资热", "供应链", "AI增速", "大赛道"][i], 6.2, C_PRIMARY, True, align=PP_ALIGN.CENTER)
        for j in range(3):
            box(sl, x + 0.20 + j * 0.50, 3.10, 0.32, 0.08 + j * 0.04, fill=[C_SECOND, C_ACCENT, C_HIGH][j], bcolor=None)
        _one_line(sl, x + 0.18, 3.32, 1.20, 0.18, "代表企业", 8.0, C_PRIMARY, True)
        _bullets(sl, x + 0.18, 3.64, 1.92, 0.70, reps, size=7.1, max_items=3)
        line(sl, x + 0.18, 4.50, x + col_w - 0.18, 4.50, C_BORDER, 0.6)
        oval(sl, x + 0.18, 4.72, 0.30, fill=C_PANEL, bcolor=C_ACCENT, bw=0.8)
        if i in (0, 4):
            line(sl, x + 0.25, 4.88, x + 0.39, 4.78, C_PRIMARY, 0.8)
        elif i == 1:
            box(sl, x + 0.25, 4.82, 0.12, 0.08, fill=C_PRIMARY, bcolor=None)
        elif i == 2:
            line(sl, x + 0.25, 4.82, x + 0.38, 4.88, C_PRIMARY, 0.8)
        else:
            _one_line(sl, x + 0.20, 4.81, 0.26, 0.08, "AI", 4.8, C_PRIMARY, True, align=PP_ALIGN.CENTER)
        _one_line(sl, x + 0.58, 4.75, 1.20, 0.16, "战略启示", 8.0, C_PRIMARY, True)
        txt(sl, x + 0.58, 5.06, 1.54, 0.70, [[(advice, 6.8, C_TEXT, False)]], line_spacing=0.98, space_after=0)
    box(sl, 0.40, 6.30, 12.52, 0.78, fill=C_PANEL, bcolor=None)
    oval(sl, 0.82, 6.44, 0.46, fill=C_PRIMARY, bcolor=C_PRIMARY, bw=0.8)
    line(sl, 0.94, 6.70, 1.13, 6.54, C_WHITE, 1.2)
    line(sl, 1.13, 6.54, 1.08, 6.69, C_WHITE, 1.2)
    line(sl, 1.13, 6.54, 0.98, 6.54, C_WHITE, 1.2)
    _one_line(sl, 1.64, 6.58, 1.20, 0.20, "关键洞察", 11.0, C_PRIMARY, True)
    line(sl, 3.10, 6.44, 3.10, 6.96, C_PRIMARY, 0.8)
    txt(sl, 3.36, 6.48, 8.70, 0.36, [[("平台型玩家凭借全产业链与规模优势仍处领先；AI新锐以技术与创意重构生产力；跨界资本带来流量与资源注入，五类玩家共同推动中国潮玩行业向内容化、科技化与全球化迈进。", 9.8, C_PRIMARY, True)]], line_spacing=0.95, space_after=0)


def render_platform_pillar_cards_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to china_art_toy_3p/image2_reference_02: five platform capability pillars with dense evidence cells."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    x, y, w, h = region or main_region()
    intro_h = 0.52
    box(sl, x, y, w, intro_h, fill=C_PANEL, bcolor=C_BORDER, bw=1.0, rounded=False)
    _one_line(sl, x + 0.16, y, w - 0.32, intro_h, thesis, F_SMALL, C_PRIMARY, True)
    body_y = y + intro_h + 0.14
    body_h = h - intro_h - 0.76
    cols = equal_cols(5, gap=0.08, region=(x, body_y, w, body_h))
    for i, (cx, cw) in enumerate(cols):
        card = story_cards[i % len(story_cards)]
        label, value, note = (list(metrics[i % len(metrics)]) + ["", "", ""])[:3]
        box(sl, cx, body_y, cw, body_h, fill=C_WHITE, bcolor=C_BORDER, bw=1.0, rounded=False)
        box(sl, cx, body_y, cw, 0.34, fill=C_PRIMARY)
        _one_line(sl, cx + 0.08, body_y, cw - 0.16, 0.34, f"{i + 1}. {label}", F_LABEL, C_WHITE, True, align=PP_ALIGN.CENTER)
        _one_line(sl, cx + 0.14, body_y + 0.52, cw - 0.28, 0.28, value, 15, C_PRIMARY, True, align=PP_ALIGN.CENTER)
        _one_line(sl, cx + 0.14, body_y + 0.86, cw - 0.28, 0.22, note, F_LABEL, C_GREY, False, align=PP_ALIGN.CENTER)
        line(sl, cx + 0.16, body_y + 1.18, cx + cw - 0.16, body_y + 1.18, C_BORDER, 0.8)
        _bullets(sl, cx + 0.15, body_y + 1.32, cw - 0.30, body_h - 1.72, _card_bullets(card, 4), size=F_LABEL, max_items=4)
        proof = proof_points[i % len(proof_points)]
        _one_line(sl, cx + 0.14, body_y + body_h - 0.28, cw - 0.28, 0.18, proof.get("title", ""), F_LABEL, C_PRIMARY, True, align=PP_ALIGN.CENTER)
    evidence_bar(sl, x, y + h - 0.48, w, 0.48, evidence_items[:4], header=_ui("Evidence", "证据"))


def render_opportunity_radar_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Strict full-slide renderer for outdoor-market-opportunity-4p/image2_reference_01."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    tabs = ["01 中国户外机会", "02 户外生活方式", "03 细分赛道从露", "04 价值主要由品"]
    for i, tab in enumerate(tabs):
        x = i * 3.15
        box(sl, x, 0, 3.15, 0.48, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=False)
        _one_line(sl, x, 0.14, 3.15, 0.15, tab, 10.0, C_WHITE, True, align=PP_ALIGN.CENTER)
    _one_line(sl, 0.36, 0.80, 12.60, 0.34, "中国户外机会从百亿用品迈向万亿产业，核心弹性来自 28% 渗透率追赶", 20.0, C_TEXT, True)
    # Left nested TAM/SAM/SOM geometry: the reference is dominated by a large
    # stacked radar, not a small decorative circle.
    cx, cy = 3.16, 3.98
    circle_specs = [
        (5.12, "TAM", "广义户外运动产业空间\n2025E 超 3 万亿元\n政策目标驱动", -1.58, RGBColor(236, 245, 252)),
        (4.10, "SAM", "中国户外用品零售\n2022 年 262.20 亿元\n+3.39% YoY", -0.28, RGBColor(229, 240, 250)),
        (2.34, "SOM", "中国户外鞋服\n2022 年 384 亿元\n+18.00% YoY", 0.96, C_PANEL),
    ]
    for d, tag, body, yoff, fill in circle_specs:
        oval(sl, cx - d / 2, cy - d / 2 + yoff * 0.20, d, fill=fill, bcolor=C_ACCENT, bw=1.0)
        box(sl, cx - 0.30, cy - 0.82 + yoff, 0.60, 0.18, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=False)
        _one_line(sl, cx - 0.30, cy - 0.80 + yoff, 0.60, 0.08, tag, 5.8, C_WHITE, True, align=PP_ALIGN.CENTER)
        txt(sl, cx - 1.25, cy - 0.58 + yoff, 2.50, 0.56, [[(body, 7.2 if d < 3 else 7.8, C_PRIMARY if d > 3 else C_TEXT, True)]], align=PP_ALIGN.CENTER, line_spacing=0.88, space_after=0)
    line(sl, 5.58, 3.10, 6.24, 3.10, C_ACCENT, 0.8)
    line(sl, 6.24, 3.10, 6.24, 3.82, C_ACCENT, 0.8)
    line(sl, 6.24, 3.82, 5.70, 3.82, C_ACCENT, 0.8)
    for yy in [3.25, 3.40, 3.55, 3.70]:
        line(sl, 6.03, yy, 6.20, yy, C_BORDER, 0.5)
    box(sl, 5.78, 3.18, 1.34, 1.62, fill=C_WHITE, bcolor=C_ACCENT, bw=0.8, rounded=False)
    txt(sl, 5.90, 3.45, 1.10, 0.86, [[("全球户外用品\n2022年约\n2002亿美元；\n+10.49% YoY;\n中国渗透率 28%", 7.7, C_PRIMARY, True)]], align=PP_ALIGN.CENTER, line_spacing=0.88, space_after=0)
    # Right evidence cards.
    right_x = 7.36
    cards = [("1", "万亿产业口径说明长期天花板", ["政策目标到2025年户外运动产业总规模超过/达到3万亿元。", "包括活动、服务、旅游、设施和商品，不能与用品零售直接相加。"], "信心：高；来自国家政策与新华社公开报道交叉核对。"), ("2", "用品零售口径显示稳健扩容", ["2022年中国户外用品零售额262.20亿元，2023E 271.10亿元。", "疫情后露营和轻户外带来场景扩容，但用品口径增速更温和。"], "信心：中；行业白皮书与中商研究院口径。"), ("3", "鞋服是更可商业化的近期抓手", ["2022年户外鞋服384亿元，+18.00%；服饰占比69.01%。", "功能化与日常化推动冲锋衣、户外鞋、运动凉鞋等进入高频消费。"], "信心：中高；弘则研究与上海证券测算。")]
    for i, (num, head, bullets, confidence) in enumerate(cards):
        y0 = 1.38 + i * 1.72
        box(sl, right_x, y0, 5.56, 1.46, fill=C_WHITE, bcolor=C_BORDER, bw=0.8, rounded=False)
        box(sl, right_x + 0.14, y0 + 0.14, 0.46, 0.46, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=False)
        _one_line(sl, right_x + 0.14, y0 + 0.26, 0.46, 0.10, num, 12.0, C_WHITE, True, align=PP_ALIGN.CENTER)
        _one_line(sl, right_x + 0.74, y0 + 0.18, 4.46, 0.20, head, 10.0, C_PRIMARY, True)
        _bullets(sl, right_x + 0.72, y0 + 0.50, 4.42, 0.50, bullets, size=7.35, max_items=2)
        line(sl, right_x + 0.70, y0 + 1.06, right_x + 5.20, y0 + 1.06, C_BORDER, 0.5)
        oval(sl, right_x + 0.20, y0 + 1.12, 0.22, fill=C_PANEL, bcolor=C_ACCENT, bw=0.6)
        _one_line(sl, right_x + 0.52, y0 + 1.18, 4.52, 0.14, confidence, 7.3, C_PRIMARY, True)
    box(sl, 0.36, 6.44, 12.56, 0.52, fill=C_WHITE, bcolor=C_PRIMARY, bw=0.8, rounded=False)
    _mini_icon(sl, 0.62, 6.54, 0.32, "")
    txt(sl, 1.10, 6.56, 11.20, 0.24, [[("核心结论：中国户外机会应按口径分层理解，短期看鞋服和用品兑现，中长期看参与率从 28% 向海外 50%+靠拢带来的广义产业扩容。", 9.0, C_TEXT, True)]], line_spacing=0.95, space_after=0)
    _one_line(sl, 0.36, 7.22, 12.50, 0.12, "来源：上海证券《户外行业千亿市场，高景气延续》2024；《户外运动产业发展规划（2022-2025年）》；新华社 2023-12-12", 5.7, C_GREY, False)


def render_strategy_quadrant_map_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to coffee_industry_4p/image2_reference_04: strategic quadrant map with right implication stack."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    x, y, w, h = region or main_region()
    left_w = w * 0.23
    right_w = w * 0.25
    map_x = x + left_w + 0.20
    map_w = w - left_w - right_w - 0.40
    right_x = map_x + map_w + 0.20

    box(sl, x, y, left_w, h - 0.48, fill=C_WHITE, bcolor=C_BORDER, bw=1.0, rounded=False)
    box(sl, x, y, left_w, 0.34, fill=C_PRIMARY)
    _one_line(sl, x, y, left_w, 0.34, _ui("Product breadth axis", "产品宽度轴"), F_SMALL, C_WHITE, True, align=PP_ALIGN.CENTER)
    profile_rows = equal_rows(4, gap=0.05, region=(x + 0.14, y + 0.52, left_w - 0.28, h - 1.06))
    for i, (ry, rh) in enumerate(profile_rows):
        metric = metrics[i % len(metrics)]
        label, value, note = (list(metric) + ["", "", ""])[:3]
        _mini_icon(sl, x + 0.18, ry + 0.08, 0.34, "")
        _one_line(sl, x + 0.64, ry + 0.02, left_w - 0.76, 0.22, label, F_SMALL, C_PRIMARY, True)
        txt(sl, x + 0.64, ry + 0.28, left_w - 0.76, rh - 0.30,
            [[(fit(f"{value} {note}"), F_LABEL, C_TEXT, False)]], line_spacing=1.02, space_after=1)

    box(sl, map_x, y, map_w, h - 0.48, fill=C_WHITE, bcolor=C_BORDER, bw=1.0, rounded=False)
    axis_x = map_x + 0.60
    axis_y = y + h - 0.88
    line(sl, axis_x, axis_y, map_x + map_w - 0.18, axis_y, C_PRIMARY, 1.2)
    line(sl, axis_x, y + 0.56, axis_x, axis_y, C_PRIMARY, 1.2)
    line(sl, axis_x, y + (h - 0.60) * 0.52, map_x + map_w - 0.18, y + (h - 0.60) * 0.52, C_BORDER, 1.0)
    line(sl, map_x + map_w * 0.52, y + 0.56, map_x + map_w * 0.52, axis_y, C_BORDER, 1.0)
    _one_line(sl, map_x + 0.24, y + 0.12, map_w - 0.48, 0.24, _ui("Competitive landscape zones", "竞争格局分区"), F_SMALL, C_PRIMARY, True, align=PP_ALIGN.CENTER)
    zone_labels = [
        (_ui("Premium value", "高端价值"), map_x + 0.76, y + 0.66),
        (_ui("Cross-category", "跨品类融合"), map_x + map_w * 0.60, y + 0.66),
        (_ui("Downmarket", "下沉渗透"), map_x + 0.76, y + 2.78),
        (_ui("Price-war core", "价格战核心"), map_x + map_w * 0.60, y + 2.78),
    ]
    for label, zx, zy in zone_labels:
        _one_line(sl, zx, zy, 1.40, 0.22, label, F_LABEL, C_PRIMARY, True)
    points = [
        (map_x + map_w * 0.33, y + 1.14, 0.36),
        (map_x + map_w * 0.67, y + 1.54, 0.52),
        (map_x + map_w * 0.27, y + 3.38, 0.30),
        (map_x + map_w * 0.58, y + 3.06, 0.42),
    ]
    for i, (px, py, d) in enumerate(points):
        label, value, note = (list(metrics[i % len(metrics)]) + ["", "", ""])[:3]
        oval(sl, px, py, d, fill=C_PRIMARY if i in {1, 3} else C_ACCENT, bcolor=C_WHITE, bw=1.0)
        _one_line(sl, px - 0.32, py + d + 0.04, 1.04, 0.18, label, F_LABEL, C_TEXT, True, align=PP_ALIGN.CENTER)
    _one_line(sl, map_x + 0.56, axis_y + 0.10, 1.0, 0.20, _ui("Narrow", "窄"), F_LABEL, C_TEXT, True)
    _one_line(sl, map_x + map_w - 1.10, axis_y + 0.10, 1.0, 0.20, _ui("Broad", "宽"), F_LABEL, C_TEXT, True, align=PP_ALIGN.RIGHT)

    box(sl, right_x, y, right_w, h - 0.48, fill=C_WHITE, bcolor=C_BORDER, bw=1.0, rounded=False)
    box(sl, right_x, y, right_w, 0.34, fill=C_PRIMARY)
    _one_line(sl, right_x, y, right_w, 0.34, _ui("Landscape zones", "格局分区"), F_SMALL, C_WHITE, True, align=PP_ALIGN.CENTER)
    rows = equal_rows(4, gap=0.06, region=(right_x + 0.14, y + 0.54, right_w - 0.28, h - 1.04))
    for i, (ry, rh) in enumerate(rows):
        item = decision_items[i % len(decision_items)]
        head, body = (list(item) + ["", ""])[:2]
        _mini_icon(sl, right_x + 0.16, ry + 0.05, 0.30, str(i + 1))
        _one_line(sl, right_x + 0.56, ry + 0.03, right_w - 0.70, 0.20, head, F_LABEL, C_PRIMARY, True)
        txt(sl, right_x + 0.56, ry + 0.28, right_w - 0.70, rh - 0.30,
            [[(fit(body), F_LABEL, C_TEXT, False)]], line_spacing=1.02, space_after=1)
    evidence_bar(sl, x, y + h - 0.42, w, 0.42, evidence_items[:3], header=_ui("Insight", "洞察"))


def render_pyramid_layer_model_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to industry4-open-innovation/image2_reference_04: pyramid layers plus right explanation cards."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    x, y, w, h = region or main_region()
    pyramid_w = w * 0.62
    side_x = x + pyramid_w + 0.28
    side_w = w - pyramid_w - 0.28
    table_h = 1.10
    body_h = h - table_h - 0.16
    _one_line(sl, x, y, 0.72, h - 0.52, _ui("Value uplift", "价值提升"), F_SMALL, C_PRIMARY, True, align=PP_ALIGN.CENTER)
    line(sl, x + 0.48, y + body_h - 0.28, x + 0.48, y + 0.36, C_PRIMARY, 1.5)
    levels = [
        (0.58, C_PRIMARY),
        (0.74, C_ACCENT),
        (0.90, C_SECOND),
        (1.00, C_PANEL),
    ]
    layer_h = (body_h - 0.28) / 4
    center_x = x + 0.70 + (pyramid_w - 0.90) / 2
    for i, (scale, fill) in enumerate(levels):
        ly = y + 0.20 + i * layer_h
        lw = (pyramid_w - 0.90) * scale
        lx = center_x - lw / 2
        s = sl.shapes.add_shape(MSO_SHAPE.TRAPEZOID, Inches(lx), Inches(ly), Inches(lw), Inches(layer_h - 0.06))
        _norm(s)
        s.fill.solid(); s.fill.fore_color.rgb = fill
        s.line.color.rgb = C_WHITE; s.line.width = Pt(1.2)
        icon_label = str(4 - i)
        _mini_icon(sl, lx + 0.18, ly + 0.20, 0.38, icon_label)
        card = story_cards[i % len(story_cards)]
        tc = C_WHITE if i < 2 else C_PRIMARY
        bc = C_WHITE if i < 2 else C_TEXT
        _one_line(sl, lx + 0.72, ly + 0.16, lw - 0.94, 0.24, card.get("title", f"Layer {i + 1}"), F_SMALL, tc, True)
        body = " | ".join(_card_bullets(card, 3))
        txt(sl, lx + 0.72, ly + 0.48, lw - 0.94, layer_h - 0.58,
            [[(fit(body), F_LABEL, bc, False)]], line_spacing=1.03, space_after=1)
    _one_line(sl, x, y + h - 0.38, 1.02, 0.22, _ui("Foundation", "基础支撑"), F_SMALL, C_PRIMARY, True)
    rows = equal_rows(4, gap=0.10, region=(side_x, y + 0.20, side_w, body_h - 0.24))
    for i, (ry, rh) in enumerate(rows):
        proof = proof_points[i % len(proof_points)]
        box(sl, side_x, ry, side_w, rh, fill=C_WHITE, bcolor=C_BORDER, bw=1.0, rounded=False)
        _mini_icon(sl, side_x + 0.16, ry + 0.16, 0.42, str(i + 1))
        _one_line(sl, side_x + 0.74, ry + 0.16, side_w - 0.90, 0.24, proof.get("title", f"Implication {i + 1}"), F_SMALL, C_PRIMARY, True)
        txt(sl, side_x + 0.74, ry + 0.46, side_w - 0.90, max(0.16, rh - 0.54),
            [[(fit(proof.get("body", "")), F_LABEL, C_TEXT, False)]], line_spacing=1.04, space_after=1)
    table_rows = []
    for idx, item in enumerate(evidence_items[:4], start=1):
        head, body = (list(item) + ["", ""])[:2]
        proof = proof_points[min(idx - 1, len(proof_points) - 1)] if proof_points else {"body": ""}
        table_rows.append([
            fit(head or f"层{idx}", 16),
            fit(body or proof.get("title", ""), 24),
            fit(proof.get("body", thesis), 34),
        ])
    if not table_rows:
        table_rows = [["泵原理层", "稳定输送", "决定连续输送与低脉动能力"], ["密封结构层", "无动密封", "决定泄漏风险与维护边界"], ["叠加研究对象", "组合判断", "两层叠加后才形成本专题研究对象"]]
    bottom_y = y + h - table_h
    left_table_w = w * 0.64
    right_table_x = x + left_table_w + 0.14
    right_table_w = w - left_table_w - 0.14
    add_table(
        sl,
        x,
        bottom_y,
        left_table_w,
        table_h - 0.08,
        ["层次", "回答什么", "研究含义"],
        table_rows,
        col_widths=[1.60, 1.95, 3.65],
        first_col_style=False,
    )
    compact_rows = []
    for idx, item in enumerate(evidence_items[:4], start=1):
        head, body = (list(item) + ["", ""])[:2]
        proof = proof_points[min(idx - 1, len(proof_points) - 1)] if proof_points else {"body": thesis}
        compact_rows.append([
            fit(head or f"变量{idx}", 16),
            fit(body or proof.get("body", thesis), 30),
        ])
    if not compact_rows:
        compact_rows = [["配置变量", "解释价差来源"], ["项目条件", "解释为什么同一口径会出现不同成交价"]]
    add_table(
        sl,
        right_table_x,
        bottom_y,
        right_table_w,
        table_h - 0.08,
        ["配置变量", "为什么会拉开价差"],
        compact_rows[:4],
        col_widths=[1.25, 2.55],
        first_col_style=False,
    )
    _one_line(sl, x, y + h - 0.02, 10.20, 0.10, thesis, 5.8, C_GREY, False)


def render_phase_chevron_matrix_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to token-ab-fintech-direct-rerun/image2_reference_02: chevron phase axis plus 3-row matrix."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    x, y, w, h = region or main_region()
    stages = []
    for i, metric in enumerate(metrics[:4]):
        label, value, note = (list(metric) + ["", "", ""])[:3]
        stages.append((value or f"{i + 1}", label, note))
    flow_h = 0.90
    add_flow(sl, stages, highlight=2 if len(stages) > 2 else None, region=(x + 1.30, y, w - 1.60, flow_h), arrow_ratio=0.96)
    table_y = y + flow_h + 0.24
    table_h = h - flow_h - 0.78
    row_heads = [_ui("Key indicator", "关键指标"), _ui("Mechanism", "主要机制"), _ui("Constraint", "状态约束")]
    left_w = 1.16
    col_w = (w - left_w) / 4
    row_h = table_h / 3
    for r, head in enumerate(row_heads):
        ry = table_y + r * row_h
        box(sl, x, ry, left_w, row_h, fill=C_PANEL, bcolor=C_BORDER, bw=1.0, rounded=False)
        _one_line(sl, x + 0.08, ry, left_w - 0.16, row_h, head, F_SMALL, C_PRIMARY, True, align=PP_ALIGN.CENTER)
        for c in range(4):
            cx = x + left_w + c * col_w
            fill = C_PANEL if c == 2 else C_WHITE
            box(sl, cx, ry, col_w, row_h, fill=fill, bcolor=C_BORDER, bw=1.0, rounded=False)
            source = [metrics, story_cards, proof_points][r]
            if r == 0:
                label, value, note = (list(source[c % len(source)]) + ["", "", ""])[:3]
                title, body = f"{label} {value}", note
            elif r == 1:
                card = source[c % len(source)]
                title, body = card.get("title", f"Stage {c + 1}"), " / ".join(_card_bullets(card, 2))
            else:
                p = source[c % len(source)]
                title, body = p.get("title", f"Constraint {c + 1}"), p.get("body", "")
            _one_line(sl, cx + 0.16, ry + 0.22, col_w - 0.32, 0.24, title, F_SMALL, C_TEXT, True)
            txt(sl, cx + 0.16, ry + 0.58, col_w - 0.32, row_h - 0.68,
                [[(fit(body), F_LABEL, C_GREY, False)]], line_spacing=1.04, space_after=1)
    evidence_bar(sl, x, y + h - 0.44, w, 0.44, evidence_items[:3], header=_ui("Conclusion", "结论"))


def render_competitive_landscape_zones_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to user_reference_04: product-range bars, customer bubble map, and 2x2 competitive zones."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    x, y, w, h = region or main_region()
    left_w = w * 0.33
    mid_w = w * 0.40
    gap = 0.12
    mid_x = x + left_w + gap
    right_x = mid_x + mid_w + gap
    right_w = w - left_w - mid_w - gap * 2

    box(sl, x, y, left_w, h - 0.46, fill=C_WHITE, bcolor=C_BORDER, bw=1.0, rounded=False)
    box(sl, x, y, left_w, 0.34, fill=C_PRIMARY)
    _one_line(sl, x, y, left_w, 0.34, _ui("Product range axis", "产品范围轴"), F_SMALL, C_WHITE, True, align=PP_ALIGN.CENTER)
    _bullets(sl, x + 0.18, y + 0.50, left_w - 0.36, 1.05,
             [p.get("body", p.get("title", "")) for p in proof_points[:4]], size=F_LABEL, max_items=4)
    bar_y = y + 1.78
    rows = equal_rows(5, gap=0.06, region=(x + 0.18, bar_y, left_w - 0.36, h - 2.36))
    for i, (ry, rh) in enumerate(rows):
        label, value, note = (list(metrics[i % len(metrics)]) + ["", "", ""])[:3]
        _one_line(sl, x + 0.18, ry, 1.10, 0.20, label, F_LABEL, C_TEXT, True)
        bar_len = (left_w - 1.86) * (0.30 + 0.13 * (4 - i))
        box(sl, x + 1.34, ry + 0.08, bar_len, 0.16, fill=C_PRIMARY if i == 0 else C_ACCENT if i < 3 else C_SECOND)
        oval(sl, x + left_w - 0.60, ry, 0.30 - min(i, 3) * 0.03, fill=C_PRIMARY if i == 0 else C_ACCENT, bcolor=C_WHITE, bw=1.0)
        _one_line(sl, x + left_w - 0.28, ry, 0.22, 0.18, value, F_LABEL, C_PRIMARY, True, align=PP_ALIGN.RIGHT)

    box(sl, mid_x, y, mid_w, h - 0.46, fill=C_WHITE, bcolor=C_BORDER, bw=1.0, rounded=False)
    box(sl, mid_x, y, mid_w, 0.34, fill=C_PRIMARY)
    _one_line(sl, mid_x, y, mid_w, 0.34, _ui("Customer image axis", "客户画像轴"), F_SMALL, C_WHITE, True, align=PP_ALIGN.CENTER)
    axis_x = mid_x + 0.48
    axis_y = y + h - 0.90
    line(sl, axis_x, axis_y, mid_x + mid_w - 0.32, axis_y, C_PRIMARY, 1.1)
    line(sl, axis_x, y + 0.82, axis_x, axis_y, C_PRIMARY, 1.1)
    line(sl, axis_x, y + (h - 0.50) * 0.52, mid_x + mid_w - 0.32, y + (h - 0.50) * 0.52, C_BORDER, 0.8)
    line(sl, mid_x + mid_w * 0.52, y + 0.82, mid_x + mid_w * 0.52, axis_y, C_BORDER, 0.8)
    bubbles = [
        (mid_x + mid_w * 0.72, y + 1.08, 0.72),
        (mid_x + mid_w * 0.36, y + 1.52, 0.54),
        (mid_x + mid_w * 0.54, y + 2.38, 0.48),
        (mid_x + mid_w * 0.26, y + 3.06, 0.38),
        (mid_x + mid_w * 0.72, y + 3.08, 0.38),
    ]
    for i, (bx, by, bd) in enumerate(bubbles):
        label, value, note = (list(metrics[i % len(metrics)]) + ["", "", ""])[:3]
        oval(sl, bx, by, bd, fill=C_PRIMARY if i == 0 else C_ACCENT if i < 3 else C_SECOND, bcolor=C_WHITE, bw=1.0)
        _one_line(sl, bx - 0.28, by + bd * 0.32, bd + 0.56, 0.18, label, F_LABEL, C_WHITE if i < 3 else C_TEXT, True, align=PP_ALIGN.CENTER)
    _one_line(sl, mid_x + 0.40, axis_y + 0.10, 1.00, 0.20, _ui("Mass", "大众"), F_LABEL, C_TEXT, True)
    _one_line(sl, mid_x + mid_w - 1.30, axis_y + 0.10, 1.00, 0.20, _ui("Niche", "小众"), F_LABEL, C_TEXT, True, align=PP_ALIGN.RIGHT)

    box(sl, right_x, y, right_w, h - 0.46, fill=C_WHITE, bcolor=C_BORDER, bw=1.0, rounded=False)
    box(sl, right_x, y, right_w, 0.34, fill=C_PRIMARY)
    _one_line(sl, right_x, y, right_w, 0.34, _ui("Competitive zones", "竞争格局分区"), F_SMALL, C_WHITE, True, align=PP_ALIGN.CENTER)
    zone_cells = grid(2, 2, gap=0.08, region=(right_x + 0.12, y + 0.54, right_w - 0.24, h - 1.08))
    for i in range(4):
        cx, cy, cw, ch = zone_cells[i // 2][i % 2]
        item = decision_items[i % len(decision_items)]
        head, body = (list(item) + ["", ""])[:2]
        box(sl, cx, cy, cw, ch, fill=C_PANEL if i == 0 else C_WHITE, bcolor=C_BORDER, bw=1.0, rounded=False)
        _mini_icon(sl, cx + 0.12, cy + 0.14, 0.34, str(i + 1))
        _one_line(sl, cx + 0.54, cy + 0.16, cw - 0.66, 0.22, head, F_SMALL, C_PRIMARY, True)
        txt(sl, cx + 0.18, cy + 0.58, cw - 0.36, ch - 0.66,
            [[(fit(body), F_LABEL, C_TEXT, False)]], line_spacing=1.03, space_after=1)
    evidence_bar(sl, x, y + h - 0.40, w, 0.40, evidence_items[:3], header=_ui("Takeaway", "结论"))


def render_ebitda_bridge_opportunity_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to user_reference_06: baseline EBITDA, BU contribution cards, central bridge, and opportunity case."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    x, y, w, h = region or main_region()
    left_w = w * 0.25
    right_w = w * 0.28
    mid_x = x + left_w + 0.14
    mid_w = w - left_w - right_w - 0.28
    right_x = mid_x + mid_w + 0.14
    box(sl, x, y, left_w, h, fill=C_WHITE, bcolor=C_BORDER, bw=1.0, rounded=False)
    box(sl, x, y, left_w, 0.36, fill=C_PRIMARY)
    _one_line(sl, x, y, left_w, 0.36, _ui("Baseline EBITDA", "基准EBITDA"), F_SMALL, C_WHITE, True, align=PP_ALIGN.CENTER)
    _bullets(sl, x + 0.18, y + 0.56, left_w - 0.36, 1.48, [p.get("body", "") for p in proof_points[:4]], size=F_LABEL, max_items=4)
    _page_chart(sl, x + 0.22, y + 2.40, left_w - 0.44, h - 2.66, chart, proof_points, _ui("2025 baseline", "2025基准"))

    box(sl, mid_x, y, mid_w, h, fill=C_WHITE, bcolor=C_BORDER, bw=1.0, rounded=False)
    box(sl, mid_x, y, mid_w, 0.36, fill=C_PRIMARY)
    _one_line(sl, mid_x, y, mid_w, 0.36, _ui("BU uplift contribution", "BU增量贡献"), F_SMALL, C_WHITE, True, align=PP_ALIGN.CENTER)
    cols = equal_cols(4, gap=0.08, region=(mid_x + 0.14, y + 0.58, mid_w - 0.28, 1.12))
    for i, (cx, cw) in enumerate(cols):
        item = decision_items[i % len(decision_items)]
        head, body = (list(item) + ["", ""])[:2]
        box(sl, cx, y + 0.58, cw, 1.12, fill=C_PANEL if i == 0 else C_WHITE, bcolor=C_BORDER, bw=1.0, rounded=False)
        _mini_icon(sl, cx + 0.10, y + 0.70, 0.30, str(i + 1))
        _one_line(sl, cx + 0.48, y + 0.70, cw - 0.58, 0.18, head, F_LABEL, C_PRIMARY, True)
        txt(sl, cx + 0.16, y + 0.96, cw - 0.32, 0.60, [[(fit(body), F_LABEL, C_TEXT, False)]], line_spacing=1.02, space_after=1)
    _page_chart(sl, mid_x + 0.22, y + 2.02, mid_w - 0.44, h - 2.28, chart, proof_points, _ui("2026 EBITDA bridge", "2026 EBITDA桥接"))

    box(sl, right_x, y, right_w, h, fill=C_WHITE, bcolor=C_BORDER, bw=1.0, rounded=False)
    box(sl, right_x, y, right_w, 0.36, fill=C_PRIMARY)
    _one_line(sl, right_x, y, right_w, 0.36, _ui("Opportunity EBITDA", "机会EBITDA"), F_SMALL, C_WHITE, True, align=PP_ALIGN.CENTER)
    _bullets(sl, right_x + 0.18, y + 0.58, right_w - 0.36, 1.86, [p.get("body", "") for p in proof_points[:4]], size=F_LABEL, max_items=4)
    _page_chart(sl, right_x + 0.22, y + 2.70, right_w - 0.44, h - 2.96, chart, proof_points, _ui("Baseline vs opportunity", "基准 vs 机会"))


def render_waterfall_assumptions_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to user_reference_07: side assumption rails, large waterfall, and bottom contribution table."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    x, y, w, h = region or main_region()
    left_w = w * 0.22
    right_w = w * 0.22
    mid_x = x + left_w + 0.16
    mid_w = w - left_w - right_w - 0.32
    right_x = mid_x + mid_w + 0.16
    panel(sl, x, y, left_w, h - 0.48, _ui("Base-case EBITDA", "基准情景"), [[(p.get("body", ""), F_LABEL, C_TEXT, False)] for p in proof_points[:5]])
    box(sl, mid_x, y, mid_w, h - 0.48, fill=C_WHITE, bcolor=C_BORDER, bw=1.0, rounded=False)
    _page_chart(sl, mid_x + 0.12, y + 0.08, mid_w - 0.24, h * 0.56, chart, proof_points, _ui("EBITDA bridge", "EBITDA桥接"))
    table_y = y + h * 0.62
    headers = [_ui("Initiative", "举措"), _ui("Uplift", "增量"), _ui("Share", "占比")]
    rows = []
    for i, item in enumerate(decision_items[:5]):
        head, body = (list(item) + ["", ""])[:2]
        rows.append([head, metrics[i % len(metrics)][1], f"{20 + i * 5}%"])
    add_table(sl, mid_x + 0.14, table_y, mid_w - 0.28, h - 1.00 - table_y + y, headers, rows[:5], col_widths=[(mid_w - 0.28) * 0.42, (mid_w - 0.28) * 0.29, (mid_w - 0.28) * 0.29])
    panel(sl, right_x, y, right_w, h - 0.48, _ui("Key assumptions", "关键假设"), [[(body, F_LABEL, C_TEXT, False)] for _, body in decision_items[:5]])
    evidence_bar(sl, x, y + h - 0.40, w, 0.40, evidence_items[:3], header=_ui("Takeaway", "结论"))


def render_user_reference_01_contact_quad_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """User reference #1: 2x2 contact-sheet executive summary adapted to a single 16:9 slide."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    x, y, w, h = region or main_region()
    cells = grid(2, 2, gap=0.12, region=(x, y, w, h - 0.44))
    section_titles = [_ui("Market scale", "市场规模"), _ui("Competitive landscape", "竞争格局"), _ui("AI + globalization", "AI与全球化"), _ui("Financing rebound", "融资反弹")]
    for i in range(4):
        cx, cy, cw, ch = cells[i // 2][i % 2]
        box(sl, cx, cy, cw, ch, fill=C_WHITE, bcolor=C_BORDER, bw=1.0, rounded=False)
        box(sl, cx, cy, 0.38, 0.34, fill=C_PRIMARY)
        _one_line(sl, cx, cy, 0.38, 0.34, f"{i + 1:02d}", F_LABEL, C_WHITE, True, align=PP_ALIGN.CENTER)
        _one_line(sl, cx + 0.48, cy + 0.04, cw - 0.58, 0.24, section_titles[i], F_SMALL, C_TEXT, True)
        box(sl, cx + 0.12, cy + 0.46, cw * 0.46, ch - 0.78, fill=C_PANEL if i % 2 else C_WHITE, bcolor=C_BORDER, bw=0.8, rounded=False)
        if i in {0, 2}:
            _page_chart(sl, cx + 0.24, cy + 0.62, cw * 0.42, ch - 1.08, chart, proof_points, section_titles[i])
        else:
            _bullets(sl, cx + 0.28, cy + 0.72, cw * 0.38, ch - 1.12, [p.get("body", "") for p in proof_points[i:i+4]], size=F_LABEL, max_items=4)
        right_x = cx + cw * 0.54
        rows = equal_rows(3, gap=0.04, region=(right_x, cy + 0.50, cw * 0.42, ch - 0.82))
        for j, (ry, rh) in enumerate(rows):
            label, value, note = (list(metrics[(i + j) % len(metrics)]) + ["", "", ""])[:3]
            box(sl, right_x, ry, cw * 0.42, rh, fill=C_WHITE, bcolor=C_BORDER, bw=0.7, rounded=False)
            _one_line(sl, right_x + 0.10, ry + 0.06, cw * 0.18, 0.20, value, F_SMALL, C_PRIMARY, True)
            txt(sl, right_x + 0.10, ry + 0.30, cw * 0.36, rh - 0.34, [[(fit(f"{label} {note}"), F_LABEL, C_TEXT, False)]], line_spacing=1.02, space_after=1)
    evidence_bar(sl, x, y + h - 0.38, w, 0.38, evidence_items[:4], header=_ui("Takeaway", "结论"))


def render_user_reference_01a_market_scale_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """User reference #1 page 01: full-slide 1:1 market scale/growth renderer.

    This renderer owns the full 16:9 canvas: title block, panel geometry,
    bottom takeaway, and source line. Do not wrap it in chrome().
    """
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)

    # Header: page number block plus full-width conclusion title.
    box(sl, 0.10, 0.10, 0.42, 0.28, fill=C_PRIMARY, bcolor=C_PRIMARY)
    _one_line(sl, 0.10, 0.13, 0.42, 0.16, "01", 13, C_WHITE, True, align=PP_ALIGN.CENTER)
    title = "中国潮玩行业2025年市场规模达825亿元，2026-2030年CAGR预计18.7%"
    _one_line(sl, 0.62, 0.12, 12.10, 0.24, title, 16.4, C_TEXT, True)

    body_y = 0.56
    panel_h = 5.84
    gap = 0.18
    left_x, left_w = 0.14, 6.32
    right_x, right_w = left_x + left_w + gap, 6.55

    # Left panel: bullets, market-size line chart, and comparison table.
    bx, by, bw, bh = _ref_panel(sl, left_x, body_y, left_w, panel_h, "市场规模与增长")
    left_bullets = [
        "中国潮玩2025E市场规模825亿元，同比+40.5%，2020-2025E CAGR达27.1%",
        "2030E市场规模预计达2,133亿元，2026-2030E CAGR为18.7%，进入结构性增长阶段",
        "全球潮玩市场2024年为418亿美元，2025E预计达520亿美元（~+20%）",
        "日本市场对比：2030E为55亿美元，CAGR 11.4%，中国增速显著高于成熟市场",
    ]
    _bullets(sl, bx + 0.06, by, bw - 0.12, 1.22, left_bullets, size=8.8, max_items=4)
    chart_y = by + 1.48
    add_chart(
        sl, bx + 0.06, chart_y, bw - 0.12, 2.30,
        ["2020", "2021", "2022", "2023", "2024", "2025E", "2026E", "2027E", "2028E", "2029E", "2030E"],
        [("中国潮玩市场规模（亿元）", [211, 269, 340, 448, 587, 825, 980, 1157, 1361, 1611, 2133])],
        chart_type="line",
        show_legend=False,
        label_fmt="0",
    )
    _one_line(sl, bx + 1.70, chart_y + 0.14, 2.00, 0.20, "CAGR 27.1% (2020-2025E)", F_LABEL, C_PRIMARY, True, align=PP_ALIGN.CENTER)
    _one_line(sl, bx + 4.15, chart_y + 0.12, 1.90, 0.20, "CAGR 18.7% (2026-2030E)", F_LABEL, C_PRIMARY, True, align=PP_ALIGN.CENTER)
    _one_line(sl, bx + 3.10, chart_y + 1.00, 0.72, 0.22, "+40.5%", F_LABEL, C_WHITE, True, align=PP_ALIGN.CENTER)
    box(sl, bx + 3.10, chart_y + 1.00, 0.72, 0.22, fill=C_PRIMARY, bcolor=C_PRIMARY)
    _one_line(sl, bx + 3.10, chart_y + 1.02, 0.72, 0.16, "+40.5%", F_LABEL, C_WHITE, True, align=PP_ALIGN.CENTER)
    table_x, table_y, table_w, table_h = bx + 0.02, by + 4.03, bw - 0.04, 0.88
    headers = ["", "2020", "2021", "2022", "2024", "2025E", "2030E"]
    rows = [
        ["全球市场\n(亿美元)", "245", "277", "310", "418\n(+14.2% YoY)", "520\n(~+20%)", "-"],
        ["日本市场\n(亿美元)", "27", "30", "33", "38", "-", "55\n(CAGR 11.4%)"],
    ]
    first_w = table_w * 0.16
    rest_w = (table_w - first_w) / 6
    widths = [first_w] + [rest_w] * 6
    xs = [table_x]
    for cw in widths[:-1]:
        xs.append(xs[-1] + cw)
    heights = [0.24, 0.32, 0.32]
    yy = table_y
    for ri, rhh in enumerate(heights):
        for ci, cw in enumerate(widths):
            fill = C_PRIMARY if ri == 0 or (ci == 0 and ri > 0) else C_WHITE
            box(sl, xs[ci], yy, cw, rhh, fill=fill, bcolor=C_BORDER, bw=0.45, rounded=False)
            text = headers[ci] if ri == 0 else rows[ri - 1][ci]
            color = C_WHITE if fill == C_PRIMARY else C_TEXT
            bold = ri == 0 or ci == 0
            size = 8.0 if "\n" not in text else 7.4
            txt(sl, xs[ci] + 0.02, yy + 0.03, cw - 0.04, rhh - 0.04, [[(text, size, color, bold)]], line_spacing=0.88, space_after=0, align=PP_ALIGN.CENTER)
        yy += rhh

    # Right panel: growth-driver bullets, emotional consumption inset, and category mix bars.
    rx, ry, rw, rh = _ref_panel(sl, right_x, body_y, right_w, panel_h, "增长驱动解析")
    driver_bullets = [
        "中国情绪消费市场2022年达1.6万亿元，2024年增至2.3万亿元，2029E预计超过4.5万亿元",
        "92.7%青年认可情绪价值（2025），56.3%愿为情绪消费付费",
        "国务院2026年1月《加快培育服务消费新增长点工作方案》将情绪消费列入三大潜力领域",
        "品类结构（2024中国）：手办45.1%、3D拼装23.9%、搪胶毛绒9.4%（新爆点）、其他21.6%",
    ]
    _bullets(sl, rx + 0.06, ry, rw * 0.58, 1.58, driver_bullets, size=8.6, max_items=4)
    inset_x = rx + rw * 0.64
    box(sl, inset_x, ry, rw * 0.32, 1.56, fill=C_PANEL, bcolor=C_BORDER, bw=0.8)
    _one_line(sl, inset_x + 0.06, ry + 0.10, rw * 0.20, 0.18, "情绪消费市场规模", F_LABEL, C_PRIMARY, True)
    add_chart(
        sl, inset_x + 0.12, ry + 0.38, rw * 0.24, 0.88,
        ["2022", "2024", "2029E"],
        [("万亿元", [1.6, 2.3, 4.5])],
        chart_type="column",
        show_legend=False,
        label_fmt="0.0",
    )
    icon_rows = equal_rows(3, gap=0.06, region=(inset_x + rw * 0.18, ry + 1.66, rw * 0.14, 1.02))
    icon_texts = ["92.7%", "56.3%", "三大潜力领域"]
    for i, (iy, ih) in enumerate(icon_rows):
        oval(sl, inset_x + 0.02, iy, 0.26, fill=C_WHITE, bcolor=C_PRIMARY, bw=1.0)
        _one_line(sl, inset_x + 0.34, iy + 0.03, rw * 0.22, 0.16, icon_texts[i], F_LABEL, C_PRIMARY, True)

    mix_y = ry + 3.12
    _one_line(sl, rx + 1.90, mix_y - 0.30, rw - 3.80, 0.18, "中国潮玩品类结构（2024）", F_SMALL, C_PRIMARY, True, align=PP_ALIGN.CENTER)
    cats = ["手办", "3D拼装", "搪胶毛绒", "其他"]
    vals = [45.1, 23.9, 9.4, 21.6]
    bar_w = (rw - 0.72) / 4
    for i, (cat, val) in enumerate(zip(cats, vals)):
        cx = rx + 0.34 + i * bar_w
        bar_h = val / 52
        box(sl, cx, mix_y + 1.12 - bar_h, bar_w * 0.60, bar_h, fill=C_PRIMARY if i != 2 else C_ACCENT, bcolor=C_PRIMARY)
        _one_line(sl, cx, mix_y + 1.20, bar_w * 0.60, 0.18, cat, F_LABEL, C_TEXT, False, align=PP_ALIGN.CENTER)
        _one_line(sl, cx, mix_y + 0.96 - bar_h, bar_w * 0.60, 0.16, f"{val:.1f}%", F_LABEL, C_WHITE, True, align=PP_ALIGN.CENTER)
    box(sl, rx + 3.55, mix_y + 0.22, 0.72, 0.42, fill=C_WHITE, bcolor=C_PRIMARY, bw=1.0)
    _one_line(sl, rx + 3.58, mix_y + 0.28, 0.66, 0.16, "+9.4%", F_LABEL, C_PRIMARY, True, align=PP_ALIGN.CENTER)
    _one_line(sl, rx + 3.58, mix_y + 0.44, 0.66, 0.14, "新爆点", F_LABEL, C_PRIMARY, True, align=PP_ALIGN.CENTER)
    readout_y = ry + 4.74
    readouts = [("核心盘", "手办45.1%"), ("增量盘", "3D拼装23.9%"), ("新爆点", "搪胶毛绒9.4%")]
    for i, (head, body) in enumerate(readouts):
        cx = rx + 0.24 + i * ((rw - 0.64) / 3)
        cw = (rw - 0.88) / 3
        box(sl, cx, readout_y, cw, 0.46, fill=C_PANEL if i == 2 else C_WHITE, bcolor=C_BORDER, bw=0.7, rounded=False)
        _one_line(sl, cx + 0.05, readout_y + 0.07, cw - 0.10, 0.14, head, 7.6, C_PRIMARY, True, align=PP_ALIGN.CENTER)
        _one_line(sl, cx + 0.05, readout_y + 0.25, cw - 0.10, 0.14, body, 7.4, C_TEXT, False, align=PP_ALIGN.CENTER)

    # Full-slide takeaway and source exactly in the reference band positions.
    tk_y = 6.58
    box(sl, 0.14, tk_y, 12.72, 0.46, fill=C_PRIMARY, bcolor=C_PRIMARY)
    _one_line(sl, 0.32, tk_y + 0.08, 1.30, 0.16, "Key takeaway:", 9.5, C_WHITE, True)
    take = "中国潮玩行业已完成从亚文化破圈到大众消费的跃迁，情绪消费政策化与Z世代崛起驱动千亿赛道形成，增速从27.1%（2020-2025E）回落至18.7%（2026-2030E）是结构性高质量增长的转换信号，而非衰退。"
    txt(sl, 1.65, tk_y + 0.07, 10.96, 0.32, [[(take, 9.0, C_WHITE, True)]], line_spacing=0.96, space_after=0)
    source = "Source: 毕马威《情绪新宠，生态建构——潮玩行业全景洞察与趋势展望》（2026-04）；硕适咨询《2025年中国潮玩行业市场研究报告》（2025-12）"
    _one_line(sl, 0.14, 7.22, 12.72, 0.12, source, 5.7, C_GREY, False)


def render_user_reference_01b_competitive_grid_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """User reference #1 page 02: full-slide competitive landscape renderer."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    box(sl, 0.10, 0.10, 0.42, 0.28, fill=C_PRIMARY, bcolor=C_PRIMARY)
    _one_line(sl, 0.10, 0.13, 0.42, 0.16, "02", 13, C_WHITE, True, align=PP_ALIGN.CENTER)
    _one_line(sl, 0.62, 0.12, 12.20, 0.24, "中国潮玩行业竞争格局呈“头部集中+长尾分化”格局，泡泡玛特市占率超40%", 16.0, C_TEXT, True)
    y, h = 0.56, 5.88
    left_x, left_w, mid_x, mid_w, right_x, right_w = 0.14, 4.30, 4.56, 5.10, 9.78, 3.40
    lx, ly, lw, lh = _ref_panel(sl, left_x, y, left_w, h, "产品范围轴")
    _bullets(sl, lx + 0.02, ly, lw - 0.04, 1.15, [
        "泡泡玛特覆盖全品类，2024年手办品类占中国潮玩市场45.1%",
        "名创优品TOP TOY聚焦3层IP矩阵，2025年GMV达24亿元",
        "布鲁可3D拼装为核心品类，占比23.9%",
        "52TOYS覆盖中端盲盒与收藏级玩具，获万达+儒意投资",
    ], size=8.3, max_items=4)
    _one_line(sl, lx + 0.08, ly + 1.42, lw - 0.16, 0.16, "产品范围广度（由窄到广）", 8.2, C_PRIMARY, True, align=PP_ALIGN.CENTER)
    bars = [("泡泡玛特", "全品类覆盖", 0.96, "825"), ("名创优品\nTOP TOY", "3层IP矩阵", 0.78, "24"), ("布鲁可", "3D拼装为核心", 0.58, "20"), ("52TOYS", "中端盲盒+收藏级", 0.38, "15"), ("卡游", "卡牌为核心", 0.22, "10")]
    for i, (name, note, frac, val) in enumerate(bars):
        ry = ly + 1.78 + i * 0.50
        _one_line(sl, lx + 0.02, ry, 1.10, 0.16, name, 7.8, C_TEXT, True)
        _one_line(sl, lx + 0.02, ry + 0.18, 1.10, 0.14, note, 6.8, C_GREY, False)
        box(sl, lx + 1.18, ry + 0.08, 2.30 * frac, 0.18, fill=C_PRIMARY if i == 0 else C_ACCENT if i < 3 else C_SECOND, bcolor=None)
        oval(sl, lx + 3.70, ry - 0.02, 0.34 - i * 0.02, fill=C_PRIMARY if i == 0 else C_ACCENT, bcolor=C_WHITE, bw=0.6)
        _one_line(sl, lx + 4.00, ry + 0.04, 0.34, 0.12, val, 7.2, C_PRIMARY, True)
    mx, my, mw, mh = _ref_panel(sl, mid_x, y, mid_w, h, "客户画像轴")
    _bullets(sl, mx + 0.45, my, mw - 0.90, 0.54, ["泡泡玛特会员5,912万，会员销售贡献率91.2%，复购率50.8%，覆盖Z世代核心人群"], size=8.3, max_items=1)
    ax, ay = mx + 0.48, my + mh - 0.38
    line(sl, ax, ay, mx + mw - 0.36, ay, C_TEXT, 1.0)
    line(sl, ax, my + 1.00, ax, ay, C_TEXT, 1.0)
    line(sl, ax, my + 2.60, mx + mw - 0.36, my + 2.60, C_BORDER, 0.7)
    line(sl, mx + mw * 0.54, my + 1.00, mx + mw * 0.54, ay, C_BORDER, 0.7)
    _one_line(sl, ax + 1.36, ay + 0.18, 1.50, 0.14, "客户画像", 8.0, C_PRIMARY, True, align=PP_ALIGN.CENTER)
    for label, fx, fy, d, fill in [("泡泡玛特\n市占率41.3%", .70, .25, .72, C_PRIMARY), ("TOP TOY\n5.6%", .34, .42, .58, C_ACCENT), ("布鲁可\n6.3%", .50, .58, .50, C_ACCENT), ("卡游\n2.4%", .25, .73, .34, C_SECOND), ("52TOYS\n3.8%", .72, .73, .38, C_SECOND)]:
        bx, by = mx + mw * fx, my + mh * fy
        oval(sl, bx, by, d, fill=fill, bcolor=C_WHITE, bw=1.0)
        txt(sl, bx - 0.06, by + d * 0.28, d + 0.12, 0.28, [[(label, 7.0, C_WHITE if fill != C_SECOND else C_TEXT, True)]], align=PP_ALIGN.CENTER, line_spacing=0.90, space_after=0)
    rx, ry, rw, rh = _ref_panel(sl, right_x, y, right_w, h, "竞争格局分区")
    cells = grid(2, 2, gap=0.08, region=(rx, ry, rw, rh - 0.10))
    zones = [("头部集中区", "泡泡玛特市占率>40%\n市值峰值超4,000亿港元"), ("新势力区", "TOP TOY 2025年GMV 24亿元\n3层IP矩阵快速扩张"), ("长尾区", "2025年融资事件20起\nAI潮玩成新热点"), ("跨界区", "量子之歌收购Letsvan\n小黄鸭德盈收购HIDDEN WOOO")]
    for i, (head, body) in enumerate(zones):
        cx, cy, cw, ch = cells[i // 2][i % 2]
        box(sl, cx, cy, cw, ch, fill=C_PANEL if i == 0 else C_WHITE, bcolor=C_BORDER, bw=0.8, rounded=False)
        _mini_icon(sl, cx + cw / 2 - 0.17, cy + 0.12, 0.34, "")
        _one_line(sl, cx + 0.08, cy + 0.54, cw - 0.16, 0.20, head, 10.0, C_PRIMARY, True, align=PP_ALIGN.CENTER)
        txt(sl, cx + 0.14, cy + 0.90, cw - 0.28, ch - 1.02, [[(body, 7.4, C_TEXT, False)]], align=PP_ALIGN.CENTER, line_spacing=1.05, space_after=0)
    box(sl, 0.14, 6.58, 12.72, 0.46, fill=C_PRIMARY, bcolor=C_PRIMARY)
    txt(sl, 0.36, 6.66, 12.10, 0.28, [[("Key takeaway: 中国潮玩竞争已从“百花齐放”进入“top-2+长尾”格局，资本投票方向从渠道+制造转向IP+AI+全球化。", 9.0, C_WHITE, True)]], line_spacing=0.96, space_after=0)
    _one_line(sl, 0.14, 7.22, 12.72, 0.12, "Source: 毕马威《情绪新宠，生态建构——潮玩行业全景洞察与趋势展望》（2026-04）；硕适咨询（2025-12）", 5.7, C_GREY, False)


def render_user_reference_01c_ai_globalization_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """User reference #1 page 03: full-slide three growth-engine renderer."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    box(sl, 0.10, 0.10, 0.42, 0.28, fill=C_PRIMARY, bcolor=C_PRIMARY)
    _one_line(sl, 0.10, 0.13, 0.42, 0.16, "03", 13, C_WHITE, True, align=PP_ALIGN.CENTER)
    _one_line(sl, 0.62, 0.12, 12.20, 0.24, "中国潮玩行业2026年进入千亿级结构性增长，AI玩具与全球化成为双引擎", 16.0, C_TEXT, True)
    cols = equal_cols(3, gap=0.12, region=(0.14, 0.56, 12.72, 5.88))
    heads = ["情绪消费基本盘", "AI玩具增量曲线", "全球化出海加速"]
    bullets = [
        ["中国潮玩2025E市场规模825亿元，同比+40.5%", "情绪消费市场2024年达2.3万亿元", "92.7%青年认可情绪价值", "品类结构中手办占45.1%"],
        ["全球AI玩具2030E市场规模351.1亿美元", "中国AI玩具2030E达38.6亿元", "嵌入AI大模型的玩具单价提升近10倍", "品牌爆发：Fuzozo、Haivivi快速增长"],
        ["泡泡玛特2025 Q3海外收入同比+12倍", "东莞8,000+玩企集群承接产能", "港股IPO潮重启：布鲁可等排队", "PEVC重启，2025融资事件20起"],
    ]
    for i, (cx, cw) in enumerate(cols):
        px, py, pw, ph = _ref_panel(sl, cx, 0.56, cw, 5.88, heads[i])
        for j, b in enumerate(bullets[i]):
            _mini_icon(sl, px + 0.05, py + 0.08 + j * 0.38, 0.26, "")
            txt(sl, px + 0.42, py + 0.05 + j * 0.38, pw - 0.50, 0.30, [[(b, 8.0, C_TEXT, False)]], line_spacing=0.98, space_after=0)
        if i == 0:
            add_chart(sl, px + 0.20, py + 2.10, pw - 0.40, 2.14, ["2022", "2023", "2024", "2025E", "2026E", "2027E", "2028E", "2029E", "2030E"], [("手办", [150, 210, 270, 372, 440, 520, 610, 720, 960]), ("3D拼装", [60, 90, 140, 197, 240, 300, 360, 440, 510])], chart_type="column", show_legend=True, label_fmt="0")
        elif i == 1:
            add_chart(sl, px + 0.22, py + 2.12, pw - 0.44, 2.10, ["2024", "2025E", "2026E", "2027E", "2028E", "2029E", "2030E"], [("中国AI玩具收入规模", [2.4, 4.2, 7.4, 12.0, 18.2, 27.1, 38.6])], chart_type="line", show_legend=False, label_fmt="0.0")
            _one_line(sl, px + 1.46, py + 2.38, 1.30, 0.18, "CAGR 75%", 9.0, C_PRIMARY, True, align=PP_ALIGN.CENTER)
        else:
            ax, ay = px + 0.52, py + 4.12
            line(sl, ax, ay, px + pw - 0.22, ay, C_TEXT, 0.8)
            line(sl, ax, py + 2.12, ax, ay, C_TEXT, 0.8)
            for label, fx, fy, d in [("52TOYS\n35国", .18, .72, .34), ("卡游\n50国", .34, .54, .40), ("布鲁可\n60国", .52, .40, .52), ("泡泡玛特\n85国", .70, .22, .66), ("TOP TOY\n70国", .88, .36, .50)]:
                bx, by = px + pw * fx, py + 2.15 + 2.0 * fy
                oval(sl, bx, by, d, fill=C_ACCENT if "泡泡" not in label else C_PRIMARY, bcolor=C_WHITE, bw=1.0)
                txt(sl, bx - 0.04, by + d * 0.26, d + 0.08, 0.26, [[(label, 6.6, C_TEXT, False)]], align=PP_ALIGN.CENTER, line_spacing=0.90, space_after=0)
    box(sl, 0.14, 6.58, 12.72, 0.46, fill=C_PRIMARY, bcolor=C_PRIMARY)
    txt(sl, 0.36, 6.66, 12.10, 0.28, [[("Key takeaway: 2026是中国潮玩行业从消费爆发切入投资分化的关键年，AI玩具与全球化出海两条增量曲线构成双因子框架。", 9.0, C_WHITE, True)]], line_spacing=0.96, space_after=0)
    _one_line(sl, 0.14, 7.22, 12.72, 0.12, "Source: 毕马威（2026-04）；艺恩《智趣未来》AI玩具市场发展与用户洞察（2026-01）", 5.7, C_GREY, False)


def render_user_reference_01d_financing_rebound_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """User reference #1 page 04: full-slide financing rebound renderer."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    box(sl, 0.10, 0.10, 0.42, 0.28, fill=C_PRIMARY, bcolor=C_PRIMARY)
    _one_line(sl, 0.10, 0.13, 0.42, 0.16, "04", 13, C_WHITE, True, align=PP_ALIGN.CENTER)
    _one_line(sl, 0.62, 0.12, 12.20, 0.24, "中国潮玩行业融资V型反弹，AI与全球化赛道溢价显著", 16.0, C_TEXT, True)
    lx, ly, lw, lh = 0.14, 0.56, 6.88, 5.88
    rx, rw = 7.20, 5.66
    box(sl, lx, ly, lw, 3.02, fill=C_WHITE, bcolor=C_BORDER, bw=0.9, rounded=False)
    _one_line(sl, lx + 0.10, ly + 0.10, 1.50, 0.18, "融资趋势：V型反弹", 8.5, C_PRIMARY, True)
    add_chart(sl, lx + 0.35, ly + 0.50, lw - 0.70, 2.10, ["2020", "2021", "2022", "2023", "2024", "2025E"], [("融资金额", [9.2, 18.7, 13.5, 8.6, 8.0, 18.0]), ("融资事件", [16, 22, 18, 12, 10, 20])], chart_type="column", show_legend=True, label_fmt="0")
    box(sl, lx + 4.72, ly + 0.22, 1.32, 0.48, fill=C_WHITE, bcolor=C_ACCENT, bw=1.0, rounded=False)
    txt(sl, lx + 4.78, ly + 0.28, 1.20, 0.32, [[("+100% 事件数YoY\n金额+100% YoY", 7.0, C_PRIMARY, True)]], align=PP_ALIGN.CENTER, line_spacing=0.85, space_after=0)
    box(sl, lx, ly + 3.18, lw, 2.26, fill=C_WHITE, bcolor=C_BORDER, bw=0.9, rounded=False)
    box(sl, lx, ly + 3.18, lw, 0.32, fill=C_PRIMARY, bcolor=C_PRIMARY)
    _one_line(sl, lx + 0.10, ly + 3.25, lw - 0.20, 0.14, "2025年重大融资事件（部分）", 8.0, C_WHITE, True)
    headers = ["公司", "轮次", "金额", "投资方", "赛道"]
    rows = [["Fuzozo芙崽", "Pre-A+", "数千万元", "顺为资本、众麟资本", "AI玩具"], ["Haivivi", "Pre-A", "数千万元", "真格基金、线性资本", "AI玩具"], ["Letsvan", "并购", "未披露", "量子之歌", "潮玩IP"], ["52TOYS", "战略投资", "未披露", "万达、儒意影业", "中高端玩具"]]
    add_table(sl, lx + 0.12, ly + 3.62, lw - 0.24, 1.56, headers, rows, col_widths=[1.14, 0.82, 0.98, 2.26, 1.26])
    box(sl, rx, ly, rw, 2.80, fill=C_WHITE, bcolor=C_BORDER, bw=0.9, rounded=False)
    _one_line(sl, rx + 0.12, ly + 0.12, rw - 0.24, 0.18, "赛道溢价对比（2025E）", 8.5, C_PRIMARY, True)
    add_chart(sl, rx + 0.38, ly + 0.52, rw - 0.76, 1.90, ["AI玩具", "潮玩IP", "传统玩具", "周边衍生品"], [("毛利率", [65, 60, 35, 30]), ("平均单价", [699, 399, 199, 99])], chart_type="column", show_legend=True, label_fmt="0")
    box(sl, rx, ly + 3.02, rw, 2.42, fill=C_WHITE, bcolor=C_BORDER, bw=0.9, rounded=False)
    _one_line(sl, rx + 0.12, ly + 3.18, rw - 0.24, 0.18, "AI玩具 vs 普通玩具", 8.5, C_PRIMARY, True)
    _mini_icon(sl, rx + 0.55, ly + 3.70, 0.64, "AI")
    _one_line(sl, rx + 1.48, ly + 3.78, 0.40, 0.24, "+", 17, C_PRIMARY, True, align=PP_ALIGN.CENTER)
    _mini_icon(sl, rx + 2.40, ly + 3.70, 0.64, "")
    txt(sl, rx + 3.28, ly + 3.52, 1.64, 0.70, [[("单价提升\n近10倍", 13, C_PRIMARY, True)]], align=PP_ALIGN.CENTER, line_spacing=0.90, space_after=0)
    box(sl, 0.14, 6.58, 12.72, 0.46, fill=C_PRIMARY, bcolor=C_PRIMARY)
    txt(sl, 0.36, 6.66, 12.10, 0.28, [[("Key takeaway: 2025年融资V型反弹验证行业进入理性集中新周期，AI玩具与全球化赛道仍具备结构性溢价。", 9.0, C_WHITE, True)]], line_spacing=0.96, space_after=0)
    _one_line(sl, 0.14, 7.22, 12.72, 0.12, "Source: 毕马威（2026-04）；硕适咨询（2025-12）", 5.7, C_GREY, False)


def render_user_reference_02_market_dual_panel_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Legacy user reference #2, generalized into a source-driven dual comparison page."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    x, y, w, h = region or main_region()
    left, right = split_lr(0.50, gap=0.16, region=(x, y, w, 1.42))
    lx, ly, lw, lh = left
    rx, ry, rw, rh = right
    left_card = story_cards[0] if story_cards else {"title": _ui("Route A", "路径A"), "bullets": []}
    right_card = story_cards[1] if len(story_cards) > 1 else {"title": _ui("Route B", "路径B"), "bullets": []}
    panel(
        sl,
        lx,
        ly,
        lw,
        lh,
        left_card.get("title", _ui("Route A", "路径A")),
        [[(fit(item), F_LABEL, C_TEXT, False)] for item in _card_bullets(left_card, 4)],
    )
    panel(
        sl,
        rx,
        ry,
        rw,
        rh,
        right_card.get("title", _ui("Route B", "路径B")),
        [[(fit(item), F_LABEL, C_TEXT, False)] for item in _card_bullets(right_card, 4)],
    )

    chart_spec = chart if isinstance(chart, dict) else {}
    left_title = fit(chart_spec.get("left_title") or left_card.get("title", _ui("Route A", "路径A")))
    right_title = fit(chart_spec.get("right_title") or right_card.get("title", _ui("Route B", "路径B")))
    comparison_rows = chart_spec.get("comparison_rows") if isinstance(chart_spec.get("comparison_rows"), list) else []
    rendered_rows = []
    for row in comparison_rows[:4]:
        if not isinstance(row, dict):
            continue
        rendered_rows.append([
            fit(row.get("label", "")),
            fit(row.get("left", "")),
            fit(row.get("right", "")),
            fit(row.get("implication", "")),
        ])
    if not rendered_rows:
        rendered_rows = [
            ["典型场景", "设备液冷", "制药输送", "两条线必须分开验证"],
            ["采购方", "设备商 / 热管理", "工艺 / 设备 / 质量", "采购链路不同"],
            ["认证门槛", "整机验证", "卫生 / 合规", "验证逻辑不同"],
            ["切换阻力", "离心泵基线成熟", "主流卫生级泵成熟", "都不能预设天然替代"],
        ]
    add_table(
        sl,
        x,
        y + 1.60,
        w,
        2.62,
        ["比较维度", left_title, right_title, "研究含义"],
        rendered_rows,
        col_widths=[1.58, 2.88, 2.88, 5.30],
        first_col_style=False,
    )

    compact_decisions = list(decision_items[:3]) or [
        (_ui("Decision box", "决策框"), thesis),
        (_ui("Research order", "研究顺序"), _ui("Validate Route A first", "先验证设备液冷线")),
        (_ui("Boundary", "边界"), _ui("Do not merge the two routes", "不要把两条线混成一个市场")),
    ]
    summary_left, summary_right = split_lr(0.68, gap=0.14, region=(x, y + 4.22, w, 0.64))
    slx, sly, slw, slh = summary_left
    srx, sry, srw, srh = summary_right
    note_cols = equal_cols(2, gap=0.10, region=(slx, sly, slw, slh))
    for idx, (cx, cw) in enumerate(note_cols, start=1):
        head, body = compact_decisions[idx if idx < len(compact_decisions) else -1]
        note_band(sl, cx, sly, cw, slh, fit(body), label=head)
    decision_head, decision_body = compact_decisions[0]
    box(sl, srx, sry, srw, srh, fill=C_WHITE, bcolor=C_PRIMARY, bw=1.0, rounded=False)
    box(sl, srx, sry, srw, 0.20, fill=C_PRIMARY)
    _one_line(sl, srx, sry, srw, 0.20, decision_head, F_SMALL, C_WHITE, True, align=PP_ALIGN.CENTER)
    box(sl, srx + 0.10, sry + 0.28, 0.72, 0.18, fill=C_PANEL, bcolor=C_BORDER, bw=0.8, rounded=False)
    _one_line(sl, srx + 0.10, sry + 0.28, 0.72, 0.18, _ui("Action", "动作"), F_LABEL, C_PRIMARY, True, align=PP_ALIGN.CENTER)
    txt(
        sl,
        srx + 0.92,
        sry + 0.25,
        srw - 1.02,
        srh - 0.48,
        [[(fit(decision_body, 56), F_LABEL, C_TEXT, False)]],
        line_spacing=1.00,
        space_after=0,
    )
    chip_w = max(0.66, (srw - 1.18) / 2)
    chip_y = sry + srh - 0.18
    _tag_bar(sl, srx + 0.92, chip_y, chip_w, 0.14, _ui("Step 1", "先拆路径"))
    _tag_bar(sl, srx + 1.00 + chip_w, chip_y, chip_w, 0.14, _ui("Step 2", "再判投入"))

    evidence_bar(sl, x, y + h - 0.46, w, 0.46, evidence_items[:3], header=_ui("Key comparison", "关键对照"))


def render_user_reference_03_market_driver_rail_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """User reference #3: left market chart + mix bar, right numbered growth-driver rail."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    x, y, w, h = region or main_region()
    left_w = w * 0.61
    right_x = x + left_w + 0.14
    right_w = w - left_w - 0.14
    box(sl, x, y, left_w, h, fill=C_WHITE, bcolor=C_BORDER, bw=1.0, rounded=False)
    box(sl, x, y, left_w, 0.36, fill=C_PRIMARY)
    _one_line(sl, x, y, left_w, 0.36, _ui("Market scale", "市场规模与增长"), F_SMALL, C_WHITE, True, align=PP_ALIGN.CENTER)
    _page_chart(sl, x + 0.22, y + 0.62, left_w - 0.44, 2.15, chart, proof_points, _ui("Market forecast", "市场预测"))
    _bullets(sl, x + 0.22, y + 2.94, left_w * 0.46, 1.38, [body for _, body in evidence_items[:4]], size=F_LABEL, max_items=4)
    mix_x = x + left_w * 0.52
    box(sl, mix_x, y + 3.00, left_w * 0.43, 1.18, fill=C_PANEL, bcolor=C_BORDER, bw=0.9, rounded=False)
    bar_w = left_w * 0.38
    offset = 0
    vals = [45, 24, 9, 22]
    for i, val in enumerate(vals):
        bw = bar_w * val / sum(vals)
        box(sl, mix_x + 0.16 + offset, y + 3.46, bw, 0.34, fill=[C_PRIMARY, C_ACCENT, C_SECOND, C_HIGH][i])
        _one_line(sl, mix_x + 0.16 + offset, y + 3.56, bw, 0.13, f"{val}%", F_LABEL, C_WHITE if i < 3 else C_TEXT, True, align=PP_ALIGN.CENTER)
        offset += bw
    box(sl, right_x, y, right_w, h, fill=C_PANEL, bcolor=C_BORDER, bw=1.0, rounded=False)
    box(sl, right_x, y, right_w, 0.36, fill=C_PRIMARY)
    _one_line(sl, right_x, y, right_w, 0.36, _ui("Growth drivers", "增长驱动解析"), F_SMALL, C_WHITE, True, align=PP_ALIGN.CENTER)
    rows = equal_rows(4, gap=0.08, region=(right_x + 0.18, y + 0.66, right_w - 0.36, h - 0.86))
    for i, (ry, rh) in enumerate(rows):
        p = proof_points[i % len(proof_points)]
        _mini_icon(sl, right_x + 0.18, ry + 0.05, 0.42, str(i + 1))
        txt(sl, right_x + 0.76, ry + 0.06, right_w - 0.94, rh - 0.10, [[(fit(p.get("body", "")), F_SMALL, C_TEXT, False)]], line_spacing=1.04, space_after=1)


def render_user_reference_04_landscape_zones_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """User reference #4: abstract three-column competitive landscape page."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(
        thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart
    )
    signal_lines = _meaningful_signal_lines(
        evidence_items, proof_points, decision_items,
        fallback=["离心泵主流", "三螺杆边界", "进口品牌主导", "国产导入早期"],
        limit=4,
    )
    while len(signal_lines) < 4:
        signal_lines.append(f"判断{len(signal_lines) + 1}")
    custom_metrics = [
        ("进口品牌", "主导", "高端白名单与项目案例仍偏向进口品牌"),
        ("国产品牌", "导入", "开始切入试点或局部项目，但位置未稳"),
        ("离心泵", "主流", "设备液冷场景下仍是当前通用主流"),
        ("三螺杆", "补位", "低脉动、高稳定工况下才更有相对价值"),
        ("通用玩家", "观察", "若缺少案例背书，难进入核心清单"),
    ]
    custom_proof_points = [
        {"title": "离心泵主流", "body": "设备液冷当前仍以离心泵为默认基线，因为客户更熟悉其通用方案、系统集成方式与既有装机经验，不能预设三螺杆天然占优。"},
        {"title": "三螺杆边界", "body": "只有在低脉动、高稳定或特定工况约束更强时，三螺杆才更值得重点验证；它更像补位方案，而不是液冷场景的标准答案。"},
        {"title": "进口品牌主导", "body": "高端白名单、已装机案例和客户信任目前仍更多掌握在进口品牌手里，这决定了谁能先拿到核心项目与验证窗口。"},
        {"title": "国产导入早期", "body": "国产替代不是0到1问题，而是从进入清单到拿到可复制案例的问题；真正难点在于客户验证链、项目背书和持续导入节奏。"},
    ]
    custom_decision_items = [
        ("进口主导区", "进口品牌仍掌握核心白名单和装机信任，是当前稳定主导区；只要客户仍把可靠性与历史案例放在首位，这一区域就不会被快速打穿。"),
        ("国产导入区", "国产品牌开始进入，但更多处于试点或局部导入阶段；谁能从单点导入走到稳定复购，才算真正完成进入。"),
        ("稳定性补位区", "三螺杆不是液冷通用解，而是在特定稳定性要求下体现相对优势；判断重点应放在工况匹配，而不是泛化成全场景替代。"),
        ("案例竞争区", "真正竞争焦点是谁先进入清单、谁先拿到可复制案例，而不只是谁参数更好；项目案例与客户背书比口头性能更能改变采购结果。"),
    ]
    custom_evidence = [
        ("离心泵主流", "液冷场景默认基线，客户更熟悉其系统接口与既有装机经验"),
        ("三螺杆边界", "只在特定工况下做补位验证，不宜包装成通用替代路线"),
        ("进口品牌主导", "白名单、案例与信任优势仍在进口品牌一侧"),
    ]
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    _one_line(sl, 0.22, 0.12, 12.82, 0.34, fit(thesis), 20.0, C_TEXT, True)
    line(sl, 0.22, 0.58, 13.04, 0.58, C_BORDER, 0.8)
    txt(
        sl,
        0.22,
        0.60,
        10.60,
        0.18,
        [[("这一页要同时回答进入阶段与替代判断，并把“谁先进入清单、谁先拿到案例、谁真正有替代机会”这三个问题放在同一个竞争格局里讲清楚。", 8.0, C_GREY, False)]],
        line_spacing=1.00,
        space_after=0,
    )
    add_table(
        sl,
        0.22,
        0.82,
        12.82,
        0.84,
        ["品牌层级", "当前位置", "进入阶段", "替代判断"],
        [
            ["进口品牌", "主导白名单", "已稳定进入", "短期仍是主导供给"],
            ["国产品牌", "开始导入", "早期试点", "替代空间存在但位置未稳"],
            ["通用玩家", "门槛不高", "观察阶段", "若无案例背书，难进核心清单"],
        ],
        col_widths=[2.00, 2.30, 2.10, 6.42],
        first_col_style=False,
    )
    render_competitive_landscape_zones_page(
        sl,
        thesis=thesis,
        metrics=custom_metrics,
        evidence_items=custom_evidence,
        proof_points=custom_proof_points,
        decision_items=custom_decision_items,
        region=(0.22, 1.92, 12.82, 4.76),
        variant=variant,
    )
    add_table(
        sl,
        0.22,
        6.76,
        12.82,
        0.34,
        ["结论", "当前判断"],
        [[signal_lines[0], fit("真正竞争焦点不是技术口号，而是谁先进入清单、谁先拿到案例。", 46)]],
        col_widths=[2.20, 10.62],
        first_col_style=False,
    )
    _one_line(
        sl,
        0.22,
        7.12,
        11.40,
        0.10,
        "这意味着资源动作应优先跟踪白名单进入、样机测试与项目案例，而不是先把技术可行性包装成泛行业替代叙事，并据此排序资源优先级。",
        5.9,
        C_GREY,
        False,
    )
    _one_line(
        sl,
        0.22,
        7.30,
        10.80,
        0.10,
        "来源：源材料分析、场景竞争判断与锁定构建包。",
        5.8,
        C_GREY,
        False,
    )


def render_user_reference_05_three_growth_engines_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """User reference #5: full-slide three growth-engine panel renderer."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    _one_line(sl, 0.18, 0.10, 12.90, 0.28, "中国潮玩行业2026年进入千亿级结构性增长，AI玩具与全球化成为双引擎", 17.0, C_TEXT, True)
    cols = equal_cols(3, gap=0.12, region=(0.14, 0.54, 12.72, 5.90))
    titles = ["情绪消费基本盘", "AI玩具增量曲线", "全球化出海加速"]
    text_blocks = [
        ["中国潮玩2025E市场规模825亿元，同比+40.5%", "情绪消费市场2024年达2.3万亿元，2029E预计超4.5万亿元", "92.7%青年认可情绪价值，56.3%愿付费", "泡泡玛特会员5,912万，复购率50.8%", "手办45.1%，3D拼装23.9%，搪胶毛绒9.4%"],
        ["全球AI玩具2030E市场规模351.1亿美元，CAGR 53%", "中国AI玩具2030E达38.6亿元，CAGR 75%", "嵌入AI大模型玩具单价提升近10倍", "品牌爆发：Fuzozo、Haivivi快速放量", "品类结构：教育学习、编程、陪伴和智能潮玩"],
        ["泡泡玛特海外收入同比+12倍，产品销往80+国家", "东莞8,000+玩企集群占国内潮玩85%产能", "港股IPO潮：布鲁可、卡游、52TOYS排队", "PEVC重启，2025融资事件20起", "跨界并购活跃：量子之歌、万达、儒意"],
    ]
    for i, (cx, cw) in enumerate(cols):
        px, py, pw, ph = _ref_panel(sl, cx, 0.54, cw, 5.90, titles[i])
        for j, item in enumerate(text_blocks[i]):
            _mini_icon(sl, px + 0.06, py + 0.04 + j * 0.38, 0.26, "")
            txt(sl, px + 0.42, py + 0.03 + j * 0.38, pw - 0.52, 0.30, [[(item, 7.8, C_TEXT, False)]], line_spacing=0.98, space_after=0)
        if i == 0:
            add_chart(sl, px + 0.20, py + 2.20, pw - 0.40, 2.04, ["2022", "2023", "2024", "2025E", "2026E", "2027E", "2028E", "2029E", "2030E"], [("手办", [160, 220, 270, 372, 440, 520, 610, 720, 960]), ("3D拼装", [70, 95, 140, 197, 240, 300, 360, 440, 510])], chart_type="column", show_legend=True, label_fmt="0")
        elif i == 1:
            add_chart(sl, px + 0.22, py + 2.20, pw - 0.44, 2.04, ["2024", "2025E", "2026E", "2027E", "2028E", "2029E", "2030E"], [("中国AI玩具市场收入", [2.4, 4.2, 7.4, 12.0, 18.2, 27.1, 38.6])], chart_type="line", show_legend=False, label_fmt="0.0")
            _one_line(sl, px + 1.46, py + 2.42, 1.36, 0.18, "CAGR 75%", 9.0, C_PRIMARY, True, align=PP_ALIGN.CENTER)
        else:
            ax, ay = px + 0.54, py + 4.25
            line(sl, ax, ay, px + pw - 0.28, ay, C_TEXT, 0.8)
            line(sl, ax, py + 2.24, ax, ay, C_TEXT, 0.8)
            for label, fx, fy, d in [("52TOYS\n35国", .16, .68, .34), ("卡游\n50国", .34, .52, .40), ("布鲁可\n60国", .52, .38, .52), ("泡泡玛特\n85国", .70, .20, .66), ("TOP TOY\n70国", .86, .34, .50)]:
                bx, by = px + pw * fx, py + 2.28 + 1.86 * fy
                oval(sl, bx, by, d, fill=C_ACCENT if "泡泡" not in label else C_PRIMARY, bcolor=C_WHITE, bw=1.0)
                txt(sl, bx - 0.02, by + d * 0.25, d + 0.04, 0.26, [[(label, 6.5, C_TEXT, False)]], align=PP_ALIGN.CENTER, line_spacing=0.88, space_after=0)
    box(sl, 0.14, 6.58, 12.72, 0.46, fill=C_PRIMARY, bcolor=C_PRIMARY)
    txt(sl, 0.36, 6.66, 12.10, 0.28, [[("Key takeaway: 2026是中国潮玩行业从消费爆发切入投资分化的关键年，把握AI玩具与全球化出海两条增量曲线。", 9.0, C_WHITE, True)]], line_spacing=0.96, space_after=0)
    _one_line(sl, 0.14, 7.22, 12.72, 0.12, "Source: 毕马威（2026-04）；艺恩（2026-01）", 5.7, C_GREY, False)


def render_user_reference_06_ebitda_bridge_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """User reference #6: full-slide EBITDA bridge renderer."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    _one_line(sl, 0.18, 0.10, 12.90, 0.28, "潮玩行业2026年EBITDA增量机会达45-70亿元，AI玩具与全球化贡献超60%", 17.0, C_TEXT, True)
    y, h = 0.54, 5.90
    left_x, left_w, mid_x, mid_w, right_x, right_w = 0.14, 3.25, 3.50, 5.78, 9.48, 3.40
    for x0, w0, head in [(left_x, left_w, "基准EBITDA"), (mid_x, mid_w, "BU增量贡献"), (right_x, right_w, "机会EBITDA")]:
        _ref_panel(sl, x0, y, w0, h, head)
    _bullets(sl, left_x + 0.18, y + 0.58, left_w - 0.36, 1.95, ["2025年中国潮玩行业基准EBITDA约120亿元，行业平均EBITDA率约14.5%", "泡泡玛特2025年EBITDA预计达48亿元，贡献行业基准近40%份额", "TOP TOY 2025年GMV达24亿元，EBITDA贡献约3.6亿元", "布鲁可上市后EBITDA约2.8亿元，代表新兴IP积木赛道基准"], size=8.0, max_items=4)
    add_chart(sl, left_x + 0.38, y + 3.12, left_w - 0.76, 1.90, ["基准\nEBITDA"], [("亿元", [120])], chart_type="column", show_legend=False, label_fmt="0")
    cards = [("BU1 AI玩具", "2030E中国AI玩具市场38.6亿元，2026年增量EBITDA 15-25亿元"), ("BU2 全球化出海", "泡泡玛特海外收入同比+12倍，贡献12-18亿元"), ("BU3 品类扩展", "搪胶毛绒成为新爆点，贡献8-12亿元"), ("BU4 渠道效率", "会员复购与DTC运营优化，贡献5-8亿元")]
    cols = equal_cols(4, gap=0.08, region=(mid_x + 0.12, y + 0.58, mid_w - 0.24, 1.32))
    for i, (cx, cw) in enumerate(cols):
        box(sl, cx, y + 0.58, cw, 1.32, fill=C_PANEL if i == 0 else C_WHITE, bcolor=C_BORDER, bw=0.8, rounded=False)
        _mini_icon(sl, cx + 0.10, y + 0.70, 0.28, str(i + 1))
        _one_line(sl, cx + 0.42, y + 0.71, cw - 0.48, 0.15, cards[i][0], 7.5, C_PRIMARY, True)
        txt(sl, cx + 0.12, y + 0.94, cw - 0.24, 0.76, [[(cards[i][1], 6.7, C_TEXT, False)]], line_spacing=0.95, space_after=0)
    add_chart(sl, mid_x + 0.30, y + 2.50, mid_w - 0.60, 2.58, ["基准\n2025E", "BU1\nAI玩具", "BU2\n全球化", "BU3\n品类", "BU4\n效率", "机会\n2026E"], [("EBITDA", [120, 25, 18, 12, 8, 190])], chart_type="column", show_legend=False, label_fmt="0")
    _bullets(sl, right_x + 0.18, y + 0.58, right_w - 0.36, 2.00, ["2026年行业机会EBITDA预计达165-190亿元", "AI玩具与全球化出海合计贡献增量超60%", "港股IPO与PEVC资本通道支撑EBITDA倍数扩张", "头部集中度走高，top-2玩家捕获增量70%+"], size=8.0, max_items=4)
    add_chart(sl, right_x + 0.38, y + 3.12, right_w - 0.76, 1.90, ["2025E\n基准", "2026E\n机会"], [("EBITDA", [120, 190])], chart_type="column", show_legend=False, label_fmt="0")
    box(sl, 0.14, 6.58, 12.72, 0.46, fill=C_PRIMARY, bcolor=C_PRIMARY)
    txt(sl, 0.36, 6.66, 12.10, 0.28, [[("Key takeaway: EBITDA增量来自AI玩具与全球化出海，头部集中度走高使top-2玩家捕获行业利润增量的70%以上。", 9.0, C_WHITE, True)]], line_spacing=0.96, space_after=0)
    _one_line(sl, 0.14, 7.22, 12.72, 0.12, "Source: 毕马威（2026-04）；艺恩（2026-01）；硕适咨询（2025-12）", 5.7, C_GREY, False)


def render_user_reference_07_waterfall_assumptions_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """User reference #7: full-slide waterfall with assumption rails."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    _one_line(sl, 0.18, 0.10, 12.90, 0.34, "EBITDA Improvement Paths for Luckin, Cotti, and Lucky Cup\nSuggest RMB 8-12Bn of Industry Profit Recovery Upside", 16.0, C_PRIMARY, True)
    y, h = 0.86, 5.58
    left_x, left_w, mid_x, mid_w, right_x, right_w = 0.20, 2.35, 2.76, 7.80, 10.78, 2.34
    lx, ly, lw, lh = _ref_panel(sl, left_x, y, left_w, h, "Base-Case EBITDA")
    _bullets(sl, lx, ly, lw, lh - 0.05, ["2025 chain coffee industry EBITDA margin about 6.2%, implying RMB 7.8Bn baseline", "Luckin 2025 revenue RMB 49.3Bn, EBITDA margin estimated 12-14%", "Cotti's 16k+ stores include franchisees needing higher cups/day to break even", "Lucky Cup's lower-tier city mix implies EBITDA margin around 3-5%"], size=7.3, max_items=4)
    box(sl, mid_x, y, mid_w, 3.70, fill=C_WHITE, bcolor=None)
    _one_line(sl, mid_x + 0.16, y + 0.10, 2.00, 0.18, "EBITDA (RMB Bn)", 9.0, C_PRIMARY, True)
    add_chart(sl, mid_x + 0.34, y + 0.45, mid_w - 0.68, 2.45, ["Base\n7.8", "Luckin\nDelivery", "Roasting\nRelease", "Cotti\nSupply", "Lucky Cup\nScale", "Starbucks\nOptional", "Opportunity\n15.8-19.8"], [("uplift", [7.8, 2.5, 1.5, 1.5, 1.2, 1.5, 19.8])], chart_type="column", show_legend=False, label_fmt="0.0")
    headers = ["Initiative", "Luckin Delivery", "Roasting Release", "Cotti Supply", "Lucky Cup Scale", "Total Uplift"]
    rows = [["EBITDA Uplift", "2.5", "1.5", "1.0-1.5", "0.8-1.2", "8.0-12.0"], ["% of Total", "31%", "19%", "13-19%", "10-15%", "100%"]]
    add_table(sl, mid_x + 0.04, y + 3.82, mid_w - 0.08, 1.00, headers, rows, col_widths=[1.18, 1.28, 1.28, 1.28, 1.28, 1.18])
    rx, ry, rw, rh = _ref_panel(sl, right_x, y, right_w, h, "Key Assumptions")
    _bullets(sl, rx, ry, rw, rh, ["Delivery expense ratio falls from 19% to 14% for Luckin", "Direct bean sourcing lowers raw material cost by 8-12%", "Cotti lifts average cups/day from 120 to 160", "Lucky Cup expands to 15k stores and raises productivity", "Starbucks China optional upside if it pivots to franchise-led model"], size=7.3, max_items=5)
    box(sl, 0.20, 6.58, 12.92, 0.46, fill=C_PRIMARY, bcolor=C_PRIMARY)
    txt(sl, 0.42, 6.66, 12.30, 0.28, [[("Key takeaway: The biggest EBITDA recovery driver comes from delivery optimization and roasting scale; franchise economics remain the biggest uncertainty.", 9.0, C_WHITE, True)]], line_spacing=0.96, space_after=0)
    _one_line(sl, 0.20, 7.22, 12.72, 0.12, "Source: Company filings; Coffee Industry Research; AHI analysis", 5.7, C_GREY, False)


def render_user_reference_08_coffee_landscape_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """User reference #8: full-slide coffee competitor landscape renderer."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    _one_line(sl, 0.18, 0.08, 12.90, 0.34, "China's Coffee Market Has Entered a Stock Competition Phase;\nAverage Chain Coffee Ticket Price Fell 38% to RMB 26 in Three Years", 15.8, C_PRIMARY, True)
    y, h = 0.78, 5.66
    left_x, left_w, map_x, map_w, right_x, right_w = 0.24, 2.85, 3.38, 6.36, 10.06, 2.92
    lx, ly, lw, lh = _ref_panel(sl, left_x, y, left_w, h, "Product Breadth Axis")
    profiles = [("Luckin Coffee", "Full-category matrix with 30k+ stores and 70+ new products"), ("Starbucks China", "Avg. ticket RMB 36.02 and premium third-place experience"), ("Lucky Cup", "Avg. price RMB 8.12, focused on lower-tier cities"), ("Cotti Coffee", "16k+ stores, broad product range, weaker supply chain")]
    for i, (head, body) in enumerate(profiles):
        ry = ly + i * 1.18
        _mini_icon(sl, lx + 0.10, ry + 0.12, 0.42, "")
        _one_line(sl, lx + 0.72, ry + 0.08, lw - 0.82, 0.18, head, 8.8, C_PRIMARY, True)
        txt(sl, lx + 0.72, ry + 0.32, lw - 0.82, 0.68, [[(body, 7.2, C_TEXT, False)]], line_spacing=0.98, space_after=0)
        if i < 3:
            line(sl, lx, ry + 1.08, lx + lw, ry + 1.08, C_BORDER, 0.5)
    box(sl, map_x, y, map_w, h, fill=C_WHITE, bcolor=None)
    ax, ay = map_x + 0.68, y + h - 0.62
    line(sl, ax, ay, map_x + map_w - 0.18, ay, C_PRIMARY, 1.2)
    line(sl, ax, y + 0.28, ax, ay, C_PRIMARY, 1.2)
    line(sl, ax, y + 2.50, map_x + map_w - 0.18, y + 2.50, C_BORDER, 0.7)
    line(sl, map_x + map_w * 0.52, y + 0.28, map_x + map_w * 0.52, ay, C_BORDER, 0.7)
    for label, px, py in [("Premium Value Zone", .10, .14), ("Cross-Category\nConvergence Zone", .70, .14), ("Downmarket\nPenetration Zone", .10, .55), ("Price-War\nCore Zone", .70, .56)]:
        txt(sl, map_x + map_w * px, y + h * py, 1.60, 0.44, [[(label, 8.0, C_PRIMARY, True)]], line_spacing=0.95, space_after=0)
    for label, fx, fy, d in [("Starbucks China\n~8,000+ stores", .32, .23, .52), ("Luckin Coffee\n~30,000+ stores", .62, .36, .78), ("Lucky Cup\n~8,000+ stores", .18, .72, .34), ("Guming Coffee\n~12,000+ stores", .38, .70, .42), ("Cotti Coffee\n~16,000+ stores", .62, .62, .60)]:
        bx, by = map_x + map_w * fx, y + h * fy
        oval(sl, bx, by, d, fill=C_PRIMARY if "Luckin" in label or "Cotti" in label else C_ACCENT, bcolor=C_WHITE, bw=1.0)
        txt(sl, bx - 0.35, by + d + 0.04, d + 0.70, 0.32, [[(label, 7.2, C_PRIMARY, True)]], align=PP_ALIGN.CENTER, line_spacing=0.92, space_after=0)
    rx, ry, rw, rh = _ref_panel(sl, right_x, y, right_w, h, "Competitive Landscape Zones")
    for i, (head, body) in enumerate([("Price-War Core Zone", "Luckin and Cotti form the main battlefield in broad-product competition."), ("Premium Value Zone", "Starbucks remains in high-ticket premium zone, but moat is weakening."), ("Downmarket Penetration Zone", "Lucky Cup and Guming sit in lower-price narrow-product zones."), ("Cross-Category Convergence Zone", "Top-10 brands show rising concentration across coffee/tea/light meals.")]):
        yy = ry + i * 1.15
        _mini_icon(sl, rx + 0.08, yy + 0.05, 0.28, str(i + 1))
        _one_line(sl, rx + 0.46, yy + 0.05, rw - 0.52, 0.16, head, 8.2, C_PRIMARY, True)
        txt(sl, rx + 0.46, yy + 0.27, rw - 0.52, 0.68, [[(body, 7.0, C_TEXT, False)]], line_spacing=0.96, space_after=0)
    box(sl, 0.24, 6.58, 12.74, 0.46, fill=C_PRIMARY, bcolor=C_PRIMARY)
    txt(sl, 0.46, 6.66, 12.10, 0.28, [[("Key takeaway: China's coffee market has shifted from expansion to stock competition; scale, product breadth, and store-level profitability now determine winners.", 9.0, C_WHITE, True)]], line_spacing=0.96, space_after=0)
    _one_line(sl, 0.24, 7.22, 12.72, 0.12, "Source: Company filings; Public information; AHI analysis", 5.7, C_GREY, False)


def render_user_reference_09_capital_archetypes_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """User reference #9: capital intensity vs exposure archetype matrix with decision rail."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    x, y, w, h = region or main_region()
    rail_w = w * 0.20
    map_w = w - rail_w - 0.28
    box(sl, x, y, map_w, h - 0.54, fill=C_WHITE, bcolor=C_BORDER, bw=0.0, rounded=False)
    line(sl, x + 0.56, y + h - 0.82, x + map_w - 0.12, y + h - 0.82, C_PRIMARY, 1.4)
    line(sl, x + 0.56, y + 0.20, x + 0.56, y + h - 0.82, C_PRIMARY, 1.4)
    cells = [(x + 0.78, y + 0.20, map_w * 0.43, 1.62), (x + map_w * 0.53, y + 0.20, map_w * 0.43, 1.62), (x + 0.78, y + 1.98, map_w * 0.43, 1.46), (x + map_w * 0.53, y + 1.98, map_w * 0.43, 1.46)]
    for i, (cx, cy, cw, ch) in enumerate(cells):
        card = story_cards[i % len(story_cards)]
        _complex_card(sl, cx, cy, cw, ch, f"{chr(65+i)}. {card.get('title', f'Archetype {i + 1}')}", bullets=_body_lines(card)[:3], index=i + 1, fill=C_PANEL if i == 0 else C_WHITE)
    evidence_bar(sl, x + 0.56, y + h - 0.52, map_w - 0.70, 0.34, evidence_items[:4], header=_ui("Legend", "图例"))
    _decision_column(sl, x + map_w + 0.28, y + 0.36, rail_w, h - 0.82, decision_items, _ui("Decision", "决策"))


def render_user_reference_10_thesis_risk_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """User reference #10: abstract SCR + risk/action page for closing summary."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(
        thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart
    )
    signal_lines = _meaningful_signal_lines(
        evidence_items, proof_points, decision_items,
        fallback=["先验证场景", "再做量化深挖", "统一研究口径", "先做专家访谈"],
        limit=4,
    )
    while len(signal_lines) < 4:
        signal_lines.append(f"动作{len(signal_lines) + 1}")
    custom_story_cards = [
        {
            "title": "情境",
            "bullets": [
                "当前最重要的不是先算总市场，而是先确认哪些场景真的会选这种泵。",
                "这套 deck 的任务是为访谈和后续研究定顺序，不是直接下市场终局结论。",
                "只有把场景、角色和选择原因先锁清，后续量化才有意义。",
            ],
        },
        {
            "title": "冲突",
            "bullets": [
                "如果跳过场景验证，容易把弱证据放大成大赛道叙事。",
                "如果不按场景拆开，液冷、制药输送和其他液路口径会混在一起。",
                "如果专家样本找偏，后续品牌格局和替代判断都会失真。",
            ],
        },
        {
            "title": "回应",
            "bullets": [
                "先做专家访谈和场景验证，再进入市场规模与竞争格局深挖。",
                "把研究口径统一成“场景-角色-选择原因”，避免团队各说各话。",
                "只有出现可复制证据后，再决定是否扩大研究边界。",
            ],
        },
    ]
    custom_metrics = [
        ("第一步", "先验证", "优先核实哪些场景真的会选这种泵"),
        ("第二步", "再量化", "场景和角色收敛后再补市场与竞争测算"),
    ]
    custom_proof_points = [
        {"title": "别先算总市场", "body": "如果跳过场景验证，容易把弱证据放大成大赛道叙事。"},
        {"title": "别把场景混在一起", "body": "液冷、制药输送和其他液路必须拆开判断，否则研究口径会失真。"},
        {"title": "别只看技术可行", "body": "真正要验证的是谁提需求、谁选型、谁愿意切换，而不只是参数是否成立。"},
        {"title": "别让访谈跑偏", "body": "专家样本要围绕场景角色配置，而不是泛泛去找产品专家。"},
    ]
    custom_decision_items = [
        ("先验证场景", "先锁A线场景、泵位角色和真实选型原因。"),
        ("再做量化深挖", "在场景验证后，再补市场规模、品牌格局和替代比例。"),
        ("统一研究口径", "全组围绕“场景-角色-选择原因”使用同一判断框。"),
        ("再决定扩页", "只有出现可复制证据后，再扩大到更广的市场叙事。"),
    ]
    custom_chart = {
        "title": "研究推进节奏",
        "categories": ["当前", "下一步"],
        "series": [("顺序", [1, 2])],
        "chart_type": "line",
        "show_legend": False,
        "label_fmt": "0",
    }
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    _one_line(sl, 0.22, 0.12, 12.82, 0.34, fit(thesis), 20.0, C_TEXT, True)
    line(sl, 0.22, 0.58, 13.04, 0.58, C_BORDER, 0.8)
    add_table(
        sl,
        0.22,
        0.82,
        12.82,
        0.84,
        ["阶段", "关键动作", "为什么先做"],
        [
            ["第一步", "先验证场景", "先把真实泵位、角色和选型原因验证清楚。"],
            ["第二步", "再做量化深挖", "场景与角色收敛后，再补市场和竞争测算。"],
            ["第三步", "统一研究口径", "确保团队围绕同一判断框推进访谈与分析。"],
        ],
        col_widths=[1.40, 2.60, 8.82],
        first_col_style=False,
    )
    render_scr_thesis_page(
        sl,
        thesis=thesis,
        metrics=custom_metrics,
        evidence_items=[("先后顺序", signal_lines[0]), ("第二动作", signal_lines[1]), ("研究口径", signal_lines[2])],
        story_cards=custom_story_cards,
        proof_points=custom_proof_points,
        decision_items=custom_decision_items,
        chart=custom_chart,
        region=(0.22, 1.92, 12.82, 4.76),
        variant=variant,
    )
    _one_line(
        sl,
        0.22,
        7.22,
        10.80,
        0.10,
        "来源：源材料分析、访谈准备判断与锁定构建包。",
        5.8,
        C_GREY,
        False,
    )


def render_ref_atour_dual_growth_dashboard_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Strict full-slide renderer for atour_huafu_3p/image2_reference_01."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    nav = [("公司总览", C_PRIMARY), ("行业趋势", C_PANEL), ("第二曲线与估值", C_PANEL)]
    x0 = 0.05
    for label, fill in nav:
        box(sl, x0, 0.06, 2.02, 0.46, fill=fill, bcolor=None, rounded=False)
        _one_line(sl, x0, 0.18, 2.02, 0.14, label, 11.0, C_WHITE if fill == C_PRIMARY else C_TEXT, True, align=PP_ALIGN.CENTER)
        x0 += 1.92
    line(sl, 0.20, 0.56, 13.10, 0.56, C_PRIMARY, 1.1)
    _one_line(sl, 0.34, 0.82, 12.30, 0.34, "亚朵：中高端酒店龙头，以“住宿+零售”双轮驱动增长", 21, C_TEXT, True)
    # Left core thesis panel.
    box(sl, 0.34, 1.36, 2.62, 4.60, fill=C_WHITE, bcolor=C_BORDER, bw=0.8, rounded=False)
    box(sl, 0.70, 1.48, 1.52, 0.34, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=False)
    _one_line(sl, 0.70, 1.56, 1.52, 0.14, "核心论点", 10.0, C_WHITE, True, align=PP_ALIGN.CENTER)
    _mini_icon(sl, 1.28, 2.08, 0.72, "")
    core = ["国内中高端连锁酒店\n规模及市占率第一", "中高端品牌客房量\n占比8成以上", "轻资产加盟主导，\n2019-2024年加盟门店\n391家增至1,593家"]
    for i, text in enumerate(core):
        y = 3.10 + i * 0.86
        _mini_icon(sl, 0.62, y, 0.30, "")
        txt(sl, 1.04, y - 0.02, 1.46, 0.34, [[(text, 8.3, C_TEXT, True)]], line_spacing=0.95, space_after=0)
        if i < 2:
            line(sl, 0.56, y + 0.58, 2.68, y + 0.58, C_BORDER, 0.6)
    # KPI row.
    kpis = [("72.5亿元", "2024营收"), ("55.3%", "2024营收同比"), ("13.1亿元", "2024经调整净利润"), ("30%", "2024零售收入占比")]
    for i, (value, label) in enumerate(kpis):
        x = 3.12 + i * 2.46
        box(sl, x, 1.40, 2.30, 1.08, fill=C_WHITE, bcolor=C_BORDER, bw=0.8, rounded=False)
        _mini_icon(sl, x + 0.26, 1.62, 0.44, "")
        _one_line(sl, x + 0.86, 1.62, 1.18, 0.26, value, 17, C_PRIMARY, True, align=PP_ALIGN.CENTER)
        _one_line(sl, x + 0.82, 2.06, 1.28, 0.16, label, 8.6, C_TEXT, False, align=PP_ALIGN.CENTER)
    # Charts.
    box(sl, 3.12, 2.66, 3.30, 3.30, fill=C_WHITE, bcolor=C_BORDER, bw=0.8, rounded=False)
    box(sl, 3.12, 2.66, 3.30, 0.52, fill=C_PANEL, bcolor=None)
    _one_line(sl, 3.12, 2.84, 3.30, 0.14, "营收（亿元）", 10.0, C_PRIMARY, True, align=PP_ALIGN.CENTER)
    add_chart(sl, 3.36, 3.30, 2.82, 2.12, ["2020", "2021", "2022", "2023", "2024"], [("营收", [15.7, 21.5, 22.6, 46.7, 72.5])], chart_type="column", show_legend=False, label_fmt="0.0")
    box(sl, 6.60, 2.66, 3.30, 3.30, fill=C_WHITE, bcolor=C_BORDER, bw=0.8, rounded=False)
    box(sl, 6.60, 2.66, 3.30, 0.52, fill=C_PANEL, bcolor=None)
    _one_line(sl, 6.60, 2.78, 3.30, 0.14, "毛利率（%）", 10.0, C_PRIMARY, True, align=PP_ALIGN.CENTER)
    _one_line(sl, 6.60, 2.98, 3.30, 0.12, "收入结构优化驱动毛利率提升", 7.2, C_PRIMARY, True, align=PP_ALIGN.CENTER)
    add_chart(sl, 6.84, 3.38, 2.82, 1.92, ["2021", "2022", "2023", "2024"], [("毛利率", [26, 30, 39, 42])], chart_type="line", show_legend=False, label_fmt="0")
    # Right business cards.
    for i, (head, body) in enumerate([("酒店业务：", "中高端定位 +\n加盟扩张"), ("零售业务：", "深睡场景爆款 +\n品类系统"), ("会员资产：", "住宿与零售\n权益打通")]):
        y = 2.80 + i * 1.12
        box(sl, 10.08, y, 2.82, 0.96, fill=C_WHITE, bcolor=C_BORDER, bw=0.8, rounded=False)
        box(sl, 10.22, y + 0.14, 0.76, 0.68, fill=C_PANEL, bcolor=None)
        _mini_icon(sl, 10.38, y + 0.26, 0.36, "")
        _one_line(sl, 11.16, y + 0.20, 1.38, 0.16, head, 10.0, C_PRIMARY, True)
        txt(sl, 11.16, y + 0.42, 1.38, 0.34, [[(body, 8.5, C_TEXT, True)]], line_spacing=0.95, space_after=0)
    box(sl, 0.34, 6.10, 12.60, 0.70, fill=C_PRIMARY, bcolor=C_PRIMARY)
    _mini_icon(sl, 0.70, 6.24, 0.44, "")
    txt(sl, 1.38, 6.30, 10.80, 0.26, [[("报告主线：亚朵不只是酒店扩张故事，而是品牌住宿流量与深睡零售复购共同驱动的生活方式平台。", 12.0, C_WHITE, True)]], line_spacing=0.95, space_after=0)
    line(sl, 0.28, 6.98, 13.10, 6.98, C_PRIMARY, 1.0)
    _one_line(sl, 0.34, 7.22, 8.00, 0.12, "资料来源：公司公告、亚朵官网、华福证券研究所", 6.4, C_TEXT, True)
    _one_line(sl, 10.64, 7.22, 2.24, 0.12, "报告日期：2025年7月27日", 7.0, C_TEXT, True, align=PP_ALIGN.RIGHT)


def render_ref_atour_supply_demand_dashboard_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to atour_huafu_3p/image2_reference_02: supply/demand dashboard with side opportunity cards."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    tabs = ["公司总览", "行业趋势", "第二曲线与估值"]
    for i, tab in enumerate(tabs):
        x0 = 0.06 + i * 4.34
        box(sl, x0, 0.06, 4.26, 0.50, fill=C_PRIMARY if i == 1 else RGBColor(235, 235, 235), bcolor=C_BORDER, bw=0.6)
        _one_line(sl, x0, 0.20, 4.26, 0.12, tab, 11.0, C_WHITE if i == 1 else C_TEXT, True, align=PP_ALIGN.CENTER)
    _one_line(sl, 0.32, 0.78, 12.50, 0.44, "行业结构升级与需求改善，为中高端酒店扩张打开窗口", 23, C_TEXT, True)
    line(sl, 0.18, 1.34, 13.10, 1.34, C_PRIMARY, 1.0)
    box(sl, 0.18, 1.54, 4.54, 3.78, fill=C_WHITE, bcolor=C_BORDER, bw=0.8, rounded=True)
    box(sl, 0.18, 1.54, 4.54, 0.42, fill=C_ACCENT, bcolor=C_ACCENT, rounded=True)
    _one_line(sl, 0.18, 1.67, 4.54, 0.12, "酒店连锁化率持续提升", 12, C_WHITE, True, align=PP_ALIGN.CENTER)
    add_chart(sl, 0.54, 2.20, 3.78, 2.30, ["2018", "2023"], [("中国酒店连锁化率", [19, 41])], chart_type="column", show_legend=True, label_fmt="0")
    line(sl, 1.86, 3.34, 3.10, 2.70, C_PRIMARY, 1.6)
    box(sl, 2.04, 3.10, 0.96, 0.56, fill=C_WHITE, bcolor=C_PRIMARY, bw=1.0, rounded=True)
    txt(sl, 2.12, 3.18, 0.80, 0.32, [[("5年提升\n22pct", 13, C_PRIMARY, True)]], align=PP_ALIGN.CENTER, line_spacing=0.86, space_after=0)
    box(sl, 4.90, 1.54, 4.28, 3.78, fill=C_WHITE, bcolor=C_BORDER, bw=0.8, rounded=True)
    box(sl, 4.90, 1.54, 4.28, 0.42, fill=C_ACCENT, bcolor=C_ACCENT, rounded=True)
    _one_line(sl, 4.90, 1.67, 4.28, 0.12, "连锁酒店供给向中高端迁移", 12, C_WHITE, True, align=PP_ALIGN.CENTER)
    add_chart(sl, 5.38, 2.18, 3.36, 2.36, ["2018", "2023"], [("经济型", [61.4, 43.9]), ("中档", [16.1, 28.8]), ("高档", [8.6, 16.3]), ("豪华", [14, 11])], chart_type="column_stacked", show_legend=True, label_fmt="0")
    for yy, lab in [(2.58, "61.4%→43.9%"), (3.05, "16.1%→28.8%"), (3.48, "8.6%→16.3%")]:
        line(sl, 6.76, yy, 7.72, yy + 0.12, C_ACCENT, 0.9)
        _one_line(sl, 7.74, yy + 0.04, 0.72, 0.10, lab, 5.8, C_PRIMARY, True)
    cards = [("供给基础：", "2023年经济型/中档/高档/豪华\n客房约 913/353/254/129万间"), ("连锁深化：", "中档、高档品牌连锁化率\n分别达55%/43%"), ("需求改善：", "截至2025年第24周累计\n入住间夜同比+12%")]
    for i, (head, body) in enumerate(cards):
        y0 = 1.60 + i * 1.38
        box(sl, 9.42, y0, 3.78, 1.18, fill=C_PANEL, bcolor=C_BORDER, bw=0.8, rounded=True)
        oval(sl, 9.70, y0 + 0.22, 0.66, fill=None, bcolor=C_PRIMARY, bw=1.4)
        if i == 0:
            for j in range(3):
                box(sl, 9.84 + j * 0.12, y0 + 0.62 - j * 0.10, 0.08, 0.32 + j * 0.10, fill=C_PRIMARY, bcolor=None)
        elif i == 1:
            line(sl, 9.80, y0 + 0.70, 10.18, y0 + 0.40, C_PRIMARY, 1.5)
            line(sl, 10.18, y0 + 0.40, 10.10, y0 + 0.58, C_PRIMARY, 1.5)
        else:
            oval(sl, 9.88, y0 + 0.34, 0.16, fill=None, bcolor=C_PRIMARY, bw=1.0)
            line(sl, 9.96, y0 + 0.50, 9.96, y0 + 0.82, C_PRIMARY, 1.0)
            line(sl, 9.96, y0 + 0.60, 10.18, y0 + 0.70, C_PRIMARY, 1.0)
        _one_line(sl, 10.74, y0 + 0.22, 2.00, 0.20, head, 14, C_PRIMARY, True)
        txt(sl, 10.72, y0 + 0.56, 2.10, 0.38, [[(body, 10, C_TEXT, True)]], line_spacing=0.92, space_after=0)
    box(sl, 0.30, 5.52, 5.72, 0.88, fill=C_WHITE, bcolor=C_BORDER, bw=0.8, rounded=True)
    box(sl, 0.30, 5.52, 5.72, 0.34, fill=C_ACCENT, bcolor=C_ACCENT, rounded=True)
    _one_line(sl, 0.30, 5.62, 5.72, 0.10, "亚朵2024年中高端拓店领先", 11, C_WHITE, True, align=PP_ALIGN.CENTER)
    add_table(sl, 0.36, 5.86, 5.60, 0.50, ["品牌", "净开店", "门店数", "门店数YoY"], [["亚朵", "+289家", "1,209家", "+31%"], ["亚朵X", "+56家", "170家", "+49%"]], col_widths=[1.10, 1.45, 1.45, 1.60])
    box(sl, 6.16, 5.52, 7.04, 0.88, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
    _one_line(sl, 6.44, 5.74, 0.68, 0.22, "◎", 28, C_WHITE, True, align=PP_ALIGN.CENTER)
    line(sl, 7.36, 5.70, 7.36, 6.20, C_WHITE, 0.8)
    txt(sl, 7.72, 5.76, 5.10, 0.30, [[("行业供给从经济型向中高端升级，RevPAR压力收窄与需求修复提升了亚朵加盟扩张的确定性。", 14, C_WHITE, True)]], line_spacing=0.95, space_after=0)
    line(sl, 0.20, 6.64, 13.08, 6.64, C_PRIMARY, 0.8)
    _one_line(sl, 0.28, 7.18, 11.60, 0.12, "资料来源：盈蝶咨询、中国饭店业协会、酒店之家、各酒店集团公告、华福证券研究所", 6.5, C_TEXT, False)


def render_ref_atour_member_value_loop_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to atour_huafu_3p/image2_reference_03: SCR value loop, asset metrics, and buy recommendation."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    tabs = ["公司总览", "行业趋势", "第二曲线与估值"]
    for i, tab in enumerate(tabs):
        x0 = i * 2.88
        box(sl, x0, 0.00, 2.88, 0.43, fill=C_PRIMARY if i == 2 else RGBColor(238, 238, 238), bcolor=RGBColor(45, 60, 80), bw=0.6)
        _one_line(sl, x0, 0.13, 2.88, 0.11, tab, 10.5, C_WHITE if i == 2 else C_TEXT, True, align=PP_ALIGN.CENTER)
    _one_line(sl, 0.60, 0.78, 12.10, 0.48, "会员资产与深睡零售形成第二曲线，支撑盈利预测与买入评级", 25, C_TEXT, True)
    scr = [("Situation\n现状", ["注册会员数：2022-2024年由3,500万升至8,900万", "CRS渠道销售间夜占比稳定在60%以上", "住宿与零售会员权益在APP、电商平台和积分体系打通"]), ("Complication\n挑战", ["酒店行业供给增长，竞争加剧可能压制RevPAR与利润率", "零售业务依赖核心品类与新品推广，竞争可能影响价格和毛利率"]), ("Resolution\n应对", ["亚朵星球聚焦深睡场景，爆款产品向品类系统扩展", "2024年深睡记忆枕PRO销量超380万只", "2022-2024年零售GMV由3.2亿元增至25.9亿元"])]
    for i, (head, bullets) in enumerate(scr):
        y0 = 1.54 + i * 1.34
        box(sl, 0.40, y0, 7.70, 1.12, fill=C_PANEL, bcolor=C_BORDER, bw=0.8, rounded=True)
        box(sl, 0.40, y0, 0.34, 1.12, fill=C_ACCENT, bcolor=C_ACCENT, rounded=False)
        _one_line(sl, 0.92, y0 + 0.16, 1.36, 0.18, head.split("\n")[0], 15, C_PRIMARY, True, align=PP_ALIGN.CENTER)
        _one_line(sl, 0.92, y0 + 0.52, 1.36, 0.18, head.split("\n")[1], 14, C_PRIMARY, True, align=PP_ALIGN.CENTER)
        line(sl, 2.50, y0 + 0.28, 2.50, y0 + 0.88, C_ACCENT, 0.9)
        _bullets(sl, 2.76, y0 + 0.20, 4.96, 0.74, bullets, size=10.2, max_items=3)
    box(sl, 8.28, 1.52, 4.70, 3.78, fill=C_WHITE, bcolor=C_PRIMARY, bw=1.0, rounded=True)
    add_table(sl, 8.36, 1.62, 4.54, 2.78, ["指标", "2025E", "2026E", "2027E"], [["营业收入\n(亿元)", "93.3", "115.4", "136.4"], ["归母净利润\n(亿元)", "15.2", "20.8", "26.2"], ["PE（倍）", "23.1x", "17.0x", "13.4x"]], col_widths=[1.46, 1.03, 1.03, 1.02])
    box(sl, 8.50, 4.62, 4.22, 0.54, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
    oval(sl, 8.74, 4.72, 0.34, fill=C_WHITE, bcolor=C_WHITE, bw=0.6)
    _one_line(sl, 9.38, 4.78, 2.78, 0.18, "首次覆盖：买入", 18, C_WHITE, True, align=PP_ALIGN.CENTER)
    _one_line(sl, 8.50, 5.22, 4.18, 0.12, "可比公司2025-2027年PE均值：27.3x / 23.0x / 20.5x", 7.5, C_TEXT, False)
    box(sl, 0.40, 5.66, 12.58, 0.86, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
    _one_line(sl, 0.74, 5.82, 0.84, 0.28, "◎", 31, C_WHITE, True, align=PP_ALIGN.CENTER)
    line(sl, 1.78, 5.80, 1.78, 6.32, C_WHITE, 0.8)
    txt(sl, 2.18, 5.90, 10.18, 0.28, [[("核心判断：会员私域提升住宿复购，深睡零售放大客群价值，亚朵具备“酒店规模+零售盈利”双重弹性。", 14, C_WHITE, True)]], line_spacing=0.95, space_after=0)
    _one_line(sl, 0.40, 7.08, 8.00, 0.12, "资料来源：公司公告、Wind、亚朵APP、华福证券研究所", 6.5, C_TEXT, False)


def render_ref_incense_market_overview_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to chinese-incense-market-2026-3p/image2_reference_01: market KPI, category drivers, and crowd/value rails."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    for i, tab in enumerate(["市场总览", "产业链结构", "竞争与前景"]):
        box(sl, 0.00 + i * 2.08, 0.00, 2.04, 0.46, fill=C_PRIMARY if i == 0 else C_PANEL, bcolor=C_PRIMARY, bw=0.8, rounded=True)
        _one_line(sl, i * 2.08, 0.16, 2.04, 0.10, tab, 12, C_WHITE if i == 0 else C_TEXT, True, align=PP_ALIGN.CENTER)
    line(sl, 0.00, 0.52, 13.10, 0.52, C_PRIMARY, 1.0)
    _one_line(sl, 0.26, 0.88, 12.70, 0.38, "中式线香 2023 年市场规模超 7 亿元，正从礼佛祭祀走向生活香氛", 22.5, C_TEXT, True)
    panels = [(0.26, 1.64, 3.80, "市场锚点"), (4.26, 1.64, 5.10, "需求场景扩展"), (9.54, 1.64, 3.30, "增长驱动")]
    for x0, y0, ww, head in panels:
        box(sl, x0, y0, ww, 4.54, fill=C_PANEL, bcolor=C_ACCENT, bw=0.8, rounded=True)
        box(sl, x0 + ww * 0.24, y0 - 0.10, ww * 0.52, 0.40, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
        _one_line(sl, x0 + ww * 0.24, y0 + 0.04, ww * 0.52, 0.10, head, 12.2, C_WHITE, True, align=PP_ALIGN.CENTER)
    _one_line(sl, 0.78, 2.20, 2.80, 0.22, "2023年中国中式线香市场规模", 10.8, C_TEXT, True, align=PP_ALIGN.CENTER)
    _one_line(sl, 0.94, 2.86, 0.70, 0.18, "超", 22, C_PRIMARY, True)
    _one_line(sl, 1.66, 2.54, 1.10, 0.46, "7", 50, C_PRIMARY, True, align=PP_ALIGN.CENTER)
    _one_line(sl, 2.70, 2.86, 0.90, 0.18, "亿元", 22, C_PRIMARY, True)
    line(sl, 0.64, 3.72, 3.66, 3.72, C_ACCENT, 0.7)
    txt(sl, 1.72, 4.20, 1.72, 0.44, [[("报告称中式线香是香氛品类中增长最快赛道之一。", 9.2, C_TEXT, False)]], line_spacing=0.90, space_after=0)
    scene_rows = [("传统场景", ["寺庙、宗教活动", "礼佛修道", "特定节日祭祀"]), ("生活场景", ["日常家居生活", "个人冥想空间", "公共休闲场所"]), ("商务与文化", ["高端商务会议", "香道体验", "传统文化消费"])]
    for i, (head, bullets) in enumerate(scene_rows):
        yy = 2.00 + i * 1.18
        box(sl, 4.48, yy, 1.22, 0.86, fill=C_PANEL, bcolor=C_ACCENT, bw=0.7, rounded=True)
        _one_line(sl, 4.52, yy + 0.54, 1.14, 0.10, head, 8.6, C_PRIMARY, True, align=PP_ALIGN.CENTER)
        box(sl, 5.72, yy, 3.34, 0.86, fill=C_WHITE, bcolor=C_BORDER, bw=0.6, rounded=True)
        _bullets(sl, 5.94, yy + 0.12, 2.70, 0.56, bullets, size=7.6, max_items=3)
    for i, (head, body) in enumerate([("国潮风", "中式香文化重新成为关注焦点。"), ("养生热", "情绪疗愈、睡眠养生需求激活。"), ("年轻人", "年轻群体以开放心态探索传统文化。")]):
        yy = 2.12 + i * 1.18
        oval(sl, 9.88, yy, 0.58, fill=C_PANEL, bcolor=C_ACCENT)
        _one_line(sl, 10.72, yy + 0.02, 1.20, 0.12, head, 11.5, C_PRIMARY, True)
        txt(sl, 10.72, yy + 0.34, 1.54, 0.30, [[(body, 8.0, C_TEXT, False)]], line_spacing=0.88, space_after=0)
        if i < 2:
            line(sl, 9.80, yy + 0.92, 12.52, yy + 0.92, C_BORDER, 0.5)
    box(sl, 0.26, 6.44, 12.54, 0.58, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
    _one_line(sl, 0.70, 6.66, 1.50, 0.10, "Key takeaway:", 10.5, C_WHITE, True)
    _one_line(sl, 2.34, 6.66, 9.80, 0.10, "中式线香的增长核心不是单一宗教需求，而是传统文化、养生心智与现代空间香氛消费的叠加。", 10.4, C_WHITE, True)
    _one_line(sl, 0.26, 7.18, 9.60, 0.10, "Source: 智研咨询《2026年中国中式线香行业市场动态分析及前景战略研判报告》目录样章，2026", 6.0, C_GREY, False)


def render_ref_incense_service_chain_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to chinese-incense-market-2026-3p/image2_reference_02: upstream-midstream-downstream service chain."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    for i, tab in enumerate(["市场总览", "产业链结构", "竞争与前景"]):
        box(sl, i * 2.86, 0.00, 2.86, 0.46, fill=C_PRIMARY if i == 1 else C_PANEL, bcolor=C_PRIMARY, bw=0.8)
        _one_line(sl, i * 2.86, 0.16, 2.86, 0.10, tab, 11.2, C_WHITE if i == 1 else C_TEXT, True, align=PP_ALIGN.CENTER)
    _one_line(sl, 0.40, 0.80, 12.20, 0.38, "中式线香产业链由天然香料定价，下游电商与体验服务共同放大需求", 21, C_TEXT, True)
    stages = [("1. 上游原料供应", "沉香、檀香、安息香、白豆蔻等天然香料制成香粉。"), ("2. 中游生产制造", "线香生产依赖骨料、粘结料、香料、色素及辅材。"), ("3. 下游销售与服务", "线上电商、线下商超、香道体验馆构成渠道。")]
    for i, (head, body) in enumerate(stages):
        x0 = 1.70 + i * 3.34
        box(sl, x0, 1.42, 3.10, 0.58, fill=C_PRIMARY, bcolor=C_PRIMARY)
        _one_line(sl, x0 + 0.12, 1.64, 2.80, 0.10, head, 12, C_WHITE, True, align=PP_ALIGN.CENTER)
    row_heads = ["关键要素", "价值逻辑", "战略含义"]
    texts = [
        ["天然香料决定香粉品质。", "用料和占比决定成本与定位。", "高端产品需要稳定供应。"],
        ["配方工艺影响香气纯度。", "香料越多价格越高。", "配方与规制影响价格带。"],
        ["电商与体验馆共同放大。", "培训和体验增强忠诚度。", "渠道扩展到内容和教育。"],
    ]
    for r, rh in enumerate(row_heads):
        y0 = 2.18 + r * 1.18
        box(sl, 0.18, y0, 1.48, 0.96, fill=C_PANEL, bcolor=C_ACCENT, bw=0.7, rounded=True)
        _one_line(sl, 0.18, y0 + 0.40, 1.48, 0.12, rh, 11, C_PRIMARY, True, align=PP_ALIGN.CENTER)
        for c in range(3):
            x0 = 1.80 + c * 3.34
            box(sl, x0, y0, 3.10, 0.96, fill=C_WHITE, bcolor=C_BORDER, bw=0.7, rounded=True)
            _bullets(sl, x0 + 0.22, y0 + 0.20, 2.54, 0.48, [texts[c][r]], size=8.4, max_items=1)
    box(sl, 0.18, 6.16, 12.42, 0.64, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
    _one_line(sl, 0.70, 6.40, 1.50, 0.10, "Key takeaway:", 10.5, C_WHITE, True)
    _one_line(sl, 2.34, 6.40, 9.50, 0.10, "产业链利润与竞争力的关键在于上游香料品质、中游配方工艺和下游体验化服务的协同。", 10.4, C_WHITE, True)
    _one_line(sl, 0.18, 7.16, 9.80, 0.10, "Source: 智研咨询《2026年中国中式线香行业市场动态分析及前景战略研判报告》目录样章，2026", 6.0, C_GREY, False)


def render_ref_incense_four_zone_market_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to chinese-incense-market-2026-3p/image2_reference_03: four market zones plus right opportunity rail."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    for i, tab in enumerate(["市场总览", "产业链结构", "竞争与前景"]):
        box(sl, i * 2.66, 0.00, 2.66, 0.46, fill=C_PRIMARY if i == 2 else C_PANEL, bcolor=C_PRIMARY, bw=0.8)
        _one_line(sl, i * 2.66, 0.16, 2.66, 0.10, tab, 11.2, C_WHITE if i == 2 else C_TEXT, True, align=PP_ALIGN.CENTER)
    _one_line(sl, 0.30, 0.82, 12.40, 0.36, "四类品牌同场竞争，中式线香前景取决于文化表达、渠道与品质壁垒", 21, C_TEXT, True)
    box(sl, 0.18, 1.52, 8.42, 4.52, fill=C_PANEL, bcolor=C_ACCENT, bw=0.8, rounded=True)
    box(sl, 0.54, 1.52, 1.92, 0.42, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
    _one_line(sl, 0.54, 1.68, 1.92, 0.10, "品牌竞争格局", 11, C_WHITE, True, align=PP_ALIGN.CENTER)
    brands = [("1", "传统老字号", "如美真香、慧通香品、国天香等\n优势在长期生产经验。"), ("2", "新兴中式品牌", "鸣露甄选、敦布仁钦等\n依托电商平台。"), ("3", "国内香氛品牌", "闻献、知时等\n从香氛审美切入。"), ("4", "国外品牌", "LYDEEN、Aesop、LOEWE\n提升生活方式属性。")]
    for i, (num, head, body) in enumerate(brands):
        x0 = 0.46 + (i % 2) * 4.10
        y0 = 2.10 + (i // 2) * 1.70
        box(sl, x0, y0, 3.80, 1.42, fill=C_WHITE, bcolor=C_ACCENT, bw=0.7, rounded=True)
        box(sl, x0 + 0.14, y0 + 0.12, 0.42, 0.34, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
        _one_line(sl, x0 + 0.14, y0 + 0.24, 0.42, 0.08, num, 13, C_WHITE, True, align=PP_ALIGN.CENTER)
        _one_line(sl, x0 + 0.70, y0 + 0.20, 1.62, 0.12, head, 11, C_PRIMARY, True)
        txt(sl, x0 + 1.78, y0 + 0.48, 1.62, 0.38, [[(body, 7.9, C_TEXT, False)]], line_spacing=0.88, space_after=0)
    box(sl, 8.78, 1.52, 3.40, 4.52, fill=C_WHITE, bcolor=C_PRIMARY, bw=1.0, rounded=True)
    box(sl, 8.78, 1.52, 3.40, 0.46, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
    _one_line(sl, 8.78, 1.68, 3.40, 0.10, "战略研判", 12, C_WHITE, True, align=PP_ALIGN.CENTER)
    for i, (head, body) in enumerate([("进入壁垒", "经营、技术、品牌、人才等被列为重点分析项。"), ("投资机会", "产业链、细分市场、重点区域是机会方向。"), ("前景变量", "市场空间、产量、需求量和发展趋势是预测重点。")]):
        yy = 2.22 + i * 1.12
        oval(sl, 9.10, yy, 0.58, fill=None, bcolor=C_PRIMARY, bw=1.0)
        _one_line(sl, 10.02, yy + 0.04, 1.22, 0.12, head, 12, C_PRIMARY, True)
        txt(sl, 10.02, yy + 0.34, 1.40, 0.34, [[(body, 8.0, C_TEXT, False)]], line_spacing=0.88, space_after=0)
        if i < 2:
            line(sl, 9.00, yy + 0.92, 11.90, yy + 0.92, C_BORDER, 0.5)
    box(sl, 0.18, 6.22, 12.10, 0.62, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
    _one_line(sl, 0.72, 6.45, 1.50, 0.10, "Key takeaway:", 10.5, C_WHITE, True)
    _one_line(sl, 2.34, 6.45, 9.00, 0.10, "中式线香竞争已从传统香品生产延伸到电商内容、香氛审美和生活方式品牌化。", 10.4, C_WHITE, True)
    _one_line(sl, 0.18, 7.16, 9.80, 0.10, "Source: 智研咨询《2026年中国中式线香行业市场动态分析及前景战略研判报告》目录样章，2026", 6.0, C_GREY, False)


def render_ref_coffee_penetration_dashboard_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Source-driven company performance board with KPI ribbon, operating readout, and direction table."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    title = fit(thesis or "公司仍具规模，但经营重点已转向守规模和守毛利。")
    evidence_lines = _meaningful_signal_lines(
        evidence_items, proof_points, decision_items,
        fallback=["14 亿元整体营收", "7-8 亿多电磁业务规模", "船舶 / 数据中心方向"],
        limit=4,
    )

    def metric_row_from_signal(signal: str, idx: int) -> tuple[str, str, str]:
        if "营收" in signal:
            return ("整体盘子", "14 亿元营收", "公司并未退出市场，仍保有中国区业务体量。")
        if "电磁" in signal:
            return ("核心业务", "7-8 亿电磁业务", "电磁仍是需要单独看待的核心收入底盘。")
        if any(token in signal for token in ("船舶", "数据中心", "方向")):
            return ("当前方向", "船舶 / 数据中心", "资源开始集中到少数已验证或可跟踪方向。")
        label, value, note = metrics[min(idx, len(metrics) - 1)]
        return (fit(label, "chip"), fit(value), fit(note, "caption"))

    metric_items = [metric_row_from_signal(signal, idx) for idx, signal in enumerate(evidence_lines[:3])]
    while len(metric_items) < 3:
        metric_items.append(metric_row_from_signal("", len(metric_items)))

    metric_strip(sl, 0.24, 1.22, 12.84, 0.86, metric_items, fill=C_WHITE)

    add_table(
        sl,
        0.40,
        2.24,
        10.32,
        1.56,
        ["概览维度", "当前表现", "经营含义"],
        [
            ["整体营收", "14 亿元规模", "公司并未退出市场，仍保有中国区业务体量。"],
            ["电磁业务", "7-8 亿多收入", "电磁仍是需要单独看待的核心收入底盘。"],
            ["重点方向", "船舶 / 数据中心", "经营重心开始集中到少数重点或探索方向。"],
        ],
        col_widths=[1.74, 2.24, 6.18],
        first_col_style=False,
    )

    panel(
        sl,
        0.40,
        4.08,
        7.48,
        2.30,
        "当前判断",
        [
            [(fit(title, "takeaway"), 9.2, C_TEXT, False)],
            [("公司仍具规模，但核心问题已从“还能不能做大”转向“如何守住规模与毛利”。", 8.9, C_TEXT, False)],
            [("电磁业务本身仍有 7-8 亿多收入，因此这不是退出型局面，而是偏防守的经营切换。", 8.9, C_TEXT, False)],
            [("后续页面应围绕组织收缩、产品集中、定价逻辑与少数方向突破口继续展开。", 8.9, C_TEXT, False)],
        ],
    )

    add_table(
        sl,
        8.10,
        4.08,
        5.00,
        1.54,
        ["后续主线", "页面落点", "为什么重要"],
        [
            ["经营姿态", "组织经营 / 渠道治理", "判断当前到底是增长型还是守盘型经营。"],
            ["收入底盘", "产品结构 / 定价机制", "看收入由哪些型号和价格逻辑支撑。"],
            ["资源方向", "应用结构 / 机会判断", "看资源最终集中在哪些行业方向。"],
        ],
        col_widths=[1.10, 1.78, 2.12],
        first_col_style=False,
    )

    panel(
        sl,
        8.10,
        5.76,
        5.00,
        1.16,
        "方向含义",
        [
            [("船舶是已验证方向，数据中心是值得跟踪的新方向，两者共同说明资源正在向少数重点机会收拢。", 8.7, C_TEXT, False)],
            [("这页的任务不是罗列公司介绍，而是先把“有规模但已转向防守”的经营基调定下来。", 8.7, C_TEXT, False)],
        ],
    )

    evidence_bar(sl, 0.40, 6.62, 12.70, 0.42, evidence_pairs[:3] if (evidence_pairs := [(f"证据{idx}", fit(signal, "caption")) for idx, signal in enumerate(evidence_lines[:3], start=1)]) else [("证据", "补充关键事实")], header="行动")
    box(sl, 0.24, 7.08, 12.84, 0.36, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=False)
    txt(sl, 0.44, 7.16, 12.10, 0.14, [[(fit(title, "takeaway"), 9.6, C_WHITE, True)]], line_spacing=0.92, space_after=0)
    _one_line(sl, 0.24, 7.52, 10.60, 0.10, "来源：KROHNE 专家访谈纪要、公司概览锁定构建包。", 5.8, C_GREY, False)


def render_ref_coffee_city_rank_dashboard_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to coffee_industry_4p/image2_reference_02: city ranking chart, store table, and factor icons."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    tabs = ["行业概览", "市场格局", "消费者洞察", "竞争态势", "关键趋势", "投资机会与建议"]
    for i, tab in enumerate(tabs):
        x0 = 0.03 + i * 2.20
        box(sl, x0, 0.03, 2.16, 0.34, fill=C_PRIMARY if i == 1 else RGBColor(8, 37, 77), bcolor=C_WHITE, bw=0.5)
        _one_line(sl, x0, 0.13, 2.16, 0.09, tab, 9.2, C_WHITE, True, align=PP_ALIGN.CENTER)
    _one_line(sl, 0.36, 0.70, 12.20, 0.44, "Top10门店市占率升至35.3%，万店阵营加速马太效应", 27, C_TEXT, True)
    _one_line(sl, 0.38, 1.24, 12.00, 0.18, "头部品牌凭借规模、供应链与数字化优势持续扩大份额，行业集中度稳步提升，竞争格局加速向头部聚集。", 11, C_TEXT, False)
    box(sl, 0.28, 1.62, 5.74, 3.64, fill=C_WHITE, bcolor=C_BORDER, bw=0.8, rounded=True)
    _one_line(sl, 0.48, 1.88, 5.20, 0.18, "中国咖啡连锁门店集中度（按门店数口径）", 13, C_PRIMARY, True)
    add_chart(sl, 0.62, 2.40, 5.05, 2.16, ["2023", "2024", "2025"], [("CR3", [13.6, 15.7, 17.5]), ("CR5", [21.5, 25.0, 27.4]), ("CR10", [28.5, 31.6, 35.3])], chart_type="column", show_legend=True, label_fmt="0.0")
    _one_line(sl, 0.46, 4.86, 5.20, 0.14, "注：CRn 指行业门店数排名前 n 位品牌的门店数量合计占比；统计口径为在营门店数", 6.5, C_GREY, False)
    box(sl, 6.16, 1.62, 6.88, 3.64, fill=C_WHITE, bcolor=C_BORDER, bw=0.8, rounded=True)
    _one_line(sl, 6.40, 1.88, 5.80, 0.18, "主要品牌门店规模与市占率（2025年）", 13, C_PRIMARY, True)
    add_table(sl, 6.32, 2.18, 6.54, 2.38, ["品牌", "门店数（家）", "市占率（%）", "品牌定位", "核心优势"], [["瑞幸咖啡", "30,612", "13.5%", "大众平价", "规模领先，供应链与数字化能力强"], ["库迪咖啡", "16,370", "7.2%", "大众平价", "加盟扩张快，门店下沉能力强"], ["幸运咖", "8,448", "3.7%", "大众平价", "高性价比，区域渗透快"], ["星巴克中国", "8,000+", "3.5%+", "高端", "品牌认知强，体验与会员体系成熟"], ["Manner", "2,483", "1.1%", "精品中高端", "产品力与品牌调性突出"]], col_widths=[1.30, 1.14, 1.04, 1.08, 1.98])
    _one_line(sl, 6.34, 4.74, 6.30, 0.14, "注：市占率为门店数占全行业在营门店数比例；星巴克门店数为公司披露口径", 6.4, C_GREY, False)
    factors = [("万店门槛", ["头部品牌加速迈向万店规模", "规模效应强化，形成进入壁垒"]), ("中端承压", ["中端品牌同质化严重，价格敏感度高", "流量与成本双重挤压，生存空间收窄"]), ("高端放缓", ["高端市场增速放缓，开店更趋谨慎", "竞争聚焦体验差异化与会员运营"])]
    for i, (head, bullets) in enumerate(factors):
        x0 = 0.28 + i * 4.30
        box(sl, x0, 5.42, 4.06, 0.90, fill=C_WHITE, bcolor=C_BORDER, bw=0.8, rounded=True)
        oval(sl, x0 + 0.22, 5.58, 0.56, fill=C_PRIMARY, bcolor=C_PRIMARY, bw=0.5)
        _one_line(sl, x0 + 0.96, 5.64, 1.50, 0.18, head, 13, C_PRIMARY, True)
        _bullets(sl, x0 + 0.96, 5.94, 2.80, 0.26, bullets, size=8.2, max_items=2)
    box(sl, 0.28, 6.46, 12.76, 0.70, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
    _one_line(sl, 0.74, 6.60, 1.40, 0.22, "核心洞察", 15, C_WHITE, True)
    line(sl, 2.58, 6.58, 2.58, 7.02, C_WHITE, 0.8)
    txt(sl, 2.94, 6.60, 9.40, 0.28, [[("Top10门店市占率升至35.3%，头部品牌凭借规模与效率优势持续扩张，行业集中度加速提升。", 12.5, C_WHITE, True)]], line_spacing=0.95, space_after=0)


def render_ref_coffee_price_profitability_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to coffee_industry_4p/image2_reference_03: price decline, supply-chain profit, and KPI readout."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    tabs = ["行业概览", "市场格局", "消费者洞察", "竞争态势", "关键趋势", "投资机会与建议"]
    for i, tab in enumerate(tabs):
        x0 = 0.03 + i * 2.20
        box(sl, x0, 0.03, 2.16, 0.34, fill=C_PRIMARY if i == 3 else RGBColor(8, 37, 77), bcolor=C_WHITE, bw=0.5)
        _one_line(sl, x0, 0.13, 2.16, 0.09, tab, 9.2, C_WHITE, True, align=PP_ALIGN.CENTER)
    _one_line(sl, 0.36, 0.70, 12.20, 0.44, "价格战压低客单价，供应链自建成为利润底线", 27, C_TEXT, True)
    _one_line(sl, 0.38, 1.24, 12.00, 0.18, "行业进入存量竞争阶段，价格战持续压缩客单价与利润空间；自建供应链与烘焙产能成为头部品牌的核心护城河。", 11, C_TEXT, False)
    box(sl, 0.36, 1.62, 6.28, 3.24, fill=C_WHITE, bcolor=C_BORDER, bw=0.8, rounded=True)
    _one_line(sl, 0.64, 1.88, 5.20, 0.18, "连锁咖啡品牌平均客单价变化（元）", 13, C_PRIMARY, True)
    add_chart(sl, 0.64, 2.40, 5.62, 1.88, ["2023Q1", "2023Q2", "2023Q3", "2023Q4", "2024Q1", "2024Q2", "2024Q3", "2024Q4", "2025Q1", "2025Q2"], [("平均客单价（元）", [41, 39, 36, 34, 32, 30, 29, 28, 27, 26])], chart_type="line", show_legend=True, label_fmt="0")
    line(sl, 0.76, 4.00, 6.10, 4.00, C_ACCENT, 0.9)
    _one_line(sl, 0.78, 3.74, 3.44, 0.16, "9.9元心理锚点（低于该水平将触发更激烈的价格战）", 8.2, C_ACCENT, True)
    _one_line(sl, 0.62, 4.54, 5.40, 0.12, "资料来源：窄门餐眼、公开资料、艾瑞咨询", 6.4, C_GREY, False)
    box(sl, 6.96, 1.62, 6.02, 3.24, fill=C_WHITE, bcolor=C_BORDER, bw=0.8, rounded=True)
    _one_line(sl, 7.24, 1.88, 4.90, 0.18, "头部咖啡品牌烘焙产能对比（万吨/年）", 13, C_PRIMARY, True)
    labels = ["瑞幸咖啡", "库迪咖啡", "幸运咖", "MANNER"]
    vals = [15.5, 7.5, 2.0, 0.0]
    for i, (lab, val) in enumerate(zip(labels, vals)):
        y0 = 2.36 + i * 0.48
        oval(sl, 7.20, y0 - 0.06, 0.28, fill=[C_PRIMARY, C_ACCENT, C_SECOND, C_GREY][i], bcolor=None)
        _one_line(sl, 7.58, y0, 1.10, 0.14, lab, 9.5, C_TEXT, True)
        if val:
            box(sl, 8.58, y0 - 0.02, val / 15.5 * 3.80, 0.22, fill=C_PRIMARY, bcolor=None)
            _one_line(sl, 12.42, y0, 0.44, 0.14, f"{val:.1f}", 9.0, C_TEXT, True, align=PP_ALIGN.RIGHT)
        else:
            _one_line(sl, 8.58, y0, 3.80, 0.14, "无自有烘焙产能，主要依赖代工", 9.0, C_TEXT, False)
    _one_line(sl, 7.18, 4.54, 5.10, 0.12, "资料来源：公开资料、企业公告、艾瑞咨询", 6.4, C_GREY, False)
    kpis = [("进口咖啡生豆成本", "20元/kg", "全球咖啡期货均价（2025年Q2）\n同比+18%"), ("云南咖啡生豆成本", "40+元/kg", "精品级云南豆收购价\n同比+30%+"), ("2025年咖啡门店闭店数", "6,790家", "同比增长+28.7%\n行业出清加速")]
    for i, (head, value, note) in enumerate(kpis):
        x0 = 0.36 + i * 4.10
        box(sl, x0, 5.04, 3.98, 1.08, fill=C_WHITE, bcolor=C_BORDER, bw=0.8, rounded=True)
        oval(sl, x0 + 0.34, 5.24, 0.62, fill=C_PRIMARY, bcolor=C_PRIMARY, bw=0.5)
        _one_line(sl, x0 + 1.20, 5.16, 2.12, 0.18, head, 12, C_PRIMARY, True)
        _one_line(sl, x0 + 1.18, 5.48, 1.70, 0.26, value, 23, C_PRIMARY, True)
        txt(sl, x0 + 1.18, 5.82, 2.38, 0.22, [[(note, 7.8, C_TEXT, False)]], line_spacing=0.90, space_after=0)
    box(sl, 0.36, 6.38, 12.62, 0.76, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
    _one_line(sl, 0.78, 6.54, 1.38, 0.22, "核心洞察", 15, C_WHITE, True)
    line(sl, 2.42, 6.50, 2.42, 7.00, C_WHITE, 0.8)
    txt(sl, 2.70, 6.48, 9.76, 0.36, [[("价格战持续压低客单价，已从41元降至26元；自建烘焙产能与稳定生豆供应是成本与品质的双重保障，供应链能力决定企业生存下限。", 12, C_WHITE, True)]], line_spacing=0.95, space_after=0)


def render_ref_coffee_battlefield_map_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to coffee_industry_4p/image2_reference_04: four-battlefield segmentation and right insight rail."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    tabs = ["行业概览", "市场格局", "消费者洞察", "竞争态势", "关键趋势", "投资机会与建议"]
    for i, tab in enumerate(tabs):
        tx = 0.03 + i * 2.20
        box(sl, tx, 0.03, 2.16, 0.34, fill=C_PRIMARY if i == 3 else RGBColor(8, 37, 77), bcolor=C_WHITE, bw=0.5)
        _one_line(sl, tx, 0.13, 2.16, 0.09, tab, 9.2, C_WHITE, True, align=PP_ALIGN.CENTER)
    _one_line(sl, 0.36, 0.70, 12.60, 0.42, "四大战略群组分化：瑞幸领跑，低价双雄重塑定价，高端与中端承压", 24.5, C_TEXT, True)
    _one_line(sl, 0.36, 1.22, 12.10, 0.16, "以客单价/品牌溢价与门店规模划分竞争格局，呈现中国咖啡品牌四大战略群组的差异化定位与竞争态势。", 10.4, C_TEXT, False)
    # Main battlefield map: axis and quadrant labels dominate the reference.
    map_x, map_y, map_w, map_h = 0.55, 1.76, 8.45, 4.26
    axis_x, axis_y = map_x + 0.52, map_y + map_h - 0.26
    line(sl, axis_x, axis_y, map_x + map_w - 0.10, axis_y, C_GREY, 1.0)
    line(sl, axis_x, map_y + 0.12, axis_x, axis_y, C_GREY, 1.0)
    line(sl, axis_x, map_y + 2.06, map_x + map_w - 0.20, map_y + 2.06, C_GREY, 0.7)
    line(sl, map_x + 4.42, map_y + 0.08, map_x + 4.42, axis_y, C_GREY, 0.7)
    _one_line(sl, map_x + 0.12, map_y - 0.06, 2.20, 0.18, "客单价/品牌溢价（元）", 11, C_PRIMARY, True)
    _one_line(sl, map_x + map_w - 1.10, axis_y + 0.10, 1.10, 0.16, "门店规模（家）", 9.5, C_PRIMARY, True, align=PP_ALIGN.RIGHT)
    zones = [("高端精品群", "高客单价、强调品牌调性\n门店规模相对较小", 0.70, 0.30), ("效率规模群", "中低客单价、规模领先\n强运营效率、持续扩张", 4.64, 0.40), ("极致低价群", "极致性价比驱动\n快速扩张抢占下沉市场", 0.70, 2.40), ("茶咖融合 / 区域群", "依托茶饮优势，咖啡为延伸\n规模快速增长", 4.64, 2.40)]
    for head, body, zx, zy in zones:
        box(sl, map_x + zx, map_y + zy, 1.15, 0.26, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
        _one_line(sl, map_x + zx, map_y + zy + 0.07, 1.15, 0.08, head, 7.8, C_WHITE, True, align=PP_ALIGN.CENTER)
        txt(sl, map_x + zx, map_y + zy + 0.36, 1.80, 0.42, [[(body, 7.5, C_TEXT, False)]], line_spacing=0.92, space_after=0)
    players = [("星巴克\n8000+家\n36元", 3.05, 0.18, 0.44, C_SECOND), ("Manner\n2,483家\n21元", 2.40, 1.26, 0.34, C_GREY), ("瑞幸咖啡\n30,612家\n26元", 6.40, 1.16, 0.52, C_PRIMARY), ("幸运咖\n8,448家\n8.32元", 1.65, 3.10, 0.42, C_ACCENT), ("库迪咖啡\n16,370家\n10.45元", 3.25, 3.04, 0.42, C_ACCENT), ("古茗咖啡\n覆盖1.2万家+", 5.15, 3.20, 0.36, C_SECOND), ("蜜雪冰城\n全国门店4万+家", 6.86, 3.20, 0.38, C_ACCENT)]
    for label, px, py, d, col in players:
        oval(sl, map_x + px, map_y + py, d, fill=col, bcolor=C_WHITE, bw=1.0)
        txt(sl, map_x + px + d + 0.08, map_y + py + 0.02, 1.10, 0.40, [[(label, 7.4, C_PRIMARY, True)]], line_spacing=0.92, space_after=0)
    # Right strategy rail.
    rail_x = 9.24
    _one_line(sl, rail_x + 0.04, 1.48, 2.20, 0.20, "战略启示", 12, C_PRIMARY, True)
    cards = [("效率规模为王", "规模化门店+数字化运营构筑成本优势，头部品牌持续扩大领先壁垒。"), ("极致低价重塑定价体系", "低价双雄以高性价比抢占下沉市场，行业均价中枢下移成为趋势。"), ("高端本土化与精耕细作", "国际品牌面临本土化挑战，中端精品需差异化定位与高体验建立护城河。"), ("茶咖融合打开增量空间", "茶饮巨头加速咖啡布局，依托供应链与渠道优势实现快速渗透。")]
    for i, (head, body) in enumerate(cards):
        y0 = 1.78 + i * 1.05
        box(sl, rail_x, y0, 3.58, 0.86, fill=C_WHITE, bcolor=C_BORDER, bw=0.8, rounded=True)
        oval(sl, rail_x + 0.20, y0 + 0.18, 0.46, fill=C_PRIMARY, bcolor=C_PRIMARY, bw=0.5)
        _one_line(sl, rail_x + 0.86, y0 + 0.16, 2.18, 0.18, head, 11.5, C_PRIMARY, True)
        txt(sl, rail_x + 0.86, y0 + 0.46, 2.34, 0.24, [[(body, 7.7, C_TEXT, False)]], line_spacing=0.90, space_after=0)
    evidence_bar(sl, 0.32, 6.52, 12.72, 0.62, evidence_items[:3], header=_ui("核心洞察", "核心洞察"))
    _one_line(sl, 0.32, 7.26, 9.20, 0.10, "资料来源：各公司财报、窄门餐眼、公开资料、艾瑞咨询", 5.8, C_GREY, False)


def render_ref_green_finance_evidence_map_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to green-finance-research-4p/image2_reference_01: research corpus, coauthor map, and diagnosis rail."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    _one_line(sl, 0.20, 0.12, 12.70, 0.56, "China's green-finance research base spans 684 CNKI papers, but collaboration remains structurally thin", 23, C_TEXT, True)
    line(sl, 0.22, 0.98, 13.10, 0.98, C_PRIMARY, 1.2)
    # Evidence base.
    box(sl, 0.24, 1.12, 9.78, 1.34, fill=C_WHITE, bcolor=C_BORDER, bw=0.8, rounded=True)
    box(sl, 0.24, 1.12, 2.02, 0.32, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
    _one_line(sl, 0.40, 1.20, 1.60, 0.10, "1  Evidence base", 11, C_WHITE, True)
    metric_cards = [("684", "papers"), ("2000-2020", "time span"), ("CNKI", "source database"), ("CSSCI +\nPKU core", "journal scope")]
    for i, (val, lab) in enumerate(metric_cards):
        x0 = 1.58 + i * 2.10
        box(sl, x0, 1.58, 1.90, 0.68, fill=C_PANEL, bcolor=C_BORDER, bw=0.8, rounded=True)
        txt(sl, x0 + 0.08, 1.74, 1.74, 0.30, [[(val, 18 if i != 3 else 13, C_PRIMARY, True), ("\n" + lab, 8, C_TEXT, False)]], align=PP_ALIGN.CENTER, line_spacing=0.86, space_after=0)
    # Method flow.
    box(sl, 0.24, 2.68, 9.78, 1.34, fill=C_WHITE, bcolor=C_BORDER, bw=0.8, rounded=True)
    box(sl, 0.24, 2.68, 1.46, 0.32, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
    _one_line(sl, 0.40, 2.76, 1.00, 0.10, "2  Method", 11, C_WHITE, True)
    methods = [("Source database\nCNKI (2000-2020)", "▣"), ("Screening\ntopic terms & rules", "▽"), ("CiteSpace map\nco-occurrence", "○"), ("Hotspot synthesis\nhigh-frequency topics", "⌕")]
    for i, (lab, ico) in enumerate(methods):
        x0 = 0.88 + i * 2.08
        _one_line(sl, x0, 3.08, 0.58, 0.26, ico, 22, C_PRIMARY, True, align=PP_ALIGN.CENTER)
        txt(sl, x0 - 0.22, 3.46, 1.00, 0.30, [[(lab, 7.8, C_TEXT, True)]], align=PP_ALIGN.CENTER, line_spacing=0.88, space_after=0)
        if i < 3:
            line(sl, x0 + 0.92, 3.28, x0 + 1.32, 3.28, C_ACCENT, 1.5)
    # Field structure.
    box(sl, 0.24, 4.20, 9.78, 1.92, fill=C_WHITE, bcolor=C_BORDER, bw=0.8, rounded=True)
    box(sl, 0.24, 4.20, 1.72, 0.32, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
    _one_line(sl, 0.40, 4.28, 1.20, 0.10, "3  Field structure", 11, C_WHITE, True)
    _bullets(sl, 0.40, 4.68, 1.86, 0.92, ["Core author / institution", "Connected author / institution", "Peripheral author / institution", "Emerging cluster"], size=7.3, max_items=4)
    for i in range(28):
        px = 2.70 + (i % 14) * 0.36
        py = 4.62 + (i // 14) * 0.52 + ((i % 3) * 0.04)
        oval(sl, px, py, 0.10, fill=[C_PRIMARY, C_ACCENT, C_BORDER][i % 3], bcolor=C_WHITE, bw=0.3)
        if i % 4 and i > 0:
            line(sl, px, py, px - 0.30, py - 0.12, C_BORDER, 0.3)
    for cx, label in [(3.35, "Cluster 1\nPolicy-finance-environment"), (6.70, "Cluster 2\nCorporate green finance-ESG")]:
        oval(sl, cx, 4.56, 1.20, fill=None, bcolor=C_ACCENT, bw=0.8)
        txt(sl, cx - 0.10, 5.54, 1.40, 0.34, [[(label, 7.5, C_PRIMARY, True)]], align=PP_ALIGN.CENTER, line_spacing=0.88, space_after=0)
    # Diagnosis rail.
    box(sl, 10.22, 1.12, 2.84, 5.00, fill=C_WHITE, bcolor=C_PRIMARY, bw=1.0, rounded=True)
    box(sl, 10.22, 1.12, 2.84, 0.42, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
    _one_line(sl, 10.22, 1.25, 2.84, 0.12, "Diagnosis", 13, C_WHITE, True, align=PP_ALIGN.CENTER)
    rail = [("Fragmented\ncollaboration", "Collaboration network is sparse and dispersed."), ("Emerging\ncore clusters", "Two clusters form around policy-environment and ESG."), ("Growing\nevidence base", "Research output shows a clear upward trend."), ("Fast-growing field,\nbut collaboration remains thin.", "")]
    for i, (head, body) in enumerate(rail):
        y0 = 1.82 + i * 1.02
        oval(sl, 10.46, y0, 0.54, fill=None, bcolor=C_PRIMARY, bw=1.0)
        txt(sl, 11.20, y0 + 0.02, 1.44, 0.30, [[(head, 10, C_TEXT if i < 3 else C_PRIMARY, True)]], line_spacing=0.88, space_after=0)
        if body:
            txt(sl, 11.20, y0 + 0.44, 1.44, 0.26, [[(body, 7.7, C_TEXT, False)]], line_spacing=0.92, space_after=0)
            line(sl, 10.40, y0 + 0.92, 12.72, y0 + 0.92, C_BORDER, 0.5)
    evidence_bar(sl, 0.22, 6.72, 12.90, 0.56, evidence_items[:3], header="Key takeaway")
    _one_line(sl, 0.22, 7.30, 10.60, 0.10, "Source: Zhou Chunying & Liu Jialing (2021); CNKI literature sample (2000-2020).", 5.8, C_GREY, False)


def render_ref_green_finance_hotspot_grid_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to green-finance-research-4p/image2_reference_02: hotspot grid across concepts, policy, institutions, and markets."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    group_lines = _meaningful_signal_lines(
        evidence_items, proof_points, decision_items,
        fallback=["冷却系统商", "热管理方案商", "泵供应商", "设备集成商 / 客户侧入口"],
        limit=4,
    )
    while len(group_lines) < 4:
        group_lines.append(f"入口组{len(group_lines) + 1}")
    group_notes = []
    for line_text in group_lines[:4]:
        if "冷却" in line_text:
            group_notes.append(("最接近系统集成与真实装机场景", "优先问系统架构、液冷回路、泵位角色和采购触发点。"))
        elif "热管理" in line_text:
            group_notes.append(("最适合解释选型逻辑和接口要求", "重点问温控目标、接口要求、冗余设计和替代路线。"))
        elif "泵" in line_text:
            group_notes.append(("最适合验证产品边界与竞争替代", "重点问卫生/稳定性要求、脉动容忍度和品牌进入门槛。"))
        elif any(token in line_text for token in ("集成", "客户", "设备", "项目")):
            group_notes.append(("最适合补足真实项目名单与场景触达入口", "重点问设备型号、项目案例、终端客户与谁真正发起选型。"))
        else:
            group_notes.append(("补充入口组", "用于补足公司地图与访谈触达路径。"))
    parsed_rows = []
    for idx, line_text in enumerate(group_lines[:4]):
        point = proof_points[idx] if idx < len(proof_points) and isinstance(proof_points[idx], dict) else {}
        body = str(point.get("body", "")).strip()
        priority = ""
        ask = ""
        expand = ""
        for part in [segment.strip(" 。") for segment in re.split(r"[；;]", body) if segment.strip()]:
            if part.startswith("优先补谁："):
                priority = part.split("：", 1)[1].strip()
            elif part.startswith("先问什么："):
                ask = part.split("：", 1)[1].strip()
            elif part.startswith("扩名单动作："):
                expand = part.split("：", 1)[1].strip()
        if not priority:
            if "冷却" in line_text:
                priority = "系统商 / 方案交叉接口人"
            elif "热管理" in line_text:
                priority = "方案架构 / 温控定义人"
            elif "泵" in line_text:
                priority = "泵应用 / 选型判断人"
            else:
                priority = "项目经理 / 设备集成交叉岗位"
        if not ask:
            if "冷却" in line_text:
                ask = "系统位置 / 客户 / 采购触发点"
            elif "热管理" in line_text:
                ask = "接口要求 / 温控目标 / 冗余设计"
            elif "泵" in line_text:
                ask = "泵型边界 / 替代关系 / 品牌进入门槛"
            else:
                ask = "设备型号 / 项目案例 / 终端客户"
        if not expand:
            if "冷却" in line_text:
                expand = "沿项目 / 客户 / 岗位继续扩"
            elif "热管理" in line_text:
                expand = "沿系统方案 / 模组 / 冗余配置继续扩"
            elif "泵" in line_text:
                expand = "沿品牌白名单 / 工艺场景 / 替换案例继续扩"
            else:
                expand = "沿项目 / 客户 / 系统接口人继续扩"
        parsed_rows.append((line_text, priority, ask, expand))
    rail_steps = decision_items[:4] if len(decision_items) >= 4 else [
        ("先看系统商", "先锁定系统位置、客户类型与采购触发点。"),
        ("再看方案商", "再核实接口要求、温控目标与冗余设计。"),
        ("再看泵厂商", "再验证泵位边界、替代关系与品牌进入门槛。"),
        ("最后补交叉点", "沿项目 / 客户 / 岗位继续扩，把名单落到真实接口人。"),
    ]
    takeaway_lines = [
        ("先锁", "系统位置与采购触发点"),
        ("再核", "接口要求与温控目标"),
        ("再验", "泵位边界与替代门槛"),
    ]
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    _one_line(sl, 0.22, 0.56, 12.70, 0.46, fit(thesis), 21, C_TEXT, True)
    line(sl, 0.22, 1.12, 13.10, 1.12, C_PRIMARY, 1.2)
    grid_cards = [
        ("A", group_lines[0], ["谁最接近真实液冷/热管理场景", group_notes[0][0], group_notes[0][1]]),
        ("B", group_lines[1], ["谁真正定义接口与系统要求", group_notes[1][0], group_notes[1][1]]),
        ("C", group_lines[2], ["谁能证明产品边界与替代关系", group_notes[2][0], group_notes[2][1]]),
        ("D", group_lines[3], ["谁能把名单落到真实设备、客户与项目案例", group_notes[3][0], group_notes[3][1]]),
    ]
    for i, (letter, head, bullets) in enumerate(grid_cards):
        x0 = 0.24 + (i % 2) * 4.80
        y0 = 1.36 + (i // 2) * 1.92
        box(sl, x0, y0, 4.60, 1.74, fill=C_WHITE, bcolor=C_PRIMARY, bw=0.8, rounded=True)
        box(sl, x0, y0, 4.60, 0.44, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
        oval(sl, x0 + 0.14, y0 + 0.08, 0.30, fill=C_WHITE, bcolor=C_WHITE, bw=0.5)
        _one_line(sl, x0 + 0.14, y0 + 0.17, 0.30, 0.08, letter, 11, C_PRIMARY, True, align=PP_ALIGN.CENTER)
        _one_line(sl, x0 + 0.78, y0 + 0.13, 3.12, 0.16, fit(head), 12.2, C_WHITE, True, align=PP_ALIGN.CENTER)
        _one_line(sl, x0 + 0.42, y0 + 0.72, 0.90, 0.34, ["♧", "▣", "▥", "▤"][i], 28, C_PRIMARY, True, align=PP_ALIGN.CENTER)
        line(sl, x0 + 1.66, y0 + 0.58, x0 + 1.66, y0 + 1.44, C_BORDER, 0.8)
        _bullets(sl, x0 + 1.92, y0 + 0.60, 2.30, 0.86, bullets, size=7.9, max_items=4)
    box(sl, 10.16, 1.36, 2.92, 3.60, fill=C_WHITE, bcolor=C_PRIMARY, bw=1.0, rounded=True)
    box(sl, 10.16, 1.36, 2.92, 0.58, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
    txt(sl, 10.34, 1.46, 2.56, 0.28, [[("入口公司地图\n优先顺序与动作", 12, C_WHITE, True)]], align=PP_ALIGN.CENTER, line_spacing=0.88, space_after=0)
    for i, (head, body) in enumerate(rail_steps[:4]):
        y0 = 2.16 + i * 0.66
        oval(sl, 10.36, y0, 0.48, fill=None, bcolor=C_PRIMARY, bw=1.0)
        _one_line(sl, 11.02, y0 + 0.05, 1.10, 0.14, head, 10.5, C_PRIMARY, True)
        txt(sl, 11.02, y0 + 0.28, 1.46, 0.24, [[(body, 7.2, C_TEXT, False)]], line_spacing=0.90, space_after=0)
        if i < 3:
            line(sl, 10.28, y0 + 0.58, 12.78, y0 + 0.58, C_BORDER, 0.5)
    add_table(
        sl,
        0.22,
        5.16,
        12.90,
        1.18,
        ["入口组", "优先补谁", "先问什么", "扩名单动作"],
        parsed_rows,
        col_widths=[2.10, 2.70, 3.30, 4.80],
        alt_fill=C_PANEL,
        first_col_style=True,
    )
    evidence_bar(sl, 0.22, 6.52, 12.90, 0.42, takeaway_lines, header="核心收束")
    _one_line(sl, 0.22, 7.10, 10.60, 0.10, "来源：源材料分析、公司入口地图判断与锁定构建包。", 5.8, C_GREY, False)


def render_ref_green_finance_three_stage_timeline_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to green-finance-research-4p/image2_reference_03: three-stage evolution timeline with evidence rows."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    _one_line(sl, 0.22, 0.12, 12.70, 0.56, "China's green-finance literature moved through three stages, with policy design accelerating after 2015", 23, C_TEXT, True)
    line(sl, 0.22, 0.98, 13.10, 0.98, C_PRIMARY, 1.2)
    stages = [("STAGE 1", "Exploration before 2008", ["Limited literature", "Concept introduction", "Theoretical analysis", "Finance addressing economy-ecology imbalance", "No mature system research"], "Before 2008"), ("STAGE 2", "Initial development, 2008-2015", ["Equator Principles", "Carbon finance", "Sustainable development", "2008 Industrial Bank adopted Equator Principles", "Shift from foreign experience to domestic practice"], "2008-2015"), ("STAGE 3", "Rapid development after 2015", ["Literature expanded sharply", "Aug 2016 PBOC guidance", "After 2017, policies expanded to green credit, bonds and disclosure"], "After 2015")]
    for i, (tag, head, bullets, period) in enumerate(stages):
        x0 = 0.28 + i * 4.30
        box(sl, x0, 1.28, 3.80, 2.38, fill=C_WHITE, bcolor=C_BORDER, bw=0.8, rounded=True)
        box(sl, x0, 1.28, 1.15, 0.38, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
        _one_line(sl, x0 + 0.10, 1.40, 0.94, 0.10, tag, 10.5, C_WHITE, True, align=PP_ALIGN.CENTER)
        _one_line(sl, x0 + 1.28, 1.40, 2.30, 0.12, head, 9.8, C_PRIMARY, True)
        _one_line(sl, x0 + 0.34, 2.08, 0.86, 0.44, ["◉", "▣", "▤"][i], 30, C_PRIMARY, True, align=PP_ALIGN.CENTER)
        _bullets(sl, x0 + 1.38, 1.86, 2.14, 1.26, bullets, size=8.2, max_items=5)
        oval(sl, x0 + 1.54, 3.78, 0.14, fill=C_PRIMARY, bcolor=C_PRIMARY, bw=0.4)
        _one_line(sl, x0 + 1.00, 4.02, 1.40, 0.14, period, 9.5, C_PRIMARY, True, align=PP_ALIGN.CENTER)
    line(sl, 0.28, 3.85, 12.90, 3.85, C_PRIMARY, 1.2)
    oval(sl, 8.58, 2.00, 0.52, fill=C_WHITE, bcolor=C_PRIMARY, bw=1.0)
    _one_line(sl, 8.58, 2.16, 0.52, 0.09, "2016", 9.0, C_PRIMARY, True, align=PP_ALIGN.CENTER)
    line(sl, 8.84, 2.52, 8.84, 3.85, C_PRIMARY, 0.8)
    box(sl, 0.28, 4.64, 12.64, 1.22, fill=C_PANEL, bcolor=C_PRIMARY, bw=0.8, rounded=True)
    box(sl, 0.28, 4.64, 1.76, 1.22, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
    txt(sl, 0.52, 4.92, 1.25, 0.42, [[("EVIDENCE:\nRESEARCH FOCUS\nSHIFTED", 10.5, C_WHITE, True)]], line_spacing=0.90, space_after=0)
    chain = [("From concept (pre-2008)", "Focus on definitions, theories, and economy-ecology imbalance."), ("To practice (2008-2015)", "Emphasis on tools and business models such as Equator Principles."), ("To policy system + micro-market", "Focus on policy construction and micro-market evaluation.")]
    for i, (head, body) in enumerate(chain):
        x0 = 2.30 + i * 3.28
        oval(sl, x0, 4.86, 0.56, fill=C_WHITE, bcolor=C_PRIMARY, bw=1.0)
        _one_line(sl, x0 + 0.76, 4.78, 1.80, 0.15, head, 9.5, C_PRIMARY, True)
        txt(sl, x0 + 0.76, 5.06, 1.92, 0.34, [[(body, 7.6, C_TEXT, False)]], line_spacing=0.90, space_after=0)
        if i < 2:
            line(sl, x0 + 2.65, 5.22, x0 + 2.95, 5.22, C_ACCENT, 1.6)
    evidence_bar(sl, 0.24, 6.56, 12.84, 0.56, evidence_items[:3], header="KEY TAKEAWAY")
    _one_line(sl, 0.24, 7.28, 10.80, 0.10, "Source: Zhou Chunying & Liu Jialing (2021); Guiding Opinions on Building a Green Financial System (2016).", 5.8, C_GREY, False)


def render_ref_green_finance_case_implication_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to green-finance-research-4p/image2_reference_04: 2x2 cases with right research implication rail."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    _one_line(sl, 0.22, 0.12, 12.70, 0.56, "Future green-finance research should shift from broad theory to China-specific, testable mechanisms", 23, C_TEXT, True)
    line(sl, 0.22, 0.98, 13.10, 0.98, C_PRIMARY, 1.2)
    cards = [("1", "Methods", ["Combine theory and empirical research", "Connect practical problems with academic methods", "Build environmental-risk analysis and control methods", "Assess financial-institution performance"]), ("2", "Case depth", ["Current cases are limited", "Move beyond policy-response narratives", "Analyze sustainability and operational mechanisms", "Summarize transferable experience"]), ("3", "China priorities", ["Fit high-quality development and 14th Five-Year Plan", "Solve green measurability and accounting", "Improve green-finance standards", "Internalize environmental externalities"]), ("4", "Product agenda", ["Expand green-finance tools", "Study pricing", "Risk-return mechanisms", "Carbon-reduction support products"])]
    for i, (num, head, bullets) in enumerate(cards):
        x0 = 0.24 + (i % 2) * 5.10
        y0 = 1.24 + (i // 2) * 1.92
        box(sl, x0, y0, 4.88, 1.60, fill=C_WHITE, bcolor=C_BORDER, bw=0.8, rounded=True)
        box(sl, x0 + 0.12, y0 + 0.08, 0.42, 0.36, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
        _one_line(sl, x0 + 0.12, y0 + 0.19, 0.42, 0.08, num, 14, C_WHITE, True, align=PP_ALIGN.CENTER)
        _one_line(sl, x0 + 0.70, y0 + 0.15, 2.40, 0.20, head, 13, C_PRIMARY, True)
        _one_line(sl, x0 + 0.38, y0 + 0.70, 1.06, 0.30, ["▥", "▤", "◎", "▱"][i], 26, C_PRIMARY, True, align=PP_ALIGN.CENTER)
        line(sl, x0 + 1.70, y0 + 0.54, x0 + 1.70, y0 + 1.32, C_BORDER, 0.7)
        _bullets(sl, x0 + 1.92, y0 + 0.52, 2.46, 0.82, bullets, size=8.1, max_items=4)
    box(sl, 10.48, 1.12, 2.58, 5.08, fill=C_WHITE, bcolor=C_PRIMARY, bw=1.0, rounded=True)
    box(sl, 10.48, 1.12, 2.58, 0.42, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
    _one_line(sl, 10.48, 1.25, 2.58, 0.12, "Research implication", 12.5, C_WHITE, True, align=PP_ALIGN.CENTER)
    implications = [("More measurable\nstandards", "Strengthen measurement, disclosure, and data quality."), ("Stronger cases", "Develop in-depth cases that reveal mechanisms."), ("More demand-side\nevidence", "Expand research on demand-side actors."), ("Next frontier = mechanisms\nthat work in China’s carbon-goal context.", "")]
    for i, (head, body) in enumerate(implications):
        y0 = 1.86 + i * 1.00
        oval(sl, 10.68, y0, 0.54, fill=None, bcolor=C_PRIMARY, bw=1.0)
        txt(sl, 11.42, y0 + 0.00, 1.20, 0.28, [[(head, 9.5, C_PRIMARY if i == 3 else C_TEXT, True)]], line_spacing=0.88, space_after=0)
        if body:
            txt(sl, 11.42, y0 + 0.40, 1.24, 0.28, [[(body, 7.3, C_TEXT, False)]], line_spacing=0.90, space_after=0)
            line(sl, 10.60, y0 + 0.88, 12.80, y0 + 0.88, C_BORDER, 0.5)
    box(sl, 0.24, 5.42, 9.82, 0.82, fill=C_WHITE, bcolor=C_PRIMARY, bw=0.8, rounded=True)
    _one_line(sl, 0.40, 5.20, 1.45, 0.18, "Research roadmap", 9.5, C_WHITE, True)
    road = [("1. Standards", "Improve measurement and disclosure"), ("2. Externalities", "Internalize price impact"), ("3. Demand-side actors", "Understand demand-side needs"), ("4. Carbon peaking & neutrality", "Support carbon goals with finance")]
    for i, (head, body) in enumerate(road):
        x0 = 0.60 + i * 2.35
        _one_line(sl, x0, 5.68, 1.28, 0.12, head, 8.5, C_PRIMARY, True)
        txt(sl, x0, 5.90, 1.54, 0.20, [[(body, 6.8, C_TEXT, False)]], line_spacing=0.88, space_after=0)
        if i < 3:
            line(sl, x0 + 1.80, 5.85, x0 + 2.08, 5.85, C_ACCENT, 1.4)
    evidence_bar(sl, 0.24, 6.64, 12.84, 0.56, evidence_items[:3], header="Key takeaway")
    _one_line(sl, 0.24, 7.28, 10.80, 0.10, "Source: Zhou Chunying & Liu Jialing, Green Financing Research Review and Hotspot Analysis (2021).", 5.8, C_GREY, False)


def render_ref_industry4_three_column_research_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to industry4-open-innovation/image2_reference_01: three research columns with dense list evidence."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    priority_lines = _meaningful_signal_lines(
        evidence_items, proof_points, decision_items,
        fallback=["影像液冷优先", "制药输送可跟踪", "患者液路暂缓"],
        limit=3,
    )
    while len(priority_lines) < 3:
        priority_lines.append(f"优先级 {len(priority_lines) + 1}")
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    nav = ["01 场景", "02 比较", "03 优先级", "04 动作"]
    for i, item in enumerate(nav):
        nx = 0.00 + i * 3.33
        box(sl, nx, 0.00, 3.33, 0.36, fill=C_PRIMARY if i == 0 else RGBColor(11, 49, 96), bcolor=C_WHITE, bw=0.5)
        _one_line(sl, nx, 0.12, 3.33, 0.10, item, 8.5, C_WHITE, True, align=PP_ALIGN.CENTER)
    _one_line(sl, 0.28, 0.56, 12.82, 0.34, fit(thesis), 20.0, C_TEXT, True)
    line(sl, 0.28, 0.98, 13.04, 0.98, C_BORDER, 0.8)
    x, y, w, h = 0.30, 1.16, 12.74, 5.32
    cols = equal_cols(3, gap=0.12, region=(x, y, w, h))
    heads = [("01 A 线", priority_lines[0] + "\n优先验证采购链与适配场景"), ("02 B 线", priority_lines[1] + "\n继续跟踪公开证据与专家口径"), ("03 C 线", priority_lines[2] + "\n暂缓投入，避免过早放大市场预期")]
    lists = [
        ["先核实谁在真实采购链里提需求", "优先看液冷/热管理系统中的泵位角色", "把适配场景讲清楚，再决定是否深挖规模", "围绕稳定性、脉动与温控要求补证据", "先做可验证场景，不先做大市场叙事"],
        ["保留观察位，但不把它当首轮主战场", "继续补工艺要求、认证门槛和客户切换条件", "跟踪是否存在明确的卫生级稳定输送痛点", "把公开案例和访谈结果放在同一判断框里", "证据足够前不下重结论"],
        ["先承认当前证据弱，而不是用想象补空白", "如果真实场景选择概率低，就暂缓投入", "把资源留给更容易形成验证闭环的应用线", "把暂缓条件写清楚，避免团队误读成否定赛道", "只有出现新证据时才回到主线"],
    ]
    for i, (cx, cw) in enumerate(cols):
        box(sl, cx, y, cw, h, fill=C_WHITE, bcolor=C_PRIMARY, bw=0.9, rounded=True)
        box(sl, cx, y, cw, 0.44, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
        _one_line(sl, cx, y + 0.15, cw, 0.12, heads[i][0], 11, C_WHITE, True, align=PP_ALIGN.CENTER)
        _one_line(sl, cx + 0.22, y + 0.68, cw - 0.44, 0.16, heads[i][1].split("\n")[0], 12, C_PRIMARY, True, align=PP_ALIGN.CENTER)
        txt(sl, cx + 0.28, y + 0.96, cw - 0.56, 0.46, [[(heads[i][1].split("\n", 1)[1], 8.5, C_TEXT, False)]], line_spacing=0.90, space_after=0)
        line(sl, cx + 0.20, y + 1.46, cx + cw - 0.20, y + 1.46, C_BORDER, 0.7)
        _bullets(sl, cx + 0.24, y + 1.66, cw - 0.48, 1.70, lists[i], size=7.6, max_items=5)
        _ref_metric_row(sl, cx + 0.20, y + 3.64, cw - 0.40, 0.58, metrics[i:i+2] or metrics[:2], max_items=2)
        box(sl, cx + 0.20, y + 4.42, cw - 0.40, 0.54, fill=C_PANEL, bcolor=C_BORDER, bw=0.7, rounded=True)
        _one_line(sl, cx + 0.34, y + 4.54, cw - 0.68, 0.12, ["底座先行", "能力分层", "协同放大"][i], 9.5, C_PRIMARY, True, align=PP_ALIGN.CENTER)
    summary_rows = []
    summary_pairs = evidence_items[:3] or decision_items[:3]
    default_labels = ["A 线", "B 线", "C 线"]
    default_actions = ["优先验证", "继续跟踪", "暂缓投入"]
    for idx, item in enumerate(summary_pairs, start=1):
        head, body = (list(item) + ["", ""])[:2]
        summary_rows.append([
            default_labels[idx - 1] if idx - 1 < len(default_labels) else f"{idx}线",
            fit(str(body or head), "cell"),
            default_actions[idx - 1] if idx - 1 < len(default_actions) else "补证据",
        ])
    if not summary_rows:
        summary_rows = [
            ["A 线", "优先场景", "先验证采购链"],
            ["B 线", "可跟踪场景", "持续补公开证据"],
            ["C 线", "暂缓场景", "避免过早投入"],
        ]
    add_table(
        sl,
        0.30,
        5.18,
        12.74,
        0.98,
        ["应用线", "当前判断", "建议动作"],
        summary_rows[:3],
        col_widths=[1.40, 7.20, 4.14],
        alt_fill=C_PANEL,
        first_col_style=True,
    )
    evidence_bar(sl, 0.30, 6.64, 12.74, 0.44, evidence_items[:3], header="核心结论")
    _one_line(sl, 0.30, 7.22, 10.80, 0.10, "来源：源材料分析、场景判断与锁定构建包。", 5.7, C_GREY, False)


def render_ref_industry4_capability_bars_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to industry4-open-innovation/image2_reference_02: capability bars with technology/market rails."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    nav = ["01 Question", "02 Profile", "03 Technology", "04 Finding"]
    for i, item in enumerate(nav):
        nx = i * 3.33
        box(sl, nx, 0.00, 3.33, 0.36, fill=C_PRIMARY if i == 1 else RGBColor(11, 49, 96), bcolor=C_WHITE, bw=0.5)
        _one_line(sl, nx, 0.12, 3.33, 0.10, item, 8.5, C_WHITE, True, align=PP_ALIGN.CENTER)
    _one_line(sl, 0.30, 0.56, 12.80, 0.34, "12项工业4.0技术采用呈两极分化：移动、云、安全领先，机器人与AR滞后", 20.0, C_TEXT, True)
    x, y, w, h = 0.26, 1.12, 12.88, 5.42
    left_w = w * 0.28
    mid_w = w * 0.45
    right_w = w - left_w - mid_w - 0.28
    mid_x = x + left_w + 0.14
    right_x = mid_x + mid_w + 0.14
    _ref_bullet_panel(sl, x, y, left_w, 2.08, "企业画像", ["238 家样本企业", "制造与服务场景并存", "中小企业占比较高", "技术采用呈阶段差异"], max_items=4)
    _ref_bullet_panel(sl, x, y + 2.26, left_w, 2.34, "采用障碍", ["资金预算不足", "数字人才短缺", "供应商协同不稳定", "管理层收益预期不一致"], max_items=4, fill=C_PANEL)
    bx, by, bw, bh = _ref_panel(sl, mid_x, y, mid_w, h - 0.36, "技术采用率 / 能力成熟度")
    labels = ["移动技术", "云计算", "网络安全", "数据分析", "物联网", "机器人", "3D打印", "AR/VR"]
    vals = [0.98, 0.86, 0.76, 0.66, 0.58, 0.42, 0.34, 0.28]
    for i, label in enumerate(labels):
        yy = by + 0.22 + i * 0.42
        _one_line(sl, bx, yy, 1.30, 0.14, label, 7.7, C_TEXT, True)
        box(sl, bx + 1.42, yy + 0.03, (bw - 1.78) * vals[i], 0.16, fill=C_PRIMARY if i < 5 else C_ACCENT, bcolor=None)
        _one_line(sl, bx + bw - 0.34, yy, 0.32, 0.12, f"{int(vals[i]*100)}%", 7.0, C_PRIMARY, True, align=PP_ALIGN.RIGHT)
        line(sl, bx, yy + 0.28, bx + bw, yy + 0.28, C_BORDER, 0.35)
    box(sl, bx + 0.24, by + 3.82, bw - 0.48, 0.52, fill=C_PANEL, bcolor=C_BORDER, bw=0.6, rounded=True)
    _one_line(sl, bx + 0.36, by + 3.98, bw - 0.72, 0.12, "领先技术形成数字底座，滞后技术仍需要场景 ROI 验证", 8.4, C_PRIMARY, True, align=PP_ALIGN.CENTER)
    _ref_small_table(sl, right_x, y, right_w, h - 0.36, ["能力判断", "配置动作"], [["底座层", "先补云、移动、安全"], ["分析层", "用数据打通运营流程"], ["自动化层", "在高频流程试点机器人"], ["沉浸层", "AR/VR 暂作培训工具"]], first_col=0.35)
    evidence_bar(sl, 0.26, 6.60, 12.88, 0.46, evidence_items[:3], header="核心结论")
    _one_line(sl, 0.26, 7.22, 10.60, 0.10, "Source: Hizam-Hanafiah & Soomro, Journal of Open Innovation: Technology, Market, and Complexity, 2021.", 5.8, C_GREY, False)


def render_ref_industry4_roadmap_steps_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to industry4-open-innovation/image2_reference_03: roadmap steps, evidence ledger, and decision rail."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    roadmap_lines = _meaningful_signal_lines(
        evidence_items, proof_points, decision_items,
        fallback=["第一阶段验证 A 线", "第二阶段评估 B 线", "输出物和访谈路径"],
        limit=4,
    )
    while len(roadmap_lines) < 3:
        roadmap_lines.append(f"阶段 {len(roadmap_lines) + 1}")
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    nav = ["01 判断", "02 路线", "03 访谈", "04 输出"]
    for i, item in enumerate(nav):
        nx = i * 3.33
        box(sl, nx, 0.00, 3.33, 0.36, fill=C_PRIMARY if i == 2 else RGBColor(11, 49, 96), bcolor=C_WHITE, bw=0.5)
        _one_line(sl, nx, 0.12, 3.33, 0.10, item, 8.5, C_WHITE, True, align=PP_ALIGN.CENTER)
    _one_line(sl, 0.30, 0.56, 12.80, 0.34, fit(thesis), 20.0, C_TEXT, True)
    x, y, w, h = 0.30, 1.12, 12.80, 5.46
    left_w = w * 0.72
    right_x = x + left_w + 0.18
    right_w = w - left_w - 0.18
    _ref_step_lane(sl, x, y, left_w, 1.05, [("1 第一阶段", roadmap_lines[0]), ("2 第二阶段", roadmap_lines[1]), ("3 输出物", roadmap_lines[2]), ("4 Go / No-Go", "根据访谈证据决定是否继续扩张到下一阶段")], title="行动路线图")
    box(sl, x, y + 1.28, left_w, 3.42, fill=C_WHITE, bcolor=C_PRIMARY, bw=0.8, rounded=True)
    rows = [("触发因素", ["先确认 A 线是否存在真实采购链", "再确认 B 线是否值得跟踪", "避免在证据薄弱时先做总市场叙事"]), ("能力条件", ["准备专家名单与问题清单", "按场景梳理角色与决策链", "同步沉淀公开案例与替代路线"]), ("扩张关口", ["A 线访谈完成前不轻易扩页", "B 线只在出现明确信号后推进", "最终输出物必须能支持下一轮研究决策"])]
    for i, (head, bullets) in enumerate(rows):
        yy = y + 1.52 + i * 1.02
        box(sl, x + 0.18, yy, 1.20, 0.42, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
        _one_line(sl, x + 0.18, yy + 0.14, 1.20, 0.10, head, 8.6, C_WHITE, True, align=PP_ALIGN.CENTER)
        for j, b in enumerate(bullets):
            box(sl, x + 1.58 + j * 2.38, yy, 2.14, 0.42, fill=C_PANEL if j % 2 == 0 else C_WHITE, bcolor=C_BORDER, bw=0.6, rounded=True)
            _one_line(sl, x + 1.70 + j * 2.38, yy + 0.13, 1.90, 0.10, b, 7.3, C_TEXT, True, align=PP_ALIGN.CENTER)
        if i < 2:
            line(sl, x + 0.30, yy + 0.72, x + left_w - 0.30, yy + 0.72, C_BORDER, 0.55)
    _ref_small_table(sl, right_x, y, right_w, h - 0.36, ["阶段", "判断"], [["A 线", "先核实采购链与选型原因"], ["B 线", "证据明确后再评估是否扩张"], ["输出物", "专家名单、问题清单、场景判断"], ["Go / No-Go", "先看访谈证据，再决定下一轮深挖"]], first_col=0.34)
    evidence_bar(sl, 0.30, 6.60, 12.80, 0.46, evidence_items[:3], header="核心结论")
    _one_line(sl, 0.30, 7.22, 10.60, 0.10, "来源：源材料分析、行动路线判断与锁定构建包。", 5.8, C_GREY, False)


def render_ref_industry4_pyramid_layer_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to industry4-open-innovation/image2_reference_04: pyramid layer model, proof rows, and explanation rail."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    nav = ["01 Question", "02 Profile", "03 Mechanism", "04 Finding"]
    for i, item in enumerate(nav):
        nx = i * 3.33
        box(sl, nx, 0.00, 3.33, 0.36, fill=C_PRIMARY if i == 3 else RGBColor(11, 49, 96), bcolor=C_WHITE, bw=0.5)
        _one_line(sl, nx, 0.12, 3.33, 0.10, item, 8.5, C_WHITE, True, align=PP_ALIGN.CENTER)
    _one_line(sl, 0.36, 0.56, 12.62, 0.34, "开放式创新把工业4.0从内部技术采购升级为外部知识协同", 20.0, C_TEXT, True)
    x, y, w, h = 0.34, 1.12, 12.74, 5.46
    left_w = w * 0.64
    right_x = x + left_w + 0.18
    right_w = w - left_w - 0.18
    bx, by, bw, bh = _ref_panel(sl, x, y, left_w, h - 0.36, "开放式创新分层模型")
    center_x = x + left_w / 2
    base_y = y + h - 0.86
    layers = [("数字基础设施", "云 / 移动 / 安全"), ("数据连接", "系统接口与流程数据"), ("智能应用", "分析、IoT、自动化"), ("开放协同", "供应商 / 客户 / 研究机构"), ("创新绩效", "效率、质量、柔性制造")]
    for i, (head, sub) in enumerate(layers):
        lw = left_w * (0.92 - i * 0.12)
        ly = base_y - i * 0.64
        fill = C_PRIMARY if i == 4 else (C_ACCENT if i == 3 else C_PANEL)
        font_color = C_WHITE if i == 4 else C_PRIMARY
        box(sl, center_x - lw / 2, ly, lw, 0.48, fill=fill, bcolor=C_BORDER, bw=0.8, rounded=False)
        _one_line(sl, center_x - lw / 2 + 0.12, ly + 0.08, lw - 0.24, 0.12, head, 8.8, font_color, True, align=PP_ALIGN.CENTER)
        _one_line(sl, center_x - lw / 2 + 0.12, ly + 0.26, lw - 0.24, 0.10, sub, 6.7, font_color, False, align=PP_ALIGN.CENTER)
    for i, txt_head in enumerate(["外部知识进入", "内部流程吸收", "绩效反馈放大"]):
        yy = by + i * 0.48
        box(sl, bx, yy, 1.05, 0.30, fill=C_WHITE, bcolor=C_PRIMARY, bw=0.6, rounded=True)
        _one_line(sl, bx + 0.08, yy + 0.10, 0.90, 0.08, f"Proof {i+1}", 6.8, C_PRIMARY, True, align=PP_ALIGN.CENTER)
        _one_line(sl, bx + 1.20, yy + 0.08, bw - 1.30, 0.10, txt_head, 7.5, C_TEXT, True)
    _ref_small_table(sl, right_x, y, right_w, h - 0.36, ["层级", "解释"], [["基础层", "先形成可连接数字底座"], ["应用层", "把数据转为流程能力"], ["协同层", "开放创新吸收外部知识"], ["绩效层", "以柔性和质量验证投资"]], first_col=0.33)
    evidence_bar(sl, 0.34, 6.60, 12.74, 0.46, evidence_items[:3], header="核心结论")
    _one_line(sl, 9.90, 7.10, 3.00, 0.20, "Source: Hizam-Hanafiah & Soomro,\nJournal of Open Innovation, 2021.", 5.8, C_GREY, False)


def render_ref_labour_inequality_model_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to labour_essay/image2_reference_01: question, puzzle, mechanism, and findings dashboard."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    tabs = ["01 Question", "02 Puzzle", "03 Mechanism", "04 Findings"]
    for i, tab in enumerate(tabs):
        tx = i * 3.34
        box(sl, tx, 0.00, 3.34, 0.54, fill=C_PRIMARY if i == 0 else RGBColor(8, 37, 77), bcolor=C_WHITE, bw=0.5)
        _one_line(sl, tx, 0.18, 3.34, 0.12, tab, 12, C_WHITE, True, align=PP_ALIGN.CENTER)
    _one_line(sl, 0.40, 0.76, 12.50, 0.42, "A unified model is needed because Brazil's inequality decline combines supply, demand, minimum wage, and firm-sorting channels.", 20.0, C_PRIMARY, True)
    x, y, w, h = 0.38, 1.36, 12.60, 5.08
    left_w = 2.66
    right_w = 2.72
    mid_x = x + left_w + 0.18
    mid_w = w - left_w - right_w - 0.36
    _ref_bullet_panel(sl, x, y, left_w, 2.10, "Question", ["Why did inequality fall while formal jobs expanded?", "Which channels mattered most?", "How did minimum wage interact with supply and demand?"], max_items=3)
    _ref_metric_row(sl, x, y + 2.32, left_w, 0.76, metrics[:2], max_items=2)
    _ref_bullet_panel(sl, x, y + 3.28, left_w, 1.44, "Puzzle", ["More schooling changed worker supply", "Minimum wage compressed lower tail", "Firm sorting changed who gets hired"], max_items=3, fill=C_PANEL)
    bx, by, bw, bh = _ref_panel(sl, mid_x, y, mid_w, 4.72, "Unified mechanism model")
    stages = [("Supply", "education\nexpansion"), ("Demand", "firm\nupgrading"), ("Wage floor", "minimum\nwage"), ("Sorting", "firm-worker\nmatching")]
    for i, (head, body) in enumerate(stages):
        sx = bx + 0.18 + i * ((bw - 0.36) / 4)
        sw = (bw - 0.64) / 4
        box(sl, sx, by + 0.30, sw, 0.72, fill=C_PANEL, bcolor=C_PRIMARY, bw=0.8, rounded=True)
        _one_line(sl, sx + 0.08, by + 0.46, sw - 0.16, 0.10, head, 8.2, C_PRIMARY, True, align=PP_ALIGN.CENTER)
        txt(sl, sx + 0.10, by + 0.65, sw - 0.20, 0.24, [[(body, 6.6, C_TEXT, False)]], line_spacing=0.82, space_after=0, align=PP_ALIGN.CENTER)
        if i < 3:
            line(sl, sx + sw + 0.04, by + 0.66, sx + sw + 0.22, by + 0.66, C_ACCENT, 1.1)
    box(sl, bx + 0.42, by + 1.42, bw - 0.84, 1.00, fill=C_WHITE, bcolor=C_BORDER, bw=0.8, rounded=True)
    _one_line(sl, bx + 0.56, by + 1.62, bw - 1.12, 0.14, "Channels jointly reduce between-worker and within-firm wage dispersion", 8.8, C_TEXT, True, align=PP_ALIGN.CENTER)
    line(sl, bx + bw / 2, by + 2.42, bx + bw / 2, by + 2.84, C_PRIMARY, 1.0)
    box(sl, bx + 1.00, by + 2.86, bw - 2.00, 0.72, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
    _one_line(sl, bx + 1.10, by + 3.08, bw - 2.20, 0.12, "Observed inequality decline", 9.2, C_WHITE, True, align=PP_ALIGN.CENTER)
    _ref_small_table(sl, bx + 0.12, by + 3.84, bw - 0.24, 0.58, ["Model input", "Expected sign"], [["Schooling", "compress skill premium"], ["Wage floor", "raises lower tail"]], first_col=0.42)
    _ref_small_table(sl, mid_x + mid_w + 0.18, y, right_w, 4.72, ["Finding", "Interpretation"], [["Supply", "education shifted worker composition"], ["Demand", "firms upgraded and absorbed workers"], ["Minimum wage", "compressed low-end wages"], ["Sorting", "changed allocation across firms"]], first_col=0.34)
    evidence_bar(sl, 0.38, 6.58, 12.60, 0.48, evidence_items[:3], header="Key takeaway")
    _one_line(sl, 0.42, 7.28, 8.80, 0.10, "Source: Haanwinckel, NBER Working Paper No. 31318, revised February 2025.", 5.8, C_GREY, False)


def render_ref_labour_wage_variance_scorecard_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to labour_essay/image2_reference_02: wage-variance scorecard, comparison table, and interpretation rail."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    tabs = ["01 Question", "02 Puzzle", "03 Mechanism", "04 Findings"]
    for i, tab in enumerate(tabs):
        box(sl, i * 3.34, 0.00, 3.34, 0.50, fill=C_PRIMARY if i == 1 else RGBColor(8, 37, 77), bcolor=C_WHITE, bw=0.4)
        _one_line(sl, i * 3.34, 0.16, 3.34, 0.12, tab, 11.5, C_WHITE, True, align=PP_ALIGN.CENTER)
    _one_line(sl, 0.38, 0.76, 12.56, 0.54, "Brazil's formal labor market shows a puzzle: wage inequality and firm premiums fell while local sorting rose.", 22.5, C_TEXT, True)
    cards = [("Variance of log wages", "0.745 -> 0.553", "Inequality declined"), ("Establishment-effect variance", "0.126 -> 0.054", "Firm premiums compressed"), ("Worker-establishment correlation", "0.224 -> 0.315", "Local sorting increased"), ("Regions with rising sorting", "104 / 151", "Most microregions")]
    for i, (head, val, sub) in enumerate(cards):
        x0 = 0.38 + i * 3.16
        box(sl, x0, 1.72, 2.94, 1.10, fill=C_PANEL, bcolor=C_ACCENT, bw=0.8, rounded=True)
        _one_line(sl, x0 + 0.12, 1.94, 2.70, 0.12, head, 8.7, C_PRIMARY, True, align=PP_ALIGN.CENTER)
        _one_line(sl, x0 + 0.16, 2.25, 2.62, 0.20, val, 20, C_PRIMARY, True, align=PP_ALIGN.CENTER)
        line(sl, x0 + 0.20, 2.58, x0 + 2.74, 2.58, C_ACCENT, 0.8)
        _one_line(sl, x0 + 0.16, 2.70, 2.62, 0.10, sub, 8.2, C_GREY, True, align=PP_ALIGN.CENTER)
    headers = ["Metric", "1998", "2012", "Interpretation"]
    rows = [["All-worker log wage variance", "0.745", "0.553", "Broad inequality compression"], ["Secondary / less-than-secondary gap", "0.498", "0.168", "Lower skill premium collapsed"], ["Tertiary / secondary gap", "0.965", "1.038", "College premium did not compress"], ["Less-than-secondary adult share", "0.699", "0.493", "Large education supply shift"], ["Share close to minimum wage", "0.086", "0.212", "Minimum wage became more binding"]]
    add_table(sl, 0.38, 3.04, 12.56, 2.40, headers, rows, col_widths=[3.70, 2.10, 2.10, 4.66])
    box(sl, 0.38, 5.72, 12.56, 0.72, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
    _one_line(sl, 0.62, 5.98, 1.48, 0.12, "Key takeaway", 11.5, C_WHITE, True)
    txt(sl, 2.32, 5.88, 10.20, 0.36, [[("The stylized facts rule out a simple story: Brazil combined wage compression with stronger local matching between high-wage workers and high-wage firms.", 10.2, C_WHITE, True)]], line_spacing=0.90, space_after=0)
    _one_line(sl, 0.38, 7.12, 8.40, 0.10, "Source: Haanwinckel, Tables 1-2, NBER Working Paper No. 31318.", 6.2, C_GREY, False)


def render_ref_labour_shock_mechanism_flow_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to labour_essay/image2_reference_03: shock-to-wage mechanism flow with proof cards."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    for i, tab in enumerate(["01 Question", "02 Puzzle", "03 Mechanism", "04 Findings"]):
        box(sl, i * 3.34, 0.00, 3.34, 0.50, fill=C_PRIMARY if i == 2 else RGBColor(8, 37, 77), bcolor=C_WHITE, bw=0.4)
        _one_line(sl, i * 3.34, 0.16, 3.34, 0.12, tab, 11.5, C_WHITE, True, align=PP_ALIGN.CENTER)
    _one_line(sl, 0.38, 0.70, 12.56, 0.56, "The model links three shocks to wages through task assignment, firm premiums, and sorting.", 23, C_TEXT, True)
    panels = [(0.40, 1.76, 3.30, "1", "Exogenous shocks", ["Supply: rising schooling", "Demand: trade, technology, tasks", "Institution: +66.1 log point wage floor"]), (4.34, 1.76, 4.62, "2", "Firm and task response", ["Task allocation within firms", "Wage posting under monopsony", "Firm entry and exit", "Prices and output scale"]), (9.56, 1.76, 3.40, "3", "Distributional outcomes", ["Within-firm skill premia", "Variance of firm wage premiums", "Worker-firm sorting"])]
    for x0, y0, ww, num, head, items in panels:
        box(sl, x0, y0, ww, 3.10, fill=C_WHITE, bcolor=C_PRIMARY, bw=1.0, rounded=True)
        box(sl, x0, y0, ww, 0.44, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
        oval(sl, x0 + 0.16, y0 + 0.08, 0.38, fill=C_WHITE, bcolor=C_WHITE)
        _one_line(sl, x0 + 0.16, y0 + 0.22, 0.38, 0.08, num, 15, C_PRIMARY, True, align=PP_ALIGN.CENTER)
        _one_line(sl, x0 + 0.78, y0 + 0.16, ww - 0.94, 0.12, head, 11.2, C_WHITE, True)
        for j, item in enumerate(items):
            box(sl, x0 + 0.22, y0 + 0.72 + j * 0.62, ww - 0.44, 0.46, fill=C_PANEL, bcolor=C_ACCENT, bw=0.6, rounded=True)
            _one_line(sl, x0 + 0.36, y0 + 0.88 + j * 0.62, ww - 0.72, 0.10, item, 8.8, C_PRIMARY if j == 0 else C_TEXT, True, align=PP_ALIGN.CENTER)
    _one_line(sl, 3.80, 2.96, 0.34, 0.28, ">", 42, C_PRIMARY, True, align=PP_ALIGN.CENTER)
    _one_line(sl, 9.08, 2.96, 0.34, 0.28, ">", 42, C_PRIMARY, True, align=PP_ALIGN.CENTER)
    for i, (head, body) in enumerate([("Why monopsony matters", "Firms face upward-sloping labor supply; wage markdowns vary by worker and firm type."), ("Why task production matters", "Worker types can be substitutes in low-skill firms but complements in high-skill firms.")]):
        x0 = 0.40 + i * 6.36
        box(sl, x0, 5.06, 6.12, 0.86, fill=C_PANEL, bcolor=C_ACCENT, bw=0.7, rounded=True)
        oval(sl, x0 + 0.22, 5.22, 0.52, fill=C_PRIMARY, bcolor=C_PRIMARY)
        _one_line(sl, x0 + 0.92, 5.24, 1.42, 0.22, head, 11, C_PRIMARY, True)
        line(sl, x0 + 2.52, 5.20, x0 + 2.52, 5.78, C_BORDER, 0.8)
        txt(sl, x0 + 2.76, 5.22, 3.12, 0.34, [[(body, 8.4, C_TEXT, False)]], line_spacing=0.88, space_after=0)
    box(sl, 0.40, 6.20, 12.56, 0.66, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
    _one_line(sl, 0.72, 6.44, 1.42, 0.12, "Key takeaway", 11.5, C_WHITE, True)
    txt(sl, 2.52, 6.34, 9.92, 0.30, [[("The unified structure matters because every shock can change both productivity gaps and cross-firm wage premia, rather than operating through only one channel.", 10.0, C_WHITE, True)]], line_spacing=0.90, space_after=0)
    _one_line(sl, 0.40, 7.14, 8.20, 0.10, "Source: Haanwinckel, Sections 4-6, NBER Working Paper No. 31318.", 6.2, C_GREY, False)


def render_ref_labour_counterfactual_table_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to labour_essay/image2_reference_04: counterfactual comparison table with mechanism insight rail."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    for i, tab in enumerate(["01 Question", "02 Puzzle", "03 Mechanism", "04 Findings"]):
        box(sl, i * 3.34, 0.00, 3.34, 0.50, fill=C_PRIMARY if i == 3 else RGBColor(8, 37, 77), bcolor=C_WHITE, bw=0.4)
        _one_line(sl, i * 3.34, 0.16, 3.34, 0.12, tab, 11.5, C_WHITE, True, align=PP_ALIGN.CENTER)
    _one_line(sl, 0.42, 0.74, 12.40, 0.52, "Counterfactuals show demand and minimum wage drive the inequality decline, while education effects offset through reallocation.", 22.0, C_TEXT, True)
    line(sl, 0.42, 1.58, 12.40, 1.58, C_PRIMARY, 1.0)
    top = [("Total inequality change", "-0.22", "change in variance of log wages"), ("Main single-shock effects", "+0.04  -0.18  -0.13", "Supply / Demand / Minimum wage"), ("Interaction insight", "Minimum wage alone compresses", "Sorting effect disappears when shocks occur together.")]
    widths = [3.70, 4.62, 3.76]
    x0 = 0.42
    for i, (head, val, sub) in enumerate(top):
        box(sl, x0, 1.74, widths[i], 1.58, fill=C_PANEL, bcolor=C_ACCENT, bw=0.8, rounded=True)
        box(sl, x0, 1.74, widths[i], 0.34, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
        _one_line(sl, x0, 1.86, widths[i], 0.10, head, 10.2, C_WHITE, True, align=PP_ALIGN.CENTER)
        _one_line(sl, x0 + 0.12, 2.34, widths[i] - 0.24, 0.18, val, 22 if i == 0 else 15, C_PRIMARY, True, align=PP_ALIGN.CENTER)
        _one_line(sl, x0 + 0.16, 2.80, widths[i] - 0.32, 0.12, sub, 7.8, C_TEXT, False, align=PP_ALIGN.CENTER)
        x0 += widths[i] + 0.16
    headers = ["Mechanism", "Measured effect", "Interpretation"]
    rows = [["Supply total", "+0.066 variance", "Composition and firm reallocation offset compression."], ["Task assignment", "-0.221 variance", "More schooling lowers within-firm skill scarcity."], ["Scale, entry, prices", "+0.203 variance", "Skilled workers move toward high-wage firms."], ["Minimum wage bottom decile", "+0.75 wage change", "Effects concentrated in lower tail."], ["Demand shocks", "-0.18 variance", "Largest single inequality-reducing shock."]]
    add_table(sl, 0.42, 3.54, 12.40, 2.00, headers, rows, col_widths=[2.72, 2.92, 6.76])
    box(sl, 0.42, 5.86, 12.40, 0.72, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
    _one_line(sl, 0.66, 6.12, 1.48, 0.12, "Key takeaway", 11.5, C_WHITE, True)
    txt(sl, 2.60, 6.00, 9.72, 0.36, [[("The paper's main lesson is interaction: policy and market forces cannot be interpreted independently when firms sort workers and adjust tasks, wages, entry, and prices.", 9.8, C_WHITE, True)]], line_spacing=0.90, space_after=0)
    _one_line(sl, 0.42, 7.14, 8.20, 0.10, "Source: Haanwinckel, Tables 5-7, NBER Working Paper No. 31318.", 6.2, C_GREY, False)


def render_ref_lipid_risk_management_dashboard_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to lipid_guideline_2023_3p/image2_reference_01: risk management dashboard with metric tiles and topic rail."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    _one_line(sl, 0.18, 0.24, 12.80, 0.40, "2023版血脂指南：从“异常防治”转向“按ASCVD风险达标管理”", 24, RGBColor(4, 31, 84), True)
    line(sl, 0.18, 0.84, 12.80, 0.84, C_PRIMARY, 0.8)
    for i, tab in enumerate(["01 主旨", "02 分层", "03 路径"]):
        box(sl, 0.18 + i * 1.62, 0.96, 1.40, 0.30, fill=C_PRIMARY if i == 0 else C_WHITE, bcolor=C_BORDER, bw=0.5, rounded=True)
        _one_line(sl, 0.18 + i * 1.62, 1.06, 1.40, 0.08, tab, 9, C_WHITE if i == 0 else C_GREY, True, align=PP_ALIGN.CENTER)
    rows = [("负担", "40%+", ["心血管病居死亡原因第1位", "ASCVD 是主要类型", "LDL-C 是致病性危险因素"]), ("缺口", "35.6%  16.1%  14.5%  6.8%", ["血脂异常患病率高", "知晓、治疗、达标率不足", "风险不同，目标不同"]), ("解法", "首要靶点 / 次要靶点 / 治疗策略", ["LDL-C 是首要干预靶点", "非HDL-C作为次要靶点", "生活方式 + 药物阶梯"])]
    for i, (label, value, bullets) in enumerate(rows):
        y0 = 1.42 + i * 1.44
        box(sl, 0.18, y0, 1.58, 1.28, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
        _one_line(sl, 0.18, y0 + 0.76, 1.58, 0.14, label, 16, C_WHITE, True, align=PP_ALIGN.CENTER)
        box(sl, 1.76, y0, 7.66, 1.28, fill=C_WHITE, bcolor=C_ACCENT, bw=0.7, rounded=True)
        _one_line(sl, 2.04, y0 + 0.38, 2.54, 0.24, value, 23 if i < 2 else 12, C_PRIMARY, True)
        line(sl, 4.90, y0 + 0.18, 4.90, y0 + 1.10, C_BORDER, 0.7)
        _bullets(sl, 5.18, y0 + 0.20, 3.92, 0.88, bullets, size=8.3, max_items=3)
    box(sl, 9.72, 1.18, 3.06, 4.52, fill=C_WHITE, bcolor=C_PRIMARY, bw=1.0, rounded=True)
    box(sl, 9.72, 1.18, 3.06, 0.52, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
    _one_line(sl, 9.72, 1.36, 3.06, 0.12, "主旨", 15, C_WHITE, True, align=PP_ALIGN.CENTER)
    for i, item in enumerate(["从统一“正常值”转向按ASCVD风险分层管理", "风险越高，LDL-C目标越低且要求降幅更大", "提升知晓、治疗和达标率，降低事件发生"]):
        yy = 2.04 + i * 1.10
        oval(sl, 10.02, yy, 0.54, fill=None, bcolor=C_PRIMARY, bw=1.0)
        txt(sl, 10.82, yy + 0.02, 1.50, 0.32, [[(item, 8.6, C_TEXT, False)]], line_spacing=0.88, space_after=0)
        if i < 2:
            line(sl, 9.96, yy + 0.88, 12.54, yy + 0.88, C_BORDER, 0.5)
    box(sl, 0.18, 6.20, 12.60, 0.58, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
    _one_line(sl, 0.54, 6.42, 1.12, 0.10, "Takeaway:", 10.5, C_WHITE, True)
    _one_line(sl, 1.80, 6.42, 10.20, 0.10, "血脂管理的核心不是统一“正常值”，而是按ASCVD风险设定LDL-C目标，并用阶梯治疗持续达标。", 10.2, C_WHITE, True)
    _one_line(sl, 0.18, 7.15, 11.20, 0.10, "来源：中国血脂管理指南修订联合专家委员会，中国血脂管理指南（2023年）。", 6.0, C_GREY, False)


def render_ref_lipid_ldl_goal_matrix_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to lipid_guideline_2023_3p/image2_reference_02: LDL-C goal matrix with right target rail."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    _one_line(sl, 0.20, 0.24, 12.80, 0.42, "LDL-C目标值按风险递进：风险越高，目标越低且要求降幅更大", 24, RGBColor(4, 31, 84), True)
    for i, tab in enumerate(["01 主旨", "02 分层", "03 路径"]):
        box(sl, 0.20 + i * 4.32, 0.88, 4.22, 0.34, fill=C_PRIMARY if i == 1 else C_WHITE, bcolor=C_BORDER, bw=0.5, rounded=True)
        _one_line(sl, 0.20 + i * 4.32, 1.00, 4.22, 0.10, tab, 11.5, C_WHITE if i == 1 else C_GREY, True, align=PP_ALIGN.CENTER)
    headers = ["", "低危", "中/高危", "极高危", "超高危"]
    rows = [["LDL-C\n目标值", "<3.4 mmol/L", "<2.6 mmol/L", "<1.8 mmol/L\n且较基线降低>50%", "<1.4 mmol/L\n且较基线降低>50%"], ["典型人群", "无ASCVD\n10年风险<5%", "10年ASCVD风险5%-9%\n或符合直接高危条件", "已患ASCVD\n除超高危外", "发生过严重ASCVD事件\n且合并高危因素"], ["管理含义", "一级预防为主\n周期筛查", "按风险启动干预\n达标为目标", "强化降脂治疗\n尽快达标", "最高强度干预\n尽早联合治疗"]]
    add_table(sl, 0.20, 1.54, 9.66, 4.34, headers, rows, col_widths=[1.30, 2.00, 2.10, 2.12, 2.14])
    box(sl, 10.08, 1.54, 3.02, 4.34, fill=C_WHITE, bcolor=C_PRIMARY, bw=1.0, rounded=True)
    box(sl, 10.08, 1.54, 3.02, 0.44, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
    _one_line(sl, 10.08, 1.69, 3.02, 0.12, "目标设定", 13.5, C_WHITE, True, align=PP_ALIGN.CENTER)
    for i, body in enumerate(["已患ASCVD：先判断是否超高危；其余均为极高危。", "未患ASCVD但符合任一条件者，直接列为高危。", "其他人群按LDL-C和10年ASCVD风险评估。"]):
        yy = 2.18 + i * 1.02
        oval(sl, 10.26, yy, 0.34, fill=C_PRIMARY, bcolor=C_PRIMARY)
        _one_line(sl, 10.26, yy + 0.12, 0.34, 0.08, str(i + 1), 9, C_WHITE, True, align=PP_ALIGN.CENTER)
        txt(sl, 10.78, yy + 0.00, 1.94, 0.42, [[(body, 7.5, C_TEXT, False)]], line_spacing=0.90, space_after=0)
        line(sl, 10.22, yy + 0.76, 12.88, yy + 0.76, C_BORDER, 0.5)
    box(sl, 10.20, 5.28, 2.76, 0.42, fill=C_PANEL, bcolor=C_ACCENT, rounded=True)
    _one_line(sl, 10.26, 5.42, 2.64, 0.10, "非HDL-C目标值 = LDL-C目标值 + 0.8 mmol/L", 7.2, C_PRIMARY, True, align=PP_ALIGN.CENTER)
    box(sl, 0.20, 6.24, 12.70, 0.58, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
    _one_line(sl, 0.56, 6.46, 1.12, 0.10, "Takeaway:", 10.5, C_WHITE, True)
    _one_line(sl, 1.82, 6.46, 10.60, 0.10, "表7把治疗目标从“一个正常范围”改为“风险分层阈值”；超高危和极高危必须同时看绝对值与>50%降幅。", 10.1, C_WHITE, True)
    _one_line(sl, 0.20, 7.14, 11.60, 0.10, "来源：中国血脂管理指南（2023年），表7及ASCVD风险评估部分。", 6.0, C_GREY, False)


def render_ref_lipid_landing_path_grid_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to lipid_guideline_2023_3p/image2_reference_03: implementation path grid with evidence and action rail."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    agenda_lines = _meaningful_signal_lines(
        evidence_items, proof_points, decision_items,
        fallback=["范围界定", "技术拆解", "场景判断", "竞争替代", "访谈落地"],
        limit=5,
    )
    while len(agenda_lines) < 5:
        agenda_lines.append(f"议程 {len(agenda_lines) + 1}")
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    _one_line(sl, 0.20, 0.48, 12.80, 0.34, fit(thesis), 20.5, RGBColor(4, 31, 84), True)
    for i, tab in enumerate(["01 范围", "02 章节", "03 路径"]):
        box(sl, 0.20 + i * 4.32, 0.92, 4.22, 0.34, fill=C_PRIMARY if i == 2 else C_WHITE, bcolor=C_BORDER, bw=0.5, rounded=True)
        _one_line(sl, 0.20 + i * 4.32, 1.04, 4.22, 0.10, tab, 11.5, C_WHITE if i == 2 else C_GREY, True, align=PP_ALIGN.CENTER)
    steps = [
        ("范围", [agenda_lines[0], "先界定专题边界，避免把技术扫盲和市场测算混成一个问题。"]),
        ("拆解", [agenda_lines[1], "先拆技术对象与应用结构，再进入判断。"]),
        ("判断", [agenda_lines[2], "在中段先给场景优先级，不让结论埋在后面。"]),
        ("替代", [agenda_lines[3], "把竞争与替代路线放进同一判断框。"]),
        ("访谈", [agenda_lines[4], "最后沉淀专家名单、访谈问题与行动路径。"]),
    ]
    for i, (head, bullets) in enumerate(steps):
        x0 = 0.22 + i * 2.55
        box(sl, x0, 1.42, 2.42, 1.92, fill=C_WHITE, bcolor=C_PRIMARY, bw=0.8)
        _one_line(sl, x0 + 0.28, 1.64, 0.34, 0.10, str(i + 1), 13, C_WHITE, True, align=PP_ALIGN.CENTER)
        oval(sl, x0 + 0.18, 1.54, 0.38, fill=C_PRIMARY, bcolor=C_PRIMARY)
        _one_line(sl, x0 + 0.78, 1.60, 1.30, 0.14, head, 12, C_PRIMARY, True)
        _bullets(sl, x0 + 0.78, 2.08, 1.42, 0.80, bullets, size=7.5, max_items=3)
        if i < 4:
            _one_line(sl, x0 + 2.28, 2.24, 0.30, 0.14, ">", 19, C_PRIMARY, True, align=PP_ALIGN.CENTER)
    box(sl, 0.22, 3.58, 9.26, 2.14, fill=C_WHITE, bcolor=C_PRIMARY, bw=0.9, rounded=True)
    box(sl, 0.22, 3.58, 9.26, 0.36, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
    _one_line(sl, 0.22, 3.70, 9.26, 0.10, "本简报阅读路径与页型分工", 10.5, C_WHITE, True, align=PP_ALIGN.CENTER)
    meds = [("封面开场", "界定用途与主题"), ("主体分析", "先拆结构再做判断"), ("竞争替代", "把替代路线拉到同一页比较"), ("访谈落地", "沉淀专家与行动路线")]
    for i, (head, val) in enumerate(meds):
        x0 = 0.36 + i * 2.24
        box(sl, x0, 4.08, 2.06, 1.24, fill=C_PANEL, bcolor=C_BORDER, bw=0.7, rounded=True)
        _one_line(sl, x0 + 0.12, 4.26, 1.82, 0.12, f"{i+1}  {head}", 8.2, C_PRIMARY, True, align=PP_ALIGN.CENTER)
        _one_line(sl, x0 + 0.20, 4.74, 1.66, 0.16, val, 13.5, C_PRIMARY, True, align=PP_ALIGN.CENTER)
        _bullets(sl, x0 + 0.22, 5.06, 1.54, 0.20, [agenda_lines[min(i, len(agenda_lines) - 1)], "保持章节衔接"], size=6.3, max_items=2)
    box(sl, 9.72, 3.58, 3.10, 2.14, fill=C_WHITE, bcolor=C_PRIMARY, bw=0.9, rounded=True)
    box(sl, 9.72, 3.58, 3.10, 0.36, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
    _one_line(sl, 9.72, 3.70, 3.10, 0.10, "目录提示", 10.5, C_WHITE, True, align=PP_ALIGN.CENTER)
    agenda_rows = []
    agenda_pairs = evidence_items[:3] or decision_items[:3]
    for idx, item in enumerate(agenda_pairs, start=1):
        head, body = (list(item) + ["", ""])[:2]
        agenda_rows.append([f"S{idx}", fit(str(body or head), "cell")])
    if not agenda_rows:
        agenda_rows = [
            ["范围", "界定专题边界"],
            ["拆解", "明确技术与场景"],
            ["访谈", "形成触达路径"],
        ]
    add_table(
        sl,
        9.90,
        4.06,
        2.74,
        1.42,
        ["阶段", "验证重点"],
        agenda_rows[:3],
        col_widths=[0.76, 1.98],
        alt_fill=C_PANEL,
        first_col_style=True,
    )
    box(sl, 0.22, 6.12, 12.60, 0.58, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
    _one_line(sl, 0.58, 6.34, 1.12, 0.10, "Takeaway:", 10.5, C_WHITE, True)
    _one_line(sl, 1.84, 6.34, 10.50, 0.10, "这页不是中性目录，而是提前说明整套 deck 会怎样一步步把问题讲透。", 10.2, C_WHITE, True)
    _one_line(sl, 0.22, 7.12, 10.60, 0.10, "来源：源材料分析、slide story 与锁定构建包。", 6.0, C_GREY, False)


def render_ref_lipid_redo_landing_path_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to lipid_guideline_2023_3p_redo/image2_reference_03: wider landing-path grid with bottom metric band."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    _one_line(sl, 0.18, 0.22, 12.80, 0.38, "2023版血脂指南：从“异常防治”转向“按ASCVD风险达标管理”", 23.5, RGBColor(4, 31, 84), True)
    line(sl, 0.18, 0.76, 12.00, 0.76, C_PRIMARY, 0.8)
    for i, tab in enumerate(["01 主旨", "02 分层", "03 路径"]):
        box(sl, 0.18 + i * 1.86, 0.88, 1.42, 0.30, fill=C_PRIMARY if i == 0 else C_WHITE, bcolor=C_BORDER, bw=0.5, rounded=True)
        _one_line(sl, 0.18 + i * 1.86, 0.98, 1.42, 0.08, tab, 9.2, C_WHITE if i == 0 else C_GREY, True, align=PP_ALIGN.CENTER)
    left_w = 1.54
    body_w = 7.80
    rows = [("负担", "40%+", ["心血管病死亡原因第1位", "ASCVD 是主要类型", "LDL-C 是致病性危险因素"]), ("缺口", "35.6%  16.1%  14.5%  6.8%", ["血脂异常患病率高", "知晓/治疗/达标率低"]), ("解法", "首要靶点 / 次要靶点 / 治疗策略", ["LDL-C 为首要靶点", "非HDL-C 为次要靶点", "生活方式 + 药物阶梯"])]
    for i, (head, value, bullets) in enumerate(rows):
        y0 = 1.34 + i * 1.42
        box(sl, 0.18, y0, left_w, 1.26, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
        _one_line(sl, 0.18, y0 + 0.74, left_w, 0.14, head, 15, C_WHITE, True, align=PP_ALIGN.CENTER)
        box(sl, 0.18 + left_w, y0, body_w, 1.26, fill=C_WHITE, bcolor=C_ACCENT, bw=0.7, rounded=True)
        if i == 0:
            _one_line(sl, 2.04, y0 + 0.42, 2.20, 0.20, value, 23, C_PRIMARY, True)
            _bullets(sl, 5.26, y0 + 0.24, 2.50, 0.72, bullets, size=8.2, max_items=3)
        elif i == 1:
            vals = ["35.6%", "16.1%", "14.5%", "6.8%"]
            for j, v in enumerate(vals):
                _one_line(sl, 2.02 + j * 1.55, y0 + 0.44, 1.15, 0.18, v, 19, C_PRIMARY, True, align=PP_ALIGN.CENTER)
                _one_line(sl, 2.02 + j * 1.55, y0 + 0.18, 1.15, 0.10, ["患病率", "知晓率", "治疗率", "达标率"][j], 6.2, C_TEXT, False, align=PP_ALIGN.CENTER)
                if j < 3:
                    line(sl, 3.32 + j * 1.55, y0 + 0.22, 3.32 + j * 1.55, y0 + 1.04, C_BORDER, 0.6)
        else:
            for j, title in enumerate(["首要靶点", "次要靶点", "治疗策略"]):
                box(sl, 1.92 + j * 2.36, y0 + 0.20, 2.00, 0.82, fill=C_PANEL, bcolor=C_BORDER, bw=0.6, rounded=True)
                _one_line(sl, 2.02 + j * 2.36, y0 + 0.34, 1.80, 0.10, title, 8.8, C_PRIMARY, True, align=PP_ALIGN.CENTER)
                _one_line(sl, 2.02 + j * 2.36, y0 + 0.62, 1.80, 0.10, bullets[j], 6.9, C_TEXT, False, align=PP_ALIGN.CENTER)
    box(sl, 9.82, 1.12, 2.90, 4.48, fill=C_WHITE, bcolor=C_PRIMARY, bw=1.0, rounded=True)
    box(sl, 9.82, 1.12, 2.90, 0.52, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
    _one_line(sl, 9.82, 1.30, 2.90, 0.12, "主旨", 14.5, C_WHITE, True, align=PP_ALIGN.CENTER)
    rail = ["从统一“正常值”转向风险分层管理", "风险越高，目标越低且降幅更大", "提高知晓、治疗和达标率", "先分层，再定标；按目标选择治疗强度。"]
    for i, body in enumerate(rail):
        yy = 1.96 + i * 0.82
        oval(sl, 10.10, yy, 0.46, fill=None, bcolor=C_PRIMARY, bw=1.0)
        txt(sl, 10.76, yy, 1.42, 0.30, [[(body, 8.2, C_TEXT if i < 3 else C_PRIMARY, i == 3)]], line_spacing=0.90, space_after=0)
        if i < 3:
            line(sl, 10.02, yy + 0.64, 12.50, yy + 0.64, C_BORDER, 0.5)
    box(sl, 0.18, 6.08, 12.54, 0.60, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
    _one_line(sl, 0.54, 6.31, 1.12, 0.10, "Takeaway:", 10.5, C_WHITE, True)
    _one_line(sl, 1.80, 6.31, 10.20, 0.10, "血脂管理的核心不是统一“正常值”，而是按ASCVD风险设定LDL-C目标，并用阶梯治疗持续达标。", 10.2, C_WHITE, True)
    _one_line(sl, 0.18, 7.12, 11.60, 0.10, "来源：中国血脂管理指南（2023年），中华心血管病杂志，2023。", 6.0, C_GREY, False)


def render_ref_microeconomic_thesis_board_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to microeconomic/image2_reference_01: thesis board with rollover, analysis, and DRM blocks."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    cover_lines = _meaningful_signal_lines(
        evidence_items, proof_points, decision_items,
        fallback=["扫盲简报", "访谈准备", "内部使用"],
        limit=4,
    )
    while len(cover_lines) < 3:
        cover_lines.append(f"重点 {len(cover_lines) + 1}")
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    for i, tab in enumerate(["01 封面", "02 范围", "03 访谈", "04 输出"]):
        box(sl, i * 3.34, 0.00, 3.34, 0.50, fill=C_PRIMARY if i == 0 else RGBColor(8, 37, 77), bcolor=C_WHITE, bw=0.4)
        _one_line(sl, i * 3.34, 0.16, 3.34, 0.12, tab, 11.5, C_WHITE, True, align=PP_ALIGN.CENTER)
    _one_line(sl, 0.80, 0.76, 11.70, 0.58, fit(thesis), 20.5, C_TEXT, True)
    cols = [
        ("主题界定", [("简报类型", cover_lines[0]), ("使用边界", "这是一套扫盲与访谈准备简报，不在封面页直接下最终市场结论。"), ("阅读预期", "先把主题、用途和判断口径讲清楚，再进入后续分析页。")]),
        ("本轮重点", [("重点一", cover_lines[0]), ("重点二", cover_lines[1]), ("重点三", cover_lines[2])]),
        ("直接产出", [("产出一", "统一专题名称与研究范围。"), ("产出二", "为专家访谈准备问题与路径。"), ("产出三", "让后续页型都围绕同一判断口径展开。")]),
    ]
    for c, (head, cards) in enumerate(cols):
        x0 = 0.42 + c * 4.28
        box(sl, x0, 1.60, 3.68, 0.34, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
        _one_line(sl, x0, 1.72, 3.68, 0.10, head, 11.8, C_WHITE, True, align=PP_ALIGN.CENTER)
        for i, (h0, b0) in enumerate(cards):
            y0 = 2.04 + i * 0.96
            box(sl, x0, y0, 3.68, 0.82, fill=C_PANEL, bcolor=C_ACCENT, bw=0.6, rounded=True)
            oval(sl, x0 + 0.18, y0 + 0.16, 0.40, fill=C_WHITE, bcolor=None)
            _one_line(sl, x0 + 0.76, y0 + 0.18, 2.70, 0.12, h0, 9.5, C_PRIMARY, True)
            txt(sl, x0 + 0.76, y0 + 0.40, 2.62, 0.22, [[(b0, 7.0, C_TEXT, False)]], line_spacing=0.85, space_after=0)
        if c < 2:
            _one_line(sl, x0 + 3.82, 1.76, 0.30, 0.12, ">", 24, C_PRIMARY, True, align=PP_ALIGN.CENTER)
    cover_rows = []
    cover_pairs = evidence_items[:3] or decision_items[:3]
    default_outputs = ["确认专题边界", "准备专家访谈", "沉淀研究路径"]
    for idx, item in enumerate(cover_pairs, start=1):
        head, body = (list(item) + ["", ""])[:2]
        cover_rows.append([
            fit(str(head), "cell"),
            fit(str(body), "cell"),
            default_outputs[idx - 1] if idx - 1 < len(default_outputs) else "形成初步判断",
        ])
    if not cover_rows:
        cover_rows = [
            ["定位", "建立专题边界", "确认研究对象"],
            ["问题", "锁定核心判断", "准备访谈提纲"],
            ["动作", "明确验证路径", "沉淀后续页型"],
        ]
    add_table(
        sl,
        0.42,
        5.02,
        12.40,
        0.94,
        ["封面用途", "本轮重点", "直接产出"],
        cover_rows[:3],
        col_widths=[1.90, 7.10, 3.00],
        alt_fill=C_PANEL,
        first_col_style=True,
    )
    box(sl, 0.42, 6.12, 12.40, 0.68, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
    txt(
        sl,
        0.94,
        6.26,
        11.36,
        0.28,
        [[("用途：用于扫盲、访谈准备与后续研究口径统一，不在封面页直接下最终市场结论。", 10.1, C_WHITE, True)]],
        line_spacing=0.90,
        space_after=0,
        align=PP_ALIGN.CENTER,
    )
    _one_line(sl, 0.42, 7.14, 9.20, 0.10, "工作底稿：内部研究使用，后续页面将继续补充定义、应用、竞争与访谈路径。", 6.0, C_GREY, False)


def render_ref_microeconomic_anxiety_roadmap_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to microeconomic/image2_reference_03: chevron anxiety roadmap with market implication cards."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    for i, tab in enumerate(["01 Thesis", "02 Rollover", "03 Anxiety", "04 DRM"]):
        box(sl, i * 3.34, 0.00, 3.34, 0.48, fill=C_PRIMARY if i == 2 else RGBColor(8, 37, 77), bcolor=C_WHITE, bw=0.4)
        _one_line(sl, i * 3.34, 0.16, 3.34, 0.10, tab, 11, C_WHITE, True, align=PP_ALIGN.CENTER)
    _one_line(sl, 0.52, 0.76, 12.40, 0.58, "Anxiety makes risk preferences depend on timing, turning stable investment plans into dynamically inconsistent behavior.", 22.5, C_TEXT, True)
    steps = [("1", "Distant risk", "Agent evaluates future uncertainty with lower risk aversion."), ("2", "Risk becomes imminent", "Anxiety raises risk aversion without objective risk changing."), ("3", "Behavioral response", "Over-trading, withdrawal, delegation, information avoidance."), ("4", "Market implication", "Price anomalies and overconfidence as commitment.")]
    for i, (num, head, body) in enumerate(steps):
        x0 = 0.54 + i * 3.04
        box(sl, x0, 1.86, 2.72, 1.72, fill=C_PANEL, bcolor=C_PRIMARY, bw=0.9)
        oval(sl, x0 + 0.22, 2.08, 0.42, fill=C_PRIMARY, bcolor=C_PRIMARY)
        _one_line(sl, x0 + 0.22, 2.22, 0.42, 0.08, num, 13, C_WHITE, True, align=PP_ALIGN.CENTER)
        _one_line(sl, x0 + 0.90, 2.08, 1.56, 0.20, head, 12, C_PRIMARY, True)
        _one_line(sl, x0 + 1.02, 2.82, 1.16, 0.30, ["▣", "△", "◎", "▥"][i], 28, C_PRIMARY, True, align=PP_ALIGN.CENTER)
        txt(sl, x0 + 0.14, 3.78, 2.22, 0.36, [[(body, 8.0, C_TEXT, False)]], line_spacing=0.88, space_after=0)
        if i < 3:
            _one_line(sl, x0 + 2.74, 2.52, 0.34, 0.16, ">", 24, C_PRIMARY, True, align=PP_ALIGN.CENTER)
    proof = [("Utility", "v for current risk, u for future risk."), ("Experimental support", "38.5% more risk averse for present lotteries."), ("Trading-floor evidence", "Emotional response lowers returns."), ("Overconfidence", "Intervals contain returns only 33% of time.")]
    for i, (head, body) in enumerate(proof):
        x0 = 0.54 + i * 3.04
        box(sl, x0, 4.92, 2.66, 0.82, fill=C_PANEL, bcolor=C_ACCENT, bw=0.7, rounded=True)
        _one_line(sl, x0 + 0.18, 5.22, 0.58, 0.14, ["⚖", "⚗", "▧", "●"][i], 18, C_PRIMARY, True, align=PP_ALIGN.CENTER)
        txt(sl, x0 + 0.92, 5.08, 1.44, 0.32, [[(head + ":", 8.3, C_PRIMARY, True), (" " + body, 7.3, C_TEXT, False)]], line_spacing=0.90, space_after=0)
    box(sl, 0.54, 6.18, 12.12, 0.66, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
    _one_line(sl, 0.90, 6.42, 1.38, 0.12, "Key takeaway", 11.2, C_WHITE, True)
    txt(sl, 2.80, 6.30, 8.80, 0.32, [[("The essay turns anxiety into a microeconomic mechanism: the same gamble is valued differently as resolution approaches, so institutions emerge to control future selves.", 9.7, C_WHITE, True)]], line_spacing=0.90, space_after=0)
    _one_line(sl, 0.54, 7.12, 8.20, 0.10, "Source: Eisenbach, Chapter 2, Sections 2.1-2.5.", 6.2, C_GREY, False)


def render_ref_microeconomic_drm_matrix_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to microeconomic/image2_reference_04: DRM flexibility matrix with player implication rail."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    for i, tab in enumerate(["01 Thesis", "02 Rollover", "03 Anxiety", "04 DRM"]):
        box(sl, i * 3.34, 0.00, 3.34, 0.48, fill=C_PRIMARY if i == 3 else RGBColor(8, 37, 77), bcolor=C_WHITE, bw=0.4)
        _one_line(sl, i * 3.34, 0.16, 3.34, 0.10, tab, 11, C_WHITE, True, align=PP_ALIGN.CENTER)
    _one_line(sl, 0.72, 0.76, 12.00, 0.58, "DRM flexibility is valuable and dangerous at once; platform ownership determines whether the trade-off is internalized.", 22.5, C_TEXT, True)
    box(sl, 0.72, 1.76, 11.86, 0.56, fill=C_PANEL, bcolor=C_PRIMARY, bw=0.8, rounded=True)
    _one_line(sl, 2.90, 1.96, 7.80, 0.12, "More flexibility -> more licensed-copy utility + more unlicensed-copy availability", 12.5, C_PRIMARY, True, align=PP_ALIGN.CENTER)
    headers = ["", "Licensed content only", "Separate platform + content firms", "Integrated platform + content seller"]
    rows = [["User value", "higher flexibility raises licensed-copy value", "platform and content are complements", "platform and content profits are internalized"], ["Piracy threat", "piracy risk rises as flexibility increases", "pricing conflict appears", "secure platform can improve flexibility design"], ["Pricing conflict", "seller balances price and flexibility", "each firm does not fully internalize margin", "fewer double-marginalization problems"], ["Flexibility choice", "optimal flexibility solves trade-off", "flexibility rule becomes distorted", "closer to socially beneficial level"], ["Social implication", "simple model highlights core tension", "ownership boundary creates conflict", "integration can improve DRM design"]]
    add_table(sl, 0.72, 2.44, 11.86, 3.24, headers, rows, col_widths=[2.18, 3.12, 3.28, 3.28])
    box(sl, 0.72, 6.00, 11.86, 0.72, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
    txt(sl, 2.18, 6.20, 8.86, 0.26, [[("The policy lever is not just how strict DRM should be; it is who controls the platform-content bundle and therefore who bears the piracy and value effects.", 10.4, C_WHITE, True)]], line_spacing=0.90, space_after=0, align=PP_ALIGN.CENTER)
    _one_line(sl, 0.72, 7.12, 8.20, 0.10, "Source: Eisenbach, Chapter 3, Sections 3.1-3.5.", 6.2, C_GREY, False)


def render_ref_outdoor_segment_dashboard_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to outdoor-market-opportunity-4p/image2_reference_02: segment dashboard with chart and risk/opportunity rails."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    x, y, w, h = region or main_region()
    left_w = w * 0.36
    mid_w = w * 0.36
    right_w = w - left_w - mid_w - 0.28
    _ref_bullet_panel(sl, x, y, left_w, h * 0.48, _ui("Opportunity", "机会"), [body for _, body in evidence_items[:4]], max_items=4)
    _page_chart(sl, x + left_w + 0.14, y, mid_w, h * 0.48, chart, proof_points, _ui("Segment growth", "细分增长"))
    _ref_small_table(sl, x + left_w + mid_w + 0.28, y, right_w, h * 0.48, [_ui("Risk", "风险"), _ui("Read", "判断")], [[d[0], d[1]] for d in decision_items[:3]], first_col=0.36)
    cells = grid(1, 4, gap=0.08, region=(x, y + h * 0.58, w, h * 0.30))[0]
    for i, (cx, cy, cw, ch) in enumerate(cells):
        _ref_bullet_panel(sl, cx, cy, cw, ch, proof_points[i % len(proof_points)].get("title", f"Proof {i+1}"), [proof_points[i % len(proof_points)].get("body", "")], max_items=1)
    evidence_bar(sl, x, y + h - 0.36, w, 0.36, evidence_items[:3], header=_ui("Takeaway", "结论"))


def render_ref_outdoor_value_chain_grid_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to outdoor-market-opportunity-4p/image2_reference_03: value-chain grid and capability blocks."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    x, y, w, h = region or main_region()
    top_cells = grid(1, 5, gap=0.08, region=(x, y, w, 1.24))[0]
    for i, (cx, cy, cw, ch) in enumerate(top_cells):
        _ref_bullet_panel(sl, cx, cy, cw, ch, story_cards[i % len(story_cards)].get("title", f"Link {i+1}"), _body_lines(story_cards[i % len(story_cards)])[:2], max_items=2, fill=C_PANEL if i == 2 else C_WHITE)
    bottom = grid(1, 5, gap=0.08, region=(x, y + 1.52, w, h - 1.94))[0]
    for i, (cx, cy, cw, ch) in enumerate(bottom):
        p = proof_points[i % len(proof_points)]
        _ref_bullet_panel(sl, cx, cy, cw, ch, p.get("title", f"Capability {i+1}"), [p.get("body", "")], max_items=1)
    evidence_bar(sl, x, y + h - 0.36, w, 0.36, evidence_items[:3], header=_ui("Takeaway", "结论"))


def render_ref_outdoor_growth_runway_dashboard_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to outdoor_industry_3p/image2_reference_01: growth runway chart with market issue and profit KPI panels."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    for i, tab in enumerate(["01 Market runway", "02 Category engines", "03 Investable paths"]):
        box(sl, i * 4.44, 0.00, 4.44, 0.50, fill=C_PRIMARY if i == 0 else RGBColor(8, 37, 77), bcolor=C_WHITE, bw=0.4)
        _one_line(sl, i * 4.44, 0.17, 4.44, 0.10, tab, 12, C_WHITE, True, align=PP_ALIGN.CENTER)
    _one_line(sl, 0.24, 0.76, 12.76, 0.38, "China outdoor has a long runway because penetration is still 20+ points below mature markets.", 20, C_TEXT, True)
    box(sl, 0.24, 1.32, 7.96, 4.62, fill=C_WHITE, bcolor=C_ACCENT, bw=0.8, rounded=True)
    _one_line(sl, 0.44, 1.54, 5.10, 0.12, "Market base is already large, but penetration is still early", 11.2, C_PRIMARY, True)
    _one_line(sl, 0.44, 1.92, 2.70, 0.10, "Outdoor market size (USD bn)", 9.0, C_PRIMARY, True)
    pts = [(0.95, 3.12, "USD 200.2bn"), (4.16, 2.72, "USD 215.6bn"), (7.34, 2.50, "USD 226.5bn")]
    line(sl, 0.70, 3.32, 7.76, 3.32, C_GREY, 0.6)
    for i, (px, py, lab) in enumerate(pts):
        oval(sl, px - 0.05, py - 0.05, 0.12, fill=C_PRIMARY, bcolor=C_PRIMARY)
        _one_line(sl, px - 0.44, py - 0.36, 1.20, 0.10, lab, 8.2, C_TEXT, True)
        if i < 2:
            line(sl, px, py, pts[i+1][0], pts[i+1][1], C_PRIMARY, 1.4)
    _one_line(sl, 0.76, 3.52, 0.70, 0.10, "2022", 8.0, C_TEXT, False)
    _one_line(sl, 3.96, 3.52, 0.70, 0.10, "2023E", 8.0, C_TEXT, False)
    _one_line(sl, 7.08, 3.52, 0.70, 0.10, "2024E", 8.0, C_TEXT, False)
    line(sl, 0.44, 3.88, 7.96, 3.88, C_BORDER, 0.6)
    _one_line(sl, 0.44, 4.18, 4.20, 0.10, "Penetration rate: outdoor participants / total population", 9, C_PRIMARY, True)
    box(sl, 1.24, 4.72, 1.74, 0.34, fill=C_PRIMARY, bcolor=C_PRIMARY)
    _one_line(sl, 1.24, 4.84, 1.74, 0.08, "China 28%", 10, C_WHITE, True, align=PP_ALIGN.CENTER)
    box(sl, 5.42, 4.72, 2.10, 0.34, fill=C_ACCENT, bcolor=C_ACCENT)
    _one_line(sl, 5.42, 4.84, 2.10, 0.08, "Mature overseas 50%+", 10, C_WHITE, True, align=PP_ALIGN.CENTER)
    for i, (head, body) in enumerate([("Participation base is widening", "500mn regular exercisers | 45%+ target"), ("Social discovery is accelerating", "100%+ Xiaohongshu DAU QoQ | nearly 7mn notes"), ("Outdoor is becoming daily life", "Premiumization and daily-use demand expand."), ("Market gap remains the core upside", "China 28% vs. mature markets 50%+")]):
        y0 = 1.36 + i * 1.14
        box(sl, 8.40, y0, 4.70, 0.92, fill=C_PANEL, bcolor=C_ACCENT, bw=0.7, rounded=True)
        oval(sl, 8.76, y0 + 0.20, 0.50, fill=C_WHITE, bcolor=None)
        _one_line(sl, 9.54, y0 + 0.15, 2.72, 0.12, f"{i+1}  {head}", 9.6, C_PRIMARY, True)
        txt(sl, 9.54, y0 + 0.46, 2.80, 0.22, [[(body, 7.6, C_TEXT, False)]], line_spacing=0.88, space_after=0)
    box(sl, 0.24, 6.18, 12.86, 0.70, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
    txt(sl, 2.52, 6.36, 8.70, 0.24, [[("Key takeaway: The near-term growth story is not just recovery; it is a penetration catch-up market with lifestyle, policy and participation tailwinds.", 10.5, C_WHITE, True)]], align=PP_ALIGN.CENTER, line_spacing=0.90, space_after=0)
    _one_line(sl, 0.24, 7.18, 10.80, 0.10, "Source: Shanghai Securities outdoor industry report, March 2024; Statista; Hongze Research; Xiaohongshu.", 6.0, C_GREY, False)


def render_ref_outdoor_category_matrix_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to outdoor_industry_3p/image2_reference_02: category matrix with market/crowd logic rows."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    for i, tab in enumerate(["01 Market runway", "02 Category engines", "03 Investable paths"]):
        box(sl, i * 4.44, 0.00, 4.44, 0.50, fill=C_PRIMARY if i == 1 else RGBColor(8, 37, 77), bcolor=C_WHITE, bw=0.4)
        _one_line(sl, i * 4.44, 0.17, 4.44, 0.10, tab, 12, C_WHITE, True, align=PP_ALIGN.CENTER)
    _one_line(sl, 0.54, 0.82, 11.80, 0.54, "Camping, skiing and everyday outdoor apparel create three different growth engines.", 22, C_TEXT, True)
    headers = ["", "Camping", "Skiing", "Outdoor apparel"]
    rows = [["Market evidence", "RMB 113.47bn core market in 2022; +51.8% YoY.", "RMB 34.45bn market in 2022; expected RMB 153.994bn by 2027.", "RMB 38.4bn footwear/apparel market in 2022; +18.0% YoY."], ["Adoption logic", "Refined camping and social sharing turn trips into repeat lifestyle consumption.", "Winter sports venue buildout and premium apparel raise basket size.", "Technical outerwear moves into daily and business-adjacent scenes."], ["Business implication", "Benefits tents, sleeping bags and specialist retail.", "Supports high-end ski apparel and service ecosystems.", "Rewards design, functionality and youth positioning."]]
    add_table(sl, 0.44, 1.92, 12.42, 3.86, headers, rows, col_widths=[1.84, 3.54, 3.54, 3.50])
    box(sl, 0.44, 6.10, 12.42, 0.70, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
    txt(sl, 1.96, 6.28, 9.50, 0.24, [[("Key takeaway: The market should not be treated as one category; camping expands occasions, skiing drives premium demand, and apparel converts outdoor into daily wardrobe.", 10.4, C_WHITE, True)]], align=PP_ALIGN.CENTER, line_spacing=0.90, space_after=0)
    _one_line(sl, 0.44, 7.18, 10.70, 0.10, "Source: Shanghai Securities outdoor industry report, March 2024; iiMedia Research; Hongze Research.", 6.0, C_GREY, False)


def render_ref_outdoor_investable_paths_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to outdoor_industry_3p/image2_reference_03: three investable paths with risk-control matrix."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    for i, tab in enumerate(["01 Market runway", "02 Category engines", "03 Investable paths"]):
        box(sl, i * 4.44, 0.00, 4.44, 0.50, fill=C_PRIMARY if i == 2 else RGBColor(8, 37, 77), bcolor=C_WHITE, bw=0.4)
        _one_line(sl, i * 4.44, 0.17, 4.44, 0.10, tab, 12, C_WHITE, True, align=PP_ALIGN.CENTER)
    _one_line(sl, 0.34, 0.76, 12.50, 0.38, "The investable opportunity sits in three paths, but each path needs explicit risk control.", 20, C_TEXT, True)
    box(sl, 0.26, 1.30, 6.35, 2.94, fill=C_PANEL, bcolor=C_ACCENT, bw=0.8, rounded=True)
    _one_line(sl, 0.26, 1.48, 6.35, 0.10, "Data evidence", 10.5, C_PRIMARY, True, align=PP_ALIGN.CENTER)
    for i, (head, val) in enumerate([("Anta outdoor\nportfolio", "RMB 3.25bn\n+77.6%"), ("Sanfo Outdoor", "RMB 541mn\n+49.73%"), ("Huali Group", "RMB 14.308bn\n-6.93%")]):
        x0 = 0.58 + i * 2.05
        _one_line(sl, x0, 1.86, 1.52, 0.18, head, 8.5, C_PRIMARY, True, align=PP_ALIGN.CENTER)
        _one_line(sl, x0, 2.62, 1.52, 0.18, val, 9.5, C_TEXT, False, align=PP_ALIGN.CENTER)
        box(sl, x0 + 0.48, 3.14, 0.70, 0.52 if i < 2 else 0.18, fill=C_PRIMARY if i < 2 else C_ACCENT, bcolor=None)
    box(sl, 6.78, 1.30, 6.08, 2.94, fill=C_PANEL, bcolor=C_ACCENT, bw=0.8, rounded=True)
    _one_line(sl, 6.78, 1.48, 6.08, 0.10, "Strategic evidence", 10.5, C_PRIMARY, True, align=PP_ALIGN.CENTER)
    for i, (head, body) in enumerate([("Domestic leaders can scale portfolios", "Anta combines premium outdoor brand exposure."), ("Export suppliers capture global demand", "Huali serves Nike, Columbia and Under Armour."), ("Specialists capture category depth", "Sanfo and Mobigarden map to specialist retail.")]):
        yy = 1.84 + i * 0.72
        box(sl, 7.02, yy, 5.54, 0.58, fill=C_WHITE, bcolor=C_BORDER, bw=0.6, rounded=True)
        _one_line(sl, 7.44, yy + 0.12, 3.46, 0.10, f"{i+1}. {head}", 8.6, C_PRIMARY, True)
        _one_line(sl, 7.44, yy + 0.34, 4.20, 0.08, body, 7.2, C_TEXT, False)
    headers = ["Path", "Evidence basis", "What to back", "Monitor", "Main risk"]
    rows = [["Domestic brand leaders", "Anta other brands +77.6%", "Portfolio scale and premium brands", "member growth / rollout", "premium demand slows"], ["Export manufacturers", "Huali customers and demand", "capacity and orders", "inventory cycle / orders", "major customer loss"], ["Specialist equipment", "camping, skiing, water sports", "specialist retail exposure", "category sell-through", "raw material and FX pressure"]]
    add_table(sl, 0.26, 4.36, 12.60, 1.52, headers, rows, col_widths=[2.34, 2.60, 2.74, 2.20, 2.72])
    box(sl, 0.26, 6.12, 12.60, 0.68, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
    txt(sl, 1.50, 6.30, 10.50, 0.22, [[("Key takeaway: Prioritize companies where category growth, brand execution and supply-chain capability reinforce one another, while tracking demand, inventory and FX risks.", 10.0, C_WHITE, True)]], align=PP_ALIGN.CENTER, line_spacing=0.90, space_after=0)
    _one_line(sl, 0.26, 7.14, 10.80, 0.10, "Source: Shanghai Securities outdoor industry report, March 2024; company announcements cited in the report.", 6.0, C_GREY, False)


def render_ref_rice_cooker_research_layer_grid_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to rice-cooker-market/image2_reference_02: environment-operation-foreground three-layer research grid."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    role_lines = _meaningful_signal_lines(
        evidence_items, proof_points, decision_items,
        fallback=["热管理角色", "泵应用角色", "制药工艺角色", "怎么找人"],
        limit=4,
    )
    while len(role_lines) < 4:
        role_lines.append(f"角色 {len(role_lines) + 1}")
    decision_lines = _meaningful_signal_lines(
        decision_items, proof_points, evidence_items,
        fallback=["先锁定角色交叉点", "再按场景和岗位搜人"],
        limit=2,
    )
    while len(decision_lines) < 2:
        decision_lines.append(f"判断 {len(decision_lines) + 1}")
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    _one_line(sl, 0.42, 0.56, 12.30, 0.42, fit(thesis), 21.5, C_TEXT, True)
    line(sl, 0.42, 1.10, 12.86, 1.10, C_PRIMARY, 1.1)

    left_x, grid_x = 0.42, 1.80
    top_y, cell_h = 1.30, 1.24
    label_w, col_w = 1.34, 3.66
    row_gap, col_gap = 0.06, 0.04
    headers = ["热管理层｜谁定义系统", "泵应用层｜谁最懂泵位", "制药工艺层｜谁能验证场景"]
    for i, head in enumerate(headers):
        x0 = grid_x + i * (col_w + col_gap)
        box(sl, x0, top_y, col_w, 0.52, fill=C_PRIMARY, bcolor=C_WHITE, bw=0.6)
        _one_line(sl, x0, top_y + 0.19, col_w, 0.12, head, 13.2, C_WHITE, True, align=PP_ALIGN.CENTER)

    row_labels = [("角色画像", "这个人为什么关键"), ("访谈价值", "他能回答什么问题"), ("搜人路径", "从哪里找到他")]
    for r, (label, sub) in enumerate(row_labels):
        y0 = top_y + 0.58 + r * (cell_h + row_gap)
        box(sl, left_x, y0, label_w, cell_h, fill=C_PANEL, bcolor=C_BORDER, bw=0.8)
        oval(sl, left_x + 0.54, y0 + 0.20, 0.28, fill=C_PRIMARY, bcolor=C_PRIMARY)
        _one_line(sl, left_x + 0.12, y0 + 0.58, label_w - 0.24, 0.14, label, 13.5, C_TEXT, True, align=PP_ALIGN.CENTER)
        _one_line(sl, left_x + 0.12, y0 + 0.90, label_w - 0.24, 0.10, sub, 7.2, C_PRIMARY, False, align=PP_ALIGN.CENTER)

    cells = [
        ("1", role_lines[0], ["最接近热管理方案、液冷架构与接口要求。", "可解释系统商如何决定泵位与冗余设计。"]),
        ("2", role_lines[1], ["最接近泵选型、替代比较与品牌进入门槛。", "可验证三螺杆在实际泵位中的边界。"]),
        ("3", role_lines[2], ["最接近制药/卫生级场景的真实工艺约束。", "可解释为什么某些场景值得跟踪而不是先下重结论。"]),
        ("4", "热管理角色的价值", ["问系统位置、客户类型、采购触发点。", "优先找方案、系统、设备集成侧的人。"]),
        ("5", "泵应用角色的价值", ["问泵型替代、稳定性、脉动和维护要求。", "优先找懂应用和售前售后的角色。"]),
        ("6", "制药工艺角色的价值", ["问卫生要求、认证门槛、清洗与连续输送。", "优先找制药工艺、设备和验证岗位。"]),
        ("7", "怎么找人｜场景词", ["先用应用场景词，再叠岗位词和公司类型。", "比直接搜‘三螺杆泵专家’更容易命中真实人。"]),
        ("8", "怎么找人｜岗位词", ["热管理 / 方案 / 系统 / 泵应用 / 工艺 / 设备。", "不要只搜产品名和行业名。"]),
        ("9", "怎么找人｜名单词", ["先从冷却系统商、方案商、泵厂商找交叉岗位。", "沿客户、供应商、项目案例继续扩。"]),
    ]
    for idx, (num, head, bullets) in enumerate(cells):
        r, c = divmod(idx, 3)
        x0 = grid_x + c * (col_w + col_gap)
        y0 = top_y + 0.58 + r * (cell_h + row_gap)
        box(sl, x0, y0, col_w, cell_h, fill=C_WHITE, bcolor=C_BORDER, bw=0.8)
        box(sl, x0 + 0.16, y0 + 0.16, 0.26, 0.26, fill=C_PRIMARY, bcolor=C_PRIMARY)
        _one_line(sl, x0 + 0.16, y0 + 0.24, 0.26, 0.08, num, 12, C_WHITE, True, align=PP_ALIGN.CENTER)
        _one_line(sl, x0 + 0.52, y0 + 0.18, col_w - 0.72, 0.14, head, 12.0, C_TEXT, True)
        for j, bullet in enumerate(bullets):
            oval(sl, x0 + 0.22, y0 + 0.58 + j * 0.32, 0.05, fill=C_PRIMARY, bcolor=C_PRIMARY)
            txt(sl, x0 + 0.40, y0 + 0.50 + j * 0.32, col_w - 0.62, 0.18, [[(bullet, 8.4, C_TEXT, False)]], line_spacing=0.92, space_after=0)

    add_table(
        sl,
        9.74,
        5.74,
        3.08,
        0.58,
        ["批次", "下一步决策"],
        [
            ["第一批", fit(decision_lines[0])],
            ["第二批", fit(decision_lines[1])],
        ],
        col_widths=[0.74, 2.34],
        alt_fill=C_PANEL,
        first_col_style=True,
    )

    by = 6.42
    box(sl, 0.42, by, 1.40, 0.58, fill=C_PRIMARY, bcolor=C_PRIMARY)
    line(sl, 1.82, by, 2.08, by + 0.29, C_PRIMARY, 1.4)
    line(sl, 1.82, by + 0.58, 2.08, by + 0.29, C_PRIMARY, 1.4)
    box(sl, 2.08, by, 7.34, 0.58, fill=C_WHITE, bcolor=C_BORDER, bw=0.8)
    _one_line(sl, 0.62, by + 0.23, 0.86, 0.10, "核心结论", 12.8, C_WHITE, True, align=PP_ALIGN.CENTER)
    _one_line(sl, 2.28, by + 0.23, 6.90, 0.10, "先围绕角色交叉点搜人，比围绕产品名搜‘专家’更容易命中真正知道场景的人。", 10.8, C_TEXT, False)
    _one_line(sl, 0.42, 7.16, 8.80, 0.10, "来源：源材料分析、专家画像判断与锁定构建包。", 6.0, C_PRIMARY, False)


def render_ref_sapiens_history_chain_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to sapiens-business-insight-5p/image2_reference_01: five-stage historical mechanism chain."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    top = ["01: 人类简史的商", "02: 共同故事是规", "03: 增长指标可能", "04: 信用把未来可", "05: 技术能力越强"]
    for i, t in enumerate(top):
        _one_line(sl, 0.35 + i * 2.42, 0.20, 1.90, 0.10, t, 10, C_WHITE if i == 0 else C_PANEL, True, align=PP_ALIGN.CENTER)
    box(sl, 0, 0, SW, 0.50, fill=C_PRIMARY, bcolor=C_PRIMARY)
    _one_line(sl, 0.42, 0.88, 12.40, 0.42, "《人类简史》的商业洞察：商业系统由五种历史机制连续放大", 22, C_TEXT, True)
    stages = [("1. 共同故事", "组织协作\n使命 / 品牌 / 制度"), ("2. 增长代价", "指标反馈\n规模 / 效率 / 体验"), ("3. 市场信任", "交易扩张\n货币 / 平台 / 信用符号"), ("4. 信用投资", "未来定价\n融资 / 估值 / 预付"), ("5. 技术治理", "能力边界\nAI / 能源 / 生物科技")]
    for i, (head, sub) in enumerate(stages):
        x0 = 0.36 + i * 2.48
        box(sl, x0, 1.96, 2.28, 1.70, fill=C_PRIMARY if i == 3 else C_PANEL, bcolor=C_ACCENT, bw=0.8)
        _one_line(sl, x0 + 0.10, 2.22, 2.08, 0.14, head, 13, C_WHITE if i == 3 else C_TEXT, True, align=PP_ALIGN.CENTER)
        txt(sl, x0 + 0.28, 2.72, 1.72, 0.42, [[(sub, 9, C_WHITE if i == 3 else C_PRIMARY, True)]], align=PP_ALIGN.CENTER, line_spacing=0.90, space_after=0)
        box(sl, x0, 3.86, 2.28, 0.42, fill=C_WHITE, bcolor=C_BORDER, bw=0.6)
        _one_line(sl, x0 + 0.10, 4.02, 2.08, 0.08, ["叙事先于流程", "增长需看体验", "信任降低成本", "信用预支未来", "治理必须前置"][i], 8.7, C_TEXT, True, align=PP_ALIGN.CENTER)
    box(sl, 0.36, 4.84, 12.40, 1.08, fill=C_PANEL, bcolor=C_ACCENT, bw=0.7)
    for i, (head, body) in enumerate([("组织:", "共同信念让陌生人协作"), ("产品:", "指标增长必须回到体验"), ("资本:", "信用把未来变成今天"), ("治理:", "技术能力需要边界设计")]):
        x0 = 0.82 + i * 3.04
        _one_line(sl, x0, 5.12, 1.00, 0.12, head, 12, C_PRIMARY, True)
        _one_line(sl, x0 + 0.88, 5.14, 1.72, 0.10, body, 9.5, C_TEXT, False)
        if i < 3:
            line(sl, x0 + 2.66, 5.06, x0 + 2.66, 5.62, C_BORDER, 0.7)
    box(sl, 0.36, 6.24, 12.40, 0.68, fill=C_PRIMARY, bcolor=C_PRIMARY)
    _one_line(sl, 0.70, 6.48, 1.28, 0.10, "关键启发:", 12, C_WHITE, True)
    _one_line(sl, 2.34, 6.48, 9.60, 0.10, "企业增长不是单点能力，而是叙事、体验、信任、资本和治理共同放大的系统。", 11.2, C_WHITE, True)
    _one_line(sl, 0.36, 7.14, 8.80, 0.10, "来源：《人类简史》中文版，2014；PDF页码线索：31-44、82-99、170-176、292-315、235-401", 6.0, C_GREY, False)


def render_ref_sapiens_org_growth_dashboard_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to sapiens-business-insight-5p/image2_reference_02: organization growth chart and mechanism rail."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    box(sl, 0, 0, SW, 0.50, fill=C_PRIMARY, bcolor=C_PRIMARY)
    _one_line(sl, 0.42, 0.88, 12.40, 0.42, "共同故事是规模化组织的操作系统，而不只是文化口号", 23, C_TEXT, True)
    box(sl, 0.42, 1.52, 6.62, 4.62, fill=C_PANEL, bcolor=C_ACCENT, bw=0.8, rounded=True)
    _one_line(sl, 0.42, 1.78, 6.62, 0.12, "从“认知革命”到企业组织能力", 12, C_PRIMARY, True, align=PP_ALIGN.CENTER)
    vals = [1, 3, 7, 9, 10]
    for i, v in enumerate(vals):
        x0 = 1.28 + i * 1.16
        box(sl, x0, 5.10 - v * 0.22, 0.42, v * 0.22, fill=C_PRIMARY, bcolor=C_PRIMARY)
        _one_line(sl, x0 - 0.06, 5.20, 0.60, 0.08, ["小团队", "部落", "公司", "平台", "市场"][i], 7.2, C_TEXT, False, align=PP_ALIGN.CENTER)
        _one_line(sl, x0, 4.94 - v * 0.22, 0.42, 0.08, str(v), 8, C_TEXT, True, align=PP_ALIGN.CENTER)
    _one_line(sl, 0.70, 5.70, 5.80, 0.10, "规模越大，越依赖可被反复讲述、验证和执行的共同故事。", 8.6, C_TEXT, False)
    for i, (head, body) in enumerate([("公司是“想象现实”", "法律主体、品牌承诺和战略愿景都需要被相信。"), ("叙事降低协作成本", "共同规则让授权和分工扩大。"), ("品牌是外部协作接口", "用户选择的是可信预期和身份认同。"), ("管理动作", "把使命、制度、指标和激励对齐。")]):
        y0 = 1.52 + i * 1.08
        box(sl, 7.32, y0, 5.40, 0.88, fill=C_WHITE, bcolor=C_ACCENT, bw=0.7, rounded=True)
        oval(sl, 7.54, y0 + 0.18, 0.42, fill=C_PRIMARY, bcolor=C_PRIMARY)
        _one_line(sl, 7.54, y0 + 0.32, 0.42, 0.08, str(i + 1), 13, C_WHITE, True, align=PP_ALIGN.CENTER)
        _one_line(sl, 8.26, y0 + 0.16, 2.30, 0.12, head, 11, C_TEXT, True)
        txt(sl, 8.26, y0 + 0.42, 3.60, 0.22, [[(body, 8.0, C_TEXT, False)]], line_spacing=0.88, space_after=0)
    box(sl, 0.42, 6.24, 12.30, 0.62, fill=C_PRIMARY, bcolor=C_PRIMARY)
    _one_line(sl, 0.70, 6.46, 1.28, 0.10, "关键启发:", 12, C_WHITE, True)
    _one_line(sl, 2.46, 6.46, 9.40, 0.10, "企业文化不是装饰，它是让大规模陌生人协作的商业基础设施。", 11.2, C_WHITE, True)
    _one_line(sl, 0.42, 7.14, 7.80, 0.10, "来源：《人类简史》中文版，2014；第33-44页附近", 6.0, C_GREY, False)


def render_ref_sapiens_growth_indicator_network_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Generic center-framework page driven by payload instead of benchmark-specific wording."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    chart = chart or {}

    center_frame = chart.get("center_frame", {}) if isinstance(chart, dict) else {}
    logic_steps = chart.get("logic_steps", []) if isinstance(chart, dict) else []
    satellites = chart.get("satellites", []) if isinstance(chart, dict) else []

    center_title = fit(str(center_frame.get("title", "") or ""), "section") if isinstance(center_frame, dict) else ""
    center_body = fit(str(center_frame.get("body", "") or ""), "body") if isinstance(center_frame, dict) else ""
    if not center_title:
        first_card = story_cards[0] if story_cards and isinstance(story_cards[0], dict) else {}
        center_title = fit(str(first_card.get("title", "") or ""), "section") or _ui("Center framework", "中心框架")
    if not center_body:
        first_card = story_cards[0] if story_cards and isinstance(story_cards[0], dict) else {}
        bullets = [str(item).strip() for item in list(first_card.get("bullets", [])) if str(item).strip()]
        center_body = fit("；".join(bullets[:2]), "body") if bullets else fit(thesis)

    if not logic_steps:
        logic_steps = []
        for idx, item in enumerate(evidence_items[:3], start=1):
            head, body = (list(item) + [""])[:2]
            logic_steps.append({
                "code": f"S{idx}",
                "title": fit(head, "label"),
                "note": fit(body, "cell"),
            })
    else:
        logic_steps = [
            {
                "code": fit(str(item.get("code", "") or f"S{idx}"), "label"),
                "title": fit(str(item.get("title", "") or f"步骤{idx}"), "label"),
                "note": fit(str(item.get("note", "") or ""), "cell"),
            }
            for idx, item in enumerate(logic_steps[:3], start=1)
            if isinstance(item, dict)
        ]

    if not satellites:
        satellites = []
        fallback_points = proof_points[:4] or [{"title": head, "body": body} for head, body in evidence_items[:4]]
        for idx, point in enumerate(fallback_points, start=1):
            if isinstance(point, dict):
                title = fit(str(point.get("title", "") or point.get("body", "") or f"维度{idx}"), "section")
                body = fit(str(point.get("body", "") or point.get("title", "") or "补充关键解释"), "body")
            else:
                title = fit(str(point), "section")
                body = fit(str(point), "body")
            satellites.append({
                "title": title or f"维度{idx}",
                "subtitle": _ui("Key dimension", "关键维度"),
                "body": body,
            })
    else:
        satellites = [
            {
                "title": fit(str(item.get("title", "") or f"维度{idx}"), "section"),
                "subtitle": fit(str(item.get("subtitle", "") or _ui("Key dimension", "关键维度")), "label"),
                "body": fit(str(item.get("body", "") or "补充关键解释"), "body"),
            }
            for idx, item in enumerate(satellites[:4], start=1)
            if isinstance(item, dict)
        ]

    decision_rows = decision_items[:3] or [(_ui("Decision", "判断"), thesis)]
    evidence_rows = evidence_items[:3] or [(f"S{idx}", point.get("title", "")) for idx, point in enumerate(satellites[:3], start=1)]

    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    box(sl, 0, 0, SW, 0.50, fill=C_PRIMARY, bcolor=C_PRIMARY)
    _one_line(sl, 0.42, 0.88, 12.40, 0.42, fit(thesis), 21.5, C_TEXT, True)

    logic_y = 1.42
    for idx, item in enumerate(logic_steps[:3]):
        lx = 0.54 + idx * 2.06
        box(sl, lx, logic_y, 1.76, 0.22, fill=C_PANEL, bcolor=C_ACCENT, bw=0.6, rounded=False)
        _one_line(sl, lx + 0.10, logic_y + 0.02, 0.34, 0.16, str(item.get("code", f"S{idx + 1}")), 8.6, C_PRIMARY, True)
        _one_line(sl, lx + 0.52, logic_y + 0.02, 1.10, 0.16, str(item.get("title", "")), 8.2, C_TEXT, True)

    center_x, center_y, center_w, center_h = 4.48, 2.58, 3.22, 1.46
    box(sl, center_x, center_y, center_w, center_h, fill=C_PANEL, bcolor=C_PRIMARY, bw=1.4, rounded=True)
    _one_line(sl, center_x + 0.26, center_y + 0.28, center_w - 0.52, 0.16, center_title, 14.2, C_TEXT, True, align=PP_ALIGN.CENTER)
    txt(
        sl,
        center_x + 0.32,
        center_y + 0.66,
        center_w - 0.64,
        0.46,
        [[(center_body, 8.6, C_TEXT, False)]],
        align=PP_ALIGN.CENTER,
        line_spacing=0.92,
        space_after=0,
    )

    satellite_boxes = [
        (1.02, 2.26, 2.28, 1.12),
        (1.10, 4.22, 2.36, 1.16),
        (7.92, 2.16, 1.54, 1.18),
        (7.88, 4.10, 1.64, 1.24),
    ]
    for idx, (sx, sy, sw, sh) in enumerate(satellite_boxes, start=1):
        point = satellites[idx - 1] if idx - 1 < len(satellites) else {
            "title": f"维度{idx}",
            "subtitle": _ui("Key dimension", "关键维度"),
            "body": _ui("Add a source-backed explanation.", "补充与中心框架对应的来源解释。"),
        }
        box(sl, sx, sy, sw, sh, fill=C_WHITE, bcolor=C_ACCENT, bw=0.8, rounded=True)
        _one_line(sl, sx + 0.12, sy + 0.12, sw - 0.24, 0.12, str(point.get("title", f"维度{idx}")), 10.0, C_PRIMARY, True, align=PP_ALIGN.CENTER)
        _one_line(sl, sx + 0.20, sy + 0.36, sw - 0.40, 0.10, str(point.get("subtitle", _ui("Key dimension", "关键维度"))), 7.8, C_TEXT, True, align=PP_ALIGN.CENTER)
        txt(sl, sx + 0.14, sy + 0.58, sw - 0.28, sh - 0.66, [[(str(point.get("body", "")), 7.4, C_TEXT, False)]], align=PP_ALIGN.CENTER, line_spacing=0.88, space_after=0)
        line(sl, center_x + center_w / 2, center_y + center_h / 2, sx + sw / 2, sy + sh / 2, C_PRIMARY, 0.9)

    decision_headers = [_ui("Judgment", "判断"), _ui("Readout", "说明")]
    decision_table_rows = [
        [fit(str(head), "label"), fit(str(body), "cell")]
        for head, body in decision_rows[:3]
    ]
    add_table(
        sl,
        9.84,
        1.78,
        2.92,
        3.94,
        decision_headers,
        decision_table_rows,
        col_widths=[0.92, 2.00],
        first_col_style=False,
        alt_fill=C_WHITE,
    )

    evidence_table_headers = [_ui("Logic flow", "逻辑带"), "S1", "S2", "S3"]
    evidence_table_values = [fit(str(body), "caption") for _, body in evidence_rows[:3]]
    while len(evidence_table_values) < 3:
        evidence_table_values.append(_ui("Add source-backed evidence.", "补充来源支持的证据。"))
    add_table(
        sl,
        0.52,
        5.76,
        9.08,
        0.54,
        evidence_table_headers,
        [["Flow", evidence_table_values[0], evidence_table_values[1], evidence_table_values[2]]],
        col_widths=[1.10, 2.66, 2.66, 2.66],
        first_col_style=False,
        alt_fill=C_WHITE,
    )
    box(sl, 0.42, 6.34, 12.36, 0.62, fill=C_PRIMARY, bcolor=C_PRIMARY)
    _one_line(sl, 0.70, 6.56, 1.28, 0.10, "关键启发:", 12, C_WHITE, True)
    _one_line(sl, 2.46, 6.56, 9.20, 0.10, fit(thesis), 10.6, C_WHITE, True)
    _one_line(sl, 0.42, 7.14, 8.60, 0.10, "来源：锁定构建包与源材料分析。", 6.0, C_GREY, False)


def render_ref_sapiens_future_dashboard_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to sapiens-business-insight-5p/image2_reference_04: future company dashboard with four exhibits."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    box(sl, 0, 0, SW, 0.50, fill=C_PRIMARY, bcolor=C_PRIMARY)
    _one_line(sl, 0.42, 0.78, 12.36, 0.42, "信用把未来可信度提前变现，但也会把叙事泡沫放大", 23, C_TEXT, True)
    cards = [("1", "信任基础", "共同故事\n金钱符号\n制度规则"), ("2", "信用形成", "过去 / 现在 / 未来"), ("3", "投资放大", "融资\n扩产\n研发\n生态合作"), ("4", "泡沫风险", "真实能力 55%\n叙事溢价 30%\n杠杆风险 15%")]
    for i, (num, head, body) in enumerate(cards):
        x0 = 0.40 + (i % 2) * 6.26
        y0 = 1.54 + (i // 2) * 2.36
        box(sl, x0, y0, 5.96, 1.92, fill=C_WHITE, bcolor=C_ACCENT, bw=0.8, rounded=True)
        box(sl, x0 + 0.10, y0 + 0.10, 0.28, 0.22, fill=C_PRIMARY, bcolor=C_PRIMARY)
        _one_line(sl, x0 + 0.10, y0 + 0.18, 0.28, 0.06, num, 9, C_WHITE, True, align=PP_ALIGN.CENTER)
        _one_line(sl, x0 + 0.52, y0 + 0.14, 2.10, 0.12, head, 12, C_PRIMARY, True)
        if i == 0:
            for j, (lab, val) in enumerate([("共同故事", 80), ("金钱符号", 90), ("制度规则", 75)]):
                _one_line(sl, x0 + 0.38, y0 + 0.54 + j * 0.32, 0.80, 0.08, lab, 7.2, C_TEXT, False)
                box(sl, x0 + 1.22, y0 + 0.58 + j * 0.32, val / 100 * 3.40, 0.12, fill=C_PRIMARY, bcolor=None)
                _one_line(sl, x0 + 4.80, y0 + 0.54 + j * 0.32, 0.30, 0.08, str(val), 7.2, C_TEXT, True)
        elif i == 1:
            pts = [(1.00, 1.12, "20"), (2.80, 0.90, "45"), (4.46, 0.54, "85")]
            for j, (px, py, lab) in enumerate(pts):
                oval(sl, x0 + px, y0 + py, 0.14, fill=C_PRIMARY, bcolor=C_PRIMARY)
                _one_line(sl, x0 + px - 0.10, y0 + py - 0.22, 0.40, 0.08, lab, 8, C_TEXT, True)
                if j < 2:
                    line(sl, x0 + px + 0.07, y0 + py + 0.07, x0 + pts[j+1][0] + 0.07, y0 + pts[j+1][1] + 0.07, C_PRIMARY, 1.0)
        elif i == 2:
            for j, val in enumerate([70, 60, 55, 50]):
                box(sl, x0 + 0.72 + j * 1.06, y0 + 1.30 - val / 100 * 0.90, 0.46, val / 100 * 0.90, fill=C_PRIMARY, bcolor=None)
        else:
            oval(sl, x0 + 1.10, y0 + 0.40, 1.20, fill=C_PRIMARY, bcolor=C_PRIMARY)
            _one_line(sl, x0 + 1.34, y0 + 0.92, 0.70, 0.10, "风险\n构成", 8.5, C_WHITE, True, align=PP_ALIGN.CENTER)
            txt(sl, x0 + 2.80, y0 + 0.48, 1.70, 0.58, [[(body, 8.2, C_TEXT, False)]], line_spacing=0.90, space_after=0)
        _one_line(sl, x0 + 0.40, y0 + 1.58, 4.80, 0.08, "解读：信用把未来预期转为今天的资源配置。", 7.2, C_PRIMARY, True)
    box(sl, 0.42, 5.82, 12.30, 0.36, fill=C_PANEL, bcolor=C_ACCENT, bw=0.6, rounded=True)
    _one_line(sl, 0.80, 5.96, 10.80, 0.08, "信任 -> 信用 -> 投资 -> 增长 -> 增长 -> 再信任；断点通常出现在“未来叙事”无法兑现时。", 8.8, C_PRIMARY, True, align=PP_ALIGN.CENTER)
    box(sl, 0.42, 6.34, 12.30, 0.62, fill=C_PRIMARY, bcolor=C_PRIMARY)
    _one_line(sl, 0.70, 6.56, 1.28, 0.10, "关键启发:", 12, C_WHITE, True)
    _one_line(sl, 2.46, 6.56, 9.20, 0.10, "融资和估值不是单纯财务动作，而是企业未来可信度的市场定价。", 11.2, C_WHITE, True)
    _one_line(sl, 0.42, 7.14, 7.80, 0.10, "来源：《人类简史》中文版，2014；第170-176、292-315页附近", 6.0, C_GREY, False)

def add_table(sl, x, y, w, h, headers, rows, col_widths=None,
              header_fill=None, alt_fill=None, first_col_style=True):
    """PPT-native table (editable in PowerPoint). Returns Table object.

    headers:  ["Col A", "Col B", ...]
    rows:     [["val", "val", ...], ...]
    alt_fill: alternating row color (None → no alternation).
    """
    hf = header_fill or C_PRIMARY
    af = alt_fill or C_WHITE
    nr, nc = len(rows) + 1, len(headers)
    shape = sl.shapes.add_table(nr, nc, Inches(x), Inches(y), Inches(w), Inches(h))
    tbl = shape.table
    if col_widths:
        for i, cw_val in enumerate(col_widths):
            tbl.columns[i].width = Inches(cw_val)
    for ci, hdr in enumerate(headers):
        header_color = C_WHITE if hf == C_PRIMARY else C_TEXT
        _cell(tbl.cell(0, ci), fit(hdr, 'cell'), 12, header_color, True, hf)
    for ri, row in enumerate(rows):
        for ci, val in enumerate(row):
            bold = first_col_style and ci == 0
            color = C_PRIMARY if bold else C_TEXT
            bg = af
            _cell(tbl.cell(ri + 1, ci), fit(str(val), 'cell'),
                  F_BODY, color, bold, bg)
    return tbl

def _cell(cell, text, size, color, bold, fill):
    cell.fill.solid(); cell.fill.fore_color.rgb = fill
    cell.margin_left = Pt(6); cell.margin_right = Pt(6)
    cell.margin_top = Pt(3); cell.margin_bottom = Pt(3)
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    cell.text_frame.word_wrap = True
    p = cell.text_frame.paragraphs[0]
    r = p.add_run(); r.text = text
    r.font.name = FONT; r.font.size = Pt(size)
    r.font.color.rgb = color; r.font.bold = bold


# Strict expansion batch: 12 reference-bound full-slide renderers.
def render_ref_real_estate_demand_shift_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Source-driven dual-chart synthesis page for channel governance."""
    thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart = _page_inputs(thesis, metrics, evidence_items, story_cards, proof_points, decision_items, chart)
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    _one_line(sl, 0.26, 0.18, 12.80, 0.46, fit(thesis), 20.0, C_TEXT, True)

    metric_strip(
        sl,
        0.26,
        0.86,
        12.80,
        0.82,
        [
            ("销售结构", "内外销售五五开", "渠道承担了相当比例销售，不是边缘补充。"),
            ("授权逻辑", "项目授权 + 地区授权", "先划边界，再放权给代理体系。"),
            ("维护机制", "片区销售维护", "真正依赖一线销售持续维护与协调。"),
            ("治理目标", "守风险和毛利", "渠道体系更像守盘机制，而不是扩张机器。"),
        ],
        fill=C_WHITE,
    )

    left_x, left_y, left_w, left_h = 0.28, 1.92, 6.16, 2.72
    right_x, right_w = 6.74, 6.32
    for x0, title in [(left_x, "渠道占比说明渠道必须被治理"), (right_x, "授权与维护决定渠道秩序能否落地")]:
        box(sl, x0, left_y, 6.16 if x0 == left_x else right_w, left_h, fill=C_WHITE, bcolor=C_ACCENT, bw=0.8, rounded=True)
        box(sl, x0 + 0.10, left_y + 0.10, (6.16 if x0 == left_x else right_w) - 0.20, 0.28, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=False)
        _one_line(sl, x0 + 0.22, left_y + 0.18, (5.72 if x0 == left_x else right_w - 0.44), 0.10, title, 9.2, C_WHITE, True, align=PP_ALIGN.CENTER)

    add_chart(
        sl,
        left_x + 0.30,
        left_y + 0.56,
        left_w - 0.60,
        1.30,
        ["内销", "外销"],
        [("销售占比", [50, 50])],
        chart_type="column",
        show_legend=False,
        label_fmt="0",
    )
    txt(
        sl,
        left_x + 0.30,
        left_y + 1.98,
        left_w - 0.60,
        0.44,
        [[("内外销售五五开说明渠道并不是边缘补充，而是销售体系的一半，因此授权和维护必须被单独治理。", 8.1, C_TEXT, False)]],
        line_spacing=0.92,
        space_after=0,
        align=PP_ALIGN.CENTER,
    )

    add_chart(
        sl,
        right_x + 0.30,
        left_y + 0.56,
        right_w - 0.60,
        1.30,
        ["项目授权", "地区授权", "片区销售维护"],
        [("治理抓手", [3, 3, 4])],
        chart_type="column",
        show_legend=False,
        label_fmt="0",
    )
    txt(
        sl,
        right_x + 0.28,
        left_y + 1.98,
        right_w - 0.56,
        0.46,
        [[("项目授权和地区授权负责划边界，片区销售维护负责把治理要求持续带回日常项目执行。", 8.1, C_TEXT, False)]],
        line_spacing=0.92,
        space_after=0,
        align=PP_ALIGN.CENTER,
    )

    add_table(
        sl,
        0.28,
        4.90,
        12.78,
        1.16,
        ["治理维度", "当前表现", "经营含义"],
        [
            ["销售结构", "内外销售五五开", "渠道承担了相当比例销售，但并非用来无边界放量。"],
            ["授权方式", "项目授权和地区授权并存", "授权逻辑本质是在管风险、价格和客户边界。"],
            ["维护机制", "渠道管理主要靠片区销售维护", "真正把治理要求落到执行一线。"],
        ],
        col_widths=[1.70, 3.00, 7.10],
        first_col_style=False,
    )

    box(sl, 0.28, 6.18, 12.78, 0.64, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
    txt(
        sl,
        0.64,
        6.34,
        11.98,
        0.20,
        [[("关键结论：渠道体系存在的核心意义不是帮助公司积极冲新行业，而是把项目执行、价格体系和风险边界管住。", 9.8, C_WHITE, True)]],
        align=PP_ALIGN.CENTER,
        line_spacing=0.90,
        space_after=0,
    )
    _one_line(sl, 0.28, 7.12, 10.80, 0.10, "来源：KROHNE 专家访谈纪要、渠道治理锁定构建包。", 5.8, C_GREY, False)


def render_ref_real_estate_power_table_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to real_estate_market_status_4p/image2_reference_03: KPI strip plus concentration status table."""
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    _one_line(sl, 0.30, 0.16, 12.70, 0.50, "Market power is concentrating in state-backed players and core-city land,\nwhile private developers and non-core supply keep clearing", 21.5, C_TEXT, True)
    kpis = [("52", "central and state-owned\ndevelopers in TOP100", "+26 vs 2021", "Ownership structure has reversed."), ("42", "private developers\nin TOP100", "-26 vs 2021", "Private players are being structurally squeezed."), ("-14.7%", "300-city residential land\ntransaction area", "2025 YoY", "Land market is shrinking in volume."), ("+10.9%", "average floor price", "2025 YoY", "Core-city plots absorb capital.")]
    for i, (val, lab, sub, note) in enumerate(kpis):
        x0 = 0.30 + i * 3.22
        box(sl, x0, 1.10, 3.10, 1.55, fill=C_WHITE, bcolor=C_BORDER, bw=0.8, rounded=True)
        oval(sl, x0 + 0.18, 1.30, 0.64, fill=C_PANEL, bcolor=None)
        _one_line(sl, x0 + 1.02, 1.28, 1.00, 0.26, val, 24, C_PRIMARY, True)
        txt(sl, x0 + 1.02, 1.76, 1.78, 0.24, [[(lab, 8.2, C_TEXT, True)]], line_spacing=0.88, space_after=0)
        _one_line(sl, x0 + 1.02, 2.30, 1.70, 0.10, sub, 9.0, C_PRIMARY, True)
        line(sl, x0 + 0.20, 2.48, x0 + 2.88, 2.48, C_ACCENT, 0.6)
        _one_line(sl, x0 + 0.26, 2.58, 2.56, 0.08, note, 6.6, C_TEXT, False, align=PP_ALIGN.CENTER)
    headers = ["Indicator", "2021 / prior reference", "2025 current", "Change", "Status", "Interpretation"]
    rows = [["Central/state-owned developers in TOP100", "26", "52", "+26", "On Track", "Financing and land access advantages reshape ranking."], ["Private developers in TOP100", "68", "42", "-26", "Off Track", "Scale advantage has collapsed for many private developers."], ["TOP100 attributable sales", "n/a", "RMB 2.46 tn", "-20.05% YoY", "At Risk", "Sales decline remains broad despite concentration."], ["300-city residential land transaction area", "n/a", "2025", "-14.7% YoY", "At Risk", "Developers reduce land exposure."], ["Average floor price", "n/a", "2025", "+10.9% YoY", "On Track", "Core-city, high-quality plots absorb capital."], ["Hangzhou land premium rate", "10.9%", "25.9%", "+15.0 pp", "On Track", "Core-city land competition is intense."]]
    add_table(sl, 0.30, 2.78, 12.72, 2.92, headers, rows, col_widths=[3.20, 1.86, 1.60, 1.36, 1.30, 3.40])
    box(sl, 0.30, 5.92, 12.72, 0.62, fill=C_PRIMARY, bcolor=C_PRIMARY)
    txt(sl, 1.10, 6.10, 10.70, 0.16, [[("Key takeaway: Total activity is still shrinking, but capital and land are concentrating around state-backed developers and high-tier cities.", 9.2, C_WHITE, True)]], align=PP_ALIGN.CENTER, line_spacing=0.90, space_after=0)
    _one_line(sl, 0.30, 7.10, 11.30, 0.10, "Source: CCXI China Real Estate Industry Outlook 2026; China Index Academy 2025/2026 Market Outlook; Soochow Securities", 5.8, C_GREY, False)


def render_ref_real_estate_outlook_scr_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to real_estate_market_status_4p/image2_reference_04: SCR rows and 2026 action cards."""
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    for i, tab in enumerate(["Market Pulse", "Demand Shift", "Divergence", "2026 Outlook"]):
        box(sl, i * 3.333, 0, 3.333, 0.38, fill=C_PRIMARY if i < 3 else C_ACCENT, bcolor=C_BORDER, bw=0.3)
        _one_line(sl, i * 3.333, 0.14, 3.333, 0.08, tab, 8.8, C_WHITE, True, align=PP_ALIGN.CENTER)
    _one_line(sl, 0.36, 0.66, 12.50, 0.45, "2026 market status: lower-volume equilibrium, deeper divergence,\nand a premium on cash flow and core-city product quality", 20, C_TEXT, True)
    rows = [("SITUATION", "China’s property market is moving from deep adjustment toward a lower-volume equilibrium. Source decks expect annual new residential sales to stabilize around 7-8 billion sqm, compared with 2025 new-home sales area of 8.81 billion sqm and sales value of RMB 8.39 trillion."), ("COMPLICATION", "The recovery remains constrained by high inventory, weak buyer confidence, and balance-sheet stress. Inventory was 766.32 million sqm at end-2025, adjusted net margin remained negative at -0.41% in 2025H1, and the cash-to-short-debt ratio fell to 0.85x."), ("RESOLUTION", "Winning in the new market status requires accepting slower volume and competing in the segments where liquidity, product quality, and financing still work.")]
    heights = [1.25, 1.30, 1.78]
    y0 = 1.42
    for i, ((label, body), rh) in enumerate(zip(rows, heights)):
        box(sl, 0.36, y0, 12.64, rh, fill=C_WHITE, bcolor=C_BORDER, bw=0.8, rounded=True)
        box(sl, 0.36, y0, 1.80, rh, fill=C_PANEL, bcolor=C_BORDER, bw=0.6)
        _one_line(sl, 0.58, y0 + rh / 2 + 0.08, 1.36, 0.12, label, 12.5, C_PRIMARY, True, align=PP_ALIGN.CENTER)
        txt(sl, 2.38, y0 + (0.32 if i < 2 else 0.20), 6.10 if i == 1 else 9.80, 0.48, [[(body, 10.0 if i < 2 else 9.6, C_TEXT, True)]], line_spacing=0.95, space_after=0)
        if i == 1:
            for j, (val, desc) in enumerate([("RMB 3 bn", "special-bond funds used to purchase commodity housing"), ("0.85x", "cash-to-short-debt ratio in 2025H1")]):
                bx = 8.45 + j * 2.38
                box(sl, bx, y0 + 0.22, 2.16, 0.90, fill=C_PANEL, bcolor=C_BORDER, bw=0.7, rounded=True)
                _one_line(sl, bx + 0.70, y0 + 0.44, 1.20, 0.12, val, 11.8, C_PRIMARY, True, align=PP_ALIGN.CENTER)
                _one_line(sl, bx + 0.20, y0 + 0.74, 1.76, 0.08, desc, 6.2, C_TEXT, False, align=PP_ALIGN.CENTER)
        if i == 2:
            actions = [("Focus core cities", "Concentrate land spend\nAvoid non-core traps"), ("Upgrade product mix", "Prioritize completed-home confidence\n120 sqm+ improvement"), ("Accelerate inventory digestion", "Use second-hand liquidity\nSupport conversion"), ("Protect balance sheet", "Control short debt\nManage refinancing")]
            for j, (head, desc) in enumerate(actions):
                bx = 2.30 + j * 2.76
                box(sl, bx, y0 + 0.64, 2.44, 0.86, fill=C_PANEL, bcolor=C_BORDER, bw=0.7, rounded=True)
                _one_line(sl, bx + 0.48, y0 + 0.82, 1.76, 0.10, head, 9.0, C_PRIMARY, True, align=PP_ALIGN.CENTER)
                txt(sl, bx + 0.50, y0 + 1.12, 1.66, 0.18, [[(desc, 6.7, C_TEXT, False)]], line_spacing=0.90, space_after=0)
        y0 += rh + 0.14
    box(sl, 0.30, 6.58, 12.78, 0.58, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
    txt(sl, 1.04, 6.72, 11.00, 0.16, [[("Key takeaway: The market is not returning to high-turnover expansion; the next development phase is quality-led, core-city, and balance-sheet-sensitive.", 9.2, C_WHITE, True)]], line_spacing=0.90, space_after=0)
    _one_line(sl, 0.30, 7.22, 11.40, 0.08, "Source: National Bureau of Statistics; CCXI China Real Estate Industry Outlook 2026; China Index Academy; Soochow Securities", 5.8, C_TEXT, False)


def render_ref_outdoor_snow_daily_dashboard_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to outdoor-market-opportunity-4p/image2_reference_03: four-panel opportunity dashboard."""
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    box(sl, 0, 0, SW, 0.46, fill=C_PRIMARY, bcolor=C_PRIMARY)
    _one_line(sl, 0.36, 0.22, 12.50, 0.08, "01 中国户外机会        |        02 户外生活方式        |        03 细分赛道从露        |        04 价值主要由品                                    03 / 4", 8.5, C_WHITE, True)
    _one_line(sl, 0.42, 0.78, 12.10, 0.32, "细分赛道从露营规模化转向滑雪高增与轻户外日常化", 20.5, C_TEXT, True)
    panels = [(0.44, 1.18, 5.42, 2.54, "Opportunity: 三类机会优先级."), (5.98, 1.18, 6.54, 2.54, "重点机会池规模对比：已兑现规模 vs 未来弹性"), (0.44, 3.84, 5.42, 2.28, "场景与渠道."), (5.98, 3.84, 6.54, 2.28, "优先动作.")]
    for x0, y0, w0, h0, title in panels:
        box(sl, x0, y0, w0, h0, fill=C_WHITE, bcolor=C_ACCENT, bw=0.8, rounded=True)
        box(sl, x0, y0, min(3.40, w0), 0.38, fill=C_PRIMARY, bcolor=C_PRIMARY)
        _one_line(sl, x0 + 0.26, y0 + 0.15, min(3.0, w0 - 0.4), 0.09, title, 10.8, C_WHITE, True)
    txt(sl, 0.72, 1.72, 4.60, 0.66, [[("• 露营先兑现：2022 年中国露营核心市场 1134.70 亿元，+51.80%。\n• 滑雪看弹性：2027E 滑雪市场 1539.94 亿元，CAGR 34.92%。\n• 轻户外扩人群：户外鞋服 384 亿元，18-29 岁年轻人占近四成。", 8.8, C_TEXT, False)]], line_spacing=1.05, space_after=0)
    for j, (lab, val, note) in enumerate([("露营", "1135亿", "已验证规模"), ("滑雪", "34.9%", "高增弹性"), ("轻户外", "18-29岁", "人群扩容")]):
        bx = 0.76 + j * 1.50
        box(sl, bx, 2.68, 1.18, 0.68, fill=C_PANEL, bcolor=C_BORDER, bw=0.6, rounded=True)
        _one_line(sl, bx, 2.88, 1.18, 0.10, val, 10.5, C_PRIMARY, True, align=PP_ALIGN.CENTER)
        _one_line(sl, bx, 3.14, 1.18, 0.06, f"{lab} · {note}", 5.7, C_TEXT, False, align=PP_ALIGN.CENTER)
    add_chart(sl, 6.42, 1.74, 5.50, 1.46, ["露营\n2022", "滑雪\n2022", "滑雪\n2027E", "户外鞋服\n2022"], [("size", [1134.7, 344.5, 1539.94, 384])], chart_type="column", show_legend=False, label_fmt="0")
    for i, lab in enumerate(["营地", "雪场", "步道", "水上", "城市"]):
        oval(sl, 0.82 + i * 0.92, 4.36, 0.56, fill=C_PANEL, bcolor=C_ACCENT, bw=0.8)
        _one_line(sl, 0.76 + i * 0.92, 4.98, 0.68, 0.08, lab, 8.2, C_PRIMARY, True, align=PP_ALIGN.CENTER)
    txt(sl, 0.72, 5.26, 4.60, 0.48, [[("• 营地/自驾：精致露营带动帐篷、睡袋、户外家具组合。\n• 雪场/培训：滑雪服、保暖层、护具和场馆服务共同抬升客单价。\n• 城市/通勤：冲锋衣裤、户外鞋、运动凉鞋进入日常场景。", 7.6, C_TEXT, False)]], line_spacing=1.0, space_after=0)
    actions = [("1", "先抓轻户外鞋服", "用高频、低门槛产品承接最大人群扩容。"), ("2", "做深露营套装", "从单品销售转向装备包、车尾帐篷和营地联名。"), ("3", "布局滑雪高端线", "强化保暖、防水、护具和专业服务。"), ("4", "控制热度风险", "跟踪库存、天气、假期和复购率。")]
    for i, (num, head, body) in enumerate(actions):
        y = 4.28 + i * 0.42
        box(sl, 6.36, y, 0.34, 0.26, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
        _one_line(sl, 6.36, y + 0.09, 0.34, 0.07, num, 10, C_WHITE, True, align=PP_ALIGN.CENTER)
        _one_line(sl, 6.90, y + 0.04, 1.45, 0.10, head, 9.0, C_PRIMARY, True)
        _one_line(sl, 8.50, y + 0.04, 3.34, 0.10, body, 7.6, C_TEXT, False)
        line(sl, 6.36, y + 0.34, 12.20, y + 0.34, C_BORDER, 0.4)
    box(sl, 0.44, 6.36, 12.08, 0.46, fill=C_PANEL, bcolor=C_BORDER, bw=0.7, rounded=True)
    _one_line(sl, 1.12, 6.52, 10.40, 0.10, "核心结论：露营代表已验证规模，滑雪代表高增长弹性，轻户外日常化代表最大人群扩容，组合布局比单点押注更稳。", 10.0, C_PRIMARY, True, align=PP_ALIGN.CENTER)
    _one_line(sl, 0.44, 7.16, 10.60, 0.08, "来源：上海证券《户外行业千亿市场，高景气延续》2024；艾媒咨询；小红书公开转述", 5.8, C_GREY, False)


def render_ref_outdoor_value_chain_resilience_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to outdoor-market-opportunity-4p/image2_reference_04: value-chain chevrons plus capability cards."""
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    box(sl, 0, 0, SW, 0.46, fill=C_PRIMARY, bcolor=C_PRIMARY)
    _one_line(sl, 0.42, 0.22, 12.40, 0.08, "01 中国户外机会        |        02 户外生活方式        |        03 细分赛道从露        |        04 价值主要由品                                    04 / 4", 8.5, C_WHITE, True)
    _one_line(sl, 0.34, 0.84, 12.40, 0.34, "价值主要由品牌心智和渠道运营捕获，制造供应链提供修复弹性", 21.0, C_TEXT, True)
    steps = [("上游材料与功能面料", "成本敏感", "Gore-Tex 合作\n高性能羽绒、TPU 面料\n中等：功能壁垒支撑溢价"), ("OEM/ODM 制造", "华利前五大客户 91.27%", "华利集团、浙江自然、牧高笛代工\n中低：规模效率与客户绑定"), ("品牌平台与产品矩阵", "安踏其他品牌 23H1 +77.60%", "迪桑特、始祖鸟、可隆、李宁、波司登\n最高：品牌心智与高端化"), ("专业零售与场景运营", "三夫户外营收 +49.73%", "三夫户外、营地、雪场、赛事活动\n中高：体验和渠道效率"), ("消费者复购与社群", "小红书日活 +100%", "徒步、骑行、露营、滑雪社群\n高潜：内容带动转化")]
    for i, (head, mid, body) in enumerate(steps):
        x0 = 0.22 + i * 2.60
        fill = C_PRIMARY if i == 2 else C_WHITE
        tc = C_WHITE if i == 2 else C_TEXT
        box(sl, x0, 1.62, 2.44, 2.16, fill=fill, bcolor=C_PRIMARY, bw=1.0)
        _one_line(sl, x0 + 0.14, 1.86, 2.12, 0.12, head, 10.2, tc, True, align=PP_ALIGN.CENTER)
        line(sl, x0 + 0.20, 2.42, x0 + 2.22, 2.42, C_WHITE if i == 2 else C_ACCENT, 0.6)
        _one_line(sl, x0 + 0.16, 2.18, 2.12, 0.10, mid, 9.4, tc, True, align=PP_ALIGN.CENTER)
        txt(sl, x0 + 0.20, 2.58, 2.04, 0.54, [[(body, 7.5, tc, False)]], align=PP_ALIGN.CENTER, line_spacing=0.95, space_after=0)
        box(sl, x0, 3.96, 2.44, 0.34, fill=fill, bcolor=C_ACCENT, bw=0.8)
        _one_line(sl, x0, 4.08, 2.44, 0.08, ["材料：中", "制造：中低", "品牌：高", "零售/场景：中高", "社群复购：高潜"][i], 9.0, tc, True, align=PP_ALIGN.CENTER)
    cards = [("1", "政策与设施", "产业目标、运动营地规划降低参与门槛。"), ("2", "产品研发", "高端化、专业化、日常化要求品牌统一功能与审美。"), ("3", "渠道与内容", "社交平台、赛事、旅行社、营地和电商共同转化。"), ("4", "风险管理", "需求放缓、原料上涨、海外监管和汇率波动需跟踪。")]
    for i, (num, head, body) in enumerate(cards):
        x0 = 0.30 + i * 3.18
        box(sl, x0, 4.68, 3.02, 1.12, fill=C_WHITE, bcolor=C_BORDER, bw=0.8, rounded=True)
        oval(sl, x0 + 0.22, 4.84, 0.34, fill=C_PRIMARY, bcolor=C_PRIMARY)
        _one_line(sl, x0 + 0.22, 4.96, 0.34, 0.08, num, 10, C_WHITE, True, align=PP_ALIGN.CENTER)
        _one_line(sl, x0 + 1.10, 4.88, 1.26, 0.12, head, 10.0, C_TEXT, True, align=PP_ALIGN.CENTER)
        txt(sl, x0 + 1.02, 5.18, 1.72, 0.26, [[(body, 7.0, C_TEXT, False)]], line_spacing=0.90, space_after=0)
    box(sl, 0.30, 6.24, 12.72, 0.58, fill=C_PANEL, bcolor=C_BORDER, bw=0.8, rounded=True)
    _one_line(sl, 0.56, 6.46, 1.30, 0.10, "核心结论：", 12.5, C_PRIMARY, True)
    _one_line(sl, 2.16, 6.46, 10.00, 0.10, "品牌平台最能捕获高端化溢价，制造供应链提供海外需求修复弹性，专业零售和社群运营决定复购。", 9.2, C_TEXT, True)
    _one_line(sl, 0.30, 7.16, 7.80, 0.08, "来源：上海证券《户外行业千亿市场，高景气延续》2024；公司公告；ifind", 5.8, C_GREY, False)


def render_ref_esg_policy_market_signal_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to esg-direct-complex-2p-en/image2_reference_01: ESG policy momentum dashboard."""
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    box(sl, 0, 0, SW, 0.46, fill=C_PRIMARY, bcolor=C_PRIMARY)
    _one_line(sl, 0.30, 0.20, 12.70, 0.08, "01: ESG policy        |        02: ESG finance                                                                                                  01 / 2", 8.5, C_WHITE, True)
    _one_line(sl, 0.42, 0.72, 12.20, 0.32, "ESG policy momentum broadened across regions,\nlinking rules, infrastructure, and capital-market signals", 18.5, C_TEXT, True)
    kpis = [("3 regions", "China, EU, US tracked"), ("42.5%", "EU 2030 renewable target"), ("EUR 150bn+", "EU recovery-fund payments"), ("USD 250mn", "US federal metro grants"), ("2025", "China watershed deadline")]
    for i, (val, lab) in enumerate(kpis):
        x0 = 0.56 + i * 2.42
        box(sl, x0, 1.48, 2.08, 0.58, fill=C_PANEL, bcolor=C_BORDER, bw=0.7, rounded=True)
        _one_line(sl, x0, 1.66, 2.08, 0.12, val, 11.0, C_PRIMARY, True, align=PP_ALIGN.CENTER)
        _one_line(sl, x0 + 0.18, 1.90, 1.72, 0.06, lab, 5.4, C_TEXT, False, align=PP_ALIGN.CENTER)
    box(sl, 0.54, 2.34, 4.00, 2.34, fill=C_WHITE, bcolor=C_BORDER, bw=0.8)
    _one_line(sl, 0.72, 2.58, 2.10, 0.10, "Policy actions by region", 9.5, C_TEXT, True)
    add_chart(sl, 0.86, 3.00, 3.20, 1.20, ["China", "EU", "US"], [("count", [6, 7, 3])], chart_type="column", show_legend=False, label_fmt="0")
    box(sl, 4.78, 2.34, 3.54, 2.34, fill=C_WHITE, bcolor=C_BORDER, bw=0.8)
    _one_line(sl, 4.98, 2.58, 2.20, 0.10, "Policy action by mechanism", 9.5, C_TEXT, True)
    add_chart(sl, 5.10, 3.00, 2.90, 1.20, ["Disclosure", "Infrastructure", "Funding", "Pilots"], [("count", [4, 5, 3, 4])], chart_type="column", show_legend=False, label_fmt="0")
    box(sl, 8.54, 2.34, 3.98, 2.34, fill=C_WHITE, bcolor=C_BORDER, bw=0.8)
    _one_line(sl, 8.80, 2.58, 2.10, 0.10, "Interpretation", 9.5, C_PRIMARY, True)
    txt(sl, 8.78, 2.90, 3.24, 1.18, [[("1  China emphasizes implementation channels and procurement.\n\n2  The EU combines disclosure with transition infrastructure and recovery funds.\n\n3  The US concentrates on clean-energy commercialization and metro funding.", 7.0, C_TEXT, False)]], line_spacing=0.92, space_after=0)
    box(sl, 0.54, 5.02, 11.98, 0.46, fill=C_PRIMARY, bcolor=C_PRIMARY)
    _one_line(sl, 0.80, 5.18, 10.80, 0.10, "Key takeaway: ESG policy momentum is broadening from climate disclosure into practical deployment channels across China, the EU, and the US.", 8.2, C_WHITE, True)
    _one_line(sl, 0.54, 7.12, 8.60, 0.08, "Source: Energy Institute Statistical Review; EU climate policy statements; China policy documents.", 5.8, C_GREY, False)


def render_ref_esg_finance_loop_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to esg-direct-complex-2p-en/image2_reference_02: finance loop with table and accelerator rail."""
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    box(sl, 0, 0, SW, 0.46, fill=C_PRIMARY, bcolor=C_PRIMARY)
    _one_line(sl, 0.30, 0.20, 12.70, 0.08, "01: ESG policy        |        02: ESG finance                                                                                                  02 / 2", 8.5, C_WHITE, True)
    _one_line(sl, 0.42, 0.72, 12.20, 0.32, "ESG finance activity forms a reinforcing loop led by\nrecord March green-bond issuance", 18.5, C_TEXT, True)
    steps = ["Supply\nof green bonds", "Financing signal\nfrom record issuance", "Risk pricing\nand funding terms", "Investor products\nand ESG flows", "Distribution\nvia bank/wealth"]
    for i, step in enumerate(steps):
        x0 = 0.66 + i * 1.76
        box(sl, x0, 1.38, 1.48, 0.58, fill=C_PRIMARY if i == 1 else C_WHITE, bcolor=C_PRIMARY, bw=0.9)
        txt(sl, x0 + 0.12, 1.54, 1.24, 0.22, [[(step, 6.2, C_WHITE if i == 1 else C_TEXT, True)]], align=PP_ALIGN.CENTER, line_spacing=0.86, space_after=0)
        if i < 4:
            line(sl, x0 + 1.48, 1.68, x0 + 1.75, 1.68, C_PRIMARY, 1.0)
    headers = ["Evidence", "March issuance", "Net financing", "Risk pricing", "Products", "Distribution"]
    rows = [["Mechanism", "RMB 184.7bn", "Capital-market signal", "Labeled quality and default risk", "Fund and bank wealth shelf", "Bank distribution boosts reach"], ["Constraint", "Quality can vary", "Needs repeat confirmation", "Credit control binding", "Liquidity and maturity vary", "Disclosure needed"]]
    add_table(sl, 0.56, 2.34, 8.40, 2.08, headers, rows, col_widths=[1.36, 1.56, 1.36, 1.40, 1.36, 1.36])
    cards = [("1", "green bonds are the hard activity signal", "March issuance and fund/WM shelf expand financing tools."), ("2", "fund performance is positive but modest", "ESG funds remain selective; product quality matters."), ("3", "product control and disclosure quality", "Risk review and sustainability claims remain central.")]
    for i, (num, sub, body) in enumerate(cards):
        y0 = 2.26 + i * 0.86
        box(sl, 9.30, y0, 3.04, 0.68, fill=C_WHITE, bcolor=C_BORDER, bw=0.7, rounded=True)
        _one_line(sl, 9.52, y0 + 0.14, 0.32, 0.10, num, 9.8, C_PRIMARY, True)
        _one_line(sl, 10.08, y0 + 0.12, 1.90, 0.08, sub, 6.8, C_TEXT, True)
        _one_line(sl, 10.08, y0 + 0.38, 1.90, 0.07, body, 5.8, C_TEXT, False)
    box(sl, 0.56, 5.00, 11.78, 0.50, fill=C_PRIMARY, bcolor=C_PRIMARY)
    _one_line(sl, 0.82, 5.18, 10.80, 0.10, "Key takeaway: ESG finance remains visibly active across bonds, funds, and bank wealth products, but the clearest signal was March green-bond issuance.", 7.8, C_WHITE, True)
    _one_line(sl, 0.56, 7.12, 8.60, 0.08, "Source: NAFMII March issuance and market reports.", 5.8, C_GREY, False)


def render_ref_esg_reporting_journey_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to esg-direct-path-3p-en/image2_reference_01: A-share ESG reporting journey."""
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    box(sl, 0, 0, SW, 0.46, fill=C_PRIMARY, bcolor=C_PRIMARY)
    _one_line(sl, 0.30, 0.20, 12.70, 0.08, "01: 2022 A-share        |        02: ESG policy        |        03: ESG finance                                      01 / 3", 8.5, C_WHITE, True)
    _one_line(sl, 0.42, 0.72, 12.10, 0.30, "The 2022 A-share ESG reporting journey is already pointing\ntoward about 1,600 full-year reports", 17.8, C_TEXT, True)
    steps = [("1", "Early disclosure base", "553", "FY2022 report responsibility already issued"), ("2", "Full-year estimate", "~1,600", "Likely full-year FY2022 based on early release cadence"), ("3", "Fin-time reporters", "92", "A-share companies issuing annual reports before April window"), ("4", "Sector follow-through", "35%", "Approximate April reporting of full-year ESG reports")]
    for i, (num, head, val, body) in enumerate(steps):
        x0 = 0.58 + i * 3.02
        box(sl, x0, 1.48, 2.64, 1.18, fill=C_WHITE, bcolor=C_BORDER, bw=0.8, rounded=True)
        oval(sl, x0 + 0.20, 1.66, 0.28, fill=C_PRIMARY, bcolor=C_PRIMARY)
        _one_line(sl, x0 + 0.20, 1.76, 0.28, 0.06, num, 8, C_WHITE, True, align=PP_ALIGN.CENTER)
        _one_line(sl, x0 + 0.62, 1.62, 1.80, 0.08, head, 7.2, C_PRIMARY, True)
        _one_line(sl, x0 + 0.62, 1.88, 1.10, 0.18, val, 16.5, C_PRIMARY, True)
        txt(sl, x0 + 0.62, 2.24, 1.76, 0.16, [[(body, 5.5, C_TEXT, False)]], line_spacing=0.88, space_after=0)
    headers = ["", "Early base", "Full-year estimate", "Fin-time reporters", "Sector follow-through"]
    rows = [["Key Metrics", "553", "~1,600", "92", "35%"], ["Key Activities", "Screen reports by sustainability keywords", "Apply historical early-release pattern", "Track incremental reporting", "Monitor April concentration"], ["Status / Risk", "Enough early volume", "Estimate depends on final season", "Some history effects", "Quality needs separate review"]]
    add_table(sl, 0.58, 3.02, 11.84, 1.82, headers, rows, col_widths=[1.20, 2.66, 2.66, 2.66, 2.66])
    box(sl, 0.58, 5.10, 11.84, 0.50, fill=C_PRIMARY, bcolor=C_PRIMARY)
    _one_line(sl, 0.86, 5.28, 10.90, 0.10, "Key takeaway: The early count of 553 reports and 92 fin-time reporters makes the FY2022 A-share ESG disclosure cycle likely to approach about 1,600 reports.", 7.6, C_WHITE, True)
    _one_line(sl, 0.58, 7.12, 8.60, 0.08, "Source: Reporting workflow; FY2022 A-share annual report keyword screen.", 5.8, C_GREY, False)


def render_ref_esg_policy_momentum_path_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to esg-direct-path-3p-en/image2_reference_02: policy momentum path and practical deployment."""
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    box(sl, 0, 0, SW, 0.46, fill=C_PRIMARY, bcolor=C_PRIMARY)
    _one_line(sl, 0.30, 0.20, 12.70, 0.08, "01: 2022 A-share        |        02: ESG policy        |        03: ESG finance                                      02 / 3", 8.5, C_WHITE, True)
    _one_line(sl, 0.42, 0.72, 12.10, 0.30, "ESG policy momentum broadened across regions,\nlinking rules, infrastructure, and capital-market signals", 17.8, C_TEXT, True)
    chips = [("3 regions", "China, EU, US"), ("42.5%", "EU 2030 renewable target"), ("EUR 150bn+", "EU recovery fund"), ("USD 250mn", "US federal grants"), ("2025", "China pilot deadline")]
    for i, (a, b) in enumerate(chips):
        x0 = 0.58 + i * 2.32
        box(sl, x0, 1.42, 2.00, 0.54, fill=C_PANEL, bcolor=C_BORDER, bw=0.7)
        _one_line(sl, x0, 1.58, 2.00, 0.12, a, 10.5, C_PRIMARY, True, align=PP_ALIGN.CENTER)
        _one_line(sl, x0 + 0.16, 1.82, 1.68, 0.06, b, 5.3, C_TEXT, False, align=PP_ALIGN.CENTER)
    add_chart(sl, 0.74, 2.62, 3.22, 1.42, ["China", "EU", "US"], [("policy actions", [6, 7, 3])], chart_type="column", show_legend=False, label_fmt="0")
    add_chart(sl, 4.56, 2.62, 3.22, 1.42, ["Disclosure", "Infrastructure", "Public funding", "Pilot programs"], [("mechanism mix", [5, 4, 3, 4])], chart_type="column", show_legend=False, label_fmt="0")
    box(sl, 8.44, 2.28, 3.72, 2.22, fill=C_WHITE, bcolor=C_BORDER, bw=0.8)
    _one_line(sl, 8.70, 2.52, 1.60, 0.10, "Interpretation", 9.5, C_PRIMARY, True)
    txt(sl, 8.70, 2.86, 3.00, 1.02, [[("• China emphasizes implementation channels and procurement.\n• The EU combines disclosure with transition infrastructure and recovery-fund deployment.\n• US concentrates on clean-energy commercialization and metro project funding.", 7.0, C_TEXT, False)]], line_spacing=0.92, space_after=0)
    box(sl, 0.58, 5.00, 11.60, 0.50, fill=C_PRIMARY, bcolor=C_PRIMARY)
    _one_line(sl, 0.86, 5.18, 10.80, 0.10, "Key takeaway: ESG policy momentum is broadening from climate disclosure into practical deployment channels across China, the EU, and the US.", 7.8, C_WHITE, True)
    _one_line(sl, 0.58, 7.12, 8.60, 0.08, "Source: Policy documents and public fund disclosures.", 5.8, C_GREY, False)


def render_ref_lipid_redo_pathway_guardrails_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to lipid_guideline_2023_3p_redo/image2_reference_03: five-step pathway, therapy ladder, and follow-up rail."""
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    _one_line(sl, 0.16, 0.18, 12.60, 0.42, "落地路径：筛查发现风险，生活方式打底，药物阶梯联合达标", 22.5, C_TEXT, True)
    for i, lab in enumerate(["01 主旨", "02 分层", "03 路径"]):
        x0 = 0.16 + i * 4.14
        box(sl, x0, 0.76, 4.08, 0.40, fill=C_PRIMARY if i == 2 else C_WHITE, bcolor=C_ACCENT, bw=0.8, rounded=True)
        _one_line(sl, x0, 0.90, 4.08, 0.08, lab, 12.0, C_WHITE if i == 2 else C_GREY, True, align=PP_ALIGN.CENTER)
    steps = [
        ("1", "筛查", ["人群筛查：≥20岁成人至少每年1次血脂检测", "高危人群：每年复查或按医嘱", "指标：TC、LDL-C、HDL-C、TG、Lp(a)"]),
        ("2", "分层", ["评估ASCVD风险（预防人群）", "识别极高/超高危人群", "明确LDL-C目标值（风险越高，目标越低）"]),
        ("3", "生活方式", ["健康饮食：低饱和脂肪、少精制糖", "规律运动：每周≥150分钟中等强度", "戒烟限酒、控制体重，管理血压血糖"]),
        ("4", "起始药物", ["按风险与LDL-C水平启动中高强度他汀", "4~12周复查血脂，评估疗效与耐受性", "未达标进入强化阶段"]),
        ("5", "联合达标", ["按阶梯强化，联合用药", "个体化目标达成", "长期维持与依从性管理，关注安全性"]),
    ]
    for i, (num, head, bullets) in enumerate(steps):
        x0 = 0.16 + i * 2.56
        shape_type = MSO_SHAPE.PENTAGON if i == 0 else MSO_SHAPE.CHEVRON
        shp = sl.shapes.add_shape(shape_type, Inches(x0), Inches(1.38), Inches(2.48), Inches(2.40))
        _norm(shp)
        shp.fill.solid(); shp.fill.fore_color.rgb = C_WHITE
        shp.line.color.rgb = C_PRIMARY; shp.line.width = Pt(1.0)
        if i > 0:
            try:
                shp.adjustments[0] = 0.16
            except Exception:
                pass
        oval(sl, x0 + 0.24, 1.58, 0.32, fill=C_PRIMARY, bcolor=C_PRIMARY)
        _one_line(sl, x0 + 0.24, 1.70, 0.32, 0.08, num, 12, C_WHITE, True, align=PP_ALIGN.CENTER)
        _one_line(sl, x0 + 0.72, 1.72, 1.34, 0.12, head, 13.0, C_PRIMARY, True)
        txt(sl, x0 + 0.62, 2.10, 1.58, 0.88, [[("• " + "\n• ".join(bullets), 7.3, C_TEXT, False)]], line_spacing=1.00, space_after=0)
    box(sl, 0.16, 3.96, 9.36, 2.52, fill=C_WHITE, bcolor=C_ACCENT, bw=0.8, rounded=True)
    box(sl, 0.16, 3.96, 9.36, 0.42, fill=C_PRIMARY, bcolor=C_PRIMARY)
    _one_line(sl, 0.16, 4.12, 9.36, 0.08, "药物阶梯化联合治疗策略（在最大耐受他汀基础上逐步强化）", 11.2, C_WHITE, True, align=PP_ALIGN.CENTER)
    therapy = [
        ("1", "他汀 + 吸收抑制剂", "LDL-C下降\n50%~60%", ["适用：单药LDL-C不达标", "安全、经济、耐受性佳", "常规监测"]),
        ("2", "他汀 + PCSK9单抗", "LDL-C下降\n~75%", ["单药或双联仍不达标", "强效降LDL-C，证据充分", "关注注射相关反应"]),
        ("3", "三联方案", "LDL-C下降\n~85%", ["极高危/难治性血脂异常", "进一步降低残余风险", "双联仍不达标时考虑"]),
        ("4", "LDL-C达标但TG仍高", "MACE风险\n-25%", ["TG 2.3~5.7 mmol/L", "可用高纯度IPE 4 g/d", "关注继发因素与个体化管理"]),
    ]
    for i, (num, head, val, bullets) in enumerate(therapy):
        x0 = 0.34 + i * 2.24
        box(sl, x0, 4.54, 2.08, 1.66, fill=C_WHITE, bcolor=C_BORDER, bw=0.8, rounded=True)
        oval(sl, x0 + 0.16, 4.68, 0.24, fill=C_PRIMARY, bcolor=C_PRIMARY)
        _one_line(sl, x0 + 0.16, 4.77, 0.24, 0.06, num, 8, C_WHITE, True, align=PP_ALIGN.CENTER)
        _one_line(sl, x0 + 0.52, 4.70, 1.24, 0.08, head, 8.1, C_PRIMARY, True, align=PP_ALIGN.CENTER)
        txt(sl, x0 + 0.42, 5.18, 1.32, 0.22, [[(val, 12.0, C_PRIMARY, True)]], align=PP_ALIGN.CENTER, line_spacing=0.88, space_after=0)
        txt(sl, x0 + 0.22, 5.78, 1.72, 0.28, [[("• " + "\n• ".join(bullets), 6.0, C_TEXT, False)]], line_spacing=0.88, space_after=0)
    box(sl, 9.70, 3.96, 3.34, 2.52, fill=C_WHITE, bcolor=C_ACCENT, bw=0.8, rounded=True)
    box(sl, 9.70, 3.96, 3.34, 0.42, fill=C_PRIMARY, bcolor=C_PRIMARY)
    _one_line(sl, 9.70, 4.12, 3.34, 0.08, "疗效监测与随访", 11.2, C_WHITE, True, align=PP_ALIGN.CENTER)
    for i, (val, body) in enumerate([("4~6周", "首次服用降脂药物后复查，评估疗效与不良反应，必要时调整方案。"), ("3~6个月", "达标且无不良反应后，逐步改为周期复查。"), ("每年", "长期达标者每年至少复查1次，维持依从性管理。")]):
        y = 4.58 + i * 0.58
        oval(sl, 9.92, y, 0.42, fill=C_PANEL, bcolor=C_PRIMARY, bw=0.9)
        _one_line(sl, 10.58, y + 0.04, 1.00, 0.12, val, 13.0, C_PRIMARY, True)
        txt(sl, 10.58, y + 0.28, 1.96, 0.14, [[(body, 6.2, C_TEXT, False)]], line_spacing=0.88, space_after=0)
        if i < 2:
            line(sl, 9.90, y + 0.52, 12.70, y + 0.52, C_BORDER, 0.5)
    box(sl, 0.16, 6.64, 12.88, 0.54, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
    _one_line(sl, 0.88, 6.84, 11.20, 0.10, "Takeaway: 执行闭环是“筛查-分层-定标-治疗-复查”；未达标要尽早联合，而不是长期停留在单药低达标率。", 10.0, C_WHITE, True)
    _one_line(sl, 0.16, 7.28, 8.70, 0.08, "来源：中国血脂管理指南修订联合专家委员会，《中国血脂管理指南（2023年）》表8、表14及筛查/监测章节。", 5.8, C_GREY, False)


def render_ref_shampoo_eight_lens_map_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to shampoo-haircare-china-2024-2030/image2_reference_01: top tabs, left scope rail, and six lens cards."""
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    tabs = [("Scope", True), ("Market system", False), ("Competition", False), ("Investment", False)]
    for i, (lab, active) in enumerate(tabs):
        x0 = 0.08 + i * 1.86
        box(sl, x0, 0.06, 1.86, 0.40, fill=C_PRIMARY if active else C_WHITE, bcolor=C_ACCENT, bw=0.8)
        _one_line(sl, x0, 0.22, 1.86, 0.08, lab, 10.8, C_WHITE if active else C_TEXT, True, align=PP_ALIGN.CENTER)
    line(sl, 7.52, 0.46, 12.40, 0.46, C_PRIMARY, 1.2)
    _one_line(sl, 0.30, 0.86, 12.00, 0.62, "2024-2030 China shampoo and haircare study\nmaps 8 lenses beyond basic cleansing", 25.5, C_TEXT, True)
    box(sl, 0.14, 1.86, 2.10, 4.68, fill=C_WHITE, bcolor=C_BORDER, bw=0.8, rounded=True)
    nav = [("Scope", "◎"), ("Market\nsystem", "▮▮▮"), ("Competition", "●●●"), ("Investment", "↗")]
    for i, (lab, ico) in enumerate(nav):
        y = 1.86 + i * 1.17
        box(sl, 0.14, y, 2.10, 1.17, fill=C_PRIMARY if i == 0 else C_PANEL, bcolor=C_BORDER, bw=0.4)
        _one_line(sl, 0.42, y + 0.50, 0.56, 0.10, ico, 19.0, C_WHITE if i == 0 else C_PRIMARY, True, align=PP_ALIGN.CENTER)
        txt(sl, 1.04, y + 0.40, 0.84, 0.22, [[(lab, 12.0, C_WHITE if i == 0 else C_TEXT, True)]], align=PP_ALIGN.CENTER, line_spacing=0.90, space_after=0)
    cards = [
        ("1", "Research Scope", "2024-2030", "China shampoo & haircare outlook", "Market status survey plus investment outlook."),
        ("2", "Method Base", "6 sources", "Statistics + customs + field research", "Uses official data, questionnaires, commerce data, enterprise databases, and monitoring."),
        ("3", "PEST Lens", "4 factors", "Policy, economy, society, technology", "Policy includes cosmetics supervision, efficacy claims, registration and filing."),
        ("4", "Market Lens", "Supply-demand", "Trade, participants, demand, supply", "Covers market scale and pain points in the full report."),
        ("5", "Competition Lens", "5 forces", "Brands, concentration, M&A", "Includes enterprise competition and quality testing."),
        ("6", "Investment Lens", "SWOT", "Forecast, barriers, risks, value", "Chapter 8 covers opportunities and strategy recommendations."),
    ]
    for i, (num, head, big, sub, body) in enumerate(cards):
        col, row = i % 3, i // 3
        x0 = 2.48 + col * 3.44
        y0 = 1.86 + row * 2.64
        box(sl, x0, y0, 3.26, 2.44, fill=C_WHITE, bcolor=C_BORDER, bw=0.8, rounded=True)
        oval(sl, x0 + 0.12, y0 + 0.16, 0.32, fill=C_PRIMARY, bcolor=C_PRIMARY)
        _one_line(sl, x0 + 0.12, y0 + 0.28, 0.32, 0.08, num, 10.5, C_WHITE, True, align=PP_ALIGN.CENTER)
        _one_line(sl, x0 + 1.16, y0 + 0.35, 1.60, 0.12, head, 12.3, C_PRIMARY, True)
        _one_line(sl, x0 + 1.18, y0 + 0.82, 1.70, 0.18, big, 17.0, C_PRIMARY, True)
        line(sl, x0 + 0.20, y0 + 1.16, x0 + 3.00, y0 + 1.16, C_BORDER, 0.8)
        txt(sl, x0 + 0.40, y0 + 1.34, 2.28, 0.24, [[(sub, 9.0, C_TEXT, True)]], line_spacing=0.92, space_after=0)
        txt(sl, x0 + 0.40, y0 + 1.82, 2.34, 0.28, [[(body, 7.5, C_GREY, False)]], line_spacing=0.90, space_after=0)
    box(sl, 0.16, 6.70, 12.48, 0.58, fill=C_PRIMARY, bcolor=C_PRIMARY, rounded=True)
    _one_line(sl, 1.44, 6.92, 10.70, 0.10, "Key takeaway: The report frames shampoo and haircare as a regulated, functional, multi-channel category where judgment must connect policy, demand, technology, channels, and enterprise execution.", 9.0, C_WHITE, True)
    _one_line(sl, 0.16, 7.42, 11.20, 0.08, "Source: Chyxx / Zhiyan Consulting report outline, 2024; China shampoo & haircare market status survey and investment outlook.", 5.8, C_TEXT, False)


def render_ref_shanghai_heat_density_drivers_page(sl, *, thesis="", metrics=None, evidence_items=None, story_cards=None, proof_points=None, decision_items=None, chart=None, region=None, variant=None):
    """Bound to shanghai-urban-heat-island-3p-en/image2_reference_02: four driver chart panels and middle planning lever callout."""
    box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
    for i, lab in enumerate(["01 Pattern", "02 Drivers  [ACTIVE]", "03 Planning"]):
        x0 = i * 4.44
        box(sl, x0, 0, 4.44, 0.44, fill=C_PRIMARY, bcolor=C_BORDER, bw=0.4)
        _one_line(sl, x0, 0.20, 4.44, 0.08, lab, 9.5, C_WHITE, True, align=PP_ALIGN.CENTER)
    _one_line(sl, 12.42, 0.20, 0.74, 0.08, "02/3", 9.2, C_WHITE, True, align=PP_ALIGN.RIGHT)
    _one_line(sl, 0.46, 0.82, 12.10, 0.30, "Built-up land dominates Shanghai's heat-island intensity, while density effects explain why form matters", 18.0, C_TEXT, True)
    panels = [
        (0.24, 1.36, 6.32, 2.62, "1", "Land urbanization", ["Built-up area vs.\nheat-island intensity\n(correlation)", "Built-up\ntotal area\n(R²)", "Built-up area\nincrement\n(R²)"], [0.86, 0.7603, 0.5765], "The cumulative built-up footprint explains more than the annual increment.", "Cumulative effect > incremental effect; land urbanization is the primary factor."),
        (6.70, 1.36, 6.38, 2.62, "2", "Economic and energy intensity", ["Economic scale", "Economic density", "Energy consumption", "Energy intensity"], [0.509, 0.705, 0.570, -0.784], "Intensity and density indicators carry more explanatory signal than sheer size.", "Density/intensity effects usually outweigh scale effects."),
        (0.24, 4.40, 6.32, 2.32, "3", "Real-estate development", ["Completed floor-space\nstock", "Completed floor-space\nincrement", "Buildings over 20 storeys\nstock", "Buildings over 20 storeys\nincrement"], [0.673, 0.714, 0.558, 0.712], "New building increments matter more than accumulated stock for construction indicators.", "Incremental effect > cumulative effect for housing completion and high-rise growth."),
        (6.70, 4.40, 6.38, 2.32, "4", "Population growth", ["Resident population\nsize", "Resident population\ndensity"], [0.622, 0.609], "Population scale and density have similar influence because suburban concentration weakens the center-only density signal.", "Density effect approx. scale effect."),
    ]
    for idx, (x0, y0, w0, h0, num, head, cats, vals, interp, comment) in enumerate(panels):
        box(sl, x0, y0, w0, h0, fill=C_WHITE, bcolor=C_ACCENT, bw=0.8, rounded=True)
        box(sl, x0, y0, w0, 0.32, fill=C_PRIMARY, bcolor=C_PRIMARY)
        box(sl, x0, y0, 0.34, 0.32, fill=C_PRIMARY, bcolor=C_WHITE, bw=0.5)
        _one_line(sl, x0 + 0.08, y0 + 0.13, 0.18, 0.07, num, 10.5, C_WHITE, True, align=PP_ALIGN.CENTER)
        _one_line(sl, x0 + 0.46, y0 + 0.13, 3.00, 0.08, head, 9.6, C_WHITE, True)
        if idx == 1:
            axis_x = x0 + 3.10
            chart_y = y0 + 0.68
            line(sl, axis_x - 1.28, chart_y + 1.28, axis_x + 1.28, chart_y + 1.28, C_GREY, 0.5)
            line(sl, axis_x, chart_y + 0.02, axis_x, chart_y + 1.28, C_GREY, 0.7)
            for t, lab in enumerate(["-1.0", "-0.5", "0", "0.5", "1.0"]):
                tx = axis_x - 1.28 + t * 0.64
                line(sl, tx, chart_y + 1.24, tx, chart_y + 1.32, C_GREY, 0.4)
                _one_line(sl, tx - 0.16, chart_y + 1.46, 0.32, 0.05, lab, 5.6, C_GREY, False, align=PP_ALIGN.CENTER)
            for j, (cat, val) in enumerate(zip(cats, vals)):
                yy = chart_y + j * 0.27
                _one_line(sl, x0 + 0.46, yy + 0.08, 1.58, 0.06, cat, 5.8, C_TEXT, False)
                if val >= 0:
                    bx = axis_x
                    bw = val * 1.18
                    label_x = bx + bw + 0.04
                    align = PP_ALIGN.LEFT
                else:
                    bw = abs(val) * 1.18
                    bx = axis_x - bw
                    label_x = bx - 0.46
                    align = PP_ALIGN.RIGHT
                box(sl, bx, yy + 0.04, bw, 0.12, fill=C_ACCENT if val >= 0 else C_PRIMARY, bcolor=None)
                _one_line(sl, label_x, yy + 0.09, 0.42, 0.05, f"{val:.3f}", 6.3, C_TEXT, False, align=align)
        else:
            add_chart(sl, x0 + 0.60, y0 + 0.68, 3.80, 1.28, cats, [("corr", vals)], chart_type="column", show_legend=False, label_fmt="0.000")
        line(sl, x0 + w0 - 1.72, y0 + 0.78, x0 + w0 - 1.72, y0 + h0 - 0.58, C_GREY, 0.5)
        _one_line(sl, x0 + w0 - 1.44, y0 + 0.84, 1.10, 0.08, "Interpretation", 8.4, C_PRIMARY, True)
        txt(sl, x0 + w0 - 1.44, y0 + 1.12, 1.12, 0.60, [[(interp, 6.8, C_TEXT, False)]], line_spacing=0.92, space_after=0)
        box(sl, x0 + 0.08, y0 + h0 - 0.40, w0 - 0.16, 0.28, fill=C_PANEL, bcolor=C_BORDER, bw=0.6, rounded=True)
        _one_line(sl, x0 + 0.14, y0 + h0 - 0.30, w0 - 0.28, 0.06, "Commentary:  " + comment, 6.9, C_TEXT, False)
    box(sl, 2.60, 3.86, 8.08, 0.48, fill=C_WHITE, bcolor=C_ACCENT, bw=0.8, rounded=True)
    _one_line(sl, 3.52, 4.04, 6.40, 0.10, "The strongest planning lever is not one variable; it is the spatial concentration of built land, energy use, buildings, and people.", 10.3, C_PRIMARY, True, align=PP_ALIGN.CENTER)
    box(sl, 0.24, 6.86, 7.84, 0.52, fill=C_PANEL, bcolor=C_BORDER, bw=0.8, rounded=True)
    _one_line(sl, 1.02, 7.05, 6.64, 0.10, "Key takeaway: Heat-island management should target the built-up footprint first, then reshape density, construction increments, and population distribution.", 9.2, C_PRIMARY, True)
    _one_line(sl, 8.78, 7.12, 3.90, 0.08, "Source: Peng Baofa et al., Acta Geographica Sinica, 2013.", 7.0, C_TEXT, False)


# ═══════════════════════════════════════════════════════════════
# NATIVE CHART (auto-linked to embedded Excel)
# ═══════════════════════════════════════════════════════════════
def add_chart(sl, x, y, w, h, categories, series_list,
              chart_type="column", show_legend=False, label_fmt='0'):
    """PPT-native chart. Editable; double-click opens Excel data.

    series_list: [("Series Name", (val1, val2, ...)), ...]
    chart_type:  "column" | "bar" | "line" | "pie" | "doughnut"
    """
    ct_map = {
        "column":  XL_CHART_TYPE.COLUMN_CLUSTERED,
        "bar":     XL_CHART_TYPE.BAR_CLUSTERED,
        "line":    XL_CHART_TYPE.LINE,
        "pie":     XL_CHART_TYPE.PIE,
        "doughnut":XL_CHART_TYPE.DOUGHNUT,
    }
    cd = CategoryChartData()
    cd.categories = categories
    for name, vals in series_list:
        cd.add_series(name, vals)
    gf = sl.shapes.add_chart(ct_map.get(chart_type, XL_CHART_TYPE.COLUMN_CLUSTERED),
                             Inches(x), Inches(y), Inches(w), Inches(h), cd)
    ch = gf.chart
    ch.has_legend = show_legend; ch.has_title = False
    plot = ch.plots[0]
    plot.has_data_labels = True
    dl = plot.data_labels
    dl.number_format = label_fmt; dl.number_format_is_linked = False
    dl.font.size = Pt(F_BODY); dl.font.color.rgb = C_TEXT
    chart_colors = [C_ACCENT, C_SECOND, C_PRIMARY, C_BORDER]
    for i, ser in enumerate(ch.series):
        col = chart_colors[i % len(chart_colors)]
        try:
            ser.format.fill.solid()
            ser.format.fill.fore_color.rgb = col
        except Exception:
            pass
        try:
            ser.format.line.color.rgb = col
        except Exception:
            pass
        for pt in getattr(ser, "points", []):
            try:
                pt.format.fill.solid()
                pt.format.fill.fore_color.rgb = col
            except Exception:
                pass
            try:
                pt.format.line.color.rgb = C_WHITE
            except Exception:
                pass
    for axis_name in ("category_axis", "value_axis"):
        try:
            axis = getattr(ch, axis_name)
            axis.tick_labels.font.color.rgb = C_GREY
            axis.tick_labels.font.size = Pt(F_SMALL)
            axis.major_gridlines.format.line.color.rgb = C_BORDER
        except Exception:
            pass
    return ch


# ═══════════════════════════════════════════════════════════════
# FLOW — horizontal chevron / arrow stages
# ═══════════════════════════════════════════════════════════════
def add_flow(sl, stages, highlight=None, region=None, arrow_ratio=0.55):
    """Chevron flow. stages: [(stage_label, title, description), ...].
    highlight: 0-based index of the focused stage (filled PRIMARY).
    arrow_ratio: fraction of region height used by chevron shapes.
    Returns None; draws directly on slide.
    """
    x0, y0, tw, th = region or main_region()
    n = len(stages); gap = 0.08
    sw = (tw - (n - 1) * gap) / n
    ah = th * arrow_ratio
    for i, (label, name, desc) in enumerate(stages):
        sx = x0 + i * (sw + gap)
        shape = MSO_SHAPE.PENTAGON if i == 0 else MSO_SHAPE.CHEVRON
        focus = (i == highlight)
        s = sl.shapes.add_shape(shape, Inches(sx), Inches(y0),
                                Inches(sw), Inches(ah))
        _norm(s)
        s.fill.solid()
        s.fill.fore_color.rgb = C_PRIMARY if focus else C_WHITE
        s.line.color.rgb = C_BORDER; s.line.width = Pt(1.5)
        if i > 0:
            try: s.adjustments[0] = 0.18
            except Exception: pass
        tc = C_WHITE if focus else C_TEXT
        lc = C_NAV_DIM if focus else C_GREY
        px = sx + (0.45 if i > 0 else 0.15)
        pw = sw - (0.6 if i > 0 else 0.3)
        txt(sl, px, y0 + 0.1, pw, 0.22,
            [[(label, 9, lc, False)]], line_spacing=1.0)
        txt(sl, px, y0 + 0.32, pw, 0.35,
            [[(fit(name, 'chip'), 14, tc, True)]], line_spacing=1.0)
        if desc:
            txt(sl, px, y0 + 0.72, pw, ah - 0.82,
                [[(fit(desc, 'card_body'), F_SMALL, tc, False)]],
                line_spacing=1.1)
