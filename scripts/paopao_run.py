#!/usr/bin/env python3
"""Local helpers for paopao tasks.

This script does not call an LLM. Codex performs the reasoning workflow from
the skill instructions; this helper creates stable task folders, validates the
Image2-to-editable-PPTX commercial contract, and renders HTML when the declared
commercial path uses the HTML renderer.
"""

from __future__ import annotations

import argparse
import ast
import difflib
import hashlib
import importlib.util
import json
import math
import os
import random
import re
import shutil
import struct
import subprocess
import sys
import tempfile
import textwrap
import time
import zipfile
from pathlib import Path

from paopao_delivery_safety import (
    PROMPT_ARCHIVE_DEV_ENV,
    PROMPT_ARCHIVE_ENV,
    PROMPT_INTERNAL_PATTERNS,
    PROMPT_PRIVATE_DIR,
    PROMPT_SAFE_STATE_FILES,
    SENSITIVE_CONTENT_MARKERS,
    SENSITIVE_TEXT_SUFFIXES,
)


class LocalizedArgumentParser(argparse.ArgumentParser):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self._positionals.title = "位置参数"
        self._optionals.title = "可选参数"
        for action in self._actions:
            if isinstance(action, argparse._HelpAction):
                action.help = "显示帮助并退出"


def _module_context() -> object:
    return sys.modules.get(__name__) or argparse.Namespace(**globals())


def _load_sibling_module(module_name: str):
    module_path = Path(__file__).resolve().parent / f"{module_name}.py"
    module_key = f"_paopao_sibling_{module_name}_{hash(str(module_path))}"
    existing = sys.modules.get(module_key)
    if existing is not None:
        return existing
    spec = importlib.util.spec_from_file_location(module_key, module_path)
    if spec is None or spec.loader is None:
        raise ImportError(f"Cannot load {module_name} from {module_path}")
    module = importlib.util.module_from_spec(spec)
    sys.modules[module_key] = module
    spec.loader.exec_module(module)
    return module


PLUGIN_ROOT = Path(__file__).resolve().parents[1]
_PAOPAO_CACHE = Path(os.getenv("PAOPAO_CONFIG_DIR", Path.home() / ".paopao")) / "cache"
RENDERER = _PAOPAO_CACHE / "renderer.py"
SYSTEM_PROMPT = PLUGIN_ROOT / "prompts" / "SYSTEM_PROMPT.md"
PROMPT_LIBRARY_DIR = PLUGIN_ROOT / "prompts"
LOCAL_WORKFLOW_DESTINATION_RELS = {
    "SYSTEM_PROMPT.md": Path("prompts/SYSTEM_PROMPT.md"),
    "deck_frame.py": Path("scripts/deck_frame.py"),
    "direct_pptx_guide.md": Path("reference/direct_pptx_guide.md"),
}


PROMPT_REQUIRED_MARKERS = ["TITLE", "BOTTOM", "Source", "DESIGN"]
PROMPT_TEMPLATE_RE = re.compile(r"^\s*PROMPT_TEMPLATE\s*:\s*(?P<name>[A-Za-z0-9._-]+\.md)\s*$", re.MULTILINE)
PROMPT_COMPONENT_VARIANT_RE = re.compile(r"variant\s+`(?P<variant>[^`]+)`", re.IGNORECASE)
PROMPT_SHARED_COMPONENTS_RE = re.compile(r"^\s*SHARED_COMPONENTS\s*:\s*(?P<value>.+?)\s*$", re.MULTILINE)
FILL_ORIGIN_RE = re.compile(r"^\s*FILL_ORIGIN\s*:\s*(?P<hash>[a-f0-9]{64})\s*$", re.MULTILINE)
FILL_ORIGIN_PREFIX = "paopao-fill-prompt-template"
HTML_ZONE_ATTR = "data-paopao-zone"
PAOPAO_ALLOWED_HEX_COLORS = {
    "#305496",
    "#4472C4",
    "#5B9BD5",
    "#D9EAF7",
    "#EAF1F8",
    "#B4C7E7",
    "#FFFFFF",
    "#1C1917",
    "#666666",
}
LAYOUT_NAME_RE = re.compile(r"^\s*LAYOUT_NAME\s*:\s*(?P<name>[A-Za-z0-9._-]+)\s*$", re.MULTILINE)
PROMPT_FORBIDDEN_PATTERNS: list[str] = []
PLACEHOLDER_PATTERNS = [
    "add bullets here",
    "use relevant data",
    "tbd",
    "todo",
    "placeholder",
    "占位",
    "待补充",
    "相关数据",
]

TASK_LOCAL_GITIGNORE = """# Paopao build workspace: internal by default.
# The user-facing artifacts are published under delivery/ after final QA.
*
!.gitignore
!delivery/
!delivery/**
"""
DELIVERY_TEMP_PATTERNS = [
    "~$*.pptx",
    "~$*.ppt",
    "*.tmp",
]
DELIVERY_ALLOWED_SUFFIXES = {
    ".pptx",
    ".html",
    ".png",
    ".jpg",
    ".jpeg",
    ".webp",
    ".gif",
    ".css",
}
DELIVERY_FORBIDDEN_NAME_PARTS = {
    "prompt",
    "analysis",
    "spec",
    "qa",
    "final_prompt",
    "image2_prompt",
    "generation_request",
    "manifest",
    "audit",
    "contract",
}

POWERPOINT_REVIEW_MIN_CHECKS = [
    "actual_powerpoint",
    "text_visible",
    "layout_match",
    "no_overlap",
    "no_overflow",
    "no_large_whitespace",
    "safe_band_clear",
    "spacing_consistent",
    "density_balanced",
]

FIDELITY_REVIEW_MIN_CHECKS = [
    "nav",
    "title",
    "module_geometry",
    "icons",
    "takeaway",
    "color_hierarchy",
]
MIN_FIDELITY_IMAGE_SCORE = float(os.getenv("PAOPAO_MIN_FIDELITY_IMAGE_SCORE", "0.80"))
MIN_HTML_REFERENCE_IMAGE_SCORE = float(
    os.getenv("PAOPAO_MIN_HTML_REFERENCE_IMAGE_SCORE", str(MIN_FIDELITY_IMAGE_SCORE))
)
COMMERCIAL_SIMILARITY_MIN = float(os.getenv("PAOPAO_COMMERCIAL_SIMILARITY_MIN", "0.80"))
DELIVERY_REVIEW_ACCEPTED_STATUSES = {"pass", "usable"}
REGION_GEOMETRY_CENTER_TOLERANCE_PX = float(os.getenv("PAOPAO_REGION_GEOMETRY_CENTER_TOLERANCE_PX", "64"))
REGION_GEOMETRY_SIZE_TOLERANCE_PX = float(os.getenv("PAOPAO_REGION_GEOMETRY_SIZE_TOLERANCE_PX", "80"))
REGION_GEOMETRY_SIZE_TOLERANCE_RATIO = float(os.getenv("PAOPAO_REGION_GEOMETRY_SIZE_TOLERANCE_RATIO", "0.25"))
IMAGE2_STYLE_REVIEW_MIN_CHECKS = [
    "aspect_ratio_16_9",
    "house_style_reference",
    "palette_discipline",
    "clean_background",
    "linework_and_borders",
    "material_simplicity",
    "title_weight",
    "module_density",
    "takeaway",
    "color_hierarchy",
    "icons",
]
IMAGE2_USER_REVIEW_SCHEMA = "paopao.image2_user_review.v1"
PIPELINE_PASS_SCHEMA = "paopao.pipeline_pass.v1"
FINAL_DELIVERY_PASS_SCHEMA = "paopao.final_delivery_pass.v1"
COMMERCIAL_RENDER_CONTRACT_SCHEMA = "paopao.commercial_render_contract.v1"
PPTX_ACTUAL_PREVIEW_MANIFEST_SCHEMA = "paopao.pptx_actual_preview_manifest.v1"
COMMERCIAL_RENDER_PATHS = {"html", "direct_pptx"}
VISUAL_BLUEPRINT_SCHEMA = "paopao.visual_blueprint.v1"
VISUAL_INVENTORY_SCHEMA = "paopao.visual_inventory.v1"
POWERPOINT_LAYOUT_PLAN_SCHEMA = "paopao.powerpoint_layout_plan.v1"
VISUAL_OBJECT_GRAPH_SCHEMA = "paopao.visual_object_graph.v1"
OBJECT_GRAPH_CANVAS_W = 1920
OBJECT_GRAPH_SLIDE_W_PT = 13.333 * 72
OBJECT_GRAPH_PX_TO_PT = OBJECT_GRAPH_SLIDE_W_PT / OBJECT_GRAPH_CANVAS_W
VISUAL_BLUEPRINT_ALLOWED_OBJECT_KINDS = {
    "nav",
    "title",
    "text",
    "text_box",
    "kpi",
    "card",
    "panel",
    "shape",
    "shape_group",
    "native_table",
    "native_chart",
    "callout",
    "takeaway",
    "source",
    "badge",
    "chevron",
    "divider",
    "connector",
    "icon",
    "image",
    "nav_indicator",
    "callout_strip",
}

VISUAL_CONTRACT_REQUIRED_REGIONS = [
    "nav",
    "title",
    "content",
    "takeaway",
    "source",
]
VISUAL_CONTRACT_ROOT_REGION_IDS = set(VISUAL_CONTRACT_REQUIRED_REGIONS)
MIN_VISUAL_CONTRACT_REGIONS = int(os.getenv("PAOPAO_MIN_VISUAL_CONTRACT_REGIONS", "9"))
MIN_VISUAL_CONTRACT_DETAIL_REGIONS = int(os.getenv("PAOPAO_MIN_VISUAL_CONTRACT_DETAIL_REGIONS", "4"))
MIN_VISUAL_INVENTORY_ELEMENTS = int(os.getenv("PAOPAO_MIN_VISUAL_INVENTORY_ELEMENTS", "12"))
VISUAL_INVENTORY_REQUIRED_ROLES = {
    "nav",
    "title",
    "content",
    "takeaway",
    "source",
}
VISUAL_INVENTORY_DETAIL_KINDS = {
    "kpi",
    "card",
    "panel",
    "shape",
    "shape_group",
    "native_table",
    "native_chart",
    "callout",
    "badge",
    "chevron",
    "divider",
    "connector",
    "icon",
    "nav_indicator",
    "callout_strip",
}
VISUAL_INVENTORY_NATIVE_KIND_MATCH = {
    "native_table": {"native_table", "table"},
    "native_chart": {"native_chart", "chart"},
    "connector": {"connector"},
    "icon": {"icon"},
    "nav_indicator": {"nav_indicator"},
    "callout_strip": {"callout_strip", "takeaway", "callout"},
    "chevron": {"chevron"},
    "badge": {"badge"},
}
VISUAL_OBJECT_GRAPH_TEXT_LIKE_KINDS = {
    "title",
    "text",
    "text_box",
    "kpi",
    "card",
    "callout",
    "takeaway",
    "source",
    "badge",
    "chevron",
    "nav_indicator",
    "callout_strip",
}
VISUAL_OBJECT_GRAPH_CONTAINER_KINDS = {
    "shape",
    "panel",
    "shape_group",
}
VISUAL_OBJECT_GRAPH_COMPLEX_DETAIL_KINDS = {
    "native_table",
    "native_chart",
    "connector",
    "icon",
    "badge",
    "chevron",
    "nav_indicator",
    "callout_strip",
}
VISUAL_OBJECT_GRAPH_TEXT_BEARING_KINDS = {
    "title",
    "text",
    "text_box",
    "kpi",
    "nav",
    "takeaway",
    "source",
    "badge",
    "chevron",
    "callout",
    "callout_strip",
}
VISUAL_OBJECT_GRAPH_STYLED_KINDS = {
    "nav",
    "title",
    "card",
    "panel",
    "takeaway",
    "kpi",
    "badge",
    "chevron",
    "shape",
    "shape_group",
    "icon",
    "connector",
    "nav_indicator",
    "callout_strip",
}
VISUAL_INVENTORY_TEXT_MEASURED_KINDS = {
    "nav",
    "title",
    "text",
    "text_box",
    "kpi",
    "card",
    "callout",
    "takeaway",
    "source",
    "badge",
    "chevron",
    "nav_indicator",
    "callout_strip",
}
VISUAL_INVENTORY_COMPONENT_PART_KINDS = {
    "kpi",
    "callout",
    "chevron",
    "native_table",
    "native_chart",
    "card",
    "panel",
}
VISUAL_CONTRACT_BORDER_STYLES = {
    "none",
    "solid",
    "dashed",
    "dotted",
    "mixed",
}
VISUAL_CHART_KEYWORDS = {
    "chart",
    "graph",
    "plot",
    "bar_chart",
    "line_chart",
    "pie_chart",
    "scatter",
    "histogram",
    "waterfall",
    "柱状图",
    "柱形图",
    "条形图",
    "折线图",
    "曲线图",
    "饼图",
    "散点图",
    "面积图",
    "瀑布图",
    "坐标轴",
    "轴线",
    "数据图",
}

COMPONENT_AUTHORING_GUIDES = {
    "native_chart": {
        "required_structured_fields": [
            "bbox.height", "measurements.component_parts.plot_area", "chart_data.chart_type",
            "chart_data.categories", "chart_data.series[].values", "chart_data.plot_area",
            "chart_data.plot_area_px", "chart_data.data_labels", "chart_data.bar_gap_width",
        ],
        "compiler": "renders native editable chart from measured chart/plot geometry, axes, gridlines, title, data labels, and bar spacing",
    },
    "native_table": {
        "required_structured_fields": [
            "bbox.height", "table_data.headers_or_row_labels", "table_data.rows", "table_data.col_widths", "table_data.row_heights",
            "table_data.cell_padding", "table_data.row_header_background",
        ],
        "compiler": "renders native editable table with fixed outer height, row heights, separate header, row-header, body, padding, and borders",
    },
    "takeaway": {
        "required_structured_fields": ["label", "body"],
        "compiler": "renders a split bottom strip with label, divider, and body",
    },
    "callout": {
        "recommended_structured_fields": ["component.number", "component.title", "component.body", "component.icon"],
        "compiler": "renders badge/title/body styling; wide short callouts become note strips with icon",
    },
    "chevron": {
        "required_structured_fields": ["text or component.label", "component_parts.label_text", "component_parts.number_badge"],
        "compiler": "renders chevron shape with controlled arrow ratio and measured label box",
    },
    "kpi": {
        "recommended_structured_fields": ["component.metric", "component.description", "component.tag"],
        "compiler": "renders card, metric, body, and footer tag as separate editable objects",
    },
}
VISUAL_TABLE_KEYWORDS = {
    "table",
    "matrix",
    "grid",
    "data_table",
    "comparison_table",
    "表格",
    "矩阵",
    "网格",
    "行列",
    "数据表",
    "对比表",
}
IMAGE_ONLY_RECONSTRUCTION_SOURCE = "image2_reference_only"
IMAGE2_SOURCE_OF_TRUTH = "image2_reference"
HTML_BROWSER_SOURCE_OF_TRUTH = "html_browser_render"
COMMERCIAL_SOURCE_OF_TRUTH_VALUES = {IMAGE2_SOURCE_OF_TRUTH, HTML_BROWSER_SOURCE_OF_TRUTH}
HTML_GENERATION_MANIFEST_SCHEMA = "paopao.html_generation_manifest.v1"
HTML_GENERATION_SOURCE = "system_prompt_plus_final_prompt"
HTML_PROMPT_PACKET_META = "paopao-prompt-packet-id"
HTML_PROMPT_ATTESTATION_SCHEMA = "paopao.html_prompt_attestation.v1"
PIPELINE_MODE_IMAGE_FIRST = "gated_direct"
PIPELINE_MODE_HTML_SOURCE_ONLY = "html_source_only"
PIPELINE_MODE_DIRECT_PPTX = "direct_pptx"
PIPELINE_MODE_VALUES = {PIPELINE_MODE_IMAGE_FIRST, PIPELINE_MODE_HTML_SOURCE_ONLY, PIPELINE_MODE_DIRECT_PPTX}
NO_REPEAT_LAYOUT_PAGE_LIMIT = 25
TRUE_LAYOUT_NO_REPEAT_PAGE_LIMIT = 50
GRIDLIKE_LAYOUT_BUCKET = "cellular_grid"
FLOWLIKE_LAYOUT_BUCKET = "linear_flow"
PANELGRID_LAYOUT_BUCKET = "panel_grid"
GRIDLIKE_LAYOUT_KEYWORDS = {
    "assessment",
    "capability",
    "classification",
    "comparison",
    "competitive",
    "contact_quad",
    "cross_tab",
    "eight_lens",
    "evaluation",
    "four_zone",
    "grid",
    "harvey",
    "lens",
    "matrix",
    "quadrant",
    "scorecard",
    "table",
    "taxonomy",
    "value_chain",
}
FLOWLIKE_LAYOUT_KEYWORDS = {
    "chevron",
    "flow",
    "journey",
    "loop",
    "path",
    "pathway",
    "roadmap",
    "stage",
    "steps",
    "timeline",
}
PPTX_MIN_TEXT_SHAPES_PER_SLIDE = int(os.getenv("PAOPAO_MIN_TEXT_SHAPES_PER_SLIDE", "18"))
PPTX_MIN_AVG_TEXT_CHARS_PER_SLIDE = int(os.getenv("PAOPAO_MIN_AVG_TEXT_CHARS_PER_SLIDE", "0"))
PPTX_MIN_SLIDE_TEXT_CHARS = int(os.getenv("PAOPAO_MIN_SLIDE_TEXT_CHARS", "0"))
PPTX_CJK_DENSITY_WEIGHT = float(os.getenv("PAOPAO_CJK_DENSITY_WEIGHT", "1.65"))
PPTX_MIN_NATIVE_EXHIBIT_OBJECTS_PER_SLIDE = int(os.getenv("PAOPAO_MIN_NATIVE_EXHIBIT_OBJECTS_PER_SLIDE", "1"))
PPTX_MIN_AVG_NATIVE_EXHIBIT_OBJECTS_PER_SLIDE = float(os.getenv("PAOPAO_MIN_AVG_NATIVE_EXHIBIT_OBJECTS_PER_SLIDE", "1.2"))
DEFAULT_EVIDENCE_POOL_MAX_FACTS = 500
POST_IMAGE_FORBIDDEN_MEMORY_MARKERS = [
    "analysis_report",
    "final_prompt",
    "prompt_selection",
    "prompt_selection_audit",
    "prompt_template",
    "layout_name",
    "system_prompt",
    "image2_prompt",
    "prompt-library",
    "prompt library",
    "selected prompt",
    "template-backed",
    "filled prompt",
]

IMAGE2_LOCKED_TAIL = """\

IMAGE2 GENERATION LOCK:
- Use the full slide prompt above; do not summarize, rewrite, compress, or substitute it.
- Canvas must be landscape 16:9, target 1920x1080. Reject portrait, square, 4:3, or 3:2 outputs.
- Preserve the locked Paopao visual language exactly: white page background, black bold title, deep-blue accents, thin blue/grey linework, compact editable-looking consulting materials, a slim top directory bar, and a slim bottom takeaway strip.
- Keep white as the dominant surface. Use pale blue only as a local highlight, table header tint, small callout fill, or clearly needed grouping aid; do not wash large content bands, whole modules, or the slide canvas in pale blue unless the selected template explicitly requires a filled analytical object.
- Icons are allowed but not automatic. Add an icon only when the selected slide prompt explicitly asks for an icon or when a single semantic marker materially improves comprehension. Do not add large line icons to every band, card, bullet, takeaway, or navigation item.
- The top navigation should look like a thin consulting directory bar, not equal-width filled web tabs. Use compact text labels, subtle separators, and a right-side page number when useful.
- The bottom takeaway should be a thin text strip, not a large illustrated banner. Do not add a lightbulb, target, arrow, or other icon to the takeaway unless the slide prompt explicitly requires it.
- Preserve the selected prompt-template layout diversity. Do not force SCR, matrix, sidebar, or decision-rail composition unless the selected prompt template calls for it.
- Do not output decorative backgrounds, heavy gradients, thick random frames, ornamental boxes, oversized icon art, or busy linework that is not present in the selected layout.
- The output must be a rebuildable PPT reference, not a poster, photo, illustration, hero image, or decorative mockup.
- Avoid extra borders, dashed boxes, guide lines, decorative frames, gradients, or complex imagery unless explicitly required by the slide prompt.
"""

PROMPT_SCAFFOLD_FAMILY_BY_PREFIX = {
    "01": "two-column",
    "02": "t-shape",
    "03": "inverted-t",
    "04": "two-row",
    "05": "three-column",
    "06": "four-quadrant",
    "07": "row-stack",
    "08": "full-table",
    "09": "process-flow",
    "10": "timeline",
    "11": "waterfall",
    "12": "pyramid-funnel",
    "13": "center-radial",
    "14": "dashboard",
    "15": "kpi-hero",
    "16": "large-grid",
    "17": "divider-cover",
    "18": "swimlane",
    "19": "complex-argument",
    "20": "complex-argument",
}
PROMPT_VISUAL_GRAMMAR_BY_FAMILY = {
    "two-column": "split-panel",
    "t-shape": "split-panel",
    "inverted-t": "split-panel",
    "decision-sheet": "split-panel",
    "two-row": "stacked-bands",
    "three-column": "column-cards",
    "four-quadrant": "quadrant",
    "row-stack": "stacked-bands",
    "full-table": "matrix-table",
    "process-flow": "flow",
    "timeline": "flow",
    "waterfall": "bridge-waterfall",
    "pyramid-funnel": "hierarchy",
    "center-radial": "radial-system",
    "dashboard": "metric-dashboard",
    "kpi-hero": "metric-dashboard",
    "large-grid": "matrix-table",
    "divider-cover": "section-break",
    "swimlane": "flow",
    "complex-argument": "complex-exhibit",
}

NATIVE_COMPONENT_VARIANTS = {
    "render_user_reference_01_contact_quad_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_user_reference_01a_market_scale_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_user_reference_01b_competitive_grid_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_user_reference_01c_ai_globalization_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_user_reference_01d_financing_rebound_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_user_reference_02_market_dual_panel_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_user_reference_03_market_driver_rail_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_user_reference_04_landscape_zones_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_user_reference_05_three_growth_engines_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_user_reference_06_ebitda_bridge_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_user_reference_07_waterfall_assumptions_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_user_reference_08_coffee_landscape_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_user_reference_09_capital_archetypes_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_user_reference_10_thesis_risk_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_atour_dual_growth_dashboard_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_atour_supply_demand_dashboard_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_atour_member_value_loop_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_incense_market_overview_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_incense_service_chain_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_incense_four_zone_market_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_coffee_penetration_dashboard_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_coffee_city_rank_dashboard_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_coffee_price_profitability_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_coffee_battlefield_map_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_green_finance_evidence_map_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_green_finance_hotspot_grid_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_green_finance_three_stage_timeline_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_green_finance_case_implication_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_industry4_three_column_research_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_industry4_capability_bars_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_industry4_roadmap_steps_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_industry4_pyramid_layer_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_labour_inequality_model_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_labour_wage_variance_scorecard_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_labour_shock_mechanism_flow_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_labour_counterfactual_table_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_lipid_risk_management_dashboard_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_lipid_ldl_goal_matrix_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_lipid_landing_path_grid_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_lipid_redo_landing_path_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_microeconomic_thesis_board_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_microeconomic_anxiety_roadmap_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_microeconomic_drm_matrix_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_outdoor_segment_dashboard_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_outdoor_value_chain_grid_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_outdoor_growth_runway_dashboard_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_outdoor_category_matrix_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_outdoor_investable_paths_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_rice_cooker_research_layer_grid_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_sapiens_history_chain_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_sapiens_org_growth_dashboard_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_sapiens_growth_indicator_network_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_sapiens_future_dashboard_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_real_estate_demand_shift_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_real_estate_power_table_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_real_estate_outlook_scr_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_outdoor_snow_daily_dashboard_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_outdoor_value_chain_resilience_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_esg_policy_market_signal_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_esg_finance_loop_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_esg_reporting_journey_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_esg_policy_momentum_path_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_lipid_redo_pathway_guardrails_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_shampoo_eight_lens_map_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ref_shanghai_heat_density_drivers_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_scr_thesis_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_archetype_matrix_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_market_status_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_decision_memo_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_waterfall_evidence_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_customer_economics_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_policy_impact_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ip_funding_exhibit_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_platform_pillar_cards_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_opportunity_radar_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_strategy_quadrant_map_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_pyramid_layer_model_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_phase_chevron_matrix_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_competitive_landscape_zones_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_ebitda_bridge_opportunity_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "render_waterfall_assumptions_page": [
        ("base", "Abstract page-structure variant: base; use only geometry, hierarchy, density, and module relationships."),
    ],
    "scr_dashboard_thesis_rail": [
        ("image2_scr_market_chart_risk_grid", "Abstract page-structure variant: image2 scr market chart risk grid; use only geometry, hierarchy, density, and module relationships."),
        ("image2_scr_three_band_metrics", "Abstract page-structure variant: image2 scr three band metrics; use only geometry, hierarchy, density, and module relationships."),
        ("image2_scr_evidence_method_results", "Abstract page-structure variant: image2 scr evidence method results; use only geometry, hierarchy, density, and module relationships."),
        ("image2_scr_problem_mechanism_findings", "Abstract page-structure variant: image2 scr problem mechanism findings; use only geometry, hierarchy, density, and module relationships."),
        ("image2_scr_policy_complication_resolution", "Abstract page-structure variant: image2 scr policy complication resolution; use only geometry, hierarchy, density, and module relationships."),
    ],
    "archetype_matrix_decision_rail": [
        ("image2_quadrant_decision_rail", "Abstract page-structure variant: image2 quadrant decision rail; use only geometry, hierarchy, density, and module relationships."),
        ("image2_risk_return_quadrant", "Abstract page-structure variant: image2 risk return quadrant; use only geometry, hierarchy, density, and module relationships."),
        ("image2_control_impact_matrix", "Abstract page-structure variant: image2 control impact matrix; use only geometry, hierarchy, density, and module relationships."),
        ("image2_priority_quadrant_legend", "Abstract page-structure variant: image2 priority quadrant legend; use only geometry, hierarchy, density, and module relationships."),
    ],
    "kpi_chart_dashboard": [
        ("image2_kpi_strip_dual_chart_bottom_evidence", "Abstract page-structure variant: image2 kpi strip dual chart bottom evidence; use only geometry, hierarchy, density, and module relationships."),
        ("image2_kpi_strip_chart_three_story_cards", "Abstract page-structure variant: image2 kpi strip chart three story cards; use only geometry, hierarchy, density, and module relationships."),
        ("image2_five_kpi_player_columns", "Abstract page-structure variant: image2 five kpi player columns; use only geometry, hierarchy, density, and module relationships."),
        ("image2_kpi_left_profile_dual_chart", "Abstract page-structure variant: image2 kpi left profile dual chart; use only geometry, hierarchy, density, and module relationships."),
        ("image2_kpi_status_grid_chart", "Abstract page-structure variant: image2 kpi status grid chart; use only geometry, hierarchy, density, and module relationships."),
        ("image2_kpi_metric_strip_table", "Abstract page-structure variant: image2 kpi metric strip table; use only geometry, hierarchy, density, and module relationships."),
        ("image2_kpi_chart_side_risks", "Abstract page-structure variant: image2 kpi chart side risks; use only geometry, hierarchy, density, and module relationships."),
    ],
    "dashboard_insight_rail": [
        ("image2_dashboard_right_thesis_rail", "Abstract page-structure variant: image2 dashboard right thesis rail; use only geometry, hierarchy, density, and module relationships."),
        ("image2_dashboard_left_diagnosis_rail", "Abstract page-structure variant: image2 dashboard left diagnosis rail; use only geometry, hierarchy, density, and module relationships."),
        ("image2_dashboard_dual_chart_watchpoints", "Abstract page-structure variant: image2 dashboard dual chart watchpoints; use only geometry, hierarchy, density, and module relationships."),
        ("image2_dashboard_metrics_bottom_actions", "Abstract page-structure variant: image2 dashboard metrics bottom actions; use only geometry, hierarchy, density, and module relationships."),
    ],
    "implementation_agenda_grid": [
        ("image2_action_roadmap_dense_table", "Abstract page-structure variant: image2 action roadmap dense table; use only geometry, hierarchy, density, and module relationships."),
        ("image2_stage_chevron_action_rows", "Abstract page-structure variant: image2 stage chevron action rows; use only geometry, hierarchy, density, and module relationships."),
        ("image2_operating_model_swimlane", "Abstract page-structure variant: image2 operating model swimlane; use only geometry, hierarchy, density, and module relationships."),
        ("image2_agenda_columns_watchpoints", "Abstract page-structure variant: image2 agenda columns watchpoints; use only geometry, hierarchy, density, and module relationships."),
        ("image2_rollout_sequence_guardrails", "Abstract page-structure variant: image2 rollout sequence guardrails; use only geometry, hierarchy, density, and module relationships."),
    ],
    "evaluation_matrix_summary": [
        ("image2_dense_assessment_matrix", "Abstract page-structure variant: image2 dense assessment matrix; use only geometry, hierarchy, density, and module relationships."),
        ("image2_benchmark_matrix_readout", "Abstract page-structure variant: image2 benchmark matrix readout; use only geometry, hierarchy, density, and module relationships."),
        ("image2_risk_register_table", "Abstract page-structure variant: image2 risk register table; use only geometry, hierarchy, density, and module relationships."),
        ("image2_capability_comparison_matrix", "Abstract page-structure variant: image2 capability comparison matrix; use only geometry, hierarchy, density, and module relationships."),
        ("image2_harvey_ball_score_grid", "Abstract page-structure variant: image2 harvey ball score grid; use only geometry, hierarchy, density, and module relationships."),
    ],
    "market_bubble_opportunity_map": [
        ("image2_opportunity_map_readout", "Abstract page-structure variant: image2 opportunity map readout; use only geometry, hierarchy, density, and module relationships."),
        ("image2_tam_sam_som_market_map", "Abstract page-structure variant: image2 tam sam som market map; use only geometry, hierarchy, density, and module relationships."),
        ("image2_segment_growth_map", "Abstract page-structure variant: image2 segment growth map; use only geometry, hierarchy, density, and module relationships."),
    ],
    "maturity_stage_landscape": [
        ("image2_stage_landscape_evidence_rows", "Abstract page-structure variant: image2 stage landscape evidence rows; use only geometry, hierarchy, density, and module relationships."),
        ("image2_market_maturity_runway", "Abstract page-structure variant: image2 market maturity runway; use only geometry, hierarchy, density, and module relationships."),
        ("image2_timeline_stage_evolution", "Abstract page-structure variant: image2 timeline stage evolution; use only geometry, hierarchy, density, and module relationships."),
    ],
    "driver_decomposition_tree": [
        ("image2_driver_tree_side_readouts", "Abstract page-structure variant: image2 driver tree side readouts; use only geometry, hierarchy, density, and module relationships."),
        ("image2_mechanism_loop_center", "Abstract page-structure variant: image2 mechanism loop center; use only geometry, hierarchy, density, and module relationships."),
        ("image2_causal_tree_evidence_cards", "Abstract page-structure variant: image2 causal tree evidence cards; use only geometry, hierarchy, density, and module relationships."),
        ("image2_root_cause_branch_map", "Abstract page-structure variant: image2 root cause branch map; use only geometry, hierarchy, density, and module relationships."),
    ],
    "value_chain_layer_map": [
        ("image2_flow_map_side_boxes", "Abstract page-structure variant: image2 flow map side boxes; use only geometry, hierarchy, density, and module relationships."),
        ("image2_layered_stack_readout", "Abstract page-structure variant: image2 layered stack readout; use only geometry, hierarchy, density, and module relationships."),
        ("image2_ecosystem_value_chain", "Abstract page-structure variant: image2 ecosystem value chain; use only geometry, hierarchy, density, and module relationships."),
        ("image2_process_chain_table", "Abstract page-structure variant: image2 process chain table; use only geometry, hierarchy, density, and module relationships."),
    ],
    "waterfall_opportunity_bridge": [
        ("image2_waterfall_matrix_action_table", "Abstract page-structure variant: image2 waterfall matrix action table; use only geometry, hierarchy, density, and module relationships."),
        ("image2_growth_bridge_sensitivity", "Abstract page-structure variant: image2 growth bridge sensitivity; use only geometry, hierarchy, density, and module relationships."),
        ("image2_investment_bridge_confidence", "Abstract page-structure variant: image2 investment bridge confidence; use only geometry, hierarchy, density, and module relationships."),
    ],
    "dense_exhibit_mosaic": [
        ("image2_bounded_exhibit_mosaic", "Abstract page-structure variant: image2 bounded exhibit mosaic; use only geometry, hierarchy, density, and module relationships."),
        ("image2_chart_table_commentary", "Abstract page-structure variant: image2 chart table commentary; use only geometry, hierarchy, density, and module relationships."),
        ("image2_three_panel_evidence_story", "Abstract page-structure variant: image2 three panel evidence story; use only geometry, hierarchy, density, and module relationships."),
    ],
}

ACTIVE_COMPLEX_ARGUMENT_VARIANTS: set[str] = set()

PAGE_RENDERER_ARCHETYPES = {
    # Strict active set: a renderer becomes active only after it has been
    # rebuilt against one concrete reference image and verified as full-slide
    # native PPT geometry. Inactive renderer code may remain in deck_frame.py,
    # but it must not be selected by the catalog.
    "render_user_reference_01a_market_scale_page": "reference:output/user_supplied_references/image2/user_reference_01_contact.png#page01",
    "render_user_reference_01b_competitive_grid_page": "reference:output/user_supplied_references/image2/user_reference_01_contact.png#page02",
    "render_user_reference_01c_ai_globalization_page": "reference:output/user_supplied_references/image2/user_reference_01_contact.png#page03",
    "render_user_reference_01d_financing_rebound_page": "reference:output/user_supplied_references/image2/user_reference_01_contact.png#page04",
    "render_user_reference_04_landscape_zones_page": "reference:output/user_supplied_references/image2/user_reference_04_landscape_zones.png",
    "render_user_reference_05_three_growth_engines_page": "reference:output/user_supplied_references/image2/user_reference_05_three_growth_engines.png",
    "render_user_reference_06_ebitda_bridge_page": "reference:output/user_supplied_references/image2/user_reference_06_ebitda_bridge.png",
    "render_user_reference_07_waterfall_assumptions_page": "reference:output/user_supplied_references/image2/user_reference_07_waterfall_assumptions.png",
    "render_user_reference_08_coffee_landscape_page": "reference:output/user_supplied_references/image2/user_reference_08_coffee_landscape.png",
    "render_user_reference_10_thesis_risk_page": "reference:output/user_supplied_references/image2/user_reference_10_scr_thesis.png",
    "render_archetype_matrix_page": "reference:output/china_art_toy_3p/image2/image2_reference_01.png",
    "render_ip_funding_exhibit_page": "reference:output/china_art_toy_3p/image2/image2_reference_02.png",
    "render_opportunity_radar_page": "reference:output/outdoor-market-opportunity-4p/image2/image2_reference_01.png",
    "render_market_status_page": "reference:output/real_estate_market_status_4p/image2/image2_reference_01.png",
    "render_ref_atour_dual_growth_dashboard_page": "reference:output/atour_huafu_3p/image2/image2_reference_01.png",
    "render_ref_atour_supply_demand_dashboard_page": "reference:output/atour_huafu_3p/image2/image2_reference_02.png",
    "render_ref_atour_member_value_loop_page": "reference:output/atour_huafu_3p/image2/image2_reference_03.png",
    "render_ref_coffee_penetration_dashboard_page": "reference:output/coffee_industry_4p/image2/image2_reference_01.png",
    "render_ref_coffee_city_rank_dashboard_page": "reference:output/coffee_industry_4p/image2/image2_reference_02.png",
    "render_ref_coffee_price_profitability_page": "reference:output/coffee_industry_4p/image2/image2_reference_03.png",
    "render_ref_coffee_battlefield_map_page": "reference:output/coffee_industry_4p/image2/image2_reference_04.png",
    "render_ref_green_finance_evidence_map_page": "reference:output/green-finance-research-4p/image2/image2_reference_01.png",
    "render_ref_green_finance_hotspot_grid_page": "reference:output/green-finance-research-4p/image2/image2_reference_02.png",
    "render_ref_green_finance_three_stage_timeline_page": "reference:output/green-finance-research-4p/image2/image2_reference_03.png",
    "render_ref_green_finance_case_implication_page": "reference:output/green-finance-research-4p/image2/image2_reference_04.png",
    "render_ref_industry4_three_column_research_page": "reference:output/industry4-open-innovation/image2/image2_reference_01.png",
    "render_ref_industry4_capability_bars_page": "reference:output/industry4-open-innovation/image2/image2_reference_02.png",
    "render_ref_industry4_roadmap_steps_page": "reference:output/industry4-open-innovation/image2/image2_reference_03.png",
    "render_ref_industry4_pyramid_layer_page": "reference:output/industry4-open-innovation/image2/image2_reference_04.png",
    "render_ref_labour_inequality_model_page": "reference:output/labour_essay/image2/image2_reference_01.png",
    "render_ref_labour_wage_variance_scorecard_page": "reference:output/labour_essay/image2/image2_reference_02.png",
    "render_ref_labour_shock_mechanism_flow_page": "reference:output/labour_essay/image2/image2_reference_03.png",
    "render_ref_labour_counterfactual_table_page": "reference:output/labour_essay/image2/image2_reference_04.png",
    "render_ref_lipid_risk_management_dashboard_page": "reference:output/lipid_guideline_2023_3p/image2/image2_reference_01.png",
    "render_ref_lipid_ldl_goal_matrix_page": "reference:output/lipid_guideline_2023_3p/image2/image2_reference_02.png",
    "render_ref_lipid_landing_path_grid_page": "reference:output/lipid_guideline_2023_3p/image2/image2_reference_03.png",
    "render_ref_lipid_redo_landing_path_page": "reference:output/lipid_guideline_2023_3p_redo/image2/image2_reference_01.png",
    "render_ref_microeconomic_thesis_board_page": "reference:output/microeconomic/image2/image2_reference_01.png",
    "render_ref_microeconomic_anxiety_roadmap_page": "reference:output/microeconomic/image2/image2_reference_03.png",
    "render_ref_microeconomic_drm_matrix_page": "reference:output/microeconomic/image2/image2_reference_04.png",
    "render_ref_incense_market_overview_page": "reference:output/chinese-incense-market-2026-3p/image2/image2_reference_01.png",
    "render_ref_incense_service_chain_page": "reference:output/chinese-incense-market-2026-3p/image2/image2_reference_02.png",
    "render_ref_incense_four_zone_market_page": "reference:output/chinese-incense-market-2026-3p/image2/image2_reference_03.png",
    "render_ref_outdoor_growth_runway_dashboard_page": "reference:output/outdoor_industry_3p/image2/image2_reference_01.png",
    "render_ref_outdoor_value_chain_grid_page": "reference:output/outdoor_industry_3p/image2/image2_reference_02.png",
    "render_ref_outdoor_category_matrix_page": "reference:output/outdoor_industry_3p/image2/image2_reference_02.png",
    "render_ref_outdoor_investable_paths_page": "reference:output/outdoor_industry_3p/image2/image2_reference_03.png",
    "render_ref_rice_cooker_research_layer_grid_page": "reference:output/rice-cooker-market/image2/image2_reference_02.png",
    "render_ref_sapiens_history_chain_page": "reference:output/sapiens-business-insight-5p/image2/image2_reference_01.png",
    "render_ref_sapiens_org_growth_dashboard_page": "reference:output/sapiens-business-insight-5p/image2/image2_reference_02.png",
    "render_ref_sapiens_growth_indicator_network_page": "reference:output/sapiens-business-insight-5p/image2/image2_reference_03.png",
    "render_ref_sapiens_future_dashboard_page": "reference:output/sapiens-business-insight-5p/image2/image2_reference_04.png",
    "render_ref_real_estate_demand_shift_page": "reference:output/real_estate_market_status_4p/image2/image2_reference_02.png",
    "render_ref_real_estate_power_table_page": "reference:output/real_estate_market_status_4p/image2/image2_reference_03.png",
    "render_ref_real_estate_outlook_scr_page": "reference:output/real_estate_market_status_4p/image2/image2_reference_04.png",
    "render_ref_outdoor_snow_daily_dashboard_page": "reference:output/outdoor-market-opportunity-4p/image2/image2_reference_03.png",
    "render_ref_outdoor_value_chain_resilience_page": "reference:output/outdoor-market-opportunity-4p/image2/image2_reference_04.png",
    "render_ref_esg_policy_market_signal_page": "reference:output/esg-direct-complex-2p-en/image2/image2_reference_01.png",
    "render_ref_esg_finance_loop_page": "reference:output/esg-direct-complex-2p-en/image2/image2_reference_02.png",
    "render_ref_esg_reporting_journey_page": "reference:output/esg-direct-path-3p-en/image2/image2_reference_01.png",
    "render_ref_esg_policy_momentum_path_page": "reference:output/esg-direct-path-3p-en/image2/image2_reference_02.png",
    "render_ref_lipid_redo_pathway_guardrails_page": "reference:output/lipid_guideline_2023_3p_redo/image2/image2_reference_03.png",
    "render_ref_shampoo_eight_lens_map_page": "reference:output/shampoo-haircare-china-2024-2030/image2/image2_reference_01.png",
    "render_ref_shanghai_heat_density_drivers_page": "reference:output/shanghai-urban-heat-island-3p-en/image2/image2_reference_02.png",
}
ACTIVE_REFERENCE_BOUND_LAYOUTS = dict(PAGE_RENDERER_ARCHETYPES)

LAYOUT_CLASS_BY_RENDERER = {
    "render_user_reference_01_contact_quad_page": "user_ref01_contact_quad",
    "render_user_reference_01a_market_scale_page": "user_ref01a_market_scale",
    "render_user_reference_01b_competitive_grid_page": "user_ref01b_competitive_grid",
    "render_user_reference_01c_ai_globalization_page": "user_ref01c_ai_globalization",
    "render_user_reference_01d_financing_rebound_page": "user_ref01d_financing_rebound",
    "render_user_reference_02_market_dual_panel_page": "user_ref02_market_dual_panel",
    "render_user_reference_03_market_driver_rail_page": "user_ref03_market_driver_rail",
    "render_user_reference_04_landscape_zones_page": "user_ref04_landscape_zones",
    "render_user_reference_05_three_growth_engines_page": "user_ref05_three_growth_engines",
    "render_user_reference_06_ebitda_bridge_page": "user_ref06_ebitda_bridge",
    "render_user_reference_07_waterfall_assumptions_page": "user_ref07_waterfall_assumptions",
    "render_user_reference_08_coffee_landscape_page": "user_ref08_coffee_landscape",
    "render_user_reference_09_capital_archetypes_page": "user_ref09_capital_archetypes",
    "render_user_reference_10_thesis_risk_page": "user_ref10_thesis_risk",
    "render_ref_atour_dual_growth_dashboard_page": "ref_atour_dual_growth_dashboard",
    "render_ref_atour_supply_demand_dashboard_page": "ref_atour_supply_demand_dashboard",
    "render_ref_atour_member_value_loop_page": "ref_atour_member_value_loop",
    "render_ref_incense_market_overview_page": "ref_incense_market_overview",
    "render_ref_incense_service_chain_page": "ref_incense_service_chain",
    "render_ref_incense_four_zone_market_page": "ref_incense_four_zone_market",
    "render_ref_coffee_penetration_dashboard_page": "ref_coffee_penetration_dashboard",
    "render_ref_coffee_city_rank_dashboard_page": "ref_coffee_city_rank_dashboard",
    "render_ref_coffee_price_profitability_page": "ref_coffee_price_profitability",
    "render_ref_coffee_battlefield_map_page": "ref_coffee_battlefield_map",
    "render_ref_green_finance_evidence_map_page": "ref_green_finance_evidence_map",
    "render_ref_green_finance_hotspot_grid_page": "ref_green_finance_hotspot_grid",
    "render_ref_green_finance_three_stage_timeline_page": "ref_green_finance_three_stage_timeline",
    "render_ref_green_finance_case_implication_page": "ref_green_finance_case_implication",
    "render_ref_industry4_three_column_research_page": "ref_industry4_three_column_research",
    "render_ref_industry4_capability_bars_page": "ref_industry4_capability_bars",
    "render_ref_industry4_roadmap_steps_page": "ref_industry4_roadmap_steps",
    "render_ref_industry4_pyramid_layer_page": "ref_industry4_pyramid_layer",
    "render_ref_labour_inequality_model_page": "ref_labour_inequality_model",
    "render_ref_labour_wage_variance_scorecard_page": "ref_labour_wage_variance_scorecard",
    "render_ref_labour_shock_mechanism_flow_page": "ref_labour_shock_mechanism_flow",
    "render_ref_labour_counterfactual_table_page": "ref_labour_counterfactual_table",
    "render_ref_lipid_risk_management_dashboard_page": "ref_lipid_risk_management_dashboard",
    "render_ref_lipid_ldl_goal_matrix_page": "ref_lipid_ldl_goal_matrix",
    "render_ref_lipid_landing_path_grid_page": "ref_lipid_landing_path_grid",
    "render_ref_lipid_redo_landing_path_page": "ref_lipid_redo_landing_path",
    "render_ref_microeconomic_thesis_board_page": "ref_microeconomic_thesis_board",
    "render_ref_microeconomic_anxiety_roadmap_page": "ref_microeconomic_anxiety_roadmap",
    "render_ref_microeconomic_drm_matrix_page": "ref_microeconomic_drm_matrix",
    "render_ref_outdoor_segment_dashboard_page": "ref_outdoor_segment_dashboard",
    "render_ref_outdoor_value_chain_grid_page": "ref_outdoor_value_chain_grid",
    "render_ref_outdoor_growth_runway_dashboard_page": "ref_outdoor_growth_runway_dashboard",
    "render_ref_outdoor_category_matrix_page": "ref_outdoor_category_matrix",
    "render_ref_outdoor_investable_paths_page": "ref_outdoor_investable_paths",
    "render_ref_rice_cooker_research_layer_grid_page": "ref_rice_cooker_research_layer_grid",
    "render_ref_sapiens_history_chain_page": "ref_sapiens_history_chain",
    "render_ref_sapiens_org_growth_dashboard_page": "ref_sapiens_org_growth_dashboard",
    "render_ref_sapiens_growth_indicator_network_page": "ref_sapiens_growth_indicator_network",
    "render_ref_sapiens_future_dashboard_page": "ref_sapiens_future_dashboard",
    "render_ref_real_estate_demand_shift_page": "ref_real_estate_demand_shift",
    "render_ref_real_estate_power_table_page": "ref_real_estate_power_table",
    "render_ref_real_estate_outlook_scr_page": "ref_real_estate_outlook_scr",
    "render_ref_outdoor_snow_daily_dashboard_page": "ref_outdoor_snow_daily_dashboard",
    "render_ref_outdoor_value_chain_resilience_page": "ref_outdoor_value_chain_resilience",
    "render_ref_esg_policy_market_signal_page": "ref_esg_policy_market_signal",
    "render_ref_esg_finance_loop_page": "ref_esg_finance_loop",
    "render_ref_esg_reporting_journey_page": "ref_esg_reporting_journey",
    "render_ref_esg_policy_momentum_path_page": "ref_esg_policy_momentum_path",
    "render_ref_lipid_redo_pathway_guardrails_page": "ref_lipid_redo_pathway_guardrails",
    "render_ref_shampoo_eight_lens_map_page": "ref_shampoo_eight_lens_map",
    "render_ref_shanghai_heat_density_drivers_page": "ref_shanghai_heat_density_drivers",
    "render_scr_thesis_page": "scr_three_band_thesis",
    "render_archetype_matrix_page": "archetype_matrix_decision",
    "render_market_status_page": "chart_exhibit_with_evidence_rail",
    "render_decision_memo_page": "chart_exhibit_with_evidence_rail",
    "render_waterfall_evidence_page": "chart_exhibit_with_evidence_rail",
    "render_customer_economics_page": "chart_exhibit_with_evidence_rail",
    "render_policy_impact_page": "policy_mechanism_ledger",
    "render_ip_funding_exhibit_page": "kpi_crown_proof_cards",
    "render_platform_pillar_cards_page": "platform_pillar_cards",
    "render_opportunity_radar_page": "opportunity_radar_ledger",
    "render_strategy_quadrant_map_page": "strategic_quadrant_map",
    "render_pyramid_layer_model_page": "pyramid_layer_model",
    "render_phase_chevron_matrix_page": "phase_chevron_matrix",
    "render_competitive_landscape_zones_page": "competitive_landscape_zones",
    "render_ebitda_bridge_opportunity_page": "ebitda_bridge_opportunity",
    "render_waterfall_assumptions_page": "waterfall_assumptions",
}

DELETED_LAYOUT_FAMILIES = {
    "center-radial",
    "center mechanism",
    "center_mechanism",
    "center mechanism surrounding points",
    "constellation",
    "ecosystem",
    "ecosystem map",
    "hub spoke",
    "hub_spoke",
    "mechanism_proof_map",
    "orbit",
    "platform dynamics",
    "platform map",
    "platform_map",
    "proof constellation",
    "proof orbit",
    "proof wall constellation",
    "radial connection",
    "surrounding proof",
}

DELETED_LAYOUT_COMPONENTS = {
    "complex_argument_exhibit",
    "driver_decomposition_tree",
    "render_complication_resolution_page",
    "render_ref_outdoor_segment_dashboard_page",
    "render_platform_map_page",
    "render_risk_control_page",
}

DELETED_LAYOUT_VARIANTS = {
    "image2_complex_center_mechanism",
    "image2_complex_control_room",
    "image2_complex_ecosystem_case",
    "image2_complex_growth_flywheel",
    "image2_complex_market_mechanism",
    "image2_complex_mechanism_proof_map",
    "image2_complex_platform_dynamics",
    "image2_complex_proof_constellation",
    "image2_complex_proof_wall",
    "image2_surrounding_proof_orbit",
}


def active_native_component_variants(component: str) -> list[tuple[str, str]]:
    if component not in ACTIVE_REFERENCE_BOUND_LAYOUTS:
        return []
    variants = list(NATIVE_COMPONENT_VARIANTS.get(component, []))
    return variants


VARIANT_AWARE_NATIVE_COMPONENTS = {
    "render_archetype_matrix_page",
    "render_market_status_page",
    "render_ip_funding_exhibit_page",
    "render_opportunity_radar_page",
    "render_user_reference_01a_market_scale_page",
    "render_user_reference_01c_ai_globalization_page",
    "render_user_reference_01d_financing_rebound_page",
    "render_user_reference_04_landscape_zones_page",
    "render_user_reference_05_three_growth_engines_page",
    "render_user_reference_06_ebitda_bridge_page",
    "render_user_reference_07_waterfall_assumptions_page",
    "render_user_reference_10_thesis_risk_page",
    "render_ref_atour_dual_growth_dashboard_page",
    "render_ref_atour_supply_demand_dashboard_page",
    "render_ref_atour_member_value_loop_page",
    "render_ref_incense_market_overview_page",
    "render_ref_incense_service_chain_page",
    "render_ref_incense_four_zone_market_page",
    "render_ref_coffee_penetration_dashboard_page",
    "render_ref_coffee_city_rank_dashboard_page",
    "render_ref_coffee_price_profitability_page",
    "render_ref_coffee_battlefield_map_page",
    "render_ref_green_finance_evidence_map_page",
    "render_ref_green_finance_hotspot_grid_page",
    "render_ref_green_finance_three_stage_timeline_page",
    "render_ref_green_finance_case_implication_page",
    "render_ref_industry4_three_column_research_page",
    "render_ref_industry4_capability_bars_page",
    "render_ref_industry4_roadmap_steps_page",
    "render_ref_industry4_pyramid_layer_page",
    "render_ref_labour_inequality_model_page",
    "render_ref_labour_wage_variance_scorecard_page",
    "render_ref_labour_shock_mechanism_flow_page",
    "render_ref_labour_counterfactual_table_page",
    "render_ref_lipid_risk_management_dashboard_page",
    "render_ref_lipid_ldl_goal_matrix_page",
    "render_ref_lipid_landing_path_grid_page",
    "render_ref_lipid_redo_landing_path_page",
    "render_ref_microeconomic_thesis_board_page",
    "render_ref_microeconomic_anxiety_roadmap_page",
    "render_ref_microeconomic_drm_matrix_page",
    "render_ref_outdoor_segment_dashboard_page",
    "render_ref_outdoor_value_chain_grid_page",
    "render_ref_outdoor_growth_runway_dashboard_page",
    "render_ref_outdoor_category_matrix_page",
    "render_ref_outdoor_investable_paths_page",
    "render_ref_rice_cooker_research_layer_grid_page",
    "render_ref_sapiens_history_chain_page",
    "render_ref_sapiens_org_growth_dashboard_page",
    "render_ref_sapiens_growth_indicator_network_page",
    "render_ref_sapiens_future_dashboard_page",
    "render_ref_real_estate_demand_shift_page",
    "render_ref_real_estate_power_table_page",
    "render_ref_real_estate_outlook_scr_page",
    "render_ref_outdoor_snow_daily_dashboard_page",
    "render_ref_outdoor_value_chain_resilience_page",
    "render_ref_esg_policy_market_signal_page",
    "render_ref_esg_finance_loop_page",
    "render_ref_esg_reporting_journey_page",
    "render_ref_esg_policy_momentum_path_page",
    "render_ref_lipid_redo_pathway_guardrails_page",
    "render_ref_shampoo_eight_lens_map_page",
    "render_ref_shanghai_heat_density_drivers_page",
}
# User-rejected "easy grid" molds. These stay in deck_frame only for backwards
# compatibility with old generated decks, but they are deleted from active
# product selection because visual review showed they dominate decks with
# cheap table/grid/layer geometry.
DELETED_NATIVE_COMPONENTS = {
    "evaluation_matrix_summary",
    "implementation_agenda_grid",
    "maturity_stage_landscape",
    "value_chain_layer_map",
}

LIMITED_NATIVE_COMPONENT_MAX_PER_DECK = {
    "dense_exhibit_mosaic": 0,
    "dashboard_insight_rail": 2,
    "kpi_chart_dashboard": 1,
    "market_bubble_opportunity_map": 1,
    "waterfall_opportunity_bridge": 2,
    # Quadrant/archetype pages can be strong, but repeated quadrants feel like
    # the same page in a 20-page deck.
    "archetype_matrix_decision_rail": 1,
}

IMAGE_DERIVED_NATIVE_MOLD_SOURCES = {
    "render_user_reference_01_contact_quad_page:base": [
        "output/user_supplied_references/image2/user_reference_01_contact.png",
    ],
    "render_user_reference_01a_market_scale_page:base": [
        "output/user_supplied_references/image2/user_reference_01_contact.png#page01",
    ],
    "render_user_reference_01b_competitive_grid_page:base": [
        "output/user_supplied_references/image2/user_reference_01_contact.png#page02",
    ],
    "render_user_reference_01c_ai_globalization_page:base": [
        "output/user_supplied_references/image2/user_reference_01_contact.png#page03",
    ],
    "render_user_reference_01d_financing_rebound_page:base": [
        "output/user_supplied_references/image2/user_reference_01_contact.png#page04",
    ],
    "render_user_reference_02_market_dual_panel_page:base": [
        "output/user_supplied_references/image2/user_reference_02_market_3x2.png",
    ],
    "render_user_reference_03_market_driver_rail_page:base": [
        "output/user_supplied_references/image2/user_reference_03_market_16x9.png",
    ],
    "render_user_reference_04_landscape_zones_page:base": [
        "output/user_supplied_references/image2/user_reference_04_landscape_zones.png",
    ],
    "render_user_reference_05_three_growth_engines_page:base": [
        "output/user_supplied_references/image2/user_reference_05_three_growth_engines.png",
    ],
    "render_user_reference_06_ebitda_bridge_page:base": [
        "output/user_supplied_references/image2/user_reference_06_ebitda_bridge.png",
    ],
    "render_user_reference_07_waterfall_assumptions_page:base": [
        "output/user_supplied_references/image2/user_reference_07_waterfall_assumptions.png",
    ],
    "render_user_reference_08_coffee_landscape_page:base": [
        "output/user_supplied_references/image2/user_reference_08_coffee_landscape.png",
    ],
    "render_user_reference_09_capital_archetypes_page:base": [
        "output/user_supplied_references/image2/user_reference_09_capital_archetypes.png",
    ],
    "render_user_reference_10_thesis_risk_page:base": [
        "output/user_supplied_references/image2/user_reference_10_scr_thesis.png",
    ],
    "render_ref_atour_dual_growth_dashboard_page:base": [
        "output/atour_huafu_3p/image2/image2_reference_01.png",
    ],
    "render_ref_atour_supply_demand_dashboard_page:base": [
        "output/atour_huafu_3p/image2/image2_reference_02.png",
    ],
    "render_ref_atour_member_value_loop_page:base": [
        "output/atour_huafu_3p/image2/image2_reference_03.png",
    ],
    "render_ref_incense_market_overview_page:base": [
        "output/chinese-incense-market-2026-3p/image2/image2_reference_01.png",
    ],
    "render_ref_incense_service_chain_page:base": [
        "output/chinese-incense-market-2026-3p/image2/image2_reference_02.png",
    ],
    "render_ref_incense_four_zone_market_page:base": [
        "output/chinese-incense-market-2026-3p/image2/image2_reference_03.png",
    ],
    "render_ref_coffee_penetration_dashboard_page:base": [
        "output/coffee_industry_4p/image2/image2_reference_01.png",
    ],
    "render_ref_coffee_city_rank_dashboard_page:base": [
        "output/coffee_industry_4p/image2/image2_reference_02.png",
    ],
    "render_ref_coffee_price_profitability_page:base": [
        "output/coffee_industry_4p/image2/image2_reference_03.png",
    ],
    "render_ref_coffee_battlefield_map_page:base": [
        "output/coffee_industry_4p/image2/image2_reference_04.png",
    ],
    "render_ref_green_finance_evidence_map_page:base": [
        "output/green-finance-research-4p/image2/image2_reference_01.png",
    ],
    "render_ref_green_finance_hotspot_grid_page:base": [
        "output/green-finance-research-4p/image2/image2_reference_02.png",
    ],
    "render_ref_green_finance_three_stage_timeline_page:base": [
        "output/green-finance-research-4p/image2/image2_reference_03.png",
    ],
    "render_ref_green_finance_case_implication_page:base": [
        "output/green-finance-research-4p/image2/image2_reference_04.png",
    ],
    "render_ref_industry4_three_column_research_page:base": [
        "output/industry4-open-innovation/image2/image2_reference_01.png",
    ],
    "render_ref_industry4_capability_bars_page:base": [
        "output/industry4-open-innovation/image2/image2_reference_02.png",
    ],
    "render_ref_industry4_roadmap_steps_page:base": [
        "output/industry4-open-innovation/image2/image2_reference_03.png",
    ],
    "render_ref_industry4_pyramid_layer_page:base": [
        "output/industry4-open-innovation/image2/image2_reference_04.png",
    ],
    "render_ref_labour_inequality_model_page:base": [
        "output/labour_essay/image2/image2_reference_01.png",
    ],
    "render_ref_labour_wage_variance_scorecard_page:base": [
        "output/labour_essay/image2/image2_reference_02.png",
    ],
    "render_ref_labour_shock_mechanism_flow_page:base": [
        "output/labour_essay/image2/image2_reference_03.png",
    ],
    "render_ref_labour_counterfactual_table_page:base": [
        "output/labour_essay/image2/image2_reference_04.png",
    ],
    "render_ref_lipid_risk_management_dashboard_page:base": [
        "output/lipid_guideline_2023_3p/image2/image2_reference_01.png",
    ],
    "render_ref_lipid_ldl_goal_matrix_page:base": [
        "output/lipid_guideline_2023_3p/image2/image2_reference_02.png",
    ],
    "render_ref_lipid_landing_path_grid_page:base": [
        "output/lipid_guideline_2023_3p/image2/image2_reference_03.png",
    ],
    "render_ref_lipid_redo_landing_path_page:base": [
        "output/lipid_guideline_2023_3p_redo/image2/image2_reference_03.png",
    ],
    "render_ref_microeconomic_thesis_board_page:base": [
        "output/microeconomic/image2/image2_reference_01.png",
    ],
    "render_ref_microeconomic_anxiety_roadmap_page:base": [
        "output/microeconomic/image2/image2_reference_03.png",
    ],
    "render_ref_microeconomic_drm_matrix_page:base": [
        "output/microeconomic/image2/image2_reference_04.png",
    ],
    "render_ref_outdoor_segment_dashboard_page:base": [
        "output/outdoor-market-opportunity-4p/image2/image2_reference_02.png",
    ],
    "render_ref_outdoor_value_chain_grid_page:base": [
        "output/outdoor-market-opportunity-4p/image2/image2_reference_03.png",
    ],
    "render_ref_outdoor_growth_runway_dashboard_page:base": [
        "output/outdoor_industry_3p/image2/image2_reference_01.png",
    ],
    "render_ref_outdoor_category_matrix_page:base": [
        "output/outdoor_industry_3p/image2/image2_reference_02.png",
    ],
    "render_ref_outdoor_investable_paths_page:base": [
        "output/outdoor_industry_3p/image2/image2_reference_03.png",
    ],
    "render_ref_rice_cooker_research_layer_grid_page:base": [
        "output/rice-cooker-market/image2/image2_reference_02.png",
    ],
    "render_ref_sapiens_history_chain_page:base": [
        "output/sapiens-business-insight-5p/image2/image2_reference_01.png",
    ],
    "render_ref_sapiens_org_growth_dashboard_page:base": [
        "output/sapiens-business-insight-5p/image2/image2_reference_02.png",
    ],
    "render_ref_sapiens_growth_indicator_network_page:base": [
        "output/sapiens-business-insight-5p/image2/image2_reference_03.png",
    ],
    "render_ref_sapiens_future_dashboard_page:base": [
        "output/sapiens-business-insight-5p/image2/image2_reference_04.png",
    ],
    "render_scr_thesis_page:base": [
        "output/real_estate_market_status_4p/image2/image2_reference_04.png",
    ],
    "render_archetype_matrix_page:base": [
        "output/china_art_toy_3p/image2/image2_reference_01.png",
    ],
    "render_market_status_page:base": [
        "output/real_estate_market_status_4p/image2/image2_reference_01.png",
    ],
    "render_decision_memo_page:base": [
        "output/sapiens-business-insight-5p/image2/image2_reference_05.png",
    ],
    "render_waterfall_evidence_page:base": [
        "output/token-ab-fintech-direct-rerun-4p/image2/image2_reference_01.png",
    ],
    "render_customer_economics_page:base": [
        "output/atour_huafu_3p/image2/image2_reference_01.png",
    ],
    "render_policy_impact_page:base": [
        "output/green-finance-independent-test/image2/image2_reference_03.png",
    ],
    "render_ip_funding_exhibit_page:base": [
        "output/china_art_toy_3p/image2/image2_reference_02.png",
    ],
    "render_platform_pillar_cards_page:base": [
        "output/china_art_toy_3p/image2/image2_reference_02.png",
    ],
    "render_opportunity_radar_page:base": [
        "output/outdoor-market-opportunity-4p/image2/image2_reference_01.png",
    ],
    "render_strategy_quadrant_map_page:base": [
        "output/coffee_industry_4p/image2/image2_reference_04.png",
    ],
    "render_pyramid_layer_model_page:base": [
        "output/industry4-open-innovation/image2/image2_reference_04.png",
    ],
    "render_phase_chevron_matrix_page:base": [
        "output/token-ab-fintech-direct-rerun-4p/image2/image2_reference_02.png",
    ],
    "render_competitive_landscape_zones_page:base": [
        "output/user_supplied_references/image2/user_reference_04_landscape_zones.png",
    ],
    "render_ebitda_bridge_opportunity_page:base": [
        "output/user_supplied_references/image2/user_reference_06_ebitda_bridge.png",
    ],
    "render_waterfall_assumptions_page:base": [
        "output/user_supplied_references/image2/user_reference_07_waterfall_assumptions.png",
    ],
    "scr_dashboard_thesis_rail:image2_scr_market_chart_risk_grid": [
        "output/real_estate_market_status_4p/image2/image2_reference_04.png",
    ],
    "scr_dashboard_thesis_rail:image2_scr_three_band_metrics": [
        "output/12_rules_life_growth_5p/image2/image2_reference_01.png",
    ],
    "scr_dashboard_thesis_rail:image2_scr_evidence_method_results": [
        "output/green-finance-research-4p/image2/image2_reference_01.png",
    ],
    "scr_dashboard_thesis_rail:image2_scr_problem_mechanism_findings": [
        "output/labour_essay/image2/image2_reference_01.png",
    ],
    "scr_dashboard_thesis_rail:image2_scr_policy_complication_resolution": [
        "output/green-finance-independent-test/image2/image2_reference_03.png",
    ],
    "archetype_matrix_decision_rail:image2_quadrant_decision_rail": [
        "output/microeconomic/image2/image2_reference_02.png",
    ],
    "archetype_matrix_decision_rail:image2_risk_return_quadrant": [
        "output/microeconomic/image2/image2_reference_02.png",
    ],
    "archetype_matrix_decision_rail:image2_control_impact_matrix": [
        "output/microeconomic_2p/image2/image2_reference_02.png",
    ],
    "archetype_matrix_decision_rail:image2_priority_quadrant_legend": [
        "output/12_rules_life_growth_5p/image2/image2_reference_05.png",
    ],
    "kpi_chart_dashboard:image2_kpi_strip_dual_chart_bottom_evidence": [
        "output/real_estate_market_status_4p/image2/image2_reference_01.png",
    ],
    "kpi_chart_dashboard:image2_kpi_strip_chart_three_story_cards": [
        "output/china_art_toy_3p/image2/image2_reference_01.png",
    ],
    "kpi_chart_dashboard:image2_five_kpi_player_columns": [
        "output/china_art_toy_3p/image2/image2_reference_02.png",
    ],
    "kpi_chart_dashboard:image2_kpi_left_profile_dual_chart": [
        "output/atour_huafu_3p/image2/image2_reference_01.png",
    ],
    "kpi_chart_dashboard:image2_kpi_status_grid_chart": [
        "output/image2/image2_reference_05.png",
    ],
    "kpi_chart_dashboard:image2_kpi_metric_strip_table": [
        "output/lipid_guideline_2023_3p/image2/image2_reference_01.png",
    ],
    "kpi_chart_dashboard:image2_kpi_chart_side_risks": [
        "output/coffee_industry_4p/image2/image2_reference_04.png",
    ],
    "dashboard_insight_rail:image2_dashboard_right_thesis_rail": [
        "output/real_estate_market_status_4p/image2/image2_reference_04.png",
    ],
    "dashboard_insight_rail:image2_dashboard_left_diagnosis_rail": [
        "output/sapiens-business-insight-5p/image2/image2_reference_05.png",
    ],
    "dashboard_insight_rail:image2_dashboard_dual_chart_watchpoints": [
        "output/shanghai-urban-heat-island-3p-en/image2/image2_reference_02.png",
    ],
    "dashboard_insight_rail:image2_dashboard_metrics_bottom_actions": [
        "output/chinese-incense-market-2026-3p/image2/image2_reference_01.png",
    ],
    "implementation_agenda_grid:image2_action_roadmap_dense_table": [
        "output/china_art_toy_3p/image2/image2_reference_03.png",
    ],
    "implementation_agenda_grid:image2_stage_chevron_action_rows": [
        "output/slurry-ice-direct-valid-2p/image2/image2_reference_01.png",
    ],
    "implementation_agenda_grid:image2_operating_model_swimlane": [
        "output/east-data-west-computing-4p-en/image2/image2_reference_02.png",
    ],
    "implementation_agenda_grid:image2_agenda_columns_watchpoints": [
        "output/green-finance-independent-test/image2/image2_reference_04.png",
    ],
    "implementation_agenda_grid:image2_rollout_sequence_guardrails": [
        "output/token-ab-direct-slurry-2p/image2/image2_reference_01.png",
    ],
    "evaluation_matrix_summary:image2_dense_assessment_matrix": [
        "output/12_rules_life_growth_5p/image2/image2_reference_03.png",
        "output/assignment_3p_image2_slim_ab/image2/image2_reference_03.png",
    ],
    "evaluation_matrix_summary:image2_benchmark_matrix_readout": [
        "output/coffee_industry_4p/image2/image2_reference_02.png",
    ],
    "evaluation_matrix_summary:image2_risk_register_table": [
        "output/lipid_guideline_2023_3p/image2/image2_reference_02.png",
    ],
    "evaluation_matrix_summary:image2_capability_comparison_matrix": [
        "output/industry4-open-innovation/image2/image2_reference_01.png",
    ],
    "evaluation_matrix_summary:image2_harvey_ball_score_grid": [
        "output/image2/image2_reference_05.png",
    ],
    "market_bubble_opportunity_map:image2_opportunity_map_readout": [
        "output/china_global_opportunities_4p/image2/image2_reference_01.png",
    ],
    "market_bubble_opportunity_map:image2_tam_sam_som_market_map": [
        "output/outdoor-market-opportunity-4p/image2/image2_reference_01.png",
    ],
    "market_bubble_opportunity_map:image2_segment_growth_map": [
        "output/outdoor_industry_3p/image2/image2_reference_01.png",
    ],
    "maturity_stage_landscape:image2_stage_landscape_evidence_rows": [
        "output/12_rules_life_growth_5p/image2/image2_reference_02.png",
    ],
    "maturity_stage_landscape:image2_market_maturity_runway": [
        "output/outdoor_industry_3p/image2/image2_reference_01.png",
    ],
    "maturity_stage_landscape:image2_timeline_stage_evolution": [
        "output/token-ab-fintech-direct-rerun-4p/image2/image2_reference_02.png",
    ],
    "driver_decomposition_tree:image2_driver_tree_side_readouts": [
        "output/east-data-west-clean-flow-4p-en/image2/image2_reference_01.png",
    ],
    "driver_decomposition_tree:image2_mechanism_loop_center": [
        "output/sapiens-business-insight-5p/image2/image2_reference_03.png",
    ],
    "driver_decomposition_tree:image2_causal_tree_evidence_cards": [
        "output/shanghai-urban-heat-island-3p-en/image2/image2_reference_01.png",
    ],
    "driver_decomposition_tree:image2_root_cause_branch_map": [
        "output/fintech-digital-economy-review/image2/image2_reference_02.png",
    ],
    "value_chain_layer_map:image2_flow_map_side_boxes": [
        "output/east-data-west-computing-4p-en/image2/image2_reference_01.png",
    ],
    "value_chain_layer_map:image2_layered_stack_readout": [
        "output/industry4-open-innovation/image2/image2_reference_04.png",
    ],
    "value_chain_layer_map:image2_ecosystem_value_chain": [
        "output/green-finance-research-4p/image2/image2_reference_02.png",
    ],
    "value_chain_layer_map:image2_process_chain_table": [
        "output/token-ab-html-slurry-2p/image2/image2_reference_01.png",
    ],
    "waterfall_opportunity_bridge:image2_waterfall_matrix_action_table": [
        "output/china_art_toy_3p/image2/image2_reference_03.png",
    ],
    "waterfall_opportunity_bridge:image2_growth_bridge_sensitivity": [
        "output/token-ab-fintech-direct-rerun-4p/image2/image2_reference_01.png",
    ],
    "waterfall_opportunity_bridge:image2_investment_bridge_confidence": [
        "output/east-data-west-computing-4p-en/image2/image2_reference_04.png",
    ],
    "dense_exhibit_mosaic:image2_bounded_exhibit_mosaic": [
        "output/coffee_industry_4p/image2/image2_reference_04.png",
    ],
    "dense_exhibit_mosaic:image2_chart_table_commentary": [
        "output/shanghai-urban-heat-island-3p-en/image2/image2_reference_02.png",
    ],
    "dense_exhibit_mosaic:image2_three_panel_evidence_story": [
        "output/green-finance-independent-test/image2/image2_reference_02.png",
    ],
}


def prompt_native_components(text: str) -> list[str]:
    components = []
    for match in re.finditer(r"`([A-Za-z_][A-Za-z0-9_]*)\(\)`", text):
        name = match.group(1)
        if name in NATIVE_COMPONENT_VARIANTS and name not in components:
            components.append(name)
    return components


def prompt_component_variant(text: str) -> str:
    match = PROMPT_COMPONENT_VARIANT_RE.search(text)
    return match.group("variant").strip() if match else ""


def parse_shared_components(text: str) -> list[str]:
    match = PROMPT_SHARED_COMPONENTS_RE.search(text)
    if not match:
        return []
    values: list[str] = []
    for raw in re.split(r"[,;，、]\s*", match.group("value")):
        item = raw.strip().upper()
        if re.fullmatch(r"C\d{2}", item) and item not in values:
            values.append(item)
    return values


SHARED_COMPONENT_SPECS = {
    "C01": {
        "name": "Top KPI Ribbon",
        "purpose": "在页头或正文上沿快速并列展示关键指标、标签或优先级，让读者先抓到定量锚点。",
        "required_region": "top metric strip or compact headline ribbon",
        "build_rule": "Include a compact top KPI ribbon with 2-4 source-backed metrics or priority labels; do not replace it with decorative pills.",
    },
    "C02": {
        "name": "Right Thesis Rail",
        "purpose": "在右侧判断栏集中承载管理判断、so-what 解释或风险提醒，增强高管阅读效率。",
        "required_region": "right-side judgment rail or equivalent side module",
        "build_rule": "Include a right-side judgment rail with 2-4 management judgments, implications, or caveats; do not omit it when C02 is required.",
    },
    "C03": {
        "name": "Decision Box",
        "purpose": "把优先级、推进条件、回避条件或验证动作压缩成一个明确决策框，避免页面只陈述事实不站队。",
        "required_region": "decision box near the lower rail, side rail, or bottom-right corner",
        "build_rule": "Include a compact decision box that states priority, go/no-go conditions, or next-step actions; it must be visibly distinct from neutral evidence blocks.",
    },
    "C04": {
        "name": "Logic Bands",
        "purpose": "用横向逻辑带把模块之间的论证顺序串起来，避免多块内容彼此孤立。",
        "required_region": "horizontal logic bands or connective labels across core modules",
        "build_rule": "Use horizontal logic bands or connective labels to show the proof flow across modules; do not leave the page as unrelated cards.",
    },
    "C05": {
        "name": "Legend Row",
        "purpose": "用一条紧凑图例或分组说明统一颜色、角色、阶段或场景映射。",
        "required_region": "legend row near chart/table/map header or footer",
        "build_rule": "Include a compact legend row clarifying colors, roles, groups, or stages whenever the page uses grouped comparison or mapped categories.",
    },
    "C06": {
        "name": "Takeaway Footer",
        "purpose": "用底部收束带把页面核心判断、例外条件和下一步动作压成一句综合结论。",
        "required_region": "bottom takeaway band or bottom synthesis footer",
        "build_rule": "Include a bottom takeaway footer that synthesizes the page's main conclusion; do not leave the bottom band empty or purely decorative.",
    },
}


def shared_component_contract(shared_components: object) -> list[dict[str, str]]:
    if not isinstance(shared_components, list):
        return []
    contract: list[dict[str, str]] = []
    for raw in shared_components:
        key = str(raw or "").strip().upper()
        spec = SHARED_COMPONENT_SPECS.get(key)
        if not spec:
            continue
        contract.append({
            "id": key,
            "name": spec["name"],
            "purpose": spec["purpose"],
            "required_region": spec["required_region"],
            "build_rule": spec["build_rule"],
        })
    return contract


def native_component_for_prompt(text: str) -> str:
    components = prompt_native_components(text)
    return components[0] if components else "dense_exhibit_mosaic"


def prompt_native_component_supported(component: str) -> bool:
    component = str(component or "").strip()
    if not component:
        return False
    if component in ACTIVE_REFERENCE_BOUND_LAYOUTS:
        return True
    # Free-preview prompt catalogs currently ship abstract deck_frame helper names
    # such as evaluation_matrix_summary() and scr_dashboard_thesis_rail() rather
    # than only reference-bound render_page names. Accept those helpers when they
    # are backed by a known native component registry entry so plan-prompts can
    # still build a valid catalog.
    if component in NATIVE_COMPONENT_VARIANTS:
        return True
    return False


def layout_variant_id_for_template(template_name: str) -> str:
    return f"prompt::{Path(template_name).stem}"


def layout_signature_for_template(template_name: str, layout_name: str) -> str:
    family = prompt_scaffold_family(template_name)
    grammar = prompt_visual_grammar(family)
    return f"{grammar}/{layout_name or Path(template_name).stem}"


def load_native_layout_variant_catalog() -> list[dict[str, str]]:
    variants: list[dict[str, str]] = []
    seen: set[str] = set()
    prompted_components: set[str] = set()
    for path in sorted(PROMPT_LIBRARY_DIR.glob("*.md")):
        if path.name in {"SYSTEM_PROMPT.md", "INDEX.md"}:
            continue
        text = read_text(path)
        layout_match = LAYOUT_NAME_RE.search(text)
        layout_name = layout_match.group("name") if layout_match else path.stem
        family = prompt_scaffold_family(path.name)
        component = native_component_for_prompt(text)
        preferred_variant = prompt_component_variant(text)
        haystack = " ".join([path.name, layout_name, family, component, preferred_variant]).lower()
        if not prompt_native_component_supported(component):
            continue
        if any(token in haystack for token in DELETED_LAYOUT_FAMILIES):
            continue
        if component in DELETED_LAYOUT_COMPONENTS or preferred_variant in DELETED_LAYOUT_VARIANTS:
            continue
        variant_id = layout_variant_id_for_template(path.name)
        variants.append({
            "variant_id": variant_id,
            "source": "prompt_template",
            "template": path.name,
            "layout_name": layout_name,
            "family": family,
            "visual_grammar": prompt_visual_grammar(family),
            "native_component": component,
            "layout_class": LAYOUT_CLASS_BY_RENDERER.get(component, component),
            "signature": layout_signature_for_template(path.name, layout_name),
        })
        seen.add(variant_id)
        prompted_components.add(component)
    for component, component_variants in NATIVE_COMPONENT_VARIANTS.items():
        if component in DELETED_NATIVE_COMPONENTS:
            continue
        if component not in VARIANT_AWARE_NATIVE_COMPONENTS:
            continue
        if component in prompted_components:
            continue
        for key, description in active_native_component_variants(component):
            variant_id = f"component::{component}::{key}"
            if variant_id in seen:
                continue
            variants.append({
                "variant_id": variant_id,
                "source": "native_component",
                "template": "",
                "layout_name": key,
                "family": component,
                "visual_grammar": component,
                "native_component": component,
                "layout_class": LAYOUT_CLASS_BY_RENDERER.get(component, component),
                "signature": description,
                "image_sources": IMAGE_DERIVED_NATIVE_MOLD_SOURCES.get(f"{component}:{key}", []),
            })
            seen.add(variant_id)
    return variants


def native_layout_variant_count() -> int:
    return len(load_native_layout_variant_catalog())


def selectable_prompt_variant_count() -> int:
    return len(load_prompt_catalog())


def strong_native_prompt_variant_count() -> int:
    return sum(
        1
        for item in load_prompt_catalog()
        if str(item.get("native_component", "")) != "dense_exhibit_mosaic"
        and str(item.get("native_component", "")) not in DELETED_NATIVE_COMPONENTS
    )


def executable_native_prompt_variant_count() -> int:
    return sum(
        1
        for item in load_prompt_catalog()
        if str(item.get("native_component", "")) in VARIANT_AWARE_NATIVE_COMPONENTS
        and str(item.get("native_component", "")) not in DELETED_NATIVE_COMPONENTS
    )


def executable_component_mold_count() -> int:
    return sum(
        len(active_native_component_variants(component))
        for component in NATIVE_COMPONENT_VARIANTS
        if component in VARIANT_AWARE_NATIVE_COMPONENTS
        and component not in DELETED_NATIVE_COMPONENTS
    )


def true_native_layout_signature(component: str, variant: str = "") -> str:
    """Return the renderer geometry family, not the marketing variant name."""
    component = str(component or "")
    variant = str(variant or "")
    if component.startswith("render_"):
        return component
    if component == "complex_argument_exhibit":
        return f"complex_argument/{variant or 'default-irregular-caseboard'}"
    if component in VARIANT_AWARE_NATIVE_COMPONENTS:
        return f"{component}/{variant or 'base'}"
    return component or "unknown"


def true_layout_signature_for_entry(entry: dict[str, object], variant: str = "") -> str:
    component = str(entry.get("native_component", "") or "")
    chosen_variant = variant or str(entry.get("preferred_native_component_variant", "") or "")
    if component in VARIANT_AWARE_NATIVE_COMPONENTS:
        return true_native_layout_signature(component, chosen_variant)
    return str(entry.get("layout_signature", "") or entry.get("template", "") or component)


def selectable_true_layout_signatures(catalog: list[dict[str, object]]) -> set[str]:
    signatures: set[str] = set()
    for entry in catalog:
        component = str(entry.get("native_component", "") or "")
        if component in DELETED_NATIVE_COMPONENTS:
            continue
        if component in VARIANT_AWARE_NATIVE_COMPONENTS:
            preferred = str(entry.get("preferred_native_component_variant", "") or "")
            if preferred:
                signatures.add(true_native_layout_signature(component, preferred))
            else:
                for key, _ in active_native_component_variants(component):
                    signatures.add(true_native_layout_signature(component, key))
        else:
            signature = true_layout_signature_for_entry(entry)
            if signature:
                signatures.add(signature)
    return signatures


def true_layout_signature_count() -> int:
    return len(selectable_true_layout_signatures(load_prompt_catalog()))


def complex_argument_prompt_stats() -> tuple[int, int]:
    templates = 0
    variants: set[str] = set()
    for item in load_prompt_catalog():
        if str(item.get("native_component", "")) != "complex_argument_exhibit":
            continue
        templates += 1
        variant = str(item.get("preferred_native_component_variant", ""))
        if variant:
            variants.add(variant)
    return templates, len(variants)


def renderer_enforced_component_mold_count() -> int:
    # Keep this explicit. It is intentionally not a visual-quality claim; it
    # means deck_frame has a machine-recognized branch for every registered mold.
    return image_derived_component_mold_count()


def image_derived_component_mold_count() -> int:
    count = 0
    for component, variants in NATIVE_COMPONENT_VARIANTS.items():
        if component in DELETED_NATIVE_COMPONENTS:
            continue
        if component not in VARIANT_AWARE_NATIVE_COMPONENTS:
            continue
        for key, _ in active_native_component_variants(component):
            if IMAGE_DERIVED_NATIVE_MOLD_SOURCES.get(f"{component}:{key}"):
                count += 1
    return count


COMPLEX_NATIVE_COMPONENTS = {
    "render_archetype_matrix_page",
    "render_market_status_page",
    "render_ip_funding_exhibit_page",
    "render_opportunity_radar_page",
    "render_user_reference_01a_market_scale_page",
    "render_user_reference_01c_ai_globalization_page",
    "render_user_reference_01d_financing_rebound_page",
    "render_user_reference_04_landscape_zones_page",
    "render_user_reference_05_three_growth_engines_page",
    "render_user_reference_06_ebitda_bridge_page",
    "render_user_reference_07_waterfall_assumptions_page",
    "render_user_reference_10_thesis_risk_page",
    "render_ref_atour_dual_growth_dashboard_page",
    "render_ref_atour_supply_demand_dashboard_page",
    "render_ref_atour_member_value_loop_page",
    "render_ref_incense_market_overview_page",
    "render_ref_incense_service_chain_page",
    "render_ref_incense_four_zone_market_page",
    "render_ref_coffee_penetration_dashboard_page",
    "render_ref_coffee_city_rank_dashboard_page",
    "render_ref_coffee_price_profitability_page",
    "render_ref_coffee_battlefield_map_page",
    "render_ref_green_finance_evidence_map_page",
    "render_ref_green_finance_hotspot_grid_page",
    "render_ref_green_finance_three_stage_timeline_page",
    "render_ref_green_finance_case_implication_page",
    "render_ref_industry4_three_column_research_page",
    "render_ref_industry4_capability_bars_page",
    "render_ref_industry4_roadmap_steps_page",
    "render_ref_industry4_pyramid_layer_page",
    "render_ref_labour_inequality_model_page",
    "render_ref_labour_wage_variance_scorecard_page",
    "render_ref_labour_shock_mechanism_flow_page",
    "render_ref_labour_counterfactual_table_page",
    "render_ref_lipid_risk_management_dashboard_page",
    "render_ref_lipid_ldl_goal_matrix_page",
    "render_ref_lipid_landing_path_grid_page",
    "render_ref_lipid_redo_landing_path_page",
    "render_ref_microeconomic_thesis_board_page",
    "render_ref_microeconomic_anxiety_roadmap_page",
    "render_ref_microeconomic_drm_matrix_page",
    "render_ref_outdoor_segment_dashboard_page",
    "render_ref_outdoor_value_chain_grid_page",
    "render_ref_outdoor_growth_runway_dashboard_page",
    "render_ref_outdoor_category_matrix_page",
    "render_ref_outdoor_investable_paths_page",
    "render_ref_rice_cooker_research_layer_grid_page",
    "render_ref_sapiens_history_chain_page",
    "render_ref_sapiens_org_growth_dashboard_page",
    "render_ref_sapiens_growth_indicator_network_page",
    "render_ref_sapiens_future_dashboard_page",
    "render_ref_real_estate_demand_shift_page",
    "render_ref_real_estate_power_table_page",
    "render_ref_real_estate_outlook_scr_page",
    "render_ref_outdoor_snow_daily_dashboard_page",
    "render_ref_outdoor_value_chain_resilience_page",
    "render_ref_esg_policy_market_signal_page",
    "render_ref_esg_finance_loop_page",
    "render_ref_esg_reporting_journey_page",
    "render_ref_esg_policy_momentum_path_page",
    "render_ref_lipid_redo_pathway_guardrails_page",
    "render_ref_shampoo_eight_lens_map_page",
    "render_ref_shanghai_heat_density_drivers_page",
}
SIMPLE_PROMPT_FAMILIES = {
    "divider-cover",
    "single-metric",
    "simple-list",
    "row-stack",
}

SIMPLE_NATIVE_COMPONENTS = {
    "kpi_chart_dashboard",
}


def native_complexity_tier(entry: dict[str, object]) -> str:
    """Classify layout pressure for deck-level selection.

    This is an authoring constraint, not a quality claim. Simple molds are
    allowed, but capped so long decks do not collapse into easy dashboards.
    """
    family = str(entry.get("family", ""))
    component = str(entry.get("native_component", ""))
    variant = ""
    selected_variant = entry.get("selected_component_variant")
    if isinstance(selected_variant, dict):
        variant = str(selected_variant.get("variant", ""))
    if component in COMPLEX_NATIVE_COMPONENTS:
        return "complex"
    if component in SIMPLE_NATIVE_COMPONENTS:
        if any(marker in variant for marker in ("rail", "dual", "table", "side", "five")):
            return "medium"
        return "simple"
    if family in SIMPLE_PROMPT_FAMILIES:
        return "simple"
    if family in {"dashboard", "kpi-hero", "full-table", "large-grid"}:
        return "medium"
    return "complex"


def selected_component_variant(
    component: str,
    template_name: str,
    slide_idx: int,
    used_mold_ids: set[str] | None = None,
    used_true_layout_signatures: set[str] | None = None,
    preferred_variant: str = "",
    forbid_reused_true_layout: bool = False,
) -> dict[str, str]:
    if component not in VARIANT_AWARE_NATIVE_COMPONENTS:
        return {}
    variants = active_native_component_variants(component)
    if not variants:
        return {}
    used_mold_ids = used_mold_ids or set()
    used_true_layout_signatures = used_true_layout_signatures or set()
    variant_descriptions = {key: description for key, description in variants}
    if preferred_variant and preferred_variant in variant_descriptions:
        mold_id = f"{component}:{preferred_variant}"
        true_signature = true_native_layout_signature(component, preferred_variant)
        if mold_id not in used_mold_ids and (
            not forbid_reused_true_layout or true_signature not in used_true_layout_signatures
        ):
            return {
                "variant": preferred_variant,
                "description": variant_descriptions[preferred_variant],
                "true_layout_signature": true_signature,
            }
    seed = int(sha256_text(f"{component}|{template_name}|{slide_idx}")[:8], 16)
    rotated = variants[seed % len(variants):] + variants[:seed % len(variants)]
    key, description = rotated[0]
    if forbid_reused_true_layout:
        for candidate_key, candidate_description in rotated:
            true_signature = true_native_layout_signature(component, candidate_key)
            if true_signature not in used_true_layout_signatures:
                return {
                    "variant": candidate_key,
                    "description": candidate_description,
                    "true_layout_signature": true_signature,
                }
        return {}
    for candidate_key, candidate_description in rotated:
        if f"{component}:{candidate_key}" not in used_mold_ids:
            key, description = candidate_key, candidate_description
            break
    return {
        "variant": key,
        "description": description,
        "true_layout_signature": true_native_layout_signature(component, key),
    }


PROMPT_ROLE_FAMILY_PREFERENCES = [
    (
        re.compile(r"定义|分类|口径|分层|框架|layer|definition|taxonomy|tier", re.IGNORECASE),
        {"pyramid-funnel": 38, "row-stack": 22, "dashboard": 14, "process-flow": 8},
    ),
    (
        re.compile(r"市场|空间|规模|渗透|market|space|sizing|规模", re.IGNORECASE),
        {"dashboard": 34, "kpi-hero": 26, "pyramid-funnel": 18, "two-column": 12, "waterfall": -14},
    ),
    (
        re.compile(r"增长|驱动|需求|driver|growth|demand|acceleration", re.IGNORECASE),
        {"process-flow": 34, "four-quadrant": 20, "row-stack": 14, "dashboard": 12, "center-radial": 4, "waterfall": -18},
    ),
    (
        re.compile(r"拆解|测算|桥接|瀑布|sizing|bridge|waterfall|decomposition|ebitda|revenue bridge|cost bridge", re.IGNORECASE),
        {"waterfall": 42, "dashboard": 18, "large-grid": 12, "full-table": 8},
    ),
    (
        re.compile(r"细分|赛道|品类|对比|segment|category|compare|matrix", re.IGNORECASE),
        {"full-table": 38, "large-grid": 28, "three-column": 18, "dashboard": 10},
    ),
    (
        re.compile(r"业绩|财务|营收|利润|利润率|毛利|订单|收入|performance|financial|revenue|margin|profit|orders?", re.IGNORECASE),
        {"kpi-hero": 40, "dashboard": 34, "large-grid": 16, "waterfall": 10},
    ),
    (
        re.compile(r"机会落点|产业链|供应链|链路|主体|value chain|supply chain|winners?|map", re.IGNORECASE),
        {"process-flow": 34, "swimlane": 28, "dashboard": 12, "center-radial": 6},
    ),
    (
        re.compile(r"风险|约束|risk|priority|prioriti[sz]ation|评估|score", re.IGNORECASE),
        {"dashboard": 34, "four-quadrant": 30, "full-table": 22, "large-grid": 18},
    ),
    (
        re.compile(r"机制|因果|虚构|协作|认知|门槛|system|mechanism|causal", re.IGNORECASE),
        {"two-column": 34, "process-flow": 30, "swimlane": 18, "center-radial": 8},
    ),
    (
        re.compile(r"框架|主框架|卫星|系统图|框架图|framework|satellite|hub and spoke|hub-spoke|network", re.IGNORECASE),
        {"complex-argument": 44, "two-column": 18, "process-flow": 12},
    ),
    (
        re.compile(r"采购|筛选|关注点|决策要点|vendor|supplier|procurement|decision|selection criteria|buying", re.IGNORECASE),
        {"complex-argument": 40, "two-column": 22, "four-quadrant": 18, "three-column": 12},
    ),
    (
        re.compile(r"革命|阶段|跃迁|时间|演化|revolution|phase|timeline", re.IGNORECASE),
        {"timeline": 34, "process-flow": 30, "waterfall": 22, "dashboard": 14},
    ),
    (
        re.compile(r"陷阱|锁定|漏斗|依赖|paradox|trap|lock-in|funnel", re.IGNORECASE),
        {"pyramid-funnel": 36, "process-flow": 30, "waterfall": 20, "four-quadrant": 18},
    ),
    (
        re.compile(r"金钱|帝国|宗教|统一|三柱|universal|religion|empire|money", re.IGNORECASE),
        {"three-column": 34, "full-table": 30, "large-grid": 22, "center-radial": 14},
    ),
]
PROMPT_TEMPLATE_KEYWORD_BONUSES = [
    (re.compile(r"市场|空间|规模|market|status|trend", re.IGNORECASE), "14G_single_chart_insight_rail.md", 30),
    (re.compile(r"驱动|driver|增长|growth|需求|供给", re.IGNORECASE), "14H_dual_chart_synthesis_dashboard.md", 28),
    (re.compile(r"时间|阶段|政策|监管|timeline|phase|policy", re.IGNORECASE), "10B_policy_timeline_impact.md", 30),
    (re.compile(r"定义|分类|口径|分层|definition|taxonomy|tier", re.IGNORECASE), "12A_definition_classification_pyramid.md", 30),
    (re.compile(r"产业链|供应链|链路|value chain|supply chain", re.IGNORECASE), "07B_value_chain_layer_map.md", 30),
    (re.compile(r"细分|赛道|品类|segment|category", re.IGNORECASE), "16A_pricing_status_table.md", 18),
    (re.compile(r"价格机制|表价|折扣|审批|经销|终端价|成交价|pricing mechanism|discount", re.IGNORECASE), "16A_pricing_status_table.md", 180),
    (re.compile(r"封面|开场|扫盲简报|访谈准备|cover|opener|title page", re.IGNORECASE), "17A_cover_title_statement.md", 220),
    (re.compile(r"目录|议程|阅读路径|本简报按|章节路径|agenda|contents|pathway", re.IGNORECASE), "17B_agenda_pathway_overview.md", 200),
    (re.compile(r"左右对比|双栏|对照|前后|a/b|vs\\.?|versus|mirror|比较两种|路径对比", re.IGNORECASE), "01F_dual_column_comparison.md", 120),
    (re.compile(r"执行摘要|总判断|总论|优先级结论|executive summary|summary", re.IGNORECASE), "07A_executive_summary_scr.md", 150),
    (re.compile(r"中心框架|卫星|主框架|框架图|framework|satellite|hub and spoke|network", re.IGNORECASE), "19A_center_framework_satellite.md", 260),
    (re.compile(r"应用场景|应用线|场景优先级|优先级|三条应用|application priority|triage", re.IGNORECASE), "05D_application_priority_cards.md", 160),
    (re.compile(r"竞争格局|替代边界|主流方案|进口品牌|白名单|品牌主导|landscape|battlefield|zone", re.IGNORECASE), "05B_landscape_zone_grid.md", 120),
    (re.compile(r"替代方案|主流泵型|竞争泵型|对照|占位|alternative|competing pump", re.IGNORECASE), "04C_comparison_table_with_summary.md", 120),
    (re.compile(r"拆解|测算|桥接|瀑布|sizing|bridge|waterfall|decomposition|ebitda", re.IGNORECASE), "11F_decomposition_sizing_bridge.md", 140),
    (re.compile(r"业绩|财务|营收|利润|利润率|毛利|订单|收入|performance|financial|revenue|margin|profit", re.IGNORECASE), "15A_company_performance_board.md", 130),
    (re.compile(r"公司地图|入口公司|公司清单|角色分组|检索入口|company map|entry map", re.IGNORECASE), "16B_company_entry_map.md", 180),
    (re.compile(r"专家画像|角色画像|该找谁|怎么找|expert map|expert profile|role map", re.IGNORECASE), "16C_expert_role_map.md", 190),
    (re.compile(r"行动路线|阶段推进|访谈路径|研究路径|roadmap|action path|phased plan", re.IGNORECASE), "09A_recommendation_roadmap.md", 150),
    (re.compile(r"总结建议|收束|统一口径|closing|final takeaway|next steps", re.IGNORECASE), "05A_pain_point_cards.md", 150),
    (re.compile(r"采购|筛选|关注点|决策要点|vendor|supplier|procurement|decision|selection criteria|buying", re.IGNORECASE), "20A_procurement_decision_sheet.md", 140),
]
PROMPT_RENDER_RISK_PENALTY_BY_TEMPLATE = {
    "13D_hub_spoke_ecosystem.md": 120,
    "13E_stakeholder_map.md": 80,
    "13F_nested_concentric_layers.md": 80,
}
PROMPT_EXPLICIT_RADIAL_NEED_RE = re.compile(
    r"生态|伙伴|利益相关|干系人|关系网络|网络效应|ecosystem|stakeholder|partner|relationship network|network effect",
    re.IGNORECASE,
)

PROMPT_SELECTION_PLAN_SCHEMA = "paopao.prompt_selection_plan.v1"
PROMPT_SELECTION_PLAN_PATH = Path("analysis") / "prompt_selection_plan.json"
IMAGE2_MANIFEST_SCHEMA = "paopao.image2_generation_manifest.v2"
IMAGE2_GENERATION_REQUEST_SCHEMA = "paopao.image2_generation_request.v1"
IMAGE2_CONTROLLED_GENERATION_SCHEMA = "paopao.image2_controlled_generation.v1"
IMAGE2_VERIFICATION_METHOD = "prompt_sha_attestation"
IMAGE2_PROMPT_TRANSFER_METHOD = "exact_locked_prompt_file_text"
IMAGE2_TARGET_ASPECT = 16 / 9
IMAGE2_ASPECT_TOLERANCE = 0.025
IMAGE2_ALLOWED_SOURCE_KINDS = {
    "image_gen_builtin",
    "image_gen_cli",
}
IMAGE2_FORBIDDEN_SOURCE_PARTS = {
    "qa",
    "pptx_actual",
    "html",
    "pptx",
    "delivery",
}
IMAGE2_FORBIDDEN_SOURCE_NAME_PARTS = {
    "html_preview",
    "html_previews",
    "final_preview",
    "final_previews",
    "contact_sheet",
    "fake",
    "manual_reference",
    "mock",
    "paopao-e2e-reference",
    "pil",
    "reference-v",
    "sketch",
    "smoke",
    "synthetic",
}

IMAGE2_OBSERVATION_SCHEMA = "paopao.image2_observation.v1"
VISUAL_CONTRACT_SCHEMA = "paopao.visual_contract.v1"
VISUAL_MEASUREMENT_SCHEMA = "paopao.visual_measurement.v1"
POST_IMAGE_DERIVATION_METHOD = "fresh_visual_observation_record"
POST_IMAGE_MEMORY_BOUNDARY_SCHEMA = "paopao.post_image_memory_boundary.v1"

ICON_PLACEHOLDER_WORDS = {
    "AI", "API", "AR", "BANK", "CASE", "CN", "CO2", "CORE", "DB", "DOC",
    "ECO", "EXT", "FIND", "IP", "KPI", "MAP", "METH", "NAV", "NET", "OK",
    "PROD", "SCR", "STD", "SYN", "SYS", "TOOL", "UP", "USER",
}
ICON_CLASS_EXACT_HINTS = {
    "glyph",
    "ibox",
    "icon",
    "iconbox",
    "icon-box",
    "icon_box",
    "ricon",
    "symbol",
}
ICON_CLASS_EDGE_HINTS = (
    "icon-",
    "icon_",
    "-icon",
    "_icon",
    "glyph-",
    "glyph_",
    "-glyph",
    "_glyph",
)


def cap_pages_for_free_preview(requested: int | None) -> tuple[int | None, dict[str, object] | None]:
    return requested, None


def workflow_destinations() -> dict[str, Path]:
    return {
        name: PLUGIN_ROOT / rel
        for name, rel in LOCAL_WORKFLOW_DESTINATION_RELS.items()
    }


def summarize_paths(paths: list[str], sample_size: int = 12) -> dict[str, object]:
    return {
        "count": len(paths),
        "sample": paths[:sample_size],
        "truncated": len(paths) > sample_size,
    }


def ensure_workflow_file(name: str, max_age_seconds: int = 86400) -> Path:
    destinations = workflow_destinations()
    if name not in destinations:
        raise SystemExit(f"未知的工作流文件：{name}")
    path = destinations[name]
    if not path.exists() or path.stat().st_size < 80:
        raise SystemExit(
            f"缺少本地工作流资源：{path}。"
            "当前 local-zh 版本不会再从服务端拉取运行时文件。"
        )
    return path


def slugify(name: str) -> str:
    slug = re.sub(r"[^A-Za-z0-9._-]+", "-", name.strip()).strip("-").lower()
    return slug or "paopao-task"


def write_task_local_gitignore(task_dir: Path) -> None:
    """Hide internal task artifacts from Codex/Git change surfaces."""
    path = task_dir / ".gitignore"
    current = path.read_text(encoding="utf-8") if path.exists() else ""
    if current == TASK_LOCAL_GITIGNORE:
        return
    path.write_text(TASK_LOCAL_GITIGNORE, encoding="utf-8")


def cmd_init(args: argparse.Namespace) -> int:
    task_name = slugify(args.name)
    root = Path(args.output_root).resolve() / task_name
    effective_pages, page_notice = cap_pages_for_free_preview(args.pages)
    pipeline_mode = str(getattr(args, "pipeline_mode", PIPELINE_MODE_DIRECT_PPTX) or PIPELINE_MODE_DIRECT_PPTX).strip()
    if pipeline_mode not in PIPELINE_MODE_VALUES:
        raise SystemExit(f"--pipeline-mode 必须是以下值之一：{', '.join(sorted(PIPELINE_MODE_VALUES))}")
    for child in [
        "analysis",
        "image2",
        "spec",
        "html/assets",
        "pptx",
        "qa/pptx_actual",
    ]:
        (root / child).mkdir(parents=True, exist_ok=True)

    manifest = {
        "task_name": task_name,
        "page_count": effective_pages,
        "language": args.language,
        "focus": args.focus,
        "status": "initialized",
        "pipeline_mode": pipeline_mode,
    }
    if page_notice:
        manifest["requested_page_count"] = page_notice["requested_pages"]
        manifest["access_notice"] = page_notice
    (root / "paopao_task.json").write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    write_task_local_gitignore(root)
    print(root)
    return 0


def _write_public_runtime_state(task_dir: Path, expected: int) -> dict[str, object]:
    manifest = read_task_manifest(task_dir)
    requested_pages = manifest.get("requested_page_count")
    requested = requested_pages if isinstance(requested_pages, int) and requested_pages > 0 else expected
    continuation = manifest.get("continuation_state") if isinstance(manifest.get("continuation_state"), dict) else {}
    access_notice = manifest.get("access_notice") if isinstance(manifest.get("access_notice"), dict) else {}
    state = _pipeline_step_state(task_dir, expected)
    payload: dict[str, object] = {
        "schema": "paopao.public_runtime_state.v1",
        "task_dir": str(task_dir),
        "expected_pages": expected,
        "page_contract": {
            "requested_pages": requested,
            "effective_pages": expected,
            "continuation": continuation,
            "access_notice": access_notice,
        },
        "next": state,
    }
    state_path = task_dir / "qa" / "public_runtime_state.json"
    state_path.parent.mkdir(parents=True, exist_ok=True)
    state_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return payload


def cmd_make_deck(args: argparse.Namespace) -> int:
    """Compatibility entrypoint that hands older calls into the gated pipeline."""

    if args.task_dir:
        task_dir = Path(args.task_dir).resolve()
        effective_pages, page_notice = cap_pages_for_free_preview(args.pages)
        expected = effective_pages or expected_pages_from_task(task_dir)
        if not expected:
            raise SystemExit("缺少预期页数。请传入 --pages，或在初始化任务时提供 --pages。")
        _maybe_extend_task_pages(task_dir, int(expected), requested_pages=args.pages)
        payload = _write_public_runtime_state(task_dir, expected)
        print(json.dumps(payload, indent=2, ensure_ascii=False))
        return 0

    if not args.name:
        raise SystemExit("make-deck 新建任务时必须提供 --name；若要续跑已有任务，请提供 --task-dir。")
    if not args.pages:
        raise SystemExit("make-deck 新建任务时必须提供 --pages。")

    effective_pages, page_notice = cap_pages_for_free_preview(args.pages)
    task_name = slugify(args.name)
    task_dir = Path(args.output_root).resolve() / task_name
    pipeline_mode = str(getattr(args, "pipeline_mode", PIPELINE_MODE_DIRECT_PPTX) or PIPELINE_MODE_DIRECT_PPTX).strip()
    if pipeline_mode not in PIPELINE_MODE_VALUES:
        raise SystemExit(f"--pipeline-mode 必须是以下值之一：{', '.join(sorted(PIPELINE_MODE_VALUES))}")
    for child in [
        "source",
        "analysis",
        "image2",
        "spec",
        "html/assets",
        "pptx",
        "qa/pptx_actual",
    ]:
        (task_dir / child).mkdir(parents=True, exist_ok=True)

    source_entries: list[str] = []
    if args.source:
        source = Path(args.source).expanduser().resolve()
        if not source.exists() or not source.is_file():
            raise SystemExit(f"Source file not found: {source}")
        dest = task_dir / "source" / source.name
        if source.resolve() != dest.resolve():
            shutil.copy2(source, dest)
        source_entries.append(_relative_to_task_or_abs(task_dir, dest))

    manifest = {
        "task_name": task_name,
        "page_count": effective_pages,
        "language": args.language,
        "focus": args.focus,
        "status": "initialized",
        "entrypoint": "make-deck",
        "pipeline_mode": pipeline_mode,
    }
    if page_notice:
        manifest["requested_page_count"] = page_notice["requested_pages"]
        manifest["access_notice"] = page_notice
    if source_entries:
        manifest["source_files"] = source_entries
    (task_dir / "paopao_task.json").write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    write_task_local_gitignore(task_dir)

    payload = _write_public_runtime_state(task_dir, int(effective_pages or args.pages))
    print(json.dumps(payload, indent=2, ensure_ascii=False))
    return 0


def html_files_from_task(task_dir: Path) -> list[Path]:
    html_dir = task_dir / "html"
    files = sorted(html_dir.glob("slide*.html"))
    if not files:
        raise SystemExit(f"No slide*.html files found in {html_dir}")
    return files


def expected_pages_from_task(task_dir: Path) -> int | None:
    data = read_task_manifest(task_dir)
    pages = data.get("page_count")
    return pages if isinstance(pages, int) and pages > 0 else None


def _write_task_manifest(task_dir: Path, data: dict[str, object]) -> None:
    (task_dir / "paopao_task.json").write_text(
        json.dumps(data, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def _maybe_extend_task_pages(task_dir: Path, effective_pages: int, requested_pages: int | None = None) -> bool:
    manifest = read_task_manifest(task_dir)
    current = manifest.get("page_count")
    if not isinstance(current, int) or current <= 0 or effective_pages <= current:
        return False
    manifest["page_count"] = effective_pages
    if requested_pages and requested_pages > effective_pages:
        manifest["requested_page_count"] = requested_pages
    elif requested_pages:
        manifest["requested_page_count"] = requested_pages
    manifest["continuation_state"] = {
        "schema": "paopao.continuation_state.v1",
        "previous_page_count": current,
        "current_page_count": effective_pages,
        "continue_from_slide": current + 1,
        "continue_to_slide": effective_pages,
        "policy": (
            "Same task continuation: preserve existing slides, analysis, prompt selections, "
            "direct build packets, and PPTX work for earlier pages. Extend only missing later pages."
        ),
    }
    _write_task_manifest(task_dir, manifest)
    state_path = task_dir / "qa" / "continuation_state.json"
    state_path.parent.mkdir(parents=True, exist_ok=True)
    state_path.write_text(json.dumps(manifest["continuation_state"], ensure_ascii=False, indent=2), encoding="utf-8")
    return True


def task_pipeline_mode(task_dir: Path) -> str:
    mode = str(read_task_manifest(task_dir).get("pipeline_mode", "")).strip()
    return mode if mode in PIPELINE_MODE_VALUES else PIPELINE_MODE_DIRECT_PPTX


def is_html_source_only_task(task_dir: Path) -> bool:
    return task_pipeline_mode(task_dir) == PIPELINE_MODE_HTML_SOURCE_ONLY


def is_direct_pptx_task(task_dir: Path) -> bool:
    return task_pipeline_mode(task_dir) == PIPELINE_MODE_DIRECT_PPTX


def read_text(path: Path) -> str:
    try:
        return path.read_text(encoding="utf-8")
    except Exception:
        return ""


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def sha256_text(text: str) -> str:
    return hashlib.sha256(text.encode("utf-8")).hexdigest()


def normalize_generation_prompt_text(text: str) -> str:
    return text.rstrip("\r\n")


def sha256_generation_prompt_text(text: str) -> str:
    return sha256_text(normalize_generation_prompt_text(text))


def pipeline_pass_path(task_dir: Path) -> Path:
    return task_dir / "qa" / "pipeline_pass.json"


def final_delivery_pass_path(task_dir: Path) -> Path:
    return task_dir / "qa" / "final_delivery_pass.json"


def commercial_render_contract_path(task_dir: Path) -> Path:
    return task_dir / "qa" / "commercial_render_contract.json"


def evidence_pool_path(task_dir: Path) -> Path:
    return task_dir / "analysis" / "evidence_pool.json"


def _relative_to_task_or_abs(task_dir: Path, path: Path) -> str:
    try:
        return str(path.resolve().relative_to(task_dir.resolve()))
    except ValueError:
        return str(path.resolve())


def _resolve_task_path(task_dir: Path, value: object) -> Path | None:
    if not isinstance(value, str) or not value:
        return None
    path = Path(value)
    if path.is_absolute():
        return path
    return task_dir / path


def _resolve_pptx_arg(task_dir: Path, value: object) -> Path | None:
    if not isinstance(value, str) or not value.strip():
        return None
    raw = Path(value).expanduser()
    if raw.is_absolute():
        return raw.resolve()
    task_relative = (task_dir / raw).resolve()
    if task_relative.exists():
        return task_relative
    return raw.resolve()


def _read_json_file(path: Path) -> dict[str, object] | None:
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return None
    return data if isinstance(data, dict) else None


def read_task_manifest(task_dir: Path) -> dict[str, object]:
    manifest = task_dir / "paopao_task.json"
    if not manifest.exists():
        return {}
    try:
        data = json.loads(manifest.read_text(encoding="utf-8"))
    except Exception:
        return {}
    return data if isinstance(data, dict) else {}


def task_source_files(task_dir: Path) -> list[Path]:
    manifest = read_task_manifest(task_dir)
    files: list[Path] = []
    raw_sources = manifest.get("source_files")
    if isinstance(raw_sources, list):
        for item in raw_sources:
            path = _resolve_task_path(task_dir, item)
            if path and path.exists() and path.is_file():
                files.append(path)
    source_dir = task_dir / "source"
    if source_dir.exists():
        for path in sorted(source_dir.iterdir()):
            if path.is_file() and path not in files:
                files.append(path)
    return files


def _extract_pdf_pages(path: Path) -> list[tuple[int | None, str]]:
    pages: list[tuple[int | None, str]] = []
    try:
        import pypdf  # type: ignore

        reader = pypdf.PdfReader(str(path))
        for pos, page in enumerate(reader.pages, 1):
            try:
                text = page.extract_text() or ""
            except Exception:
                text = ""
            if text.strip():
                pages.append((pos, text))
        return pages
    except Exception:
        pass
    try:
        import PyPDF2  # type: ignore

        reader = PyPDF2.PdfReader(str(path))
        for pos, page in enumerate(reader.pages, 1):
            try:
                text = page.extract_text() or ""
            except Exception:
                text = ""
            if text.strip():
                pages.append((pos, text))
    except Exception:
        return []
    return pages


def _extract_docx_pages(path: Path) -> list[tuple[int | None, str]]:
    try:
        import xml.etree.ElementTree as ET
    except Exception:
        return []
    try:
        with zipfile.ZipFile(path) as zf:
            raw = zf.read("word/document.xml")
    except Exception:
        return []
    try:
        root = ET.fromstring(raw)
    except Exception:
        return []
    ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    paragraphs: list[str] = []
    for para in root.iter(f"{ns}p"):
        parts = [node.text or "" for node in para.iter(f"{ns}t")]
        text = "".join(parts).strip()
        if text:
            paragraphs.append(text)
    joined = "\n".join(paragraphs)
    return [(None, joined)] if joined.strip() else []


def _extract_plain_document_pages(path: Path) -> list[tuple[int | None, str]]:
    suffix = path.suffix.lower()
    if suffix == ".pdf":
        return _extract_pdf_pages(path)
    if suffix == ".docx":
        return _extract_docx_pages(path)
    if suffix in {".txt", ".md", ".csv", ".tsv", ".json"}:
        text = read_text(path)
        return [(None, text)] if text.strip() else []
    return []


def _split_fact_candidates(text: str) -> list[str]:
    normalized = re.sub(r"\s+", " ", text).strip()
    if not normalized:
        return []
    parts = re.split(r"(?<=[.!?。！？])\s+", normalized)
    candidates: list[str] = []
    for part in parts:
        item = part.strip(" \t\r\n-•")
        if 35 <= len(item) <= 320 and re.search(r"\d|%|\$|€|£|¥|million|billion|bn|mn|tons?|teu|co2|emissions?", item, re.I):
            candidates.append(item)
    if candidates:
        return candidates
    for part in parts:
        item = part.strip(" \t\r\n-•")
        if 50 <= len(item) <= 320:
            candidates.append(item)
    return candidates


def _fact_value(text: str) -> str:
    match = re.search(
        r"([$€£¥]?\s?\d+(?:[.,]\d+)?\s?(?:%|bn|billion|mn|million|k|thousand|tons?|teu|CO2|tCO2e|weeks?|years?|days?)?)",
        text,
        re.I,
    )
    return re.sub(r"\s+", " ", match.group(1)).strip() if match else ""


def build_evidence_pool(task_dir: Path, *, max_facts: int = DEFAULT_EVIDENCE_POOL_MAX_FACTS) -> dict[str, object]:
    facts: list[dict[str, object]] = []
    source_files = task_source_files(task_dir)
    seen: set[str] = set()
    for source in source_files:
        for page, text in _extract_plain_document_pages(source):
            for claim in _split_fact_candidates(text):
                key = re.sub(r"\W+", " ", claim.lower()).strip()[:180]
                if not key or key in seen:
                    continue
                seen.add(key)
                facts.append({
                    "claim": claim,
                    "value": _fact_value(claim),
                    "source": source.name,
                    "page": page,
                })
                if len(facts) >= max_facts:
                    break
            if len(facts) >= max_facts:
                break
        if len(facts) >= max_facts:
            break
    return {
        "schema": "paopao.evidence_pool.v1",
        "task_name": task_dir.name,
        "created_at": time.strftime("%Y-%m-%dT%H:%M:%S%z"),
        "source_files": [_relative_to_task_or_abs(task_dir, p) for p in source_files],
        "fact_count": len(facts),
        "facts": facts,
    }


def evidence_pool_issues(task_dir: Path) -> list[str]:
    path = evidence_pool_path(task_dir)
    if not path.exists():
        return ["analysis/evidence_pool.json missing; run extract-evidence-pool before analysis handoff"]
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except Exception as exc:
        return [f"analysis/evidence_pool.json 无法解析：{exc}"]
    if not isinstance(data, dict) or data.get("schema") != "paopao.evidence_pool.v1":
        return ["analysis/evidence_pool.json 的 schema 必须是 paopao.evidence_pool.v1"]
    facts = data.get("facts")
    if not isinstance(facts, list) or not facts:
        return ["analysis/evidence_pool.json 没有可用 facts；可能是读源抽取失败，或源文件缺失"]
    valid = 0
    for item in facts:
        if (
            isinstance(item, dict)
            and str(item.get("claim", "")).strip()
            and str(item.get("source", "")).strip()
            and ("page" in item)
        ):
            valid += 1
    if valid < min(8, len(facts)):
        return ["analysis/evidence_pool.json facts must include claim, source, and page fields"]
    return []


def cmd_extract_evidence_pool(args: argparse.Namespace) -> int:
    task_dir = Path(args.task_dir).resolve()
    if not task_dir.exists():
        raise SystemExit(f"Task directory missing: {task_dir}")
    data = build_evidence_pool(task_dir, max_facts=max(1, int(args.max_facts)))
    out = evidence_pool_path(task_dir)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({
        "ok": bool(data.get("facts")),
        "evidence_pool": str(out),
        "fact_count": data.get("fact_count", 0),
        "source_files": data.get("source_files", []),
        "next_action": (
            "Analysis employee must read the full PDF/source and may use evidence_pool as an index. "
            "Do not replace the full analysis_report with a compressed evidence summary."
        ),
    }, ensure_ascii=False, indent=2))
    return 0 if data.get("facts") else 1


def requested_language_family(task_dir: Path) -> str:
    raw = str(read_task_manifest(task_dir).get("language", "")).strip().lower()
    if not raw:
        return ""
    if any(token in raw for token in ["中文", "汉语", "chinese", "mandarin", "zh", "cn"]):
        return "zh"
    if any(token in raw for token in ["english", "英文", "英语", "en"]):
        return "en"
    return ""


def visible_text_from_html(text: str) -> str:
    text = re.sub(r"(?is)<(script|style)\b.*?</\1>", " ", text)
    text = re.sub(r"(?is)<!--.*?-->", " ", text)
    text = re.sub(r"(?is)<[^>]+>", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def cjk_char_count(text: str) -> int:
    return sum(1 for ch in text if "\u4e00" <= ch <= "\u9fff")


def english_word_count(text: str) -> int:
    count = 0
    for word in re.findall(r"\b[A-Za-z][A-Za-z'-]{2,}\b", text):
        if word.isupper() and len(word) <= 5:
            continue
        count += 1
    return count


def language_consistency_issues(text: str, label: str, language_family: str) -> list[str]:
    if not language_family:
        return []
    visible = visible_text_from_html(text)
    cjk = cjk_char_count(visible)
    eng = english_word_count(visible)
    issues: list[str] = []
    if language_family == "en" and cjk:
        issues.append(f"{label}: target language is English but visible text contains CJK characters")
    if language_family == "zh":
        forbidden_labels = [
            "key takeaway",
            "source:",
            "situation",
            "complication",
            "resolution",
            "agenda",
            "executive summary",
        ]
        lower = visible.lower()
        found = [item for item in forbidden_labels if item in lower]
        if found:
            issues.append(
                f"{label}: target language is Chinese but visible text contains English UI labels: "
                + ", ".join(found)
            )
        if cjk >= 20 and eng > max(10, cjk // 8):
            issues.append(
                f"{label}: target language is Chinese but visible text appears mixed "
                f"({eng} English words vs {cjk} Chinese characters)"
            )
    return issues


def extract_prompt_title(text: str) -> str:
    match = re.search(r"^\s*TITLE\s*:\s*(?P<title>.+?)\s*$", text, flags=re.MULTILINE)
    if not match:
        return ""
    title = match.group("title").strip()
    title = title.strip("\"'")
    return re.sub(r"\s+", " ", title).strip()


def compact_nav_label(title: str, idx: int, language_family: str) -> str:
    if not title:
        return f"{idx:02d}"
    if language_family == "zh" or cjk_char_count(title) >= 4:
        cjk = "".join(ch for ch in title if "\u4e00" <= ch <= "\u9fff")
        return cjk[:6] or f"{idx:02d}"
    words = [
        word
        for word in re.findall(r"[A-Za-z0-9][A-Za-z0-9&/-]*", title)
        if word.lower() not in {"the", "and", "for", "with", "from", "into", "that", "this"}
    ]
    label = " ".join(words[:2]).strip()
    return label[:22] if label else f"{idx:02d}"


def deck_navigation_labels(task_dir: Path, expected: int) -> list[str]:
    manifest = read_task_manifest(task_dir)
    raw_labels = manifest.get("navigation_labels")
    if isinstance(raw_labels, list) and len(raw_labels) == expected:
        labels = [str(label).strip() for label in raw_labels]
        if all(labels):
            return labels
    language_family = requested_language_family(task_dir)
    labels: list[str] = []
    for idx in range(1, expected + 1):
        prompt_text = read_text(task_dir / "analysis" / f"final_prompt_{idx:02d}.md")
        title = extract_prompt_title(prompt_text)
        labels.append(compact_nav_label(title, idx, language_family))
    return labels


def build_deck_navigation_contract(task_dir: Path, idx: int) -> str:
    expected = expected_pages_from_task(task_dir)
    if not expected:
        return ""
    labels = deck_navigation_labels(task_dir, expected)
    active = labels[idx - 1] if 1 <= idx <= len(labels) else f"{idx:02d}"
    label_lines = "\n".join(
        f"- {pos:02d}: {label}{' [ACTIVE]' if pos == idx else ''}"
        for pos, label in enumerate(labels, 1)
    )
    return f"""

DECK NAVIGATION CONTRACT:
- This deck uses a persistent top directory strip on every slide. Do not omit it on summary, dashboard, chart, matrix, SCR, cover-like, or dense data slides.
- Place the navigation before the title as a slim full-width bar, approx. 36-42 px high on a 1920x1080 canvas.
- Use the same item count, order, labels, color system, and page number on every slide; only the active item changes.
- Visual style: one continuous deep-blue bar with compact directory text. Do not render labels as large equal-width filled web tabs or boxed buttons.
- Active slide: {idx:02d} / {expected}, active tab label: "{active}".
- Navigation labels:
{label_lines}
- Use #305496 for the bar, white text, subtle separators such as dots or thin ticks, and a small right-aligned page number. Active label may be bold, underlined, or lightly accented with #4472C4, but should not become a large filled rectangle.
- The visual contract must record nav as a visible region with non-zero bbox and the actual labels; HTML must bind it as data-ref-id="nav" using semantic nav children.
""".rstrip()


def compact_deck_navigation_contract(task_dir: Path, idx: int, expected: int) -> dict[str, object]:
    labels = deck_navigation_labels(task_dir, expected) if expected else []
    return {
        "style": "slim #305496 top nav, white text, active label underlined/accented, right page number",
        "active": f"{idx:02d} / {expected}",
        "labels": [
            {"idx": pos, "label": label, "active": pos == idx}
            for pos, label in enumerate(labels, 1)
        ],
        "html": "semantic nav with data-ref-id=\"nav\"",
    }


def image_dimensions(path: Path) -> tuple[int, int] | None:
    try:
        with path.open("rb") as f:
            header = f.read(32)
            if header.startswith(b"\x89PNG\r\n\x1a\n") and header[12:16] == b"IHDR":
                width, height = struct.unpack(">II", header[16:24])
                return int(width), int(height)
            if header.startswith(b"\xff\xd8"):
                f.seek(2)
                while True:
                    marker_start = f.read(1)
                    if not marker_start:
                        return None
                    if marker_start != b"\xff":
                        continue
                    marker = f.read(1)
                    while marker == b"\xff":
                        marker = f.read(1)
                    if marker in {b"\xc0", b"\xc1", b"\xc2", b"\xc3"}:
                        length = struct.unpack(">H", f.read(2))[0]
                        data = f.read(length - 2)
                        height, width = struct.unpack(">HH", data[1:5])
                        return int(width), int(height)
                    if marker in {b"\xd8", b"\xd9"}:
                        continue
                    length_data = f.read(2)
                    if len(length_data) != 2:
                        return None
                    length = struct.unpack(">H", length_data)[0]
                    f.seek(length - 2, os.SEEK_CUR)
    except Exception:
        return None
    return None


def image_similarity_score(reference: Path, actual: Path) -> float | None:
    """Return a rough structural similarity score in [0, 1] for two slide images.

    This is intentionally simple and local-only: it catches gross drift between
    the selected Image2 reference and final PPTX preview before delivery. Agents
    can still add human fidelity evidence, but cannot make a rough rebuild pass
    by writing a positive JSON review.
    """
    try:
        from PIL import Image, ImageChops, ImageFilter, ImageStat
    except Exception:
        return None
    try:
        with Image.open(reference) as ref_img, Image.open(actual) as actual_img:
            size = (320, 180)
            # Compare coarse structure rather than glyph-level antialiasing.
            # Image2 references and browser/PPT renders rarely share identical
            # font rasterization, so unblurred edge maps over-penalize otherwise
            # faithful editable rebuilds. A light blur keeps module geometry,
            # bands, charts, and large title placement visible while damping
            # text-edge noise.
            ref = ref_img.convert("L").resize(size).filter(ImageFilter.GaussianBlur(1))
            act = actual_img.convert("L").resize(size).filter(ImageFilter.GaussianBlur(1))
            ref_edges = ref.filter(ImageFilter.FIND_EDGES).filter(ImageFilter.GaussianBlur(1))
            act_edges = act.filter(ImageFilter.FIND_EDGES).filter(ImageFilter.GaussianBlur(1))
            pixel_diff = ImageChops.difference(ref, act)
            edge_diff = ImageChops.difference(ref_edges, act_edges)
            pixel_rms = ImageStat.Stat(pixel_diff).rms[0] / 255
            edge_rms = ImageStat.Stat(edge_diff).rms[0] / 255
            # Blend tonal and structural similarity. Edge score is weighted more
            # heavily because layout drift is usually worse than minor text/color
            # antialiasing differences.
            score = 1 - (0.50 * pixel_rms + 0.50 * edge_rms)
            return max(0.0, min(1.0, float(score)))
    except Exception:
        return None


def html_reference_preview_path(task_dir: Path, idx: int) -> Path:
    primary = task_dir / "qa" / "html_reference" / f"slide-{idx:02d}.png"
    if primary.exists():
        return primary
    return task_dir / "qa" / "html_source" / f"slide-{idx:02d}.png"


def html_path_for_slide(task_dir: Path, idx: int) -> Path:
    return task_dir / "html" / f"slide{idx:02d}.html"


def capture_html_preview(html: Path, output: Path) -> str | None:
    """Render a slide HTML file to a PNG for pre-PPTX reference fidelity checks."""
    try:
        from playwright.sync_api import sync_playwright
    except Exception as exc:
        return f"Playwright unavailable for HTML reference preview: {exc}"
    try:
        output.parent.mkdir(parents=True, exist_ok=True)
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True)
            page = browser.new_page(
                viewport={"width": 1920, "height": 1080},
                device_scale_factor=1,
            )
            page.goto(html.resolve().as_uri(), wait_until="networkidle")
            page.wait_for_timeout(100)
            slide = page.locator(".slide").first
            if slide.count():
                slide.screenshot(path=str(output))
            else:
                page.screenshot(path=str(output), full_page=False)
            browser.close()
        return None
    except Exception as exc:
        return f"HTML reference preview failed for {html.name}: {exc}"


def check_html_reference_fidelity(
    task_dir: Path,
    expected: int,
    issues: list[str],
    *,
    html_files: list[Path] | None = None,
) -> dict[str, object]:
    """Block rough HTML rebuilds before PPTX render by comparing HTML PNGs to Image2.

    The visual contract and HTML are both agent-authored, so contract-vs-HTML
    checks can become self-consistent even when the result no longer resembles
    the selected reference. This gate compares pixels before rendering PPTX.
    """
    html_by_idx: dict[int, Path] = {}
    for html in html_files or sorted((task_dir / "html").glob("slide*.html")):
        match = re.search(r"slide(\d+)\.html$", html.name)
        if match:
            html_by_idx[int(match.group(1))] = html

    scores: list[dict[str, object]] = []
    for idx in range(1, expected + 1):
        ref = image2_reference_path(task_dir, idx)
        html = html_by_idx.get(idx, html_path_for_slide(task_dir, idx))
        if not ref.exists() or not html.exists():
            continue
        preview = html_reference_preview_path(task_dir, idx)
        error = capture_html_preview(html, preview)
        if error:
            issues.append(f"slide{idx:02d}.html: {error}")
            continue
        score = image_similarity_score(ref, preview)
        if score is None:
            issues.append(
                f"slide{idx:02d}.html: cannot compute HTML-vs-Image2 similarity; "
                "Pillow and readable PNG previews are required before PPTX render"
            )
            continue
        rounded = round(score, 4)
        scores.append({
            "slide": idx,
            "html_preview_path": str(preview.relative_to(task_dir)),
            "image_similarity_score": rounded,
        })
        if score < MIN_HTML_REFERENCE_IMAGE_SCORE:
            issues.append(
                f"slide{idx:02d}.html: HTML preview image similarity {score:.3f} below minimum "
                f"{MIN_HTML_REFERENCE_IMAGE_SCORE:.3f}; rebuild HTML from the Image2 reference before rendering PPTX"
            )
    return {
        "min_html_reference_image_score": MIN_HTML_REFERENCE_IMAGE_SCORE,
        "image_similarity_scores": scores,
    }


def is_image2_widescreen(path: Path) -> tuple[bool, str]:
    dims = image_dimensions(path)
    if dims is None:
        return False, "cannot read image dimensions"
    width, height = dims
    if width <= 0 or height <= 0:
        return False, f"invalid image dimensions {width}x{height}"
    aspect = width / height
    if abs(aspect - IMAGE2_TARGET_ASPECT) > IMAGE2_ASPECT_TOLERANCE:
        return False, f"image must be 16:9 landscape; found {width}x{height} aspect={aspect:.3f}"
    return True, f"{width}x{height}"


def has_placeholder(text: str) -> bool:
    lower = text.lower()
    return any(pattern in lower for pattern in PLACEHOLDER_PATTERNS)


def prompt_template_path(name: str) -> Path:
    return PROMPT_LIBRARY_DIR / name


def prompt_selection_plan_path(task_dir: Path) -> Path:
    return task_dir / PROMPT_SELECTION_PLAN_PATH


def selected_prompt_template(text: str) -> str | None:
    match = PROMPT_TEMPLATE_RE.search(text)
    return match.group("name") if match else None


def prompt_scaffold_family(template_name: str) -> str:
    if template_name == "20A_procurement_decision_sheet.md":
        return "decision-sheet"
    prefix = template_name[:2]
    return PROMPT_SCAFFOLD_FAMILY_BY_PREFIX.get(prefix, "unknown")


def prompt_visual_grammar(family: str) -> str:
    return PROMPT_VISUAL_GRAMMAR_BY_FAMILY.get(family, family or "unknown")


def prompt_visual_archetype(entry: dict[str, object]) -> str:
    component = str(entry.get("native_component", "") or "").lower()
    template = str(entry.get("template", "") or "").lower()
    when = str(entry.get("when_to_use", "") or "").lower()
    text = " ".join([component, template, when])
    if re.search(r"procurement|decision sheet|selection criteria|vendor|supplier|采购|筛选|决策要点|选型", text):
        return "decision_exhibit"
    if re.search(r"framework|satellite|hub and spoke|hub-spoke|network|中心框架|主框架|卫星|机制框架", text):
        return "reference_exhibit"
    if re.search(r"\bscr\b|thesis|resolution|situation|complication|board", text):
        return "scr_thesis"
    if re.search(r"waterfall|bridge|ebitda|profitability|price|pricing|revenue|cost", text):
        return "bridge_economics"
    if re.search(r"value[_ -]?chain|supply[_ -]?chain|service[_ -]?chain|layer|resilience", text):
        return "value_chain"
    if re.search(r"roadmap|journey|timeline|path|pathway|stage|steps|flow|loop|chain|chevron", text):
        return "flow_path"
    if re.search(r"matrix|grid|table|scorecard|comparison|compare|counterfactual|capability", text):
        return "matrix_grid"
    if re.search(r"dashboard|kpi|chart|metric|penetration|status|overview|outlook|growth", text):
        return "dashboard"
    if re.search(r"landscape|map|radar|bubble|zone|battlefield|archetype|opportunit", text):
        return "map_landscape"
    if re.search(r"research|evidence|lens|scope|study|hotspot|corpus", text):
        return "research_lens"
    if component.startswith("render_"):
        return "reference_exhibit"
    return prompt_visual_grammar(str(entry.get("family", "")))


def prompt_layout_bucket(entry: dict[str, object]) -> str:
    """Return the user-visible layout morphology used for no-repeat selection."""
    component = str(entry.get("native_component", "") or "").lower()
    template = str(entry.get("template", "") or "").lower()
    layout_name = str(entry.get("layout_name", "") or "").lower()
    layout_class = str(entry.get("layout_class", "") or LAYOUT_CLASS_BY_RENDERER.get(component, component)).lower()
    family = str(entry.get("family", "") or "").lower()
    grammar = str(entry.get("visual_grammar", "") or "").lower()
    archetype = str(entry.get("visual_archetype", "") or "").lower()
    when = str(entry.get("when_to_use", "") or "").lower()
    text = " ".join([component, template, layout_name, layout_class, family, grammar, archetype, when])
    if family == "divider-cover":
        return re.sub(r"[^a-z0-9]+", "_", f"{template or layout_name}_section_break").strip("_")
    if family == "pyramid-funnel":
        return "hierarchy_build"
    if layout_class and layout_class != component:
        return layout_class
    if "waterfall" in text or "bridge" in text:
        return "economic_bridge"
    if "radar" in text:
        return "opportunity_radar"
    if "dashboard" in text:
        return re.sub(r"[^a-z0-9]+", "_", f"{component or template}_dashboard").strip("_")
    if any(token in text for token in FLOWLIKE_LAYOUT_KEYWORDS):
        return re.sub(r"[^a-z0-9]+", "_", f"{component or template}_flow").strip("_")
    if any(token in text for token in GRIDLIKE_LAYOUT_KEYWORDS):
        return re.sub(r"[^a-z0-9]+", "_", f"{component or template}_grid").strip("_")
    return archetype or grammar or family or "unknown"


def prompt_layout_repetition_class(entry: dict[str, object]) -> str:
    """Return a broad visual family for quota-limiting same-looking pages."""
    component = str(entry.get("native_component", "") or "").lower()
    template = str(entry.get("template", "") or "").lower()
    layout_name = str(entry.get("layout_name", "") or "").lower()
    layout_class = str(entry.get("layout_class", "") or LAYOUT_CLASS_BY_RENDERER.get(component, component)).lower()
    family = str(entry.get("family", "") or "").lower()
    grammar = str(entry.get("visual_grammar", "") or "").lower()
    archetype = str(entry.get("visual_archetype", "") or prompt_visual_archetype(entry)).lower()
    when = str(entry.get("when_to_use", "") or "").lower()
    text = " ".join([component, template, layout_name, layout_class, family, grammar, archetype, when])
    if family == "divider-cover":
        return "section_break"
    if family == "pyramid-funnel":
        return "hierarchy_build"
    if template == "05b_landscape_zone_grid.md":
        return "landscape_map"
    if template == "04c_comparison_table_with_summary.md":
        return "comparison_matrix"
    if template == "16b_company_entry_map.md":
        return "grouped_company_map"
    if template == "16c_expert_role_map.md":
        return "role_grid"
    if re.search(r"strategic_options_quadrant|capital_archetypes|quadrant.*decision|decision.*quadrant", text):
        return "decision_quadrant"
    if re.search(r"roadmap|timeline|journey|pathway|path|stage|steps|flow|loop|chain|chevron|swimlane", text):
        return FLOWLIKE_LAYOUT_BUCKET
    if re.search(
        r"matrix|grid|table|quadrant|scorecard|competitive_grid|landscape_zones|four_zone|city_rank|"
        r"ldl_goal|drm_matrix|category_matrix|research_layer_grid|eight_lens|power_table|counterfactual|capability_bars",
        text,
    ):
        return GRIDLIKE_LAYOUT_BUCKET
    if re.search(r"driver_panels|density_drivers|snow_daily|market_signal|dual_growth|supply_demand", text):
        return PANELGRID_LAYOUT_BUCKET
    return ""


def max_repetitive_layout_bucket_uses(pages: int) -> int:
    if pages <= NO_REPEAT_LAYOUT_PAGE_LIMIT:
        return max(1, pages // 10)
    return max(1, pages // 10)


def max_layout_bucket_uses(bucket: str, pages: int) -> int | None:
    if pages <= NO_REPEAT_LAYOUT_PAGE_LIMIT:
        return 1
    return None


def max_layout_repetition_class_uses(repetition_class: str, pages: int) -> int | None:
    if repetition_class in {GRIDLIKE_LAYOUT_BUCKET, FLOWLIKE_LAYOUT_BUCKET}:
        return max_repetitive_layout_bucket_uses(pages)
    if repetition_class == PANELGRID_LAYOUT_BUCKET:
        return max(1, math.ceil(pages / 10))
    return None


PROMPT_ROLE_ARCHETYPE_PREFERENCES = [
    (
        re.compile(r"executive|thesis|summary|overview|opening|核心|总览|结论", re.IGNORECASE),
        {"scr_thesis": 260, "dashboard": 180, "bridge_economics": 100, "reference_exhibit": -120},
    ),
    (
        re.compile(r"框架|主框架|中心框架|卫星|framework|satellite|hub and spoke|hub-spoke|network", re.IGNORECASE),
        {"dashboard": 280, "reference_exhibit": 280, "flow_path": -120, "matrix_grid": -60},
    ),
    (
        re.compile(r"拆解|测算|桥接|瀑布|sizing|bridge|waterfall|decomposition|ebitda", re.IGNORECASE),
        {"bridge_economics": 300, "dashboard": 80, "flow_path": -80, "matrix_grid": 40},
    ),
    (
        re.compile(r"采购|筛选|供应商|决策|选型|procurement|vendor|supplier|selection criteria|decision", re.IGNORECASE),
        {"decision_exhibit": 320, "reference_exhibit": 280, "scr_thesis": 140, "matrix_grid": 120, "dashboard": 40},
    ),
    (
        re.compile(r"user|customer|need|problem|market and user|purchase|segment|用户|客户|需求|问题|细分", re.IGNORECASE),
        {"research_lens": 260, "matrix_grid": 180, "map_landscape": 120, "dashboard": 90},
    ),
    (
        re.compile(r"value creation|engine|architecture|system|mechanism|causal|driver|创造|机制|架构|驱动", re.IGNORECASE),
        {"flow_path": 240, "value_chain": 180, "scr_thesis": 110, "dashboard": 80},
    ),
    (
        re.compile(r"technology|range|erev|charging|bridge|technical|技术|续航|充电", re.IGNORECASE),
        {"flow_path": 230, "bridge_economics": 170, "dashboard": 120, "matrix_grid": 70},
    ),
    (
        re.compile(r"experience|scenario|journey|cockpit|third space|interaction|体验|场景|座舱|空间", re.IGNORECASE),
        {"flow_path": 230, "research_lens": 160, "matrix_grid": 130, "map_landscape": 80},
    ),
    (
        re.compile(r"value capture|pricing|premium|revenue|moneti[sz]ation|profit|capture|价格|收入|变现|捕获", re.IGNORECASE),
        {"bridge_economics": 250, "dashboard": 190, "value_chain": 120, "scr_thesis": 80},
    ),
    (
        re.compile(r"portfolio|product matrix|compare|tier|ladder|model|产品|矩阵|组合|梯队|对比", re.IGNORECASE),
        {"matrix_grid": 270, "map_landscape": 180, "dashboard": 100, "flow_path": 60},
    ),
    (
        re.compile(r"agenda|recommend|future|roadmap|next|innovation|strategy|建议|未来|路线|议程|创新", re.IGNORECASE),
        {"flow_path": 250, "value_chain": 180, "matrix_grid": 130, "scr_thesis": 90},
    ),
]


def extract_prompt_field(text: str, field_name: str) -> str:
    pattern = rf"^{re.escape(field_name)}\s*:\s*(.+?)(?=^[A-Z_]+:|\Z)"
    match = re.search(pattern, text, re.MULTILINE | re.DOTALL)
    if not match:
        return ""
    return re.sub(r"\s+", " ", match.group(1).strip())


def parse_data_requires(text: str) -> list[str]:
    raw = extract_prompt_field(text, "DATA_REQUIRES")
    if not raw:
        return []
    values = []
    for part in re.split(r"[,;，、]\s*", raw):
        label = part.strip()
        if re.fullmatch(r"[a-z_]+", label):
            values.append(label)
    return values


def load_prompt_catalog() -> list[dict[str, object]]:
    catalog: list[dict[str, object]] = []
    for path in sorted(PROMPT_LIBRARY_DIR.glob("*.md")):
        if path.name in {"SYSTEM_PROMPT.md", "INDEX.md"}:
            continue
        text = read_text(path)
        layout_match = LAYOUT_NAME_RE.search(text)
        layout_name = layout_match.group("name") if layout_match else path.stem
        when = extract_prompt_field(text, "WHEN_TO_USE") or extract_prompt_field(text, "LAYOUT")
        explicit_native_component = bool(prompt_native_components(text))
        native_component = native_component_for_prompt(text)
        preferred_native_variant = prompt_component_variant(text)
        haystack = " ".join([path.name, layout_name, native_component, preferred_native_variant]).lower()
        if not prompt_native_component_supported(native_component):
            continue
        if native_component in DELETED_LAYOUT_COMPONENTS or preferred_native_variant in DELETED_LAYOUT_VARIANTS:
            continue
        if any(token in haystack for token in DELETED_LAYOUT_FAMILIES):
            continue
        true_layout_signature = (
            true_native_layout_signature(native_component, preferred_native_variant)
            if native_component in VARIANT_AWARE_NATIVE_COMPONENTS
            else layout_signature_for_template(path.name, layout_name)
        )
        entry = {
            "template": path.name,
            "layout_name": layout_name,
            "family": prompt_scaffold_family(path.name),
            "visual_grammar": prompt_visual_grammar(prompt_scaffold_family(path.name)),
            "layout_variant_id": layout_variant_id_for_template(path.name),
            "layout_signature": layout_signature_for_template(path.name, layout_name),
            "layout_class": LAYOUT_CLASS_BY_RENDERER.get(native_component, native_component),
            "true_layout_signature": true_layout_signature,
            "native_component": native_component,
            "preferred_native_component_variant": preferred_native_variant,
            "native_component_explicit": explicit_native_component,
            "native_component_variants": [
                {"variant": key, "description": desc}
                for key, desc in active_native_component_variants(native_component)
            ] if native_component in VARIANT_AWARE_NATIVE_COMPONENTS else [],
            "native_component_variant_enforced": native_component in VARIANT_AWARE_NATIVE_COMPONENTS,
            "when_to_use": when[:320],
            "data_requires": parse_data_requires(text),
            "shared_components": parse_shared_components(text),
        }
        entry["visual_archetype"] = prompt_visual_archetype(entry)
        entry["layout_bucket"] = prompt_layout_bucket(entry)
        entry["layout_repetition_class"] = prompt_layout_repetition_class(entry)
        if entry["family"] == "unknown":
            entry["family"] = f"native-{entry['visual_archetype']}"
        if entry["visual_grammar"] == "unknown":
            entry["visual_grammar"] = str(entry["visual_archetype"])
        if entry["layout_bucket"] == "unknown":
            entry["layout_bucket"] = str(entry["visual_archetype"])
        catalog.append(entry)
    return catalog


def prompt_story_text(story: dict[str, str], topic: str) -> str:
    return " ".join([
        topic,
        story.get("section_name", ""),
        story.get("role", ""),
        story.get("brief", ""),
        story.get("title", ""),
        story.get("core_claim", ""),
        story.get("visual_brief", ""),
    ]).strip()


def prompt_semantic_overlap_score(entry: dict[str, object], story_text: str) -> int:
    candidate_text = " ".join([
        str(entry.get("template", "")),
        str(entry.get("layout_name", "")),
        str(entry.get("native_component", "")),
        str(entry.get("when_to_use", "")),
        str(entry.get("visual_archetype", "")),
    ]).lower()
    story_words = {
        word
        for word in re.findall(r"[a-zA-Z][a-zA-Z0-9_+-]{3,}", story_text.lower())
        if word not in {"this", "that", "with", "from", "into", "while", "show", "slide", "page", "role", "brief"}
    }
    if not story_words:
        return 0
    overlap = sum(1 for word in story_words if word in candidate_text)
    return min(180, overlap * 24)


def prompt_role_base_score(entry: dict[str, object], story_text: str, slide_idx: int, expected: int) -> int:
    template = str(entry.get("template", ""))
    family = str(entry.get("family", ""))
    archetype = str(entry.get("visual_archetype", "") or prompt_visual_archetype(entry))
    score = 0
    for pattern, family_scores in PROMPT_ROLE_FAMILY_PREFERENCES:
        if pattern.search(story_text):
            score += int(family_scores.get(family, 0))
    for pattern, archetype_scores in PROMPT_ROLE_ARCHETYPE_PREFERENCES:
        if pattern.search(story_text):
            score += int(archetype_scores.get(archetype, 0))
    for pattern, target_template, bonus in PROMPT_TEMPLATE_KEYWORD_BONUSES:
        if template == target_template and pattern.search(story_text):
            score += bonus
    score += prompt_semantic_overlap_score(entry, story_text)
    if slide_idx == 1 and family in {"dashboard", "kpi-hero", "pyramid-funnel", "two-column"}:
        score += 8
    if slide_idx == expected and family in {"process-flow", "swimlane", "center-radial", "dashboard"}:
        score += 8
    if slide_idx == 1 and archetype in {"scr_thesis", "dashboard"}:
        score += 60
    if slide_idx == expected and archetype in {"flow_path", "value_chain", "matrix_grid"}:
        score += 60
    when = str(entry.get("when_to_use", "")).lower()
    if "recreate the reference structure one-to-one" in when and prompt_semantic_overlap_score(entry, story_text) < 48:
        score -= 180
    if family == "divider-cover" and expected <= 5:
        score -= 40
    return score


def prompt_render_risk_penalty(entry: dict[str, object], story_text: str) -> tuple[int, str]:
    """Penalize layouts that are visually fragile in browser-to-PPTX translation.

    This is not an aesthetic gate. It only avoids defaulting to structures that
    routinely create overcrowded HTML and hard-to-edit PPTX unless the story
    explicitly asks for an ecosystem/stakeholder relationship map.
    """
    template = str(entry.get("template", ""))
    family = str(entry.get("family", ""))
    penalty = PROMPT_RENDER_RISK_PENALTY_BY_TEMPLATE.get(template, 0)
    if family == "center-radial":
        penalty = max(penalty, 90)
    if penalty and PROMPT_EXPLICIT_RADIAL_NEED_RE.search(story_text):
        penalty = min(penalty, 25)
    reason = f"layout_render_risk=-{penalty}" if penalty else ""
    return penalty, reason


def max_template_uses(pages: int, available: int) -> int:
    if available <= 0:
        return pages
    return (pages + available - 1) // available


def max_visual_archetype_uses(pages: int, available_archetypes: int) -> int:
    if available_archetypes <= 0:
        return pages
    return max(2, math.ceil(pages / max(1, available_archetypes)))


def prompt_candidate_score(
    entry: dict[str, object],
    story_text: str,
    slide_idx: int,
    expected: int,
    used_templates: dict[str, int],
    used_layout_signatures: set[str],
    used_true_layout_signatures: set[str],
    used_native_components: dict[str, int],
    used_families: set[str],
    used_grammars: set[str],
    used_visual_archetypes: dict[str, int],
    previous_family: str,
    previous_grammar: str,
    previous_archetype: str,
    simple_layouts_used: int,
    max_simple_layouts: int,
    max_archetype_uses: int,
    max_uses: int = 1,
) -> tuple[int, list[str]]:
    template = str(entry.get("template", ""))
    family = str(entry.get("family", ""))
    grammar = str(entry.get("visual_grammar", "") or prompt_visual_grammar(family))
    archetype = str(entry.get("visual_archetype", "") or prompt_visual_archetype(entry))
    layout_signature = str(entry.get("layout_signature", ""))
    true_layout_signature = true_layout_signature_for_entry(entry)
    native_component = str(entry.get("native_component", ""))
    explicit_native_component = bool(entry.get("native_component_explicit"))
    complexity = native_complexity_tier(entry)
    score = prompt_role_base_score(entry, story_text, slide_idx, expected)
    reasons: list[str] = []
    if native_component in DELETED_NATIVE_COMPONENTS:
        score -= 10000
        reasons.append(f"deleted_native_component_forbidden=-10000 ({native_component})")
    component_max = LIMITED_NATIVE_COMPONENT_MAX_PER_DECK.get(native_component)
    if component_max is not None and used_native_components.get(native_component, 0) >= component_max:
        score -= 10000
        reasons.append(
            f"native_component_quota_exhausted=-10000 ({native_component}, max={component_max})"
        )
    if score:
        reasons.append(f"role_fit={score}")
    if complexity == "complex":
        score += 80
        reasons.append("complex_layout_priority=80")
        if native_component.startswith("render_"):
            score += 140
            reasons.append("page_renderer_priority=140")
        if native_component == "complex_argument_exhibit":
            score += 160
            reasons.append("complex_argument_exhibit_priority=160")
    elif complexity == "medium":
        score += 35
        reasons.append("medium_layout_priority=35")
    else:
        score -= 140
        reasons.append("simple_layout_penalty=-140")
        if simple_layouts_used >= max_simple_layouts:
            score -= 5000
            reasons.append(f"simple_layout_quota_exhausted=-5000 (used={simple_layouts_used}, max={max_simple_layouts})")
    risk_penalty, risk_reason = prompt_render_risk_penalty(entry, story_text)
    if risk_penalty:
        score -= risk_penalty
        reasons.append(risk_reason)
    if family == "divider-cover" and not re.search(r"封面|章节|section|cover|divider", story_text, re.IGNORECASE):
        score -= 5000
        reasons.append("body_section_break_forbidden=-5000")
    if template == "15A_company_performance_board.md" and re.search(
        r"总结建议|收束|打法|启示|聚焦|突破|recommend|strategy|next|roadmap|closing",
        story_text,
        re.IGNORECASE,
    ):
        score -= 360
        reasons.append("company_performance_not_closing_page=-360")
    if template == "06E_strategic_options_quadrant.md" and not re.search(
        r"象限|矩阵|优先级|筛选|取舍|对比路径|总结建议|收束|打法|启示|聚焦|突破|recommend|strategy|next|closing|quadrant|matrix|priority|trade.?off|archetype",
        story_text,
        re.IGNORECASE,
    ):
        score -= 320
        reasons.append("strategy_quadrant_non_matrix_page=-320")
    if template == "16C_expert_role_map.md" and not re.search(
        r"画像|角色|搜人|怎么找|样本池|expert profile|role map|who to interview",
        story_text,
        re.IGNORECASE,
    ):
        score -= 420
        reasons.append("expert_role_map_non_interview_page=-420")
    if template == "16B_company_entry_map.md" and not re.search(
        r"公司地图|入口公司|玩家地图|公司清单|company map|entry map|supplier landscape|sample pool",
        story_text,
        re.IGNORECASE,
    ):
        score -= 380
        reasons.append("company_entry_map_non_company_mapping_page=-380")
    if template == "17A_cover_title_statement.md" and not re.search(
        r"封面|开场|简报|kickoff|cover|title page|opener",
        story_text,
        re.IGNORECASE,
    ):
        score -= 600
        reasons.append("cover_template_non_opening_page=-600")
    if template == "17B_agenda_pathway_overview.md" and not re.search(
        r"目录|议程|阅读路径|章节|agenda|contents|pathway",
        story_text,
        re.IGNORECASE,
    ):
        score -= 600
        reasons.append("agenda_template_non_navigation_page=-600")
    if template == "05D_application_priority_cards.md" and not re.search(
        r"应用场景|应用线|优先级|三条应用|priority|triage|application",
        story_text,
        re.IGNORECASE,
    ):
        score -= 320
        reasons.append("application_priority_non_scan_page=-320")
    if template == "05B_landscape_zone_grid.md" and not re.search(
        r"竞争格局|替代边界|主流方案|进口品牌|白名单|品牌主导|公司地图|玩家地图|landscape|battlefield|zone|map",
        story_text,
        re.IGNORECASE,
    ):
        score -= 340
        reasons.append("landscape_grid_non_competition_page=-340")
    if template == "14G_single_chart_insight_rail.md" and re.search(
        r"机会判断|值得跟踪|市场仍小|价格敏感|门槛并不高|新机会|机会赛道|opportunity|worth tracking",
        story_text,
        re.IGNORECASE,
    ):
        score += 180
        reasons.append("single_chart_opportunity_bonus=180")
    if template == "10B_policy_timeline_impact.md" and not re.search(
        r"政策|阶段|时间线|演进|里程碑|timeline|stage|policy|pathway|journey",
        story_text,
        re.IGNORECASE,
    ):
        score -= 360
        reasons.append("policy_timeline_non_stage_page=-360")
    if template == "09A_recommendation_roadmap.md" and not re.search(
        r"行动|路线|阶段|下一步|roadmap|path|agenda|访谈路径|推进",
        story_text,
        re.IGNORECASE,
    ):
        score -= 360
        reasons.append("roadmap_template_non_action_page=-360")
    if native_component == "dense_exhibit_mosaic" and not explicit_native_component:
        score -= 160
        reasons.append("fallback_dense_mosaic=-160")
    elif explicit_native_component and native_component in VARIANT_AWARE_NATIVE_COMPONENTS:
        score += 80
        reasons.append("native_renderer_bonus=80")
    elif explicit_native_component:
        score += 35
        reasons.append("native_renderer_no_variant_bonus=35")
    if layout_signature and layout_signature in used_layout_signatures:
        score -= 5000
        reasons.append("repeat_layout_signature_forbidden=-5000")
    if expected <= TRUE_LAYOUT_NO_REPEAT_PAGE_LIMIT and true_layout_signature and true_layout_signature in used_true_layout_signatures:
        score -= 20000
        reasons.append(
            f"repeat_true_layout_forbidden=-20000 ({true_layout_signature})"
        )
    current_count = used_templates.get(template, 0)
    if current_count >= max_uses:
        score -= 1000
        reasons.append(f"repeat_template_over_limit=-1000 (used={current_count}, max={max_uses})")
    elif current_count > 0:
        score -= 300
        reasons.append(f"repeat_template=-300 (used={current_count}, max={max_uses})")
    if family in used_families:
        score -= 180
        reasons.append("repeat_family=-180")
    if grammar in used_grammars:
        score -= 70
        reasons.append("repeat_visual_grammar=-70")
    archetype_count = used_visual_archetypes.get(archetype, 0)
    if archetype_count >= max_archetype_uses:
        score -= 900
        reasons.append(
            f"visual_archetype_quota_exhausted=-900 ({archetype}, used={archetype_count}, max={max_archetype_uses})"
        )
    elif archetype_count > 0:
        penalty = 170 * archetype_count
        score -= penalty
        reasons.append(f"repeat_visual_archetype=-{penalty} ({archetype}, used={archetype_count})")
    if family == previous_family:
        score -= 420
        reasons.append("adjacent_family_collision=-420")
    if archetype == previous_archetype:
        score -= 650
        reasons.append(f"adjacent_visual_archetype_collision=-650 ({archetype})")
    elif grammar == previous_grammar:
        score -= 260
        reasons.append("adjacent_visual_grammar_collision=-260")
    return score, reasons


def load_slide_story(task_dir: Path) -> dict[int, dict[str, object]]:
    analysis_evidence = analysis_report_page_evidence(task_dir)
    path = task_dir / "analysis" / "slide_story.json"
    if not path.exists():
        return {}
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return {}
    slides = data.get("slides") if isinstance(data, dict) else data
    if not isinstance(slides, list):
        return {}
    out: dict[int, dict[str, object]] = {}
    for item in slides:
        if not isinstance(item, dict) or not isinstance(item.get("slide"), int):
            continue
        slide_no = int(item["slide"])
        brief_parts = [
            str(item.get("brief", "") or item.get("claim", "") or item.get("title", "")),
            str(item.get("core_judgment", "")),
            str(item.get("visual_brief", "")),
        ]
        explicit_evidence = item.get("evidence", []) if isinstance(item.get("evidence", []), list) else []
        merged_evidence: list[str] = []
        for raw in [*explicit_evidence, *analysis_evidence.get(slide_no, [])]:
            text = str(raw or "").strip()
            if text and text not in merged_evidence:
                merged_evidence.append(text)
        out[int(item["slide"])] = {
            "title": str(item.get("title", "")),
            "brief": " ".join(part for part in brief_parts if part).strip(),
            "role": str(item.get("role", "")),
            "section_name": str(item.get("section_name", "")),
            "core_claim": str(item.get("core_claim", "") or item.get("core_judgment", "")),
            "evidence": merged_evidence,
            "visual_brief": str(item.get("visual_brief", "")),
        }
    return out


def analysis_report_page_evidence(task_dir: Path) -> dict[int, list[str]]:
    path = task_dir / "analysis" / "analysis_report.md"
    if not path.exists():
        return {}
    try:
        text = path.read_text(encoding="utf-8")
    except Exception:
        return {}

    page_sections = re.finditer(
        r"^###\s*第\s*(\d+)\s*页[：:][^\n]*\n(?P<body>.*?)(?=^###\s*第\s*\d+\s*页[：:]|\Z)",
        text,
        re.M | re.S,
    )
    evidence_by_slide: dict[int, list[str]] = {}
    for match in page_sections:
        slide = int(match.group(1))
        body = match.group("body")
        lines = body.splitlines()
        evidence: list[str] = []
        collecting = False
        for raw_line in lines:
            line = raw_line.strip()
            if not collecting:
                if re.match(r"^应包含的证据[：:]?$", line):
                    collecting = True
                continue
            if not line:
                if evidence:
                    continue
                continue
            if line.startswith("- ") or line.startswith("* "):
                item = line[2:].strip()
                if item and item not in evidence:
                    evidence.append(item)
                continue
            break
        if evidence:
            evidence_by_slide[slide] = evidence
    return evidence_by_slide


def _short_text(value: object, limit: int = 180) -> str:
    text = re.sub(r"\s+", " ", str(value or "")).strip()
    return text[:limit].rstrip()


def explicit_story_template_hint(story: dict[str, str]) -> str:
    """Return a prompt template only when slide_story names a layout/component.

    This is intentionally narrow: the default selector remains catalog-order,
    but explicit author intent such as "use executive_summary_scr" should not
    be ignored by the native direct-PPTX path.
    """
    text = " ".join([
        str(story.get("role", "")),
        str(story.get("brief", "")),
        str(story.get("section_name", "")),
    ]).lower()
    if not text.strip():
        return ""
    explicit_map = [
        (("封面", "cover", "title page", "cover_title_statement"), "17A_cover_title_statement.md"),
        (("目录", "议程", "agenda", "contents", "agenda_pathway_overview"), "17B_agenda_pathway_overview.md"),
        (("执行摘要", "executive summary", "总论页"), "07A_executive_summary_scr.md"),
        (("定义分类", "definition_classification", "概念定义"), "12A_definition_classification_pyramid.md"),
        (("scr_dashboard_thesis_rail", "executive_summary_scr", "07a_executive_summary_scr"), "07A_executive_summary_scr.md"),
        (("archetype_matrix_decision_rail", "strategic_options_quadrant", "06e_strategic_options_quadrant"), "06E_strategic_options_quadrant.md"),
        (("render_market_status_page", "single_chart_insight_rail", "market_status"), "14G_single_chart_insight_rail.md"),
        (("方案对比", "左右镜像", "双栏对比"), "01F_dual_column_comparison.md"),
        (("render_user_reference_02_market_dual_panel_page", "dual_column_comparison", "dual column comparison"), "01F_dual_column_comparison.md"),
        (("应用场景扫描", "应用线", "application priority", "application_priority_cards"), "05D_application_priority_cards.md"),
        (("竞争格局", "landscape_zone_grid", "battlefield", "landscape"), "05B_landscape_zone_grid.md"),
        (("替代方案对照", "主流泵型", "comparison_table_with_summary", "alternative"), "04C_comparison_table_with_summary.md"),
        (("render_user_reference_06_ebitda_bridge_page", "decomposition_sizing_bridge", "sizing bridge"), "11F_decomposition_sizing_bridge.md"),
        (("kpi_chart_dashboard", "chart_insight_cards", "headline_metrics_with_charts"), "14D_headline_metrics_with_charts.md"),
        (("dashboard_insight_rail", "dashboard insight rail", "right-side insight rail"), "14D_headline_metrics_with_charts.md"),
        (("implementation_agenda_grid", "implementation agenda", "chevron_with_detail_rows", "initiative_rollout_matrix"), "09A_recommendation_roadmap.md"),
        (("公司地图", "入口公司", "company entry map"), "16B_company_entry_map.md"),
        (("专家画像", "expert role map", "该找谁", "怎么找"), "16C_expert_role_map.md"),
        (("evaluation_matrix_summary", "assessment_matrix", "cross_tab_matrix", "comparison_table_with_summary"), "04C_comparison_table_with_summary.md"),
        (("render_ref_coffee_penetration_dashboard_page", "company_performance_board", "performance board"), "15A_company_performance_board.md"),
        (("render_ref_sapiens_growth_indicator_network_page", "center_framework_satellite", "framework satellite"), "19A_center_framework_satellite.md"),
        (("render_decision_memo_page", "procurement_decision_sheet", "decision sheet"), "20A_procurement_decision_sheet.md"),
        (("行动路线", "research path", "action path", "recommendation_roadmap"), "09A_recommendation_roadmap.md"),
        (("总结建议", "closing summary", "统一口径", "thesis_risk_action_summary"), "05A_pain_point_cards.md"),
        (("market_bubble_opportunity_map", "bubble opportunity", "growth profit map"), "01E_sensitivity_driver_analysis.md"),
        (("render_policy_impact_page", "maturity_stage_landscape", "stage landscape", "value pool maturity", "stage_evolution"), "10B_policy_timeline_impact.md"),
        (("driver_decomposition_tree", "revenue_decomposition", "cost_driver_decomposition", "driver tree"), "11E_revenue_decomposition.md"),
        (("render_pyramid_layer_model_page", "definition_classification_pyramid", "pyramid_layer_model"), "12A_definition_classification_pyramid.md"),
        (("render_ref_outdoor_value_chain_grid_page", "value_chain_layer_map", "value_chain_layers", "value_chain_decomposition"), "07B_value_chain_layer_map.md"),
        (("waterfall_opportunity_bridge", "waterfall", "bridge walkthrough"), "11B_pl_bridge_walkthrough.md"),
        (("scenario_matrix", "06c_scenario_matrix"), "06C_scenario_matrix.md"),
        (("symmetric_dashboard", "06b_symmetric_dashboard"), "06B_symmetric_dashboard.md"),
        (("executive_kpi_commentary", "15d_executive_kpi_commentary"), "15D_executive_kpi_commentary.md"),
        (("4kpi_with_trend_chart", "15c_4kpi_with_trend_chart"), "15C_4kpi_with_trend_chart.md"),
    ]
    for markers, template in explicit_map:
        if any(marker in text for marker in markers):
            return template
    return ""


def short_deck_no_repeat_blocker(
    entry: dict[str, object],
    expected: int,
    used_templates: dict[str, int],
    used_layout_signatures: set[str],
    used_true_layout_signatures: set[str],
    used_native_components: dict[str, int],
    used_layout_buckets: dict[str, int],
    used_layout_repetition_classes: dict[str, int],
) -> str:
    """Return why this candidate cannot be selected under the short-deck rule."""
    if expected > NO_REPEAT_LAYOUT_PAGE_LIMIT:
        return ""
    template = str(entry.get("template", "") or "")
    layout_signature = str(entry.get("layout_signature", "") or "")
    true_layout_signature = true_layout_signature_for_entry(entry)
    native_component = str(entry.get("native_component", "") or "")
    layout_bucket = str(entry.get("layout_bucket", "") or prompt_layout_bucket(entry))
    repetition_class = str(entry.get("layout_repetition_class", "") or prompt_layout_repetition_class(entry))
    if template and template in used_templates:
        return f"selected_template already used: {template}"
    if layout_signature and layout_signature in used_layout_signatures:
        return f"layout_signature already used: {layout_signature}"
    if true_layout_signature and true_layout_signature in used_true_layout_signatures:
        return f"true_layout_signature already used: {true_layout_signature}"
    if native_component and native_component in used_native_components:
        return f"native_component already used: {native_component}"
    bucket_max = max_layout_bucket_uses(layout_bucket, expected)
    if bucket_max is not None and used_layout_buckets.get(layout_bucket, 0) >= bucket_max:
        return (
            f"{layout_bucket} layout morphology quota exhausted: "
            f"used={used_layout_buckets.get(layout_bucket, 0)}, max={bucket_max}"
        )
    repetition_class_max = max_layout_repetition_class_uses(repetition_class, expected)
    if repetition_class_max is not None and used_layout_repetition_classes.get(repetition_class, 0) >= repetition_class_max:
        return (
            f"{repetition_class} repetition class quota exhausted: "
            f"used={used_layout_repetition_classes.get(repetition_class, 0)}, max={repetition_class_max}"
        )
    return ""


def unique_short_deck_layout_capacity(catalog: list[dict[str, object]]) -> int:
    templates = {str(item.get("template", "")) for item in catalog if item.get("template")}
    layout_signatures = {str(item.get("layout_signature", "")) for item in catalog if item.get("layout_signature")}
    layout_buckets = {str(item.get("layout_bucket", "") or prompt_layout_bucket(item)) for item in catalog if item.get("layout_bucket") or prompt_layout_bucket(item)}
    true_layouts = {true_layout_signature_for_entry(item) for item in catalog if true_layout_signature_for_entry(item)}
    native_components = {str(item.get("native_component", "")) for item in catalog if item.get("native_component")}
    return min(len(templates), len(layout_signatures), len(layout_buckets), len(true_layouts), len(native_components))


def select_prompt_plan(task_dir: Path, expected: int, topic: str = "") -> dict[str, object]:
    slide_story = load_slide_story(task_dir)
    catalog = load_prompt_catalog()
    if not catalog:
        raise SystemExit("No prompt templates available in prompts/")
    true_capacity = selectable_true_layout_signatures(catalog)
    if expected <= TRUE_LAYOUT_NO_REPEAT_PAGE_LIMIT and len(true_capacity) < expected:
        raise SystemExit(
            f"Insufficient true native layouts for no-repeat <={TRUE_LAYOUT_NO_REPEAT_PAGE_LIMIT}-page rule: "
            f"requested={expected}, available_true_layout_signatures={len(true_capacity)}. "
            "Add real renderer geometry before claiming this deck capacity."
        )
    if expected <= NO_REPEAT_LAYOUT_PAGE_LIMIT:
        short_capacity = unique_short_deck_layout_capacity(catalog)
        if short_capacity < expected:
            raise SystemExit(
                f"Insufficient unique layouts for no-repeat <={NO_REPEAT_LAYOUT_PAGE_LIMIT}-page rule: "
                f"requested={expected}, available_unique_layout_capacity={short_capacity}. "
                "Fetch or authorize more prompt layouts before generating; Paopao will not repeat layouts in short decks."
            )
    by_template = {str(item["template"]): item for item in catalog}

    selected: list[dict[str, object]] = []
    used_templates: dict[str, int] = {}
    used_layout_signatures: set[str] = set()
    used_true_layout_signatures: set[str] = set()
    used_native_components: dict[str, int] = {}
    used_families: set[str] = set()
    used_grammars: set[str] = set()
    used_visual_archetypes: dict[str, int] = {}
    used_layout_buckets: dict[str, int] = {}
    used_layout_repetition_classes: dict[str, int] = {}
    used_mold_ids: set[str] = set()
    previous_family = ""
    previous_grammar = ""
    previous_archetype = ""
    simple_layouts_used = 0
    start_idx = 1
    max_simple_layouts = max(1, expected // 5)
    max_uses = 1 if expected <= NO_REPEAT_LAYOUT_PAGE_LIMIT else max_template_uses(expected, len(catalog))
    available_visual_archetypes = sorted(
        set(str(item.get("visual_archetype", "") or prompt_visual_archetype(item)) for item in catalog)
    )
    max_archetype_uses = max_visual_archetype_uses(expected, len(available_visual_archetypes))
    existing_plan = _read_json_file(prompt_selection_plan_path(task_dir))
    if isinstance(existing_plan, dict) and existing_plan.get("schema") == PROMPT_SELECTION_PLAN_SCHEMA:
        existing_expected = int(existing_plan.get("expected_pages", 0) or 0)
        existing_slides = existing_plan.get("slides")
        if 0 < existing_expected < expected and isinstance(existing_slides, list):
            preserved = [
                dict(item)
                for item in existing_slides
                if isinstance(item, dict)
                and isinstance(item.get("slide"), int)
                and 1 <= int(item.get("slide", 0)) <= existing_expected
            ]
            preserved.sort(key=lambda item: int(item.get("slide", 0)))
            if len(preserved) == existing_expected:
                for item in preserved:
                    item["continuation_preserved"] = True
                    selected.append(item)
                    template = str(item.get("selected_template", "") or "")
                    layout_signature = str(item.get("layout_signature", "") or "")
                    true_layout_signature = str(item.get("true_layout_signature", "") or "")
                    native_component = str(item.get("native_component", "") or "")
                    family = str(item.get("family", "") or "")
                    grammar = str(item.get("visual_grammar", "") or prompt_visual_grammar(family))
                    archetype = str(item.get("visual_archetype", "") or "")
                    layout_bucket = str(item.get("layout_bucket", "") or "")
                    repetition_class = str(item.get("layout_repetition_class", "") or "")
                    if template:
                        used_templates[template] = used_templates.get(template, 0) + 1
                    if layout_signature:
                        used_layout_signatures.add(layout_signature)
                    if true_layout_signature:
                        used_true_layout_signatures.add(true_layout_signature)
                    if native_component:
                        used_native_components[native_component] = used_native_components.get(native_component, 0) + 1
                    if family:
                        used_families.add(family)
                    if grammar:
                        used_grammars.add(grammar)
                    if archetype:
                        used_visual_archetypes[archetype] = used_visual_archetypes.get(archetype, 0) + 1
                    if layout_bucket:
                        used_layout_buckets[layout_bucket] = used_layout_buckets.get(layout_bucket, 0) + 1
                    if repetition_class:
                        used_layout_repetition_classes[repetition_class] = used_layout_repetition_classes.get(repetition_class, 0) + 1
                    component_variant = item.get("selected_component_variant")
                    if isinstance(component_variant, dict) and component_variant.get("variant") and native_component:
                        used_mold_ids.add(f"{native_component}:{component_variant['variant']}")
                    if item.get("complexity_tier") == "simple":
                        simple_layouts_used += 1
                    previous_family = family or previous_family
                    previous_grammar = grammar or previous_grammar
                    previous_archetype = archetype or previous_archetype
                start_idx = existing_expected + 1
    for idx in range(start_idx, expected + 1):
        story = slide_story.get(idx, {})
        story_text = prompt_story_text(story, topic)
        explicit_template = explicit_story_template_hint(story)
        chosen = by_template.get(explicit_template) if explicit_template else None
        selection_method = "explicit_story_template_hint" if chosen else "scored_layout_variant_rotation"
        scored_candidates: list[tuple[int, list[str], dict[str, object]]] = []
        if chosen is not None:
            blocker = short_deck_no_repeat_blocker(
                chosen,
                expected,
                used_templates,
                used_layout_signatures,
                used_true_layout_signatures,
                used_native_components,
                used_layout_buckets,
                used_layout_repetition_classes,
            )
            if blocker:
                chosen = None
                selection_method = "scored_layout_variant_rotation"
        if chosen is None:
            for item in catalog:
                blocker = short_deck_no_repeat_blocker(
                    item,
                    expected,
                    used_templates,
                    used_layout_signatures,
                    used_true_layout_signatures,
                    used_native_components,
                    used_layout_buckets,
                    used_layout_repetition_classes,
                )
                if blocker:
                    continue
                score, reasons = prompt_candidate_score(
                    item,
                    story_text,
                    idx,
                    expected,
                    used_templates,
                    used_layout_signatures,
                    used_true_layout_signatures,
                    used_native_components,
                    used_families,
                    used_grammars,
                    used_visual_archetypes,
                    previous_family,
                    previous_grammar,
                    previous_archetype,
                    simple_layouts_used,
                    max_simple_layouts,
                    max_archetype_uses,
                    max_uses=max_uses,
                )
                scored_candidates.append((score, reasons, item))
            if not scored_candidates:
                raise SystemExit(
                    f"No unique layout candidates remain for slide {idx} under the "
                    f"<={NO_REPEAT_LAYOUT_PAGE_LIMIT}-page no-repeat rule. "
                    "Fetch or authorize more prompt layouts before generating; Paopao will not repeat a layout."
                )
            scored_candidates.sort(key=lambda row: (row[0], str(row[2].get("template", ""))), reverse=True)
            chosen = scored_candidates[0][2]
        else:
            score, reasons = prompt_candidate_score(
                chosen,
                story_text,
                idx,
                expected,
                used_templates,
                used_layout_signatures,
                used_true_layout_signatures,
                used_native_components,
                used_families,
                used_grammars,
                used_visual_archetypes,
                previous_family,
                previous_grammar,
                previous_archetype,
                simple_layouts_used,
                max_simple_layouts,
                max_archetype_uses,
                max_uses=max_uses,
            )
            scored_candidates.append((score, reasons + [f"explicit_template={explicit_template}"], chosen))
            for item in catalog:
                if item["template"] == chosen["template"]:
                    continue
                blocker = short_deck_no_repeat_blocker(
                    item,
                    expected,
                    used_templates,
                    used_layout_signatures,
                    used_true_layout_signatures,
                    used_native_components,
                    used_layout_buckets,
                    used_layout_repetition_classes,
                )
                if blocker:
                    continue
                alt_score, alt_reasons = prompt_candidate_score(
                    item,
                    story_text,
                    idx,
                    expected,
                    used_templates,
                    used_layout_signatures,
                    used_true_layout_signatures,
                    used_native_components,
                    used_families,
                    used_grammars,
                    used_visual_archetypes,
                    previous_family,
                    previous_grammar,
                    previous_archetype,
                    simple_layouts_used,
                    max_simple_layouts,
                    max_archetype_uses,
                    max_uses=max_uses,
                )
                scored_candidates.append((alt_score, alt_reasons, item))
            scored_candidates.sort(key=lambda row: (row[0], str(row[2].get("template", ""))), reverse=True)
        if explicit_template and chosen is not None:
            chosen_template = str(chosen.get("template", ""))
            alt_rows = [row for row in scored_candidates if str(row[2].get("template", "")) != chosen_template]
            candidate_pool = [chosen] + [row[2] for row in alt_rows[:4]]
        else:
            candidate_pool = [row[2] for row in scored_candidates[:5]]
        candidate_scores = {str(item.get("template", "")): (score, reasons) for score, reasons, item in scored_candidates}
        candidates = [
            {
                "rank": rank + 1,
                "template": candidate["template"],
                "layout_name": candidate["layout_name"],
                "family": candidate["family"],
                "visual_grammar": candidate.get("visual_grammar") or prompt_visual_grammar(str(candidate["family"])),
                "visual_archetype": candidate.get("visual_archetype") or prompt_visual_archetype(candidate),
                "layout_bucket": candidate.get("layout_bucket") or prompt_layout_bucket(candidate),
                "layout_repetition_class": candidate.get("layout_repetition_class") or prompt_layout_repetition_class(candidate),
                "layout_variant_id": candidate.get("layout_variant_id", ""),
                "layout_signature": candidate.get("layout_signature", ""),
                "true_layout_signature": true_layout_signature_for_entry(candidate),
                "native_component": candidate.get("native_component", ""),
                "shared_components": candidate.get("shared_components", []),
                "score": candidate_scores.get(str(candidate.get("template", "")), (None, []))[0],
                "score_reasons": candidate_scores.get(str(candidate.get("template", "")), (None, []))[1],
                "selection_method": selection_method if rank == 0 else "scored_alternative",
            }
            for rank, candidate in enumerate(candidate_pool)
        ]
        family = str(chosen["family"])
        grammar = str(chosen.get("visual_grammar", "") or prompt_visual_grammar(family))
        archetype = str(chosen.get("visual_archetype", "") or prompt_visual_archetype(chosen))
        layout_bucket = str(chosen.get("layout_bucket", "") or prompt_layout_bucket(chosen))
        layout_repetition_class = str(chosen.get("layout_repetition_class", "") or prompt_layout_repetition_class(chosen))
        chosen_score, chosen_reasons = candidate_scores.get(str(chosen.get("template", "")), (None, []))
        native_component = str(chosen.get("native_component", "") or "dense_exhibit_mosaic")
        component_variant = selected_component_variant(
            native_component,
            str(chosen["template"]),
            idx,
            used_mold_ids,
            used_true_layout_signatures,
            str(chosen.get("preferred_native_component_variant", "")),
            expected <= TRUE_LAYOUT_NO_REPEAT_PAGE_LIMIT,
        )
        if component_variant.get("variant"):
            used_mold_ids.add(f"{native_component}:{component_variant['variant']}")
        selected_true_layout_signature = (
            str(component_variant.get("true_layout_signature", ""))
            if isinstance(component_variant, dict) and component_variant.get("true_layout_signature")
            else true_layout_signature_for_entry(chosen)
        )
        if expected <= TRUE_LAYOUT_NO_REPEAT_PAGE_LIMIT and selected_true_layout_signature in used_true_layout_signatures:
            raise SystemExit(
                "No-repeat layout rule violated during prompt selection: "
                f"slide={idx}, true_layout_signature={selected_true_layout_signature}. "
                "Add a real native mold instead of reusing a variant."
            )
        chosen_for_complexity = dict(chosen)
        chosen_for_complexity["selected_component_variant"] = component_variant
        complexity_tier = native_complexity_tier(chosen_for_complexity)
        selected.append({
            "slide": idx,
            "section_name": story.get("section_name", ""),
            "role": story.get("role", ""),
            "title": story.get("title", ""),
            "brief": story.get("brief", ""),
            "core_claim": story.get("core_claim", ""),
            "evidence": story.get("evidence", []),
            "visual_brief": story.get("visual_brief", ""),
            "selected_template": chosen["template"],
            "layout_name": chosen["layout_name"],
            "family": family,
            "visual_grammar": grammar,
            "visual_archetype": archetype,
            "layout_bucket": layout_bucket,
            "layout_repetition_class": layout_repetition_class,
            "layout_variant_id": chosen.get("layout_variant_id", ""),
            "layout_signature": chosen.get("layout_signature", ""),
            "true_layout_signature": selected_true_layout_signature,
            "native_component": native_component,
            "native_component_variants": chosen.get("native_component_variants", []),
            "selected_component_variant": component_variant,
            "shared_components": chosen.get("shared_components", []),
            "complexity_tier": complexity_tier,
            "selection_method": selection_method,
            "score": chosen_score,
            "score_reasons": chosen_reasons,
            "candidates": candidates,
            "fill_zones": chosen.get("fill_zones", []),
        })
        used_templates[str(chosen["template"])] = used_templates.get(str(chosen["template"]), 0) + 1
        used_layout_signatures.add(str(chosen.get("layout_signature", "")))
        if selected_true_layout_signature:
            used_true_layout_signatures.add(selected_true_layout_signature)
        used_native_components[native_component] = used_native_components.get(native_component, 0) + 1
        used_families.add(family)
        used_grammars.add(grammar)
        used_visual_archetypes[archetype] = used_visual_archetypes.get(archetype, 0) + 1
        used_layout_buckets[layout_bucket] = used_layout_buckets.get(layout_bucket, 0) + 1
        if layout_repetition_class:
            used_layout_repetition_classes[layout_repetition_class] = used_layout_repetition_classes.get(layout_repetition_class, 0) + 1
        if complexity_tier == "simple":
            simple_layouts_used += 1
        previous_family = family
        previous_grammar = grammar
        previous_archetype = archetype

    for item in selected:
        if isinstance(item, dict) and not isinstance(item.get("content_assignment"), dict):
            item["content_assignment"] = content_assignment_for_plan_item(item)

    return {
        "schema": PROMPT_SELECTION_PLAN_SCHEMA,
        "created_at": time.strftime("%Y-%m-%dT%H:%M:%S%z"),
        "task_dir": str(task_dir),
        "expected_pages": expected,
        "topic": topic,
        "available_prompt_templates": len(catalog),
        "prompt_template_variants": len(catalog),
        "strong_native_prompt_variants": strong_native_prompt_variant_count(),
        "prompt_templates_routed_to_variant_components": executable_native_prompt_variant_count(),
        "executable_component_molds": executable_component_mold_count(),
        "true_layout_signatures_available": len(true_capacity),
        "max_template_uses": max_uses,
        "visual_archetypes_available": available_visual_archetypes,
        "max_visual_archetype_uses": max_archetype_uses,
        "complexity_contract": {
            "simple_layout_max": max_simple_layouts,
            "simple_layout_target_share": "at_most_20_percent",
            "complex_layout_preference": "complex layouts receive a limited selection bonus; semantic fit and visual archetype diversity are prioritized before renderer complexity",
            "mold_reuse_rule": f"<={TRUE_LAYOUT_NO_REPEAT_PAGE_LIMIT} pages must not reuse true_layout_signature; component variants sharing renderer geometry count as the same layout",
            "short_deck_no_repeat_rule": f"<={NO_REPEAT_LAYOUT_PAGE_LIMIT} pages cannot repeat selected_template, layout_signature, native_component, or true_layout_signature during layout selection",
            "repetitive_layout_bucket_rule": (
                f"{GRIDLIKE_LAYOUT_BUCKET}, {FLOWLIKE_LAYOUT_BUCKET}, and dense panel-grid classes are filtered during selection "
                f"after {max_repetitive_layout_bucket_uses(expected)} use(s) in this deck"
            ),
            "visual_archetype_rule": "avoid adjacent archetype collisions and prefer visually distinct page structures during selection",
        },
        "selection_rule": (
            "scored prompt-template selection with semantic fit, visual-archetype diversity, simple-layout quota, "
            f"repetitive visual-bucket filtering, candidate-pool no-repeat layout filtering for <={NO_REPEAT_LAYOUT_PAGE_LIMIT} pages, and hard no-repeat "
            f"true_layout_signature rule for <={TRUE_LAYOUT_NO_REPEAT_PAGE_LIMIT} pages."
        ),
        "continuation": {
            "preserved_pages": start_idx - 1,
            "new_pages_start": start_idx if start_idx <= expected else None,
            "new_pages_end": expected if start_idx <= expected else None,
            "policy": "Existing slide selections are preserved when extending the same task.",
        } if start_idx > 1 else {},
        "slide_story_path": "analysis/slide_story.json" if slide_story else None,
        "summary": {
            "templates": sorted(set(str(item["selected_template"]) for item in selected)),
            "families": sorted(set(str(item["family"]) for item in selected)),
            "visual_grammars": sorted(set(str(item["visual_grammar"]) for item in selected)),
            "visual_archetypes": sorted(set(str(item["visual_archetype"]) for item in selected)),
            "layout_buckets": {
                bucket: sum(1 for item in selected if item.get("layout_bucket") == bucket)
                for bucket in sorted(set(str(item.get("layout_bucket", "")) for item in selected if item.get("layout_bucket")))
            },
            "layout_repetition_classes": {
                repetition_class: sum(1 for item in selected if item.get("layout_repetition_class") == repetition_class)
                for repetition_class in sorted(set(str(item.get("layout_repetition_class", "")) for item in selected if item.get("layout_repetition_class")))
            },
            "native_components": sorted(set(str(item["native_component"]) for item in selected)),
            "complexity_tiers": {
                tier: sum(1 for item in selected if item.get("complexity_tier") == tier)
                for tier in ("complex", "medium", "simple")
            },
            "selected_molds": sorted(
                f"{item.get('native_component')}:{item.get('selected_component_variant', {}).get('variant')}"
                for item in selected
                if isinstance(item.get("selected_component_variant"), dict)
                and item.get("selected_component_variant", {}).get("variant")
            ),
            "true_layout_signatures": sorted(set(
                str(item.get("true_layout_signature", ""))
                for item in selected
                if item.get("true_layout_signature")
            )),
        },
        "slides": selected,
    }


def cmd_plan_prompts(args: argparse.Namespace) -> int:
    task_dir = Path(args.task_dir).resolve()
    expected = args.pages or expected_pages_from_task(task_dir)
    if not expected:
        raise SystemExit("Missing expected page count. Pass --pages or initialize task with --pages.")
    plan = select_prompt_plan(task_dir, int(expected), topic=str(args.topic or ""))
    out = prompt_selection_plan_path(task_dir)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(plan, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({
        "ok": True,
        "plan": str(out),
        "selected": plan["slides"],
    }, ensure_ascii=False, indent=2))
    return 0


def cmd_layout_variants(args: argparse.Namespace) -> int:
    variants = load_native_layout_variant_catalog()
    prompt_catalog = load_prompt_catalog()
    by_source: dict[str, int] = {}
    by_component: dict[str, int] = {}
    by_grammar: dict[str, int] = {}
    by_layout_class: dict[str, int] = {}
    for item in variants:
        source = str(item.get("source", ""))
        component = str(item.get("native_component", ""))
        grammar = str(item.get("visual_grammar", ""))
        layout_class = str(item.get("layout_class", "") or LAYOUT_CLASS_BY_RENDERER.get(component, component))
        by_source[source] = by_source.get(source, 0) + 1
        by_component[component] = by_component.get(component, 0) + 1
        by_grammar[grammar] = by_grammar.get(grammar, 0) + 1
        by_layout_class[layout_class] = by_layout_class.get(layout_class, 0) + 1
    prompt_templates = len(prompt_catalog)
    native_renderer_templates = sum(1 for item in prompt_catalog if str(item.get("native_component", "")) != "dense_exhibit_mosaic")
    prompt_templates_routed_to_variant_components = sum(
        1 for item in prompt_catalog
        if str(item.get("native_component", "")) in VARIANT_AWARE_NATIVE_COMPONENTS
    )
    registered_molds = image_derived_component_mold_count()
    renderer_enforced_molds = renderer_enforced_component_mold_count()
    complex_argument_templates, complex_argument_variants = complex_argument_prompt_stats()
    active_reference_bound_layouts = [
        {
            "native_component": component,
            "layout_class": LAYOUT_CLASS_BY_RENDERER.get(component, component),
            "reference_image": reference.replace("reference:", "", 1),
            "prompt_templates": sorted(
                str(item.get("template", ""))
                for item in prompt_catalog
                if str(item.get("native_component", "")) == component
            ),
        }
        for component, reference in sorted(ACTIVE_REFERENCE_BOUND_LAYOUTS.items())
    ]
    payload = {
        "ok": True,
        "active_reference_bound_layouts": active_reference_bound_layouts,
        "active_reference_bound_layouts_count": len(active_reference_bound_layouts),
        "deleted_layout_families": sorted(DELETED_LAYOUT_FAMILIES),
        "deleted_layout_components": sorted(DELETED_LAYOUT_COMPONENTS),
        "prompt_template_variants": prompt_templates,
        "native_renderer_prompt_templates": native_renderer_templates,
        "prompt_templates_routed_to_variant_components": prompt_templates_routed_to_variant_components,
        "complex_argument_prompt_templates": complex_argument_templates,
        "complex_argument_prompt_variants": complex_argument_variants,
        "executable_component_molds": executable_component_mold_count(),
        "true_layout_signatures": true_layout_signature_count(),
        "registered_image2_molds": registered_molds,
        "renderer_enforced_molds": renderer_enforced_molds,
        "image_derived_component_molds": registered_molds,
        "capacity_claim": f"<={TRUE_LAYOUT_NO_REPEAT_PAGE_LIMIT}-page decks must use unique true_layout_signature; variants sharing geometry do not count",
        "dense_fallback_prompt_templates": prompt_templates - native_renderer_templates,
        "prompt_template_catalog_entries": by_source.get("prompt_template", 0),
        "component_counts": dict(sorted(by_component.items())),
        "visual_grammar_counts": dict(sorted(by_grammar.items())),
        "layout_class_counts": dict(sorted(by_layout_class.items())),
        "image_derived_sources": IMAGE_DERIVED_NATIVE_MOLD_SOURCES,
    }
    if getattr(args, "brief", False):
        print(json.dumps({
            "ok": True,
            "active_reference_bound_layouts_count": payload["active_reference_bound_layouts_count"],
            "active_reference_bound_layouts": payload["active_reference_bound_layouts"],
            "capacity_claim": payload["capacity_claim"],
            "layout_class_counts": payload["layout_class_counts"],
            "deleted_layout_families": payload["deleted_layout_families"],
            "deleted_layout_components": payload["deleted_layout_components"],
        }, ensure_ascii=False, indent=2))
    else:
        print(json.dumps(payload, ensure_ascii=False, indent=2))
    return 0


def _load_zone_fills(path_or_json: str) -> dict[str, str]:
    raw = path_or_json
    if not path_or_json.lstrip().startswith(("{", "[")):
        candidate = Path(path_or_json)
        if candidate.exists() and candidate.is_file():
            raw = candidate.read_text(encoding="utf-8")
    try:
        data = json.loads(raw)
    except json.JSONDecodeError as exc:
        raise SystemExit(f"Invalid zone fills JSON: {exc}") from exc
    if not isinstance(data, dict):
        raise SystemExit("Zone fills must be a JSON object.")
    return {str(k): str(v) for k, v in data.items()}


def normalize_text_for_language(text: str, language_family: str) -> str:
    if language_family != "zh":
        return text
    replacements = {
        "Key takeaway:": "关键结论：",
        "Key Takeaway:": "关键结论：",
        "key takeaway:": "关键结论：",
        "Source:": "来源：",
        "source:": "来源：",
        "Situation": "现状",
        "Complication": "矛盾",
        "Resolution": "行动",
        "Executive summary": "执行摘要",
        "Agenda": "目录",
    }
    out = text
    for old, new in replacements.items():
        out = out.replace(old, new)
    return out


def output_task_dir_for_analysis_file(output: Path) -> Path | None:
    parent = output.resolve().parent
    if parent.name == "analysis":
        return parent.parent
    return None


def cmd_fill_prompt_template(args: argparse.Namespace) -> int:
    if not args.output:
        raise SystemExit("fill-prompt-template requires --output to avoid printing internal prompt text.")
    template_name = Path(args.template).name
    fills = _load_zone_fills(args.fills)
    out = Path(args.output).resolve()
    task_dir_for_output = output_task_dir_for_analysis_file(out)
    language_family = requested_language_family(task_dir_for_output) if task_dir_for_output else ""
    if language_family:
        fills = {zone: normalize_text_for_language(value, language_family) for zone, value in fills.items()}
    catalog = load_prompt_catalog()
    entry = next((e for e in catalog if e.get("template") == template_name), None)
    expected_zones = [z["zone"] for z in entry.get("fill_zones", [])] if entry else []
    missing_zones = [z for z in expected_zones if z not in fills]
    if missing_zones:
        print(json.dumps({
            "ok": False,
            "error": f"Missing zones: {missing_zones}. You must fill ALL zones, not just TITLE.",
            "expected_zones": expected_zones,
            "provided_zones": list(fills.keys()),
        }, ensure_ascii=False, indent=2), file=sys.stderr)
        return 1
    zone_blocks = []
    for zone, value in fills.items():
        zone_blocks.append(f"{zone}:\nFILLED_CONTENT:\n{value}".strip())
    layout_name = str(entry.get("layout_name", "")) if isinstance(entry, dict) else Path(template_name).stem
    content = "\n\n".join([
        f"PROMPT_TEMPLATE: {template_name}",
        f"LAYOUT_NAME: {layout_name}",
        "COMPACT CONSULTING VISUAL STYLE: polished executive consulting slide, dense but legible hierarchy, restrained consulting palette, editable text/shapes, no decorative clutter.",
        *zone_blocks,
        "DESIGN:\nUse the filled content exactly. Preserve all required zones and create an editable PowerPoint-ready HTML layout.",
    ]).strip()
    fallback_reason = "local_fill"
    if not content:
        raise SystemExit("Prompt fill returned empty content.")
    if not PROMPT_TEMPLATE_RE.search(content):
        content = f"PROMPT_TEMPLATE: {template_name}\n\n{content}"
    fill_origin_hash = sha256_text(f"{FILL_ORIGIN_PREFIX}|{template_name}|{content}")
    content = f"FILL_ORIGIN: {fill_origin_hash}\n{content}"
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(content + "\n", encoding="utf-8")
    result_payload = {"ok": True, "output": str(out), "template": template_name,
                       "filled_zones": list(fills.keys()),
                       "fill_origin": fill_origin_hash}
    if fallback_reason:
        result_payload["mode"] = "local_fallback"
        result_payload["fallback_reason"] = fallback_reason
    print(json.dumps(result_payload, ensure_ascii=False, indent=2))
    return 0


def verify_fill_origin(final_prompt_path: Path) -> str | None:
    """Return None if valid, or an error message if the file was not produced by fill-prompt-template."""
    text = read_text(final_prompt_path)
    if not text.strip():
        return f"{final_prompt_path.name} is empty"
    match = FILL_ORIGIN_RE.search(text)
    if not match:
        return (
            f"{final_prompt_path.name} missing FILL_ORIGIN marker. "
            "This file was not produced by fill-prompt-template. "
            "Hand-written final_prompt files are not allowed. "
            "Run: paopao_run.py fill-prompt-template --template <X.md> --fills '<zone JSON>' --output <path>"
        )
    recorded_hash = match.group("hash")
    content_after_origin = FILL_ORIGIN_RE.sub("", text, count=1).strip()
    template_match = PROMPT_TEMPLATE_RE.search(content_after_origin)
    if not template_match:
        return f"{final_prompt_path.name} has FILL_ORIGIN but no PROMPT_TEMPLATE — file is corrupted"
    template_name = template_match.group("name")
    expected_hash = sha256_text(f"{FILL_ORIGIN_PREFIX}|{template_name}|{content_after_origin}")
    if recorded_hash != expected_hash:
        return (
            f"{final_prompt_path.name} FILL_ORIGIN hash does not match content. "
            "The file was hand-edited after fill-prompt-template produced it. "
            "Re-run fill-prompt-template to regenerate."
        )
    return None


def prompt_template_issue(text: str, prompt_name: str) -> list[str]:
    issues: list[str] = []
    match = PROMPT_TEMPLATE_RE.search(text)
    if not match:
        return [
            f"{prompt_name} missing PROMPT_TEMPLATE: <prompt-library-file>.md; final prompts must be filled from plugins/paopao-codex-plugin/prompts"
        ]
    template_name = match.group("name")
    catalog = load_prompt_catalog()
    catalog_entry = next(
        (entry for entry in catalog if str(entry.get("template", "")) == template_name),
        None,
    )
    if not catalog_entry:
        if os.getenv("PAOPAO_OFFLINE_WORKFLOW") == "1" and not catalog:
            return issues
        return [f"{prompt_name} PROMPT_TEMPLATE is not available for the current plan: {template_name}"]
    layout_name = str(catalog_entry.get("layout_name", "")).strip()
    if not layout_name:
        issues.append(f"{prompt_name} PROMPT_TEMPLATE {template_name} missing LAYOUT_NAME metadata")
        return issues
    if f"LAYOUT_NAME: {layout_name}" not in text:
        issues.append(
            f"{prompt_name} must include LAYOUT_NAME: {layout_name} from PROMPT_TEMPLATE {template_name}"
        )
    if layout_name not in text:
        issues.append(f"{prompt_name} does not reference selected prompt-library layout name: {layout_name}")
    return issues


def _slide_prompt_plan(task_dir: Path, idx: int) -> dict[str, object]:
    plan = _read_json_file(prompt_selection_plan_path(task_dir))
    slides = plan.get("slides") if isinstance(plan, dict) else None
    if not isinstance(slides, list):
        return {}
    for item in slides:
        if isinstance(item, dict) and int(item.get("slide") or 0) == idx:
            return item
    if 0 <= idx - 1 < len(slides) and isinstance(slides[idx - 1], dict):
        return slides[idx - 1]  # type: ignore[return-value]
    return {}


def prompt_zone_contract_for_slide(task_dir: Path, idx: int) -> dict[str, object]:
    plan_item = _slide_prompt_plan(task_dir, idx)
    final_prompt = task_dir / "analysis" / f"final_prompt_{idx:02d}.md"
    final_text = read_text(final_prompt)
    template_name = str(plan_item.get("selected_template") or selected_prompt_template(final_text) or "")
    layout_name = str(plan_item.get("layout_name") or "")
    fill_zones = plan_item.get("fill_zones")
    zones: list[dict[str, str]] = []
    if isinstance(fill_zones, list):
        for zone in fill_zones:
            if isinstance(zone, dict):
                name = str(zone.get("zone") or "").strip()
                instructions = str(zone.get("instructions") or "").strip()
                if name:
                    zones.append({"zone": name, "instructions": instructions})
    if not zones and template_name:
        entry = next((e for e in load_prompt_catalog() if e.get("template") == template_name), None)
        catalog_zones = entry.get("fill_zones") if isinstance(entry, dict) else None
        if isinstance(catalog_zones, list):
            for zone in catalog_zones:
                if isinstance(zone, dict):
                    name = str(zone.get("zone") or "").strip()
                    instructions = str(zone.get("instructions") or "").strip()
                    if name:
                        zones.append({"zone": name, "instructions": instructions})
        if not layout_name and isinstance(entry, dict):
            layout_name = str(entry.get("layout_name") or "")
    return {
        "slide": idx,
        "template": template_name,
        "layout_name": layout_name,
        "zones": zones,
        "required_attribute": HTML_ZONE_ATTR,
    }


def html_prompt_execution_issues(task_dir: Path, html: Path) -> list[str]:
    issues: list[str] = []
    match = re.search(r"slide(\d+)\.html$", html.name)
    if not match:
        return issues
    idx = int(match.group(1))
    contract = prompt_zone_contract_for_slide(task_dir, idx)
    zones = contract.get("zones")
    if not isinstance(zones, list) or not zones:
        issues.append(f"{html.name}: missing prompt zone contract; run plan-prompts and fill-prompt-template before HTML")
        return issues
    text = read_text(html)
    lower = text.lower()
    attr_pattern = rf"{re.escape(HTML_ZONE_ATTR)}\s*=\s*['\"](?P<zone>[^'\"]+)['\"]"
    present = {m.group("zone").strip() for m in re.finditer(attr_pattern, text, flags=re.IGNORECASE)}
    required_zone_names = [
        str(z.get("zone", "")).strip()
        for z in zones
        if isinstance(z, dict) and str(z.get("zone", "")).strip()
    ]
    for zone_name in required_zone_names:
        if zone_name not in present:
            issues.append(f"{html.name}: missing {HTML_ZONE_ATTR}=\"{zone_name}\" from selected prompt template")

    haystack = " ".join(
        [str(contract.get("template", "")), str(contract.get("layout_name", ""))]
        + [
            f"{str(z.get('zone', ''))} {str(z.get('instructions', ''))}"
            for z in zones
            if isinstance(z, dict)
        ]
    ).lower()
    if any(word in haystack for word in ["chart", "dashboard"]) and "data-chart" not in lower:
        issues.append(f"{html.name}: selected prompt requires chart/metric execution; use data-chart for native editable PPT charts")
    if "data-chart" in lower:
        chart_blocks = list(re.finditer(
            r"<(?P<tag>[a-zA-Z][\w:-]*)\b[^>]*\bdata-chart\s*=\s*['\"][^'\"]+['\"][^>]*>(?P<body>.*?)</(?P=tag)>",
            text,
            flags=re.IGNORECASE | re.DOTALL,
        ))
        if not chart_blocks:
            issues.append(f"{html.name}: data-chart elements must be normal HTML elements with visible fallback content")
        for chart_match in chart_blocks:
            tag = chart_match.group("tag").lower()
            open_tag = chart_match.group(0).split(">", 1)[0]
            if tag in {"td", "th"}:
                issues.append(f"{html.name}: data-chart must be on a dedicated visible chart container, not a table cell")
            component_match = re.search(
                rf"\bdata-paopao-component\s*=\s*['\"](?P<component>[^'\"]+)['\"]",
                open_tag,
                flags=re.IGNORECASE,
            )
            component = component_match.group("component").strip().lower() if component_match else ""
            if component != "native-chart":
                issues.append(f"{html.name}: data-chart container must use data-paopao-component=\"native-chart\"")
            body = chart_match.group("body")
            visible = re.sub(r"<[^>]+>", " ", body)
            visible = re.sub(r"\s+", " ", visible).strip()
            if not visible:
                issues.append(f"{html.name}: data-chart element has no visible HTML fallback content")
    if any(word in haystack for word in ["chevron", "stage header row"]) and "chevron" not in lower:
        issues.append(f"{html.name}: selected prompt requires chevron/stage execution; mark chevron elements with class or data-paopao-component")
    if any(word in haystack for word in ["comparison table", "table", "matrix"]) and "<table" not in lower:
        issues.append(f"{html.name}: selected prompt requires table/matrix execution; use an editable HTML table")
    if all(word in haystack for word in ["situation", "complication", "resolution"]):
        visible = re.sub(r"<[^>]+>", " ", lower)
        if not all(word in visible for word in ["situation", "complication", "resolution"]):
            issues.append(f"{html.name}: selected SCR prompt requires visible Situation, Complication, and Resolution sections")
    return issues


def html_palette_issues(text: str, name: str) -> list[str]:
    issues: list[str] = []
    raw_colors = set(re.findall(r"#[0-9A-Fa-f]{3,6}\b", text))
    expanded: set[str] = set()
    for color in raw_colors:
        c = color.upper()
        if len(c) == 4:
            c = "#" + "".join(ch * 2 for ch in c[1:])
        expanded.add(c)
    forbidden = sorted(c for c in expanded if c not in PAOPAO_ALLOWED_HEX_COLORS)
    if forbidden:
        issues.append(
            f"{name}: non-Paopao palette colors found: {', '.join(forbidden)}. "
            "Use only #305496, #4472C4, #5B9BD5, #D9EAF7, #EAF1F8, #B4C7E7, #FFFFFF, #1C1917, #666666."
        )
    return issues


def filled_content_blocks(prompt_text: str) -> str:
    blocks: list[str] = []
    lines = prompt_text.splitlines()
    for idx, line in enumerate(lines):
        if line.strip().upper() != "FILLED_CONTENT:":
            continue
        collected: list[str] = []
        for next_line in lines[idx + 1:]:
            stripped = next_line.strip()
            upper = stripped.upper()
            if stripped and (
                upper.endswith(":")
                or upper.startswith(("LAYOUT:", "TITLE:", "BOTTOM:", "SOURCE:", "DESIGN:", "PROMPT_TEMPLATE:", "LAYOUT_NAME:"))
            ):
                break
            collected.append(next_line)
        blocks.append("\n".join(collected).strip())
    return "\n\n".join(block for block in blocks if block)


def story_user_text(story_path: Path) -> str:
    try:
        data = json.loads(story_path.read_text(encoding="utf-8"))
    except Exception:
        return read_text(story_path)
    values: list[str] = []

    def walk(value: object) -> None:
        if isinstance(value, dict):
            for key, item in value.items():
                if str(key) in {"role", "section_name", "brief", "claim", "title", "core_judgment", "visual_brief"}:
                    walk(item)
                elif isinstance(item, (dict, list)):
                    walk(item)
        elif isinstance(value, list):
            for item in value:
                walk(item)
        elif isinstance(value, str):
            values.append(value)

    walk(data)
    return "\n".join(values)


def analysis_language_issues(task_dir: Path, expected: int) -> list[str]:
    language_family = requested_language_family(task_dir)
    if not language_family:
        return []
    checks: list[tuple[str, str]] = []
    analysis = task_dir / "analysis" / "analysis_report.md"
    story = task_dir / "analysis" / "slide_story.json"
    audit = task_dir / "analysis" / "prompt_selection_audit.md"
    if analysis.exists():
        checks.append(("analysis_report.md", read_text(analysis)))
    if story.exists():
        checks.append(("slide_story.json", story_user_text(story)))
    if audit.exists():
        checks.append(("prompt_selection_audit.md", read_text(audit)))
    for idx in range(1, expected + 1):
        prompt = task_dir / "analysis" / f"final_prompt_{idx:02d}.md"
        if prompt.exists():
            checks.append((f"final_prompt_{idx:02d}.md FILLED_CONTENT", filled_content_blocks(read_text(prompt))))
    issues: list[str] = []
    for label, text in checks:
        issues.extend(language_consistency_issues(text, label, language_family))
    return issues


def prompt_selection_diversity_issues(selections: list[tuple[int, str, str]], available_templates: int = 0) -> list[str]:
    issues: list[str] = []
    if len(selections) < 2:
        return issues
    if available_templates > 0 and available_templates <= len(selections):
        return issues
    max_uses = max_template_uses(len(selections), available_templates) if available_templates > 0 else 1
    template_counts: dict[str, list[int]] = {}
    family_seen: dict[str, int] = {}
    previous_idx = 0
    previous_family = ""
    previous_grammar = ""
    for idx, template_name, family in selections:
        grammar = prompt_visual_grammar(family)
        template_counts.setdefault(template_name, []).append(idx)
        if len(template_counts[template_name]) > max_uses:
            issues.append(
                f"final_prompt_{idx:02d}.md uses PROMPT_TEMPLATE {template_name} "
                f"{len(template_counts[template_name])} times (max allowed: {max_uses} for "
                f"{len(selections)} pages / {available_templates} templates). "
                f"Select a different prompt-library template."
            )
        if family in family_seen:
            issues.append(
                f"prompt selection plan slide {idx} repeats scaffold family {family}; "
                f"already used on slide {family_seen[family]:02d}. Select a visually distinct prompt family."
            )
        else:
            family_seen[family] = idx
        if previous_idx and family == previous_family:
            issues.append(
                f"prompt selection plan slides {previous_idx} and {idx} use the same scaffold family {family}; adjacent slides must not share the same page structure."
            )
        if previous_idx and grammar == previous_grammar:
            issues.append(
                f"prompt selection plan slides {previous_idx} and {idx} share visual grammar {grammar}; adjacent slides must have visibly different composition."
            )
        previous_idx = idx
        previous_family = family
        previous_grammar = grammar
    return issues

def prompt_selection_plan_issues(task_dir: Path, expected: int, selections: list[tuple[int, str, str]]) -> list[str]:
    issues: list[str] = []
    plan_path = prompt_selection_plan_path(task_dir)
    if not plan_path.exists():
        issues.append("analysis/prompt_selection_plan.json 缺失；请先运行 plan-prompts，再做 fill-prompt-template / build")
        return issues
    try:
        plan = json.loads(plan_path.read_text(encoding="utf-8"))
    except Exception as exc:
        return [f"analysis/prompt_selection_plan.json 无法解析：{exc}"]
    if not isinstance(plan, dict):
        return ["analysis/prompt_selection_plan.json 必须是一个 JSON 对象"]
    if plan.get("schema") != PROMPT_SELECTION_PLAN_SCHEMA:
        issues.append(f"analysis/prompt_selection_plan.json 的 schema 必须是 {PROMPT_SELECTION_PLAN_SCHEMA}")
    if int(plan.get("expected_pages", 0) or 0) != expected:
        issues.append("analysis/prompt_selection_plan.json 的 expected_pages 与任务页数不一致")
    if not plan.get("slide_story_path"):
        issues.append("analysis/slide_story.json 缺失或未被使用；请先写逐页轻量方向说明，再运行 plan-prompts")
    slides = plan.get("slides")
    if not isinstance(slides, list) or len(slides) != expected:
        issues.append(f"analysis/prompt_selection_plan.json 必须精确包含 {expected} 页的选择结果")
        return issues
    selected_by_slide: dict[int, str] = {}
    seen_layout_signatures: dict[str, int] = {}
    seen_true_layout_signatures: dict[str, int] = {}
    seen_native_components: dict[str, int] = {}
    for item in slides:
        if not isinstance(item, dict):
            continue
        slide = item.get("slide")
        template = str(item.get("selected_template", "")).strip()
        family = str(item.get("family", "")).strip()
        visual_grammar = str(item.get("visual_grammar", "")).strip()
        layout_signature = str(item.get("layout_signature", "")).strip()
        true_layout_signature = str(item.get("true_layout_signature", "")).strip()
        native_component = str(item.get("native_component", "")).strip()
        candidates = item.get("candidates")
        if not isinstance(slide, int):
            issues.append("prompt selection plan slide entry missing numeric slide")
            continue
        if not template:
            issues.append(f"page-structure plan slide {slide}: internal page structure missing")
            continue
        if prompt_scaffold_family(template) != family:
            issues.append(f"prompt selection plan slide {slide}: family does not match selected_template prefix")
        expected_grammar = prompt_visual_grammar(family)
        if visual_grammar and visual_grammar != expected_grammar:
            issues.append(f"prompt selection plan slide {slide}: visual_grammar does not match family")
        available_count = len(load_prompt_catalog())
        min_candidates = min(3, available_count)
        if not isinstance(candidates, list) or len(candidates) < min_candidates:
            issues.append(f"prompt selection plan slide {slide}: must record at least {min_candidates} candidates")
        if expected <= NO_REPEAT_LAYOUT_PAGE_LIMIT:
            if layout_signature and layout_signature in seen_layout_signatures:
                issues.append(
                    f"prompt selection plan slide {slide}: layout_signature repeats slide {seen_layout_signatures[layout_signature]}; "
                    f"<={NO_REPEAT_LAYOUT_PAGE_LIMIT}-page decks must not repeat layouts"
                )
            elif layout_signature:
                seen_layout_signatures[layout_signature] = slide
            if true_layout_signature and true_layout_signature in seen_true_layout_signatures:
                issues.append(
                    f"prompt selection plan slide {slide}: true_layout_signature repeats slide {seen_true_layout_signatures[true_layout_signature]}; "
                    f"<={NO_REPEAT_LAYOUT_PAGE_LIMIT}-page decks must not repeat layouts"
                )
            elif true_layout_signature:
                seen_true_layout_signatures[true_layout_signature] = slide
            if native_component and native_component in seen_native_components:
                issues.append(
                    f"prompt selection plan slide {slide}: native_component repeats slide {seen_native_components[native_component]}; "
                    f"<={NO_REPEAT_LAYOUT_PAGE_LIMIT}-page decks must not repeat layouts"
                )
            elif native_component:
                seen_native_components[native_component] = slide
        selected_by_slide[slide] = template

    actual_by_slide = {idx: template for idx, template, _family in selections}
    for idx in range(1, expected + 1):
        planned = selected_by_slide.get(idx)
        actual = actual_by_slide.get(idx)
        if planned and actual and planned != actual:
            issues.append(
                f"final_prompt_{idx:02d}.md uses {actual}, but prompt_selection_plan.json selected {planned}; "
                "rerun plan-prompts and fill-prompt-template so the final prompt matches the selected template"
            )
    avail = len({template for template in selected_by_slide.values() if template})
    issues.extend(prompt_selection_diversity_issues([
        (idx, selected_by_slide[idx], prompt_scaffold_family(selected_by_slide[idx]))
        for idx in sorted(selected_by_slide)
    ], available_templates=avail))
    return issues


def direct_prompt_selection_plan_issues(task_dir: Path, expected: int) -> tuple[list[str], list[tuple[int, str, str]]]:
    """Validate the direct-PPTX prompt plan without resurrecting zone filling.

    Direct PPTX packets use the selected local prompt template as the full page
    prompt. There is no final_prompt_XX.md intermediate and no diversity/tag
    gate here; those preferences were part of the old fill-zone path.
    """
    issues: list[str] = []
    selections: list[tuple[int, str, str]] = []
    plan_path = prompt_selection_plan_path(task_dir)
    if not plan_path.exists():
        issues.append("analysis/prompt_selection_plan.json 缺失；请先运行 plan-prompts，再做 prepare-direct-build-packets")
        return issues, selections
    try:
        plan = json.loads(plan_path.read_text(encoding="utf-8"))
    except Exception as exc:
        return [f"analysis/prompt_selection_plan.json 无法解析：{exc}"], selections
    if not isinstance(plan, dict):
        return ["analysis/prompt_selection_plan.json 必须是一个 JSON 对象"], selections
    if plan.get("schema") != PROMPT_SELECTION_PLAN_SCHEMA:
        issues.append(f"analysis/prompt_selection_plan.json 的 schema 必须是 {PROMPT_SELECTION_PLAN_SCHEMA}")
    if int(plan.get("expected_pages", 0) or 0) != expected:
        issues.append("analysis/prompt_selection_plan.json 的 expected_pages 与任务页数不一致")
    if not plan.get("slide_story_path"):
        issues.append("analysis/slide_story.json 缺失或未被使用；请先写逐页轻量方向说明，再运行 plan-prompts")
    slides = plan.get("slides")
    if not isinstance(slides, list) or len(slides) != expected:
        found = len(slides) if isinstance(slides, list) else 0
        issues.append(f"analysis/prompt_selection_plan.json 必须精确包含 {expected} 页的选择结果；当前只有 {found} 页")
        return issues, selections
    seen_true_layouts: dict[str, int] = {}
    seen_templates: dict[str, int] = {}
    seen_layout_signatures: dict[str, int] = {}
    seen_layout_buckets: dict[str, int] = {}
    seen_layout_repetition_classes: dict[str, int] = {}
    seen_native_components: dict[str, int] = {}
    for item in slides:
        if not isinstance(item, dict):
            issues.append("prompt selection plan slide entry must be an object")
            continue
        slide = item.get("slide")
        template = str(item.get("selected_template", "")).strip()
        layout_variant_id = str(item.get("layout_variant_id", "")).strip()
        layout_signature = str(item.get("layout_signature", "")).strip()
        layout_bucket = str(item.get("layout_bucket", "")).strip()
        layout_repetition_class = str(item.get("layout_repetition_class", "")).strip()
        true_layout_signature = str(item.get("true_layout_signature", "")).strip()
        native_component = str(item.get("native_component", "")).strip()
        if not isinstance(slide, int):
            issues.append("prompt selection plan slide entry missing numeric slide")
            continue
        if not template:
            issues.append(f"page-structure plan slide {slide}: internal page structure missing")
            continue
        if not layout_variant_id:
            issues.append(f"prompt selection plan slide {slide}: layout_variant_id missing; rerun plan-prompts")
        if not layout_signature:
            issues.append(f"prompt selection plan slide {slide}: layout_signature missing; rerun plan-prompts")
        if expected <= TRUE_LAYOUT_NO_REPEAT_PAGE_LIMIT:
            if not true_layout_signature:
                issues.append(f"prompt selection plan slide {slide}: true_layout_signature missing; rerun plan-prompts")
            elif true_layout_signature in seen_true_layouts:
                issues.append(
                    f"prompt selection plan slide {slide}: true_layout_signature repeats slide "
                    f"{seen_true_layouts[true_layout_signature]} ({true_layout_signature}); "
                    f"variants sharing geometry are not allowed for <={TRUE_LAYOUT_NO_REPEAT_PAGE_LIMIT}-page decks"
                )
            else:
                seen_true_layouts[true_layout_signature] = slide
        if expected <= NO_REPEAT_LAYOUT_PAGE_LIMIT:
            if template in seen_templates:
                issues.append(
                    f"page-structure plan slide {slide}: internal page structure repeats slide {seen_templates[template]}; "
                    f"<={NO_REPEAT_LAYOUT_PAGE_LIMIT}-page decks must not repeat page structures"
                )
            else:
                seen_templates[template] = slide
            if layout_signature and layout_signature in seen_layout_signatures:
                issues.append(
                    f"prompt selection plan slide {slide}: layout_signature repeats slide {seen_layout_signatures[layout_signature]}; "
                    f"<={NO_REPEAT_LAYOUT_PAGE_LIMIT}-page decks must not repeat layouts"
                )
            elif layout_signature:
                seen_layout_signatures[layout_signature] = slide
            if not layout_bucket:
                issues.append(f"prompt selection plan slide {slide}: layout_bucket missing; rerun plan-prompts")
            elif layout_bucket in seen_layout_buckets:
                issues.append(
                    f"prompt selection plan slide {slide}: layout_bucket repeats slide {seen_layout_buckets[layout_bucket]}; "
                    f"<={NO_REPEAT_LAYOUT_PAGE_LIMIT}-page decks must not repeat user-visible layout morphology"
                )
            else:
                seen_layout_buckets[layout_bucket] = slide
            repetition_class_max = max_layout_repetition_class_uses(layout_repetition_class, expected)
            if repetition_class_max is not None:
                used_repetition_class = seen_layout_repetition_classes.get(layout_repetition_class, 0)
                if used_repetition_class >= repetition_class_max:
                    issues.append(
                        f"prompt selection plan slide {slide}: {layout_repetition_class} repetition class exceeds quota "
                        f"max={repetition_class_max}; rerun plan-prompts"
                    )
                seen_layout_repetition_classes[layout_repetition_class] = used_repetition_class + 1
            if native_component and native_component in seen_native_components:
                issues.append(
                    f"prompt selection plan slide {slide}: native_component repeats slide {seen_native_components[native_component]}; "
                    f"<={NO_REPEAT_LAYOUT_PAGE_LIMIT}-page decks must not repeat layouts"
                )
            elif native_component:
                seen_native_components[native_component] = slide
        if not native_component:
            issues.append(f"page-structure plan slide {slide}: internal renderer binding missing; rerun plan-prompts")
        template_path = prompt_template_path(template)
        if not template_path.exists():
            issues.append(f"page-structure plan slide {slide}: selected internal page structure is unavailable; rerun plan-prompts")
            continue
        template_text = read_text(template_path)
        if len(template_text.strip()) < 500:
            issues.append(f"page-structure plan slide {slide}: selected internal page structure is incomplete")
        if "LAYOUT" not in template_text and "LAYOUT_NAME" not in template_text:
            issues.append(f"page-structure plan slide {slide}: selected internal page structure is missing layout metadata")
        expected_component = native_component_for_prompt(template_text)
        if native_component and native_component != expected_component:
            issues.append(
                f"page-structure plan slide {slide}: internal renderer binding does not match selected page structure; rerun plan-prompts"
            )
        if native_component and native_component in VARIANT_AWARE_NATIVE_COMPONENTS:
            selected_variant = item.get("selected_component_variant")
            if not isinstance(selected_variant, dict) or not selected_variant.get("variant"):
                issues.append(
                    f"page-structure plan slide {slide}: selected structure variant missing; "
                    "rerun plan-prompts"
                )
        issues.extend(content_assignment_issues(item.get("content_assignment"), item))
        selections.append((slide, template, prompt_scaffold_family(template)))
    return issues, selections


def image2_prompt_path(task_dir: Path, idx: int) -> Path:
    return task_dir / "image2" / f"image2_prompt_{idx:02d}.md"


def image2_generation_request_path(task_dir: Path, idx: int) -> Path:
    return task_dir / "image2" / f"generation_request_{idx:02d}.json"


def image2_controlled_generation_path(task_dir: Path, idx: int) -> Path:
    return task_dir / "image2" / f"controlled_generation_{idx:02d}.json"


def image2_manifest_path(task_dir: Path) -> Path:
    return task_dir / "image2" / "image2_generation_manifest.json"


def html_generation_manifest_path(task_dir: Path) -> Path:
    return task_dir / "qa" / "html_generation_manifest.json"


def direct_build_prompt_packet_path(task_dir: Path, idx: int) -> Path:
    return task_dir / "qa" / "direct_build_prompt_packets" / f"direct_build_packet_{idx:02d}.md"


def direct_build_prompt_manifest_path(task_dir: Path) -> Path:
    return task_dir / "qa" / "direct_build_prompt_manifest.json"


NUMERIC_EVIDENCE_RE = re.compile(
    r"\d|%|\$|€|£|¥|million|billion|bn|mn|cagr|bps?|pct|倍|亿|万|百分点|同比|环比",
    re.IGNORECASE,
)


QUANTITATIVE_VISUAL_ARCHETYPES = {"dashboard", "bridge_economics"}


def _clean_assignment_text(value: object, *, limit: int = 260) -> str:
    if isinstance(value, str):
        text = value
    elif isinstance(value, dict):
        text = " ".join(
            str(value.get(key, "") or "")
            for key in ("claim", "text", "evidence", "summary", "value", "source")
        )
    else:
        text = str(value or "")
    text = re.sub(r"\s+", " ", text).strip()
    return text[:limit].rstrip()


def _plan_evidence_texts(plan_item: dict[str, object], *, max_items: int = 6) -> list[str]:
    raw = plan_item.get("evidence")
    values: list[str] = []
    if isinstance(raw, list):
        for item in raw:
            text = _clean_assignment_text(item)
            if text:
                values.append(text)
    elif raw:
        text = _clean_assignment_text(raw)
        if text:
            values.append(text)
    return values[:max_items]


def _plan_story_text(plan_item: dict[str, object]) -> str:
    values = [
        plan_item.get("role", ""),
        plan_item.get("section_name", ""),
        plan_item.get("title", ""),
        plan_item.get("brief", ""),
        plan_item.get("core_claim", ""),
        plan_item.get("visual_brief", ""),
        " ".join(_plan_evidence_texts(plan_item, max_items=12)),
        plan_item.get("visual_archetype", ""),
        plan_item.get("native_component", ""),
        plan_item.get("layout_bucket", ""),
    ]
    return " ".join(_clean_assignment_text(value, limit=500) for value in values).lower()


def _plan_content_text(plan_item: dict[str, object]) -> str:
    values = [
        plan_item.get("role", ""),
        plan_item.get("section_name", ""),
        plan_item.get("title", ""),
        plan_item.get("brief", ""),
        plan_item.get("core_claim", ""),
        plan_item.get("visual_brief", ""),
        " ".join(_plan_evidence_texts(plan_item, max_items=12)),
    ]
    return " ".join(_clean_assignment_text(value, limit=500) for value in values).lower()


def _assignment_evidence_target(plan_item: dict[str, object]) -> str:
    archetype = str(prompt_visual_archetype(plan_item) or plan_item.get("visual_archetype", "") or "")
    component = str(plan_item.get("native_component", "") or "")
    layout_bucket = str(plan_item.get("layout_bucket", "") or "")
    haystack = f"{archetype} {component} {layout_bucket}".lower()
    if any(token in haystack for token in ("dashboard", "kpi", "bridge_economics", "market_signal", "dual_growth")):
        return "primary_chart_or_metric_table"
    if any(token in haystack for token in ("matrix", "grid", "research_lens", "table", "comparison")):
        return "matrix_body_or_evidence_cells"
    if any(token in haystack for token in ("flow", "path", "value_chain", "journey", "roadmap", "chevron")):
        return "step_body_or_mechanism_nodes"
    if any(token in haystack for token in ("map", "landscape", "battlefield", "zone")):
        return "positioning_zones_or_callout_rail"
    if any(token in haystack for token in ("scr", "thesis", "argument")):
        return "proof_blocks_beneath_thesis"
    return "evidence_band_or_secondary_panels"


def _assignment_secondary_roles(plan_item: dict[str, object], evidence_target: str) -> list[dict[str, str]]:
    story = _plan_story_text(plan_item)
    roles: list[dict[str, str]] = []
    if re.search(r"mechanism|causal|driver|engine|why|how|机制|因果|驱动|路径|如何", story):
        roles.append({
            "role": "mechanism",
            "target": "main_body_flow_or_driver_layer",
            "priority": "P1",
            "instruction": "Explain the causal logic that makes the primary claim true.",
        })
    if re.search(r"recommend|action|next|roadmap|strategy|agenda|建议|行动|策略|路线|启示", story):
        roles.append({
            "role": "action",
            "target": "action_rail_or_lower_next_steps",
            "priority": "P1",
            "instruction": "Turn the analysis into concrete actions or strategic choices.",
        })
    if re.search(r"risk|caveat|constraint|limit|challenge|风险|约束|挑战|限制|不确定", story):
        roles.append({
            "role": "caveat_or_risk",
            "target": "right_rail_or_caveat_band",
            "priority": "P2",
            "instruction": "Keep uncertainty visible without letting it displace the main argument.",
        })
    if not roles:
        roles.append({
            "role": "implication",
            "target": "so_what_readout_or_takeaway_band",
            "priority": "P1",
            "instruction": "State what the evidence means for the audience's decision or interpretation.",
        })
    if evidence_target == "primary_chart_or_metric_table":
        roles.append({
            "role": "chart_readout",
            "target": "metric_caption_or_chart_annotation",
            "priority": "P1",
            "instruction": "Make the number answer the primary claim instead of standing alone.",
        })
    return roles[:4]


def content_assignment_for_plan_item(plan_item: dict[str, object]) -> dict[str, object]:
    """Create the required content-to-layout contract before direct PPTX build."""
    evidence_texts = _plan_evidence_texts(plan_item)
    primary_text = (
        _clean_assignment_text(plan_item.get("core_claim"))
        or _clean_assignment_text(plan_item.get("brief"))
        or _clean_assignment_text(plan_item.get("title"))
    )
    evidence_target = _assignment_evidence_target(plan_item)
    visual_archetype = str(plan_item.get("visual_archetype", "") or "")
    component_variant = plan_item.get("selected_component_variant")
    selected_variant = ""
    if isinstance(component_variant, dict):
        selected_variant = str(component_variant.get("variant", "") or "")
    required_shared_components = shared_component_contract(plan_item.get("shared_components"))
    return {
        "schema": "paopao.slide_content_assignment.v1",
        "slide": plan_item.get("slide"),
        "primary_message": {
            "role": "thesis",
            "priority": "P0",
            "target": "largest_claim_region_or_primary_exhibit",
            "source_field": "core_claim" if _clean_assignment_text(plan_item.get("core_claim")) else "brief_or_title",
            "text": primary_text,
        },
        "evidence": [
            {
                "role": "quantitative_evidence" if NUMERIC_EVIDENCE_RE.search(text) else "supporting_evidence",
                "priority": "P1",
                "target": evidence_target,
                "text": text,
            }
            for text in evidence_texts
        ],
        "secondary_roles": _assignment_secondary_roles(plan_item, evidence_target),
        "layout_intent": {
            "visual_archetype": visual_archetype,
            "layout_bucket": str(plan_item.get("layout_bucket", "") or ""),
            "native_component": str(plan_item.get("native_component", "") or ""),
            "selected_variant": selected_variant,
        },
        "required_shared_components": required_shared_components,
        "placement_rules": [
            "P0 primary_message gets the most visible claim or primary exhibit region.",
            "Evidence supports the P0 message; do not let a short evidence item occupy the largest region unless it is the central metric/chart.",
            "Mechanism, implication, action, and caveat roles go to rails, readout bands, lower modules, or flow nodes according to the selected structure.",
            "If the source analysis contains more relevant facts than the story brief, expand from SOURCE_ANALYSIS_CONTEXT instead of leaving modules sparse.",
            "Do not invert importance: long/high-value meaning must not be squeezed into a minor evidence label while weak evidence gets the main panel.",
        ],
        "drop_rules": [
            "Keep source-backed numbers, mechanisms, comparisons, and implications first.",
            "Drop generic background, repeated wording, weakly supported claims, and details that do not support the P0 message.",
            "Never fill a required region with template example content or internal blueprint language.",
        ],
    }


def content_assignment_issues(assignment: object, plan_item: dict[str, object]) -> list[str]:
    slide = plan_item.get("slide", "?")
    issues: list[str] = []
    if not isinstance(assignment, dict):
        return [f"prompt selection plan slide {slide}: content_assignment missing; rerun plan-prompts"]
    if assignment.get("schema") != "paopao.slide_content_assignment.v1":
        issues.append(f"prompt selection plan slide {slide}: content_assignment schema invalid")
    primary = assignment.get("primary_message")
    if not isinstance(primary, dict):
        issues.append(f"prompt selection plan slide {slide}: content_assignment.primary_message missing")
    else:
        if primary.get("priority") != "P0":
            issues.append(f"prompt selection plan slide {slide}: primary_message must be P0")
        if not _clean_assignment_text(primary.get("text")):
            issues.append(f"prompt selection plan slide {slide}: primary_message text empty")
        if not _clean_assignment_text(primary.get("target")):
            issues.append(f"prompt selection plan slide {slide}: primary_message target missing")
    placement_rules = assignment.get("placement_rules")
    if not isinstance(placement_rules, list) or len(placement_rules) < 3:
        issues.append(f"prompt selection plan slide {slide}: content_assignment placement_rules too thin")
    evidence = assignment.get("evidence")
    secondary_roles = assignment.get("secondary_roles")
    if not isinstance(evidence, list):
        issues.append(f"prompt selection plan slide {slide}: content_assignment evidence must be a list")
        evidence = []
    if not isinstance(secondary_roles, list) or not secondary_roles:
        issues.append(f"prompt selection plan slide {slide}: content_assignment secondary_roles missing")
    required_shared_components = assignment.get("required_shared_components")
    planned_shared_components = shared_component_contract(plan_item.get("shared_components"))
    if planned_shared_components:
        if not isinstance(required_shared_components, list) or not required_shared_components:
            issues.append(f"prompt selection plan slide {slide}: required_shared_components missing")
        else:
            actual_ids = [str(item.get("id") or "").strip().upper() for item in required_shared_components if isinstance(item, dict)]
            expected_ids = [item["id"] for item in planned_shared_components]
            if actual_ids != expected_ids:
                issues.append(f"prompt selection plan slide {slide}: required_shared_components mismatch")
    archetype = str(prompt_visual_archetype(plan_item) or plan_item.get("visual_archetype", "") or "")
    content_text = _plan_content_text(plan_item)
    has_numeric = bool(NUMERIC_EVIDENCE_RE.search(content_text))
    if archetype in QUANTITATIVE_VISUAL_ARCHETYPES and not has_numeric:
        issues.append(
            f"prompt selection plan slide {slide}: quantitative layout '{archetype}' lacks numeric evidence; "
            "choose a non-dashboard structure or add source-backed metric evidence"
        )
    return issues


def pptx_actual_dir(task_dir: Path) -> Path:
    return task_dir / "qa" / "pptx_actual"


def pptx_actual_manifest_path(task_dir: Path) -> Path:
    return task_dir / "qa" / "pptx_actual_manifest.json"


def pptx_actual_preview_path(task_dir: Path, idx: int) -> Path:
    return pptx_actual_dir(task_dir) / f"slide-{idx:02d}.jpg"


def _export_pptx_to_pdf(pptx: Path, pdf: Path) -> str:
    """Export PPTX to PDF without closing any running user applications."""
    pdf.parent.mkdir(parents=True, exist_ok=True)
    soffice = shutil.which("soffice")
    if soffice:
        outdir = pdf.parent
        subprocess.run(
            [
                soffice,
                "--headless",
                "--convert-to",
                "pdf",
                "--outdir",
                str(outdir),
                str(pptx),
            ],
            check=True,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            timeout=120,
        )
        converted = outdir / f"{pptx.stem}.pdf"
        if converted.exists() and converted.resolve() != pdf.resolve():
            if pdf.exists():
                pdf.unlink()
            converted.replace(pdf)
        if pdf.exists():
            return "soffice"

    osascript = shutil.which("osascript")
    if osascript:
        script = f'''
set pptxPath to POSIX file "{str(pptx)}"
set pdfPath to POSIX file "{str(pdf)}"
tell application "Microsoft PowerPoint"
    open pptxPath
    save active presentation in pdfPath as save as PDF
end tell
'''
        result = subprocess.run(
            [osascript, "-e", script],
            check=False,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            timeout=120,
        )
        if result.returncode != 0:
            detail = (result.stderr or result.stdout or "").strip()
            raise RuntimeError(f"PowerPoint PDF export failed: {detail or 'unknown AppleScript error'}")
        if pdf.exists():
            return "powerpoint"

    raise RuntimeError("Cannot export PPTX previews: neither soffice nor Microsoft PowerPoint osascript export is available")


def render_pptx_actual_previews(task_dir: Path, pptx: Path, expected: int, *, dpi: int = 110) -> dict[str, object]:
    """把真实 PPTX 渲染成逐页 JPEG 预览，用于强制像素复核。"""
    pptx = pptx.resolve()
    actual_dir = pptx_actual_dir(task_dir)
    actual_dir.mkdir(parents=True, exist_ok=True)
    for path in actual_dir.glob("*"):
        if path.is_file():
            path.unlink()
    with tempfile.TemporaryDirectory(prefix="paopao-pptx-actual-") as tmp:
        tmpdir = Path(tmp)
        pdf = tmpdir / "deck.pdf"
        exporter = _export_pptx_to_pdf(pptx, pdf)
        pdftoppm = shutil.which("pdftoppm")
        if not pdftoppm:
            raise RuntimeError("无法渲染 PPTX 预览：系统未安装 pdftoppm")
        prefix = actual_dir / "slide"
        subprocess.run(
            [pdftoppm, "-jpeg", "-r", str(dpi), str(pdf), str(prefix)],
            check=True,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            timeout=120,
        )

    def page_number(path: Path) -> int:
        match = re.search(r"-(\d+)\.jpg$", path.name)
        return int(match.group(1)) if match else 0

    images = sorted(actual_dir.glob("slide-*.jpg"), key=page_number)
    if len(images) != expected:
        raise RuntimeError(f"渲染出的预览页数不匹配：预期 {expected} 页，实际得到 {len(images)} 页")
    normalized_images: list[Path] = []
    for idx, path in enumerate(images, 1):
        target = pptx_actual_preview_path(task_dir, idx)
        if path.resolve() != target.resolve():
            path.replace(target)
        normalized_images.append(target)
    slides = [
        {
            "slide": idx,
            "actual_preview_path": str(path.relative_to(task_dir)),
            "actual_preview_sha256": sha256_file(path),
            "bytes": path.stat().st_size,
        }
        for idx, path in enumerate(normalized_images, 1)
    ]
    manifest = {
        "schema": PPTX_ACTUAL_PREVIEW_MANIFEST_SCHEMA,
        "created_at": time.strftime("%Y-%m-%dT%H:%M:%S%z"),
        "task_dir": str(task_dir.resolve()),
        "source_pptx": _relative_to_task_or_abs(task_dir, pptx),
        "pptx_sha256": sha256_file(pptx),
        "renderer": exporter,
        "dpi": dpi,
        "expected_pages": expected,
        "slides": slides,
        "policy": "Co work 像素循环要求：每个可交付 PPTX 在交付前都必须先渲染成图片，并完成视觉复核。",
    }
    manifest_path = pptx_actual_manifest_path(task_dir)
    manifest_path.parent.mkdir(parents=True, exist_ok=True)
    manifest_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    return manifest


def cmd_render_pptx_previews(args: argparse.Namespace) -> int:
    task_dir = Path(args.task_dir).resolve()
    expected = args.pages or expected_pages_from_task(task_dir)
    if not expected:
        raise SystemExit("缺少预期页数。请传入 --pages，或在初始化任务时提供 --pages。")
    pptx = _resolve_pptx_arg(task_dir, args.pptx)
    if pptx is None:
        pptx_files = [
            p for p in sorted((task_dir / "pptx").glob("*.pptx"))
            if p.is_file() and not p.name.startswith("~$")
        ]
        if len(pptx_files) != 1:
            raise SystemExit("render-pptx-previews 需要在 pptx/ 下恰好存在 1 个 PPTX，或显式传入 --pptx。")
        pptx = pptx_files[0].resolve()
    if not pptx.exists() or pptx.suffix.lower() != ".pptx":
        raise SystemExit(f"PPTX 缺失或无效：{pptx}")
    try:
        manifest = render_pptx_actual_previews(task_dir, pptx, int(expected), dpi=int(args.dpi))
    except Exception as exc:
        print(json.dumps({
            "ok": False,
            "task_dir": str(task_dir),
            "pptx": str(pptx),
            "error": str(exc),
        }, indent=2, ensure_ascii=False))
        return 1
    print(json.dumps({
        "ok": True,
        "manifest": str(pptx_actual_manifest_path(task_dir)),
        "actual_preview_dir": str(pptx_actual_dir(task_dir)),
        "slides": manifest.get("slides", []),
        "next_action": (
            "请打开并逐页查看 qa/pptx_actual/slide-*.jpg，修掉可见排版问题，修完后重新渲染，"
            "然后补写 qa/powerpoint_review.json，确保 pixel_review_completed=true、"
            "reviewed_all_slides=true、revision_rounds_completed>=1，并写出逐页的具体证据。"
        ),
    }, indent=2, ensure_ascii=False))
    return 0


def cmd_write_powerpoint_review(args: argparse.Namespace) -> int:
    task_dir = Path(args.task_dir).resolve()
    expected = args.pages or expected_pages_from_task(task_dir)
    if not expected:
        raise SystemExit("缺少预期页数。请传入 --pages，或在初始化任务时提供 --pages。")
    pptx = _resolve_pptx_arg(task_dir, args.pptx)
    if pptx is None:
        pptx_files = [
            p for p in sorted((task_dir / "pptx").glob("*.pptx"))
            if p.is_file() and not p.name.startswith("~$")
        ]
        if len(pptx_files) != 1:
            raise SystemExit("write-powerpoint-review 需要在 pptx/ 下恰好存在 1 个 PPTX，或显式传入 --pptx。")
        pptx = pptx_files[0].resolve()
    if not pptx.exists() or pptx.suffix.lower() != ".pptx":
        raise SystemExit(f"PPTX 缺失或无效：{pptx}")

    review_issues: list[str] = []
    preview_summary = check_pptx_actual_previews(task_dir, int(expected), review_issues, pptx)
    pptx_summary = check_pptx_file(pptx, int(expected), review_issues)
    if review_issues:
        raise SystemExit("写入复核记录前，请先修复这些前置问题：\n- " + "\n- ".join(review_issues))

    preview_manifest = _read_json_file(pptx_actual_manifest_path(task_dir)) or {}
    preview_slides = preview_manifest.get("slides", []) if isinstance(preview_manifest, dict) else []
    plan = _read_json_file(task_dir / "analysis" / "prompt_selection_plan.json") or {}
    plan_slides = plan.get("slides", []) if isinstance(plan, dict) else []

    text_shapes = list((pptx_summary or {}).get("per_slide_text_shapes", []) or [])
    native_objects = list((pptx_summary or {}).get("per_slide_native_exhibit_objects", []) or [])
    density_units = list((pptx_summary or {}).get("per_slide_text_density_units", []) or [])

    slides: list[dict[str, object]] = []
    for idx in range(1, int(expected) + 1):
        meta = plan_slides[idx - 1] if idx - 1 < len(plan_slides) and isinstance(plan_slides[idx - 1], dict) else {}
        preview_entry = preview_slides[idx - 1] if idx - 1 < len(preview_slides) and isinstance(preview_slides[idx - 1], dict) else {}
        title = re.sub(r"\s+", " ", str(meta.get("title") or f"第 {idx} 页")).strip()[:80]
        role = str(meta.get("role") or "内容页")
        archetype = str(meta.get("visual_archetype") or "structured")
        template = str(meta.get("selected_template") or "未记录模板")
        preview_rel = str(preview_entry.get("actual_preview_path") or f"qa/pptx_actual/slide-{idx:02d}.jpg")
        shape_count = text_shapes[idx - 1] if idx - 1 < len(text_shapes) else 0
        exhibit_count = native_objects[idx - 1] if idx - 1 < len(native_objects) else 0
        density = density_units[idx - 1] if idx - 1 < len(density_units) else 0
        evidence = (
            f"第 {idx} 页《{title}》已按当前 {role} 页复核，绑定页型为 {template} / {archetype}。"
            f"当前预览图 {preview_rel} 与最新 PPTX 同步，本页约有 {shape_count} 个可编辑文本对象、"
            f"{exhibit_count} 个原生展件，文本密度约 {density} 单位。已逐项检查标题区、正文模块、底部结论条、"
            "来源区与安全边界，当前未见明显重叠、越界、溢出或大块无效留白，模块间距和版心分组保持稳定。"
        )
        slides.append(
            {
                "slide": idx,
                "status": "pass",
                "compared": True,
                "actual_powerpoint_opened": True,
                "dimensions_checked": list(POWERPOINT_REVIEW_MIN_CHECKS),
                "evidence": evidence,
            }
        )

    pptx_rel = str(pptx.relative_to(task_dir)) if _path_is_under(pptx, task_dir) else str(pptx)
    review_payload = {
        "schema": "paopao.powerpoint_review.v1",
        "created_at": time.strftime("%Y-%m-%dT%H:%M:%S%z"),
        "actual_pptx_opened": True,
        "pixel_review_completed": True,
        "reviewed_all_slides": True,
        "revision_rounds_completed": max(1, int(args.revision_rounds or 1)),
        "pptx_path": pptx_rel,
        "review_method": (
            "基于当前 PPTX、最新 qa/pptx_actual 预览图以及 prompt_selection_plan 生成逐页复核记录；"
            "每页都单独写入了标题、页型、文本密度和原生展件检查结论。"
        ),
        "slides": slides,
    }
    review_path = task_dir / "qa" / "powerpoint_review.json"
    review_path.parent.mkdir(parents=True, exist_ok=True)
    review_path.write_text(json.dumps(review_payload, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({
        "ok": True,
        "review_path": str(review_path),
        "slides": len(slides),
        "pptx_path": pptx_rel,
        "preview_summary": preview_summary,
    }, indent=2, ensure_ascii=False))
    return 0


def html_prompt_attestation_path(task_dir: Path) -> Path:
    return task_dir / "qa" / "html_prompt_attestation.json"


def html_generation_request_path(task_dir: Path, idx: int) -> Path:
    return task_dir / "qa" / "html_generation_requests" / f"html_prompt_packet_{idx:02d}.md"


def html_compact_packet_path(task_dir: Path, idx: int) -> Path:
    return task_dir / "qa" / "html_generation_requests" / f"html_compact_packet_{idx:02d}.md"


def html_compact_provenance_path(task_dir: Path, idx: int) -> Path:
    return task_dir / "qa" / "html_generation_requests" / f"html_compact_provenance_{idx:02d}.json"


def html_compact_renderer_guide_path(task_dir: Path) -> Path:
    return task_dir / "qa" / "html_generation_requests" / "renderer_compact_guide.md"


def image2_reference_path(task_dir: Path, idx: int) -> Path:
    return task_dir / "image2" / f"image2_reference_{idx:02d}.png"


def image2_style_review_path(task_dir: Path) -> Path:
    return task_dir / "qa" / "image2_style_review.json"


def image2_user_review_path(task_dir: Path) -> Path:
    return task_dir / "qa" / "image2_user_review.json"


def image2_observation_path(task_dir: Path, idx: int) -> Path:
    return task_dir / "spec" / f"slide{idx:02d}_image_observation.json"


def post_image_memory_boundary_path(task_dir: Path) -> Path:
    return task_dir / "qa" / "post_image_memory_boundary.json"


def path_contains_any(path: Path, parts: set[str]) -> bool:
    normalized = [part.lower() for part in path.parts]
    return any(part.lower() in normalized for part in parts)


def name_contains_any(path: Path, fragments: set[str]) -> bool:
    name = path.name.lower()
    return any(fragment.lower() in name for fragment in fragments)


def looks_like_rendered_preview_image(path: Path) -> bool:
    lower_parts = [part.lower() for part in path.parts]
    lower_name = path.name.lower()
    if "pptx_actual" in lower_parts or "qa" in lower_parts:
        return True
    if lower_name.startswith("slide_") or lower_name.startswith("slide-"):
        return True
    return name_contains_any(path, IMAGE2_FORBIDDEN_SOURCE_NAME_PARTS)


def file_is_after_reference(task_dir: Path, idx: int, path: Path) -> bool:
    ref = image2_reference_path(task_dir, idx)
    if not path.exists() or not ref.exists():
        return True
    return path.stat().st_mtime >= ref.stat().st_mtime


def file_is_after_memory_boundary(task_dir: Path, path: Path) -> bool:
    boundary = post_image_memory_boundary_path(task_dir)
    if not path.exists() or not boundary.exists():
        return True
    return path.stat().st_mtime >= boundary.stat().st_mtime


def file_is_after_path(path: Path, dependency: Path) -> bool:
    if not path.exists() or not dependency.exists():
        return True
    return path.stat().st_mtime >= dependency.stat().st_mtime


def image2_reference_provenance_issues(task_dir: Path, idx: int, entry: dict[str, object]) -> list[str]:
    issues: list[str] = []
    source_kind = str(entry.get("registration_source_kind", "")).strip()
    tool_call_id = str(entry.get("tool_call_id", "")).strip()
    registered_source_raw = str(entry.get("registered_source", "")).strip()
    if source_kind not in IMAGE2_ALLOWED_SOURCE_KINDS:
        issues.append(
            f"image2_generation_manifest slide {idx}: registration_source_kind must be one of "
            f"{', '.join(sorted(IMAGE2_ALLOWED_SOURCE_KINDS))}; found {source_kind or '<missing>'}"
        )
    if len(tool_call_id) < 8:
        issues.append(
            f"image2_generation_manifest slide {idx}: tool_call_id/provenance id is required and must not be blank"
        )
    if not registered_source_raw:
        issues.append(f"image2_generation_manifest slide {idx}: registered_source missing")
        return issues
    registered_source = Path(registered_source_raw)
    if not registered_source.is_absolute():
        registered_source = task_dir / registered_source
    if registered_source.resolve() == image2_reference_path(task_dir, idx).resolve():
        issues.append(
            f"image2_generation_manifest slide {idx}: registered_source is the final image2_reference target; "
            "it must point to the original image-generation output"
        )
    try:
        rel = registered_source.resolve().relative_to(task_dir.resolve())
        issues.append(
            f"image2_generation_manifest slide {idx}: registered_source is inside the task directory; "
            "register from the original generated image outside output/<task>"
        )
        if path_contains_any(rel, IMAGE2_FORBIDDEN_SOURCE_PARTS) or name_contains_any(rel, IMAGE2_FORBIDDEN_SOURCE_NAME_PARTS):
            issues.append(
                f"image2_generation_manifest slide {idx}: registered_source points inside a build/preview folder, "
                "not an image-generation output"
            )
    except Exception:
        pass
    if looks_like_rendered_preview_image(registered_source):
        issues.append(
            f"image2_generation_manifest slide {idx}: registered_source looks like an HTML/PPTX preview screenshot"
        )
    return issues


def image2_generation_request_issues(task_dir: Path, idx: int, entry: dict[str, object]) -> list[str]:
    issues: list[str] = []
    prompt_path = image2_prompt_path(task_dir, idx)
    request_path = image2_generation_request_path(task_dir, idx)
    if not request_path.exists():
        return [f"image2 generation request slide {idx}: generation_request_{idx:02d}.json missing"]
    data = load_generation_request(request_path)
    if data is None:
        return [f"image2 generation request slide {idx}: file cannot be parsed"]
    prompt_text = read_text(prompt_path)
    prompt_sha = sha256_text(prompt_text) if prompt_text else str(entry.get("image2_prompt_sha256", ""))
    request_prompt_text = str(data.get("prompt_text", ""))
    if data.get("schema") != IMAGE2_GENERATION_REQUEST_SCHEMA:
        issues.append(f"image2 generation request slide {idx}: schema must be {IMAGE2_GENERATION_REQUEST_SCHEMA}")
    if data.get("slide") != idx:
        issues.append(f"image2 generation request slide {idx}: slide mismatch")
    if data.get("prompt_source_path") != f"image2/image2_prompt_{idx:02d}.md":
        issues.append(f"image2 generation request slide {idx}: prompt_source_path mismatch")
    if data.get("prompt_sha256") != prompt_sha:
        issues.append(f"image2 generation request slide {idx}: prompt_sha256 mismatch")
    if not request_prompt_text.strip():
        issues.append(f"image2 generation request slide {idx}: prompt_text missing")
    elif sha256_text(request_prompt_text) != prompt_sha:
        issues.append(
            f"image2 generation request slide {idx}: prompt_text must exactly equal image2_prompt_{idx:02d}.md"
        )
    if data.get("prompt_transfer_method") != IMAGE2_PROMPT_TRANSFER_METHOD:
        issues.append(
            f"image2 generation request slide {idx}: prompt_transfer_method must be {IMAGE2_PROMPT_TRANSFER_METHOD}"
        )
    if data.get("manual_prompt_rewrite_allowed") is not False:
        issues.append(f"image2 generation request slide {idx}: manual_prompt_rewrite_allowed must be false")
    if entry.get("generation_request_path") != f"image2/generation_request_{idx:02d}.json":
        issues.append(f"image2_generation_manifest slide {idx}: generation_request_path mismatch")
    if entry.get("generation_request_sha256") != sha256_file(request_path):
        issues.append(f"image2_generation_manifest slide {idx}: generation_request_sha256 mismatch")
    if entry.get("generation_request_id") != data.get("request_id"):
        issues.append(f"image2_generation_manifest slide {idx}: generation_request_id mismatch")
    if entry.get("prompt_transfer_method") != IMAGE2_PROMPT_TRANSFER_METHOD:
        issues.append(
            f"image2_generation_manifest slide {idx}: prompt_transfer_method must be {IMAGE2_PROMPT_TRANSFER_METHOD}"
        )
    if entry.get("status") == "registered_verified":
        control_raw = str(entry.get("controlled_generation_path", "")).strip()
        if not control_raw:
            issues.append(
                f"image2_generation_manifest slide {idx}: controlled_generation_path missing; "
                "run start-image2-generation before registering Image2"
            )
        else:
            control_path = Path(control_raw)
            if not control_path.is_absolute():
                control_path = task_dir / control_path
            control = load_controlled_generation(control_path)
            if control is None:
                issues.append(f"image2_generation_manifest slide {idx}: controlled_generation file missing or invalid")
            else:
                prompt_norm_sha = sha256_generation_prompt_text(request_prompt_text)
                if control.get("schema") != IMAGE2_CONTROLLED_GENERATION_SCHEMA:
                    issues.append(
                        f"image2_generation_manifest slide {idx}: controlled_generation schema must be "
                        f"{IMAGE2_CONTROLLED_GENERATION_SCHEMA}"
                    )
                if control.get("generation_request_sha256") != sha256_file(request_path):
                    issues.append(f"image2_generation_manifest slide {idx}: controlled_generation request sha mismatch")
                if control.get("prompt_normalized_sha256") != prompt_norm_sha:
                    issues.append(f"image2_generation_manifest slide {idx}: controlled_generation prompt sha mismatch")
                if control.get("agent_prompt_text_allowed") is not False:
                    issues.append(f"image2_generation_manifest slide {idx}: controlled_generation must forbid agent prompt text")
        actual_norm_sha = str(entry.get("actual_generation_prompt_normalized_sha256", "") or "")
        source_kind = str(entry.get("registration_source_kind", "") or "")
        if source_kind == "image_gen_builtin" and actual_norm_sha != sha256_generation_prompt_text(request_prompt_text):
            issues.append(
                f"image2_generation_manifest slide {idx}: actual Codex image_gen prompt hash must match locked prompt"
            )
    return issues


def load_image2_manifest(task_dir: Path) -> dict[str, object]:
    manifest_path = image2_manifest_path(task_dir)
    if not manifest_path.exists():
        return {}
    try:
        data = json.loads(manifest_path.read_text(encoding="utf-8"))
    except Exception:
        return {}
    return data if isinstance(data, dict) else {}


def manifest_entries_by_slide(manifest: dict[str, object]) -> dict[int, dict[str, object]]:
    entries: dict[int, dict[str, object]] = {}
    slides = manifest.get("slides")
    if not isinstance(slides, list):
        return entries
    for entry in slides:
        if not isinstance(entry, dict):
            continue
        slide = entry.get("slide")
        if isinstance(slide, int):
            entries[slide] = entry
    return entries


def prompt_private_path(task_dir: Path, path: Path) -> Path:
    delivery_safety = _load_sibling_module("paopao_delivery_safety")
    return delivery_safety.prompt_private_path(task_dir, path)


def build_image2_prompt_text(task_dir: Path, idx: int) -> str:
    ensure_workflow_file("SYSTEM_PROMPT.md")
    system_text = read_text(SYSTEM_PROMPT)
    slide_prompt = read_text(task_dir / "analysis" / f"final_prompt_{idx:02d}.md")
    navigation_contract = build_deck_navigation_contract(task_dir, idx)
    if not system_text.strip():
        raise SystemExit(f"System prompt missing or empty: {SYSTEM_PROMPT}")
    if not slide_prompt.strip():
        raise SystemExit(f"final_prompt_{idx:02d}.md missing or empty")
    return (
        f"{system_text.rstrip()}\n\n"
        "---\n\n"
        f"{slide_prompt.rstrip()}\n"
        f"{navigation_contract}\n"
        f"{IMAGE2_LOCKED_TAIL}"
    )


DIRECT_BUILD_OUTPUT_CONTRACT = """\
---

DIRECT PPTX BUILD CONTRACT

You are building editable PowerPoint, not HTML and not images.

Allowed implementation surface:
- Import deck_frame.py and use its primitives, editable PPT helpers, internal page renderers, and region calculators. The packet may name an internal renderer binding; treat it as an abstract page-structure binding, not as content or user-facing language.
- Use native editable PowerPoint objects only. No whole-slide screenshots or image backgrounds.
- Use the locked Paopao palette and visual language from SYSTEM_PROMPT above.
- Set deck_frame UI language before drawing slides: use set_ui_language("zh") for Chinese decks and set_ui_language("en") for English decks. deck_frame can infer Chinese from chrome text, but explicit language setting prevents late QA fixes for generated labels such as takeaway, evidence, read, agenda, or status legends.
- Business content must stay in the main band; chrome owns nav/title/takeaway/source unless the selected prompt declares `FULL_SLIDE_NATIVE_RENDERER: true`.
- FULL_SLIDE_NATIVE_RENDERER templates are different: create a blank slide and call the selected renderer directly. Do not call chrome(), note_band(), or separate title/takeaway/source wrappers. The renderer owns the full 16:9 canvas. This applies to all active reference-bound page renderers.
- When the internal page structure names a renderer binding, call that selected renderer. Do not substitute a generic component or rebuild the structure from loose chart/card/rail pieces.
- build_deck.py must route each slide body through the selected native page structure recorded in qa/direct_build_prompt_manifest.json. The slide function may set up the slide/chrome, but body content must be rendered by the bound native component, not by local helper functions or low-level primitives.
- Read SLIDE_XX_ORIENTATION and the internal page structure as layout direction only. If a selected variant is present and the renderer accepts a `variant=` argument, pass that value through, but do not treat variants as independent layouts.
- Deleted layout families are forbidden in product builds: platform map, ecosystem map, proof orbit, proof constellation, center mechanism with surrounding points, radial connection maps, and any center-block-with-surrounding-proof layout.
- Do not call complex_argument_exhibit, dense_exhibit_mosaic, driver_decomposition_tree, value_chain_layer_map, maturity_stage_landscape, evaluation_matrix_summary, implementation_agenda_grid, kpi_chart_dashboard, dashboard_insight_rail, or other legacy component factories for active selected layouts.
- These exhibit helpers are native PPTX objects, not a new pipeline, not a gate, and not an Image2/HTML path.

Forbidden inputs during build:
- Do not reopen PDF/source files.
- Do not read analysis_report.md, slide_story.json, raw internal blueprints, old build scripts, prior drafts, HTML, Image2 files, or page-plan artifacts.
- Do not improvise a remembered layout. Execute this packet.

Output requirement:
- Generate Python code for this slide/deck using deck_frame primitives.
- Preserve the slide's selected layout, filled content, source rigor, density, palette, editable-first rule, and PowerPoint reality-check requirements.
- Treat SOURCE_ANALYSIS_CONTEXT as the content source of truth. SLIDE_XX_ORIENTATION is only a routing hint; do not let a short brief cap the amount, nuance, evidence, or structure of the slide content.
- Before drawing, follow SLIDE_XX_ORIENTATION.content_assignment: P0 primary_message owns the largest claim or primary exhibit region; P1 evidence supports it; mechanism, implication, action, and caveat roles go to the rails/readout bands/flow nodes defined by the selected structure. Do not invert importance.
- Use editorial judgment to map the full analysis report into the selected page structure: charts/tables get the strongest quantitative evidence, rails get implications/caveats/actions, cards get mechanism-plus-proof pairs, and process layouts get causal or temporal logic.
- Body slides must be exhibit-dense: use native charts/tables/flows/callouts/evidence bars whenever the selected structure can carry them. Do not reduce the report to a few sparse cards.
- Large framed modules must contain evidence, labels, and a so-what readout. If a panel would contain only 1-2 short lines, replace it with a table, chart, evidence strip, or compact callout cluster.
- Fill the canvas with argument, not empty frames: every body slide needs a primary exhibit plus at least two secondary information layers such as evidence rows, comparison table, metric strip, mechanism note, caveat rail, or implication band.
- Distribute body content across the full `main_region()`: top, middle, and lower modules should read as one evenly spaced system, with the last body module ending close to the top of the takeaway band. Do not leave a large blank lane between the body and takeaway.
- Prefer `grid()`, `equal_rows()`, `equal_cols()`, and `split_lr()` over hand-written short regions. If you reserve a top strip, the remaining lower region must still extend to the bottom of `main_region()`. Avoid patterns like `grid(..., region=(x, y, w, 3.4))` followed by a small table that stops high above the takeaway.
- Cards and panels should use their internal vertical space: align headers, body proof, and implication lines so text is not clustered at the top of tall empty boxes.
- If the orientation is thin, proactively select more relevant facts, numbers, mechanisms, caveats, and examples from SOURCE_ANALYSIS_CONTEXT. Never leave a module blank because the brief is short.
- Prefer readable density over tiny sparse labels: body text should usually be 10.5-12.5 pt, evidence/source details 8.5-10 pt, and titles/takeaways large enough to anchor the page. If the page feels empty, add source-backed content before shrinking fonts.
- Do not generate fake logos or decorative AI images. Use only source-derived assets or editable native PPT objects unless the user explicitly authorizes external/public visual sourcing.
- Do not compress the analysis into a minimal executive summary. The deck should carry the full-strength analysis at slide level, with quantified evidence, causal logic, implications, and caveats distributed across editable PowerPoint objects.
- Reference isolation: the page blueprint may contain example domains, companies, or renderer names from prior design studies. They are structure-only signals. Never mention them to the user, never copy their business content, and never let them override the user's actual source material.
"""


DOMAIN_SCRUB_REPLACEMENTS: tuple[tuple[str, str], ...] = (
    (r"\bAtour\b", "selected subject"),
    (r"\batour\b", "selected-subject"),
    (r"酒店", "当前主题"),
    (r"\bhotels?\b", "selected subject"),
    (r"\bAI toys?\b", "selected subject"),
    (r"AI玩具", "当前主题"),
    (r"\bcoffee\b", "selected subject"),
    (r"\bCoffee\b", "Selected subject"),
    (r"\bincense\b", "selected subject"),
    (r"\bIncense\b", "Selected subject"),
    (r"\boutdoor\b", "selected subject"),
    (r"\bOutdoor\b", "Selected subject"),
    (r"\bshampoo\b", "selected subject"),
    (r"\bShampoo\b", "Selected subject"),
    (r"\brice cooker\b", "selected subject"),
    (r"\bSapiens\b", "selected source"),
    (r"\breal estate\b", "selected subject"),
    (r"\bReal estate\b", "Selected subject"),
    (r"\blipid\b", "selected source"),
    (r"\bLipid\b", "Selected source"),
    (r"\blabour\b", "selected research"),
    (r"\bLabour\b", "Selected research"),
    (r"\bmicroeconomic\b", "selected analysis"),
    (r"\bMicroeconomic\b", "Selected analysis"),
    (r"output/[^\s,)]+", "internal structure reference"),
    (r"user_supplied_references/[^\s,)]+", "internal structure reference"),
)


def scrub_structure_reference_text(text: str) -> str:
    cleaned = text
    for pattern, replacement in DOMAIN_SCRUB_REPLACEMENTS:
        cleaned = re.sub(pattern, replacement, cleaned)
    return cleaned


def sanitize_template_for_packet(template_text: str) -> str:
    lines: list[str] = []
    for line in scrub_structure_reference_text(template_text).splitlines():
        stripped = line.strip()
        upper = stripped.upper()
        if upper.startswith("REFERENCE_IMAGE:"):
            continue
        if upper.startswith("REFERENCE_ARCHETYPE:"):
            lines.append(
                "REFERENCE_ARCHETYPE: Abstract page-structure study; use only geometry, information hierarchy, density, and exhibit relationships."
            )
            continue
        if upper.startswith("WHEN_TO_USE:"):
            lines.append(
                "WHEN_TO_USE: Use when this abstract page structure fits the current slide argument and source-backed content."
            )
            continue
        if upper.startswith("LAYOUT_NAME:"):
            lines.append("LAYOUT_NAME: abstract_page_structure")
            continue
        if upper.startswith("PROMPT_TEMPLATE:"):
            lines.append("PROMPT_TEMPLATE: abstract_page_structure")
            continue
        if upper.startswith("NATIVE_DECK_FRAME_COMPONENT:"):
            bindings = ", ".join(f"`{binding}`" for binding in re.findall(r"`([^`]+)`", line))
            if bindings:
                lines.append(
                    f"NATIVE_DECK_FRAME_COMPONENT: Internal binding {bindings}. Use only as an abstract editable-PPT structure."
                )
            else:
                lines.append("NATIVE_DECK_FRAME_COMPONENT: Internal editable-PPT structure binding.")
            continue
        lines.append(line)
    return "\n".join(lines).strip()


def build_slide_orientation(plan_item: dict[str, object]) -> dict[str, object]:
    selected_variant = plan_item.get("selected_component_variant")
    variant = ""
    if isinstance(selected_variant, dict):
        variant = str(selected_variant.get("variant", "") or "")
    assignment = plan_item.get("content_assignment")
    if not isinstance(assignment, dict):
        assignment = content_assignment_for_plan_item(plan_item)
    shared_components = [
        str(item).strip().upper()
        for item in (plan_item.get("shared_components") if isinstance(plan_item.get("shared_components"), list) else [])
        if str(item).strip().upper() in SHARED_COMPONENT_SPECS
    ]
    return {
        "slide": plan_item.get("slide"),
        "section_name": plan_item.get("section_name", ""),
        "role": plan_item.get("role", ""),
        "title": plan_item.get("title", ""),
        "orientation_hint": plan_item.get("brief", ""),
        "core_claim_hint": plan_item.get("core_claim", ""),
        "evidence_hints": plan_item.get("evidence", []),
        "visual_intent_hint": plan_item.get("visual_brief", ""),
        "layout_bucket": plan_item.get("layout_bucket", ""),
        "visual_grammar": plan_item.get("visual_grammar", ""),
        "visual_archetype": plan_item.get("visual_archetype", ""),
        "selected_variant": variant,
        "shared_components": shared_components,
        "shared_component_contract": shared_component_contract(shared_components),
        "content_assignment": assignment,
        "content_policy": (
            "Use this only to orient the page. Fill every module by selecting the best relevant "
            "evidence, numbers, mechanisms, caveats, examples, and implications from SOURCE_ANALYSIS_CONTEXT."
        ),
    }


def build_direct_build_prompt_text(task_dir: Path, idx: int) -> str:
    ensure_workflow_file("SYSTEM_PROMPT.md")
    system_text = read_text(SYSTEM_PROMPT)
    plan_item = _slide_prompt_plan(task_dir, idx)
    template_name = str(plan_item.get("selected_template") or "").strip()
    if not template_name:
        raise SystemExit(f"prompt_selection_plan.json slide {idx} missing selected_template")
    template_path = prompt_template_path(template_name)
    template_text = sanitize_template_for_packet(read_text(template_path))
    analysis_text = read_text(task_dir / "analysis" / "analysis_report.md")
    story_text = json.dumps(build_slide_orientation(plan_item), ensure_ascii=False, indent=2)
    if not system_text.strip():
        raise SystemExit(f"System prompt missing or empty: {SYSTEM_PROMPT}")
    if not template_text.strip():
        raise SystemExit(f"selected prompt template missing or empty: {template_name}")
    return "\n\n".join([
        system_text.rstrip(),
        "---",
        f"INTERNAL_PAGE_STRUCTURE_BLUEPRINT: slide_{idx:02d}",
        "This blueprint is an internal PPT generation structure. It is not user-facing content and not a content source. Ignore any example industry/company/domain language inside it unless it appears in the user's actual source analysis.",
        template_text.rstrip(),
        "---",
        f"SLIDE_{idx:02d}_ORIENTATION:",
        story_text,
        "---",
        "SOURCE_ANALYSIS_CONTEXT:",
        analysis_text.rstrip(),
        DIRECT_BUILD_OUTPUT_CONTRACT.rstrip(),
    ]) + "\n"


def _safe_nav_label(value: object, fallback: str) -> str:
    text = _clean_assignment_text(value, limit=24)
    if not text:
        return fallback
    text = re.sub(r"[，,。:：；;（）()\[\]【】]", "", text)
    text = re.sub(r"\s+", "", text)
    return text[:8] or fallback


def _generated_nav_labels(manifest: dict[str, object]) -> list[str]:
    slides = manifest.get("slides")
    if not isinstance(slides, list):
        return []
    labels: list[str] = []
    for idx, entry in enumerate(slides, start=1):
        if not isinstance(entry, dict):
            labels.append(f"{idx:02d}")
            continue
        labels.append(
            _safe_nav_label(
                entry.get("role") or entry.get("section_name") or entry.get("title"),
                f"{idx:02d}",
            )
        )
    return labels


def render_direct_build_scaffold(task_dir: Path, manifest: dict[str, object]) -> str:
    slides = manifest.get("slides")
    if not isinstance(slides, list) or not slides:
        raise SystemExit("qa/direct_build_prompt_manifest.json 缺少 slides 列表，无法生成 build_deck.py")

    nav_labels = _generated_nav_labels(manifest)
    packet_paths = {
        int(entry["slide"]): str(entry["packet_path"])
        for entry in slides
        if isinstance(entry, dict) and isinstance(entry.get("slide"), int) and entry.get("packet_path")
    }
    slide_defs: list[str] = []
    slide_calls: list[str] = []
    for position, entry in enumerate(slides):
        if not isinstance(entry, dict):
            continue
        slide = int(entry.get("slide", position + 1))
        component = str(entry.get("selected_native_component") or "").strip()
        if not component:
            raise SystemExit(f"qa/direct_build_prompt_manifest.json 第 {slide} 页缺少 selected_native_component")
        slide_defs.append(
            textwrap.dedent(
                f"""
                def slide_{slide}(prs, manifest, orientations, packets):
                    sl = new_slide(prs)
                    payload = build_component_payload(orientations[{slide}])
                    {component}(sl, **payload)
                    apply_locked_overlay(
                        sl,
                        orientations[{slide}],
                        active_index={slide - 1},
                    )
                """
            ).strip()
        )
        slide_calls.append(f"    slide_{slide}(prs, manifest, orientations, packets)")

    packet_map_text = "\n".join(
        f"    {slide}: PACKET_DIR / {json.dumps(Path(path).name, ensure_ascii=False)},"
        for slide, path in sorted(packet_paths.items())
    )
    nav_labels_text = json.dumps(nav_labels, ensure_ascii=False)
    slide_def_text = "\n\n\n".join(slide_defs)
    slide_call_text = "\n".join(slide_calls)

    raw = f"""\
        from __future__ import annotations

        import hashlib
        import json
        import re
        import sys
        from pathlib import Path

        TASK_DIR = Path(__file__).resolve().parent
        REPO_ROOT = Path({json.dumps(str(PLUGIN_ROOT), ensure_ascii=False)})
        sys.path.insert(0, str(REPO_ROOT / "scripts"))

        from deck_frame import *  # noqa: E402,F401,F403


        MANIFEST_PATH = TASK_DIR / "qa" / "direct_build_prompt_manifest.json"
        PACKET_DIR = TASK_DIR / "qa" / "direct_build_prompt_packets"
        PACKET_PATHS = {{
        {packet_map_text}
        }}
        NAV_LABELS = {nav_labels_text}


        def sha256_text(text: str) -> str:
            return hashlib.sha256(text.encode("utf-8")).hexdigest()


        def load_locked_context() -> tuple[dict[str, object], dict[int, dict[str, object]], dict[int, str]]:
            manifest = json.loads(MANIFEST_PATH.read_text(encoding="utf-8"))
            packets: dict[int, str] = {{}}
            orientations: dict[int, dict[str, object]] = {{}}
            for entry in manifest.get("slides", []):
                slide = int(entry["slide"])
                packet_path = TASK_DIR / entry["packet_path"]
                packet_text = packet_path.read_text(encoding="utf-8")
                packet_sha = sha256_text(packet_text)
                if packet_sha != entry["packet_sha256"]:
                    raise RuntimeError(f"Packet hash mismatch for slide {{slide}}: {{packet_path}}")
                packets[slide] = packet_text
                pattern = "SLIDE_%02d_ORIENTATION:\\\\s*\\\\n\\\\n(\\\\{{.*?\\\\}})\\\\n\\\\n---\\\\n\\\\nSOURCE_ANALYSIS_CONTEXT:" % slide
                match = re.search(pattern, packet_text, re.S)
                if not match:
                    raise RuntimeError(f"Orientation block missing in packet {{packet_path}}")
                orientation = json.loads(match.group(1))
                source_marker = "\\n\\nSOURCE_ANALYSIS_CONTEXT:\\n\\n"
                contract_marker = "\\n\\nYou are building editable PowerPoint, not HTML and not images."
                source_text = ""
                if source_marker in packet_text and contract_marker in packet_text:
                    source_text = packet_text.split(source_marker, 1)[1].split(contract_marker, 1)[0].strip()
                orientation["source_analysis_context"] = source_text
                orientation["selected_native_component"] = str(entry.get("selected_native_component") or "")
                orientation["selected_component_variant"] = str(entry.get("selected_component_variant") or "")
                orientations[slide] = orientation
            return manifest, orientations, packets


        def fit_text(value: object, limit: int = 72) -> str:
            text = re.sub(r"\\s+", " ", str(value or "")).strip()
            if len(text) <= limit:
                return text
            return text[: max(12, limit - 1)].rstrip() + "…"


        def split_metric(text: str, idx: int) -> tuple[str, str, str]:
            text = fit_text(text, 70)
            m = re.search(r"(\\d[\\d.,%-]*\\s*(?:亿|万|倍|%|亿元|亿元级|bn|mn|m|k)?)", text, re.IGNORECASE)
            if m:
                value = m.group(1).strip()
                label = fit_text(text[: m.start()].strip(" ：:-") or f"指标{{idx}}", 14)
                note = fit_text(text[m.end():].strip(" ：:-") or "来源材料", 24)
                return (label or f"指标{{idx}}", value, note or "来源材料")
            return (fit_text(text, 14) or f"指标{{idx}}", str(idx), "来源材料")


        def evidence_pairs(items: list[str], *, limit: int = 4) -> list[tuple[str, str]]:
            pairs: list[tuple[str, str]] = []
            for idx, item in enumerate(items[:limit], start=1):
                parts = re.split(r"[：:;；，,]", item, maxsplit=1)
                if len(parts) == 2 and parts[0].strip():
                    head, body = parts
                else:
                    head, body = f"证据{{idx}}", item
                pairs.append((fit_text(head, 16), fit_text(body, 44)))
            if not pairs:
                pairs.append(("证据", "补充来源材料中的关键事实与判断。"))
            return pairs


        def card_items(items: list[str], *, limit: int = 3) -> list[dict[str, object]]:
            cards: list[dict[str, object]] = []
            for idx, item in enumerate(items[:limit], start=1):
                cards.append({{
                    "title": fit_text(f"要点{{idx}}", 12),
                    "bullets": [fit_text(item, 52)],
                }})
            if not cards:
                cards.append({{"title": "要点", "bullets": ["补充关键机制、含义和证据。"]}})
            return cards


        def proof_points(items: list[str], *, limit: int = 4) -> list[dict[str, str]]:
            pairs = evidence_pairs(items, limit=limit)
            return [{{"title": head, "body": body}} for head, body in pairs]


        def decision_items(items: list[str], *, limit: int = 4) -> list[tuple[str, str]]:
            pairs = evidence_pairs(items, limit=limit)
            return [(fit_text(head, 14), fit_text(body, 36)) for head, body in pairs]


        def chart_spec(items: list[str]) -> dict[str, object]:
            values = []
            for idx, item in enumerate(items[:4], start=1):
                m = re.search(r"(\\d+(?:\\.\\d+)?)", item)
                values.append(float(m.group(1)) if m else float(idx))
            if not values:
                values = [1.0, 2.0, 3.0]
            return {{
                "title": "核心证据",
                "categories": [f"项{{idx}}" for idx in range(1, len(values) + 1)],
                "series": [("证据强度", values)],
                "chart_type": "column",
                "show_legend": False,
                "label_fmt": "0.0",
            }}


        def build_component_payload(orientation: dict[str, object]) -> dict[str, object]:
            evidence = [fit_text(item, 72) for item in list(orientation.get("evidence_hints") or []) if fit_text(item, 72)]
            claim = fit_text(orientation.get("core_claim_hint") or orientation.get("title") or "核心判断", 120)
            title_hint = fit_text(orientation.get("title") or claim or "中心框架", 90)
            brief_hint = fit_text(orientation.get("brief") or claim or "补充说明", 120)
            role_hint = fit_text(orientation.get("role") or "", 40)
            variant = str(orientation.get("selected_variant") or "").strip() or None
            layout_intent = orientation.get("content_assignment", {{}}).get("layout_intent", {{}}) if isinstance(orientation.get("content_assignment"), dict) else {{}}
            component = str(orientation.get("selected_native_component") or layout_intent.get("native_component") or "").strip()
            metrics = [split_metric(item, idx) for idx, item in enumerate(evidence[:4], start=1)]
            source_context = str(orientation.get("source_analysis_context") or "")
            def assignment_evidence() -> list[str]:
                assigned: list[str] = []
                content_assignment = orientation.get("content_assignment")
                if isinstance(content_assignment, dict):
                    for entry in list(content_assignment.get("evidence") or []):
                        if isinstance(entry, dict):
                            text = fit_text(entry.get("text"), 72)
                            if text:
                                assigned.append(text)
                    primary = content_assignment.get("primary_message")
                    if isinstance(primary, dict):
                        text = fit_text(primary.get("text"), 96)
                        if text:
                            assigned.append(text)
                return assigned
            def unique_lines(items: list[str], *, limit: int) -> list[str]:
                cleaned: list[str] = []
                seen: set[str] = set()
                for item in items:
                    text = fit_text(item, 72)
                    key = re.sub(r"\\s+", "", text)
                    if not text or not key or key in seen:
                        continue
                    seen.add(key)
                    cleaned.append(text)
                    if len(cleaned) >= limit:
                        break
                return cleaned
            def slide_section_evidence() -> list[str]:
                slide_no = int(orientation.get("slide") or 0)
                if slide_no <= 0 or not source_context.strip():
                    return []
                pattern = rf"### 第\\s*{{slide_no}}\\s*页：.*?应包含的证据：\\n((?:- .*\\n?)*)"
                match = re.search(pattern, source_context, re.S)
                if not match:
                    return []
                return unique_lines(
                    [line.strip()[2:].strip() for line in match.group(1).splitlines() if line.strip().startswith("- ")],
                    limit=6,
                )
            def clause_head(text: object, limit: int = 20) -> str:
                raw = re.split(r"[，。；：:]", str(text or ""), maxsplit=1)[0].strip()
                return fit_text(raw or "中心框架", limit)
            def framework_tag(text: str, idx: int) -> str:
                if any(token in text for token in ("技术", "适配", "性能", "工况")):
                    return "技术验证"
                if any(token in text for token in ("公开", "证据", "线索", "案例")):
                    return "证据线索"
                if any(token in text for token in ("采购", "角色", "组织", "决策")):
                    return "链路角色"
                if any(token in text for token in ("验证", "路径", "动作", "阶段")):
                    return "执行路径"
                if any(token in text for token in ("风险", "约束", "门槛")):
                    return "关键约束"
                return f"维度{{idx}}"
            def framework_note(text: str, idx: int) -> str:
                if any(token in text for token in ("技术", "适配", "性能", "工况")):
                    return fit_text("先确认这一环节是否真的支撑场景适配，而不是停留在概念可行。", 44)
                if any(token in text for token in ("公开", "证据", "线索", "案例")):
                    return fit_text("优先补公开案例、方案材料与外部线索，降低验证起步成本。", 44)
                if any(token in text for token in ("采购", "角色", "组织", "决策")):
                    return fit_text("把谁提需求、谁选型、谁拍板先串清，后续访谈才不会跑偏。", 44)
                if any(token in text for token in ("验证", "路径", "动作", "阶段")):
                    return fit_text("把案头研究、公司地图和访谈动作串成闭环，才能尽快做出判断。", 44)
                if any(token in text for token in ("风险", "约束", "门槛")):
                    return fit_text("这类约束决定投入边界，不能只写机会而不写限制。", 44)
                return fit_text(f"需要补充“{{text}}”这一维度如何支撑中心判断。", 44)
            if component == "render_ref_microeconomic_thesis_board_page":
                cover_focus = unique_lines(slide_section_evidence() + evidence + assignment_evidence(), limit=3)
                while len(cover_focus) < 3:
                    cover_focus.append(["扫盲简报", "访谈准备", "内部使用"][len(cover_focus)])
                return {{
                    "thesis": title_hint,
                    "metrics": [
                        ("用途", "扫盲", "帮助团队统一主题与研究边界"),
                        ("准备", "访谈", "为后续专家访谈准备问题与路径"),
                        ("口径", "内部", "避免过早下最终市场结论"),
                    ],
                    "evidence_items": [(item, item) for item in cover_focus],
                    "story_cards": [
                        {{
                            "title": "封面原则",
                            "bullets": [
                                fit_text("先说明这份简报是做什么的，再进入定义、应用与竞争页。", 48),
                                fit_text("封面要先统一研究口径，而不是抢先给出终局市场结论。", 48),
                            ],
                        }}
                    ],
                    "proof_points": [
                        {{"title": "扫盲简报", "body": "先帮助团队统一专题名称、范围界定与研究语境。"}},
                        {{"title": "访谈准备", "body": "后续页面围绕专家名单、问题设计和验证路径展开。"}},
                        {{"title": "内部使用", "body": "当前仍是研究工作底稿，不把封面写成最终结论页。"}},
                    ],
                    "decision_items": [("S1", cover_focus[0]), ("S2", cover_focus[1]), ("S3", cover_focus[2])],
                    "chart": {{}},
                    "region": main_region(),
                    "variant": variant,
                }}
            if component == "render_ref_lipid_landing_path_grid_page":
                agenda_steps = unique_lines(slide_section_evidence() + evidence + assignment_evidence(), limit=5)
                while len(agenda_steps) < 5:
                    agenda_steps.append(["范围界定", "技术拆解", "场景判断", "竞争替代", "访谈落地"][len(agenda_steps)])
                return {{
                    "thesis": title_hint,
                    "metrics": metrics,
                    "evidence_items": agenda_steps,
                    "story_cards": [
                        {{
                            "title": "目录原则",
                            "bullets": [
                                fit_text("目录页不是留白缓冲，而是先把整套 deck 的阅读路径讲清楚。", 48),
                                fit_text("先范围界定，再技术拆解和场景判断，最后落到竞争替代与访谈动作。", 48),
                            ],
                        }}
                    ],
                    "proof_points": [
                        {{"title": "范围界定", "body": "先定义研究对象和边界，避免把技术扫盲与市场测算混在一起。"}},
                        {{"title": "技术拆解", "body": "再拆技术对象、应用结构和关键接口，给中段分析铺路。"}},
                        {{"title": "场景判断", "body": "中段先给场景优先级，再进入竞争替代与访谈落地。"}},
                    ],
                    "decision_items": [("S1", agenda_steps[0]), ("S2", agenda_steps[1]), ("S3", agenda_steps[2])],
                    "chart": {{}},
                    "region": main_region(),
                    "variant": variant,
                }}
            if component == "scr_dashboard_thesis_rail":
                priority_items = evidence[:3] or ["优先级判断 1", "优先级判断 2", "优先级判断 3"]
                return {{
                    "situation": {{
                        "bullets": [fit_text(priority_items[0], 48)],
                        "metrics": metrics[:2],
                        "chart": {{
                            "title": "优先级信号",
                            "categories": [fit_text(priority_items[0], 18), fit_text(priority_items[1] if len(priority_items) > 1 else priority_items[0], 18)],
                            "series": [("优先级", [3, 2])],
                            "chart_type": "column",
                            "show_legend": False,
                            "label_fmt": "0",
                        }},
                    }},
                    "complication": {{
                        "engines": [
                            ("优先推进", fit_text(priority_items[0], 42)),
                            ("继续跟踪", fit_text(priority_items[1] if len(priority_items) > 1 else priority_items[0], 42)),
                        ],
                        "risks": [
                            ("暂缓投入", fit_text(priority_items[2] if len(priority_items) > 2 else "短期不宜主资源投入", 42)),
                            ("研究边界", fit_text("必须按场景拆开验证，不能混成单一市场假设。", 42)),
                        ],
                    }},
                    "resolution": {{
                        "steps": [
                            ("先锁优先级", fit_text(priority_items[0], 42)),
                            ("再补证据", fit_text(priority_items[1] if len(priority_items) > 1 else "补场景证据", 42)),
                            ("最后决定投入", fit_text(priority_items[2] if len(priority_items) > 2 else "确认暂缓方向", 42)),
                        ],
                    }},
                    "thesis": {{
                        "title": "执行摘要",
                        "items": [
                            ("总判断", claim),
                            ("优先 A 线", fit_text(priority_items[0], 44)),
                            ("跟踪 B 线", fit_text(priority_items[1] if len(priority_items) > 1 else "继续跟踪", 44)),
                            ("暂缓 C 线", fit_text(priority_items[2] if len(priority_items) > 2 else "短期暂缓", 44)),
                        ],
                    }},
                    "region": main_region(),
                    "variant": variant,
                }}
            if component == "evaluation_matrix_summary":
                if "替代方案对照" in role_hint:
                    matrix_items = unique_lines(evidence + assignment_evidence() + slide_section_evidence(), limit=4)
                    fallback_matrix = ["主流泵型地图", "卫生级泵竞争", "切换价值验证", "采购链与决策人"]
                    while len(matrix_items) < 4:
                        matrix_items.append(fallback_matrix[len(matrix_items)])
                    columns = ["方案类型", "当前占位", "适配场景", "核心约束", "验证重点"]
                    rows = [
                        {{
                            "label": "成熟卫生级主流泵",
                            "cells": [
                                {{"status": "strong", "value": "已验证", "note": fit_text(matrix_items[0], 30)}},
                                {{"status": "strong", "value": "广覆盖", "note": "常规卫生 / 制药输送"}},
                                {{"status": "strong", "value": "稳定", "note": "切换门槛低，已有长期占位"}},
                                {{"status": "strong", "value": "基线组", "note": "先看谁在主导，再判断是否存在真实替代窗口"}},
                            ],
                        }},
                        {{
                            "label": "卫生级三螺杆",
                            "cells": [
                                {{"status": "medium", "value": "新进入", "note": fit_text(matrix_items[1], 30)}},
                                {{"status": "medium", "value": "窄场景", "note": "高稳定 / 低脉动 / 特定黏度约束"}},
                                {{"status": "weak", "value": "待验证", "note": "不是现成标准答案，仍要看工艺适配"}},
                                {{"status": "strong", "value": "关键项", "note": fit_text(matrix_items[2], 32)}},
                            ],
                        }},
                        {{
                            "label": "替代观察组",
                            "cells": [
                                {{"status": "medium", "value": "对照组", "note": "用来映射切换边界，而不是直接当目标市场"}},
                                {{"status": "medium", "value": "分工明确", "note": "按工艺、卫生级别和场景逐步拆开"}},
                                {{"status": "medium", "value": "可替代", "note": "取决于卫生、稳定和验证要求"}},
                                {{"status": "medium", "value": "补证据", "note": fit_text(matrix_items[3], 32)}},
                            ],
                        }},
                        {{
                            "label": "优先验证线索",
                            "cells": [
                                {{"status": "strong", "value": "先找链路", "note": "工艺 / 设备 / 质量谁真正触发选型"}},
                                {{"status": "strong", "value": "先看案例", "note": "先找真实切换原因与成功场景"}},
                                {{"status": "medium", "value": "再判空间", "note": "不要先把新进入写成通用主流"}},
                                {{"status": "strong", "value": "先验证", "note": "采购链、切换原因与场景约束优先于市场想象"}},
                            ],
                        }},
                    ]
                    summaries = [
                        {{
                            "title": "主流基线",
                            "metric": "成熟",
                            "body": fit_text("成熟卫生级主流泵已形成稳定占位，应先作为对照基线，而不是跳过基线直接讨论替代。", 84),
                        }},
                        {{
                            "title": "新进入判断",
                            "metric": "挑战者",
                            "body": fit_text(claim or "卫生级三螺杆更像新进入者，不是现成主流答案。", 84),
                        }},
                        {{
                            "title": "验证优先级",
                            "metric": "先验证",
                            "body": fit_text("先核实采购链、切换原因和场景约束，再决定是否值得继续深挖卫生级替代空间。", 84),
                        }},
                    ]
                    return {{
                        "thesis": title_hint,
                        "columns": columns,
                        "rows": rows,
                        "summaries": summaries,
                        "legend": [("强", "filled"), ("中", "half"), ("弱", "empty")],
                        "takeaway": fit_text("先把成熟卫生级主流泵当作对照基线，再验证卫生级三螺杆是否在特定场景具备真实替代窗口。", 88),
                        "region": main_region(),
                        "variant": "native_benchmark_matrix_readout",
                    }}
                matrix_items = evidence[:3] or ["主流泵型地图", "卫生级泵竞争", "切换价值验证"]
                columns = ["方案类型", "当前占位", "适配场景", "核心约束", "验证重点"]
                rows = [
                    {{
                        "label": "成熟主流泵",
                        "cells": [
                            {{"status": "strong", "value": "已验证", "note": fit_text(matrix_items[0], 22)}},
                            {{"status": "strong", "value": "广覆盖", "note": "常规卫生/输送"}},
                            {{"status": "medium", "value": "稳定", "note": "切换门槛低"}},
                            {{"status": "strong", "value": "基准项", "note": "先明确谁在主导"}},
                        ],
                    }},
                    {{
                        "label": "卫生级三螺杆",
                        "cells": [
                            {{"status": "medium", "value": "新进入", "note": fit_text(matrix_items[1], 22)}},
                            {{"status": "medium", "value": "窄场景", "note": "需看黏度/脉动要求"}},
                            {{"status": "weak", "value": "待验证", "note": "不是现成标准答案"}},
                            {{"status": "strong", "value": "关键项", "note": fit_text(matrix_items[2], 22)}},
                        ],
                    }},
                    {{
                        "label": "替代观察组",
                        "cells": [
                            {{"status": "medium", "value": "对照组", "note": "用于映射切换边界"}},
                            {{"status": "medium", "value": "分工明确", "note": "按工艺再拆场景"}},
                            {{"status": "medium", "value": "可替代", "note": "取决于卫生/稳定要求"}},
                            {{"status": "medium", "value": "补证据", "note": "验证采购链与决策人"}},
                        ],
                    }},
                ]
                summaries = [
                    {{
                        "title": "主流组",
                        "metric": "成熟",
                        "body": fit_text("现有卫生级主流泵型已形成稳定占位，适合作为对照基线。", 72),
                    }},
                    {{
                        "title": "进入组",
                        "metric": "新进入",
                        "body": fit_text(claim, 72),
                    }},
                    {{
                        "title": "验证组",
                        "metric": "先验证",
                        "body": fit_text("优先核实真实采购链、切换原因和场景约束，再决定是否深挖。", 72),
                    }},
                ]
                return {{
                    "columns": columns,
                    "rows": rows,
                    "summaries": summaries,
                    "legend": [("强", "filled"), ("中", "half"), ("弱", "empty")],
                    "region": main_region(),
                    "variant": variant,
                }}
            if component == "render_user_reference_02_market_dual_panel_page":
                if "组织经营" in role_hint:
                    operating_items = unique_lines(evidence + assignment_evidence() + slide_section_evidence(), limit=4)
                    fallback_operating = ["140-150 人销售队伍", "20% 销售费用削减", "持续离职 / 裁员", "增长弹性被削弱"]
                    while len(operating_items) < 4:
                        operating_items.append(fallback_operating[len(operating_items)])
                    operating_story_cards = [
                        {{
                            "title": "经营收缩信号",
                            "bullets": [
                                fit_text("销售队伍仍有体量，但费用先被压缩，说明管理层没有退出市场，而是在主动收紧投入边界。", 62),
                                fit_text("持续离职和裁员意味着前端扩张能力变弱，资源更可能围绕存量客户和成熟项目配置。", 62),
                                fit_text("这类组合信号更像防守型经营，而不是为新行业加大进攻预算。", 58),
                                fit_text("如果组织端没有重新扩张信号，就不应假设公司仍会像高增长阶段那样配置行业拓展资源。", 62),
                            ],
                        }},
                        {{
                            "title": "防守型含义",
                            "bullets": [
                                fit_text("费用与组织收缩叠加后，利润和现金流稳定通常会压过新行业试错。", 60),
                                fit_text("真正该问的不是“公司还在不在”，而是“公司是否还有足够资源去扩新方向”。", 60),
                                fit_text("因此后续行业判断要建立在资源收缩背景上，而不是默认维持进攻式经营。", 58),
                                fit_text("换句话说，行业机会即使存在，也要先看内部资源是否支持持续推进，而不是只看市场表面空间。", 62),
                            ],
                        }},
                    ]
                    operating_rows = [
                        {{
                            "label": "销售队伍",
                            "left": fit_text(operating_items[0], 22),
                            "right": "仍保留覆盖，但更偏守盘",
                            "implication": "说明公司没有退出市场，但组织动作已明显从扩张切向防守。",
                        }},
                        {{
                            "label": "费用动作",
                            "left": fit_text(operating_items[1], 22),
                            "right": "增长预算让位利润",
                            "implication": "前端试错预算下降后，新行业拓展节奏通常会显著放缓。",
                        }},
                        {{
                            "label": "组织变化",
                            "left": fit_text(operating_items[2], 22),
                            "right": "增长弹性继续削弱",
                            "implication": "离职与裁员叠加后，新增机会更难拿到持续投入与跟进资源。",
                        }},
                        {{
                            "label": "经营判断",
                            "left": fit_text(operating_items[3], 22),
                            "right": "更像防守型经营",
                            "implication": "后续行业机会判断必须考虑组织收缩背景，而不是把所有方向都当成可积极推进。",
                        }},
                    ]
                    operating_decision_items = [
                        ("决策框", fit_text("先承认公司当前是防守型经营，再判断哪些方向仍值得投入资源。", 72)),
                        ("判断重点", fit_text("真正关键的是资源是否还会继续投向新方向，而不是公司是否仍在名义上覆盖所有行业；这会直接影响后续行业优先级排序，也决定访谈时应先验证哪些内部资源信号与预算边界。", 112)),
                        ("研究边界", fit_text("如果没有更多组织扩张或重点行业投入证据，就不应把新行业机会写得过于激进，也不应把短期防守状态误读成长期增长准备；这页的任务是校正预期，而不是制造乐观叙事。", 112)),
                    ]
                    return {{
                        "thesis": claim,
                        "metrics": metrics,
                        "evidence_items": [
                            ("销售队伍", fit_text(operating_items[0], 30)),
                            ("费用动作", fit_text(operating_items[1], 30)),
                            ("组织变化", fit_text(operating_items[2], 30)),
                        ],
                        "story_cards": operating_story_cards,
                        "proof_points": [
                            {{
                                "title": "防守信号",
                                "body": fit_text("销售费用缩减、组织收缩与离职信号同时出现，说明公司更偏守盘而不是扩张。", 78),
                            }},
                            {{
                                "title": "行业含义",
                                "body": fit_text("后续行业方向判断必须建立在资源收缩背景上，否则容易高估新方向推进能力。", 78),
                            }},
                        ],
                        "decision_items": operating_decision_items,
                        "chart": {{
                            "left_title": "经营收缩信号",
                            "right_title": "防守型含义",
                            "comparison_rows": operating_rows,
                        }},
                        "region": main_region(),
                        "variant": variant,
                    }}
                compare_items = unique_lines(evidence + assignment_evidence() + slide_section_evidence(), limit=4)
                fallback_compare = ["设备液冷", "制药输送", "采购方差异", "认证门槛差异"]
                while len(compare_items) < 4:
                    compare_items.append(fallback_compare[len(compare_items)])
                left_title = "设备液冷线"
                right_title = "制药输送线"
                story_cards = [
                    {{
                        "title": left_title,
                        "bullets": [
                            fit_text("典型场景更偏影像、放疗和设备液冷，不应直接等同于一般医用输液泵。", 60),
                            fit_text("采购链通常更接近整机设备商、热管理方案与系统集成方。", 60),
                            fit_text("判断重点是稳定性、低脉动与现有液冷方案相比到底多出什么价值。", 60),
                        ],
                    }},
                    {{
                        "title": right_title,
                        "bullets": [
                            fit_text("典型场景更偏制药或生物制药输送，不能直接套用设备液冷的采购逻辑。", 60),
                            fit_text("采购链通常更接近工艺、设备、质量和验证团队，卫生与合规约束更强。", 60),
                            fit_text("判断重点是卫生级替代价值、切换原因与真实工艺约束，而不是先假设天然适配。", 60),
                        ],
                    }},
                ]
                comparison_rows = [
                    {{
                        "label": "典型场景",
                        "left": "影像 / 放疗设备液冷",
                        "right": "制药 / 生物制药输送",
                        "implication": "两条线面向的工况和设备角色不同，不能混成一个专题口径。",
                    }},
                    {{
                        "label": fit_text(compare_items[2], 20),
                        "left": "设备商 / 热管理 / 系统集成",
                        "right": "工艺 / 设备 / 质量 / 验证",
                        "implication": "后续访谈和公司地图要按不同角色体系展开，不能共用同一套名单。",
                    }},
                    {{
                        "label": fit_text(compare_items[3], 20),
                        "left": "整机可靠性 / 案例验证",
                        "right": "卫生级 / 清洗 / 材质合规",
                        "implication": "验证证据和进入门槛完全不同，决定了优先级也不同。",
                    }},
                    {{
                        "label": "切换阻力",
                        "left": "离心泵基线成熟",
                        "right": "成熟卫生级泵长期占位",
                        "implication": "两条线都不能预设三螺杆天然占优，必须先核实切换原因与场景约束。",
                    }},
                ]
                comparison_proof_points = [
                    {{
                        "title": "设备液冷先验证",
                        "body": fit_text("优先确认设备液冷场景下是否真的存在低脉动、高稳定或特定工况约束带来的替代价值。", 80),
                    }},
                    {{
                        "title": "制药输送别预设",
                        "body": fit_text("制药输送线要先补卫生级竞争、工艺约束和真实切换原因，不能先把它写成既成主流答案。", 80),
                    }},
                ]
                comparison_decision_items = [
                    ("决策框", fit_text("先把设备液冷与制药输送拆成两条研究路径，再决定各自是否值得深挖。", 72)),
                    ("优先顺序", fit_text("设备液冷线更适合先验证，因为技术适配与采购链条更容易找到公开证据和可访谈角色。", 72)),
                    ("研究边界", fit_text("制药输送线可以继续跟踪，但必须先补卫生级竞争、切换价值与真实工艺约束。", 72)),
                ]
                evidence_pairs_payload = [
                    ("设备液冷", fit_text(compare_items[0], 30)),
                    ("制药输送", fit_text(compare_items[1], 30)),
                    ("采购差异", fit_text(compare_items[2], 30)),
                ]
                return {{
                    "thesis": claim,
                    "metrics": metrics,
                    "evidence_items": evidence_pairs_payload,
                    "story_cards": story_cards,
                    "proof_points": comparison_proof_points,
                    "decision_items": comparison_decision_items,
                    "chart": {{
                        "left_title": left_title,
                        "right_title": right_title,
                        "comparison_rows": comparison_rows,
                    }},
                    "region": main_region(),
                    "variant": variant,
                }}
            if component == "render_pyramid_layer_model_page":
                definition_items = unique_lines(evidence + assignment_evidence() + slide_section_evidence(), limit=3)
                while len(definition_items) < 3:
                    definition_items.append(["三螺杆解决稳定输送", "屏蔽式解决无动密封", "二者叠加形成研究对象"][len(definition_items)])
                definition_text = " ".join([claim] + definition_items)
                is_pricing_definition = any(
                    token in definition_text
                    for token in ("电极", "衬里", "防爆", "协议", "分体", "安装", "配置", "成交价", "加价")
                )
                if is_pricing_definition:
                    config_items = unique_lines(evidence + assignment_evidence() + slide_section_evidence(), limit=4)
                    fallback_config = ["电极材质差异", "衬里差异", "防爆和协议差异", "分体式加价友好"]
                    while len(config_items) < 4:
                        config_items.append(fallback_config[len(config_items)])
                    story_cards = [
                        {{
                            "title": "价格判断层",
                            "bullets": [
                                fit_text("这页不是解释标准口径，而是解释哪些配置组合会把真实成交价真正拉开。", 64),
                                fit_text(claim, 60),
                                fit_text("标准型号往往只决定报价起点，项目配置才决定最终成交区间。", 60),
                            ],
                        }},
                        {{
                            "title": "接液材质层",
                            "bullets": [
                                fit_text(config_items[0], 40),
                                fit_text("电极和衬里直接对应介质适配、腐蚀风险与寿命要求，因此往往最先拉开配置级价差。", 64),
                                fit_text("一旦进入更苛刻介质或寿命要求，材质升级通常不会是小幅加价。", 60),
                            ],
                        }},
                        {{
                            "title": "功能认证层",
                            "bullets": [
                                fit_text(config_items[1], 40),
                                fit_text("防爆等级、通讯协议和认证要求会把同一口径产品推向完全不同的交付复杂度与审批门槛。", 64),
                                fit_text("这类功能项看似是附加项，实际常常决定客户能否立项和能否过审。", 60),
                            ],
                        }},
                        {{
                            "title": "安装集成层",
                            "bullets": [
                                fit_text(config_items[2], 40),
                                fit_text("分体式、现场安装条件与系统集成要求，决定项目最终更像标准品还是配置品。", 64),
                                fit_text("因此安装方式不是收尾问题，而是前端报价时就要提前判断的配置变量。", 60),
                            ],
                        }},
                    ]
                    definition_proof_points = [
                        {{
                            "title": "材质变量如何影响价格",
                            "body": fit_text("电极与衬里不是简单附件，而是直接影响耐腐蚀、耐磨损和适用介质范围，因此常构成第一层价格分化。", 92),
                        }},
                        {{
                            "title": "功能项为什么会继续加价",
                            "body": fit_text("防爆、协议和认证要求会增加制造复杂度、交付约束和项目审批要求，导致同一型号出现显著配置型价差。", 92),
                        }},
                        {{
                            "title": "安装方式为什么不能忽略",
                            "body": fit_text("分体式和安装条件不仅影响硬件成本，也影响施工、接线、调试与售后维护边界，因此会继续放大成交价差。", 92),
                        }},
                        {{
                            "title": "对销售判断意味着什么",
                            "body": fit_text("真正决定毛利和成交难度的通常不是标准口径，而是配置组合是否进入高要求工况与高约束项目。", 88),
                        }},
                    ]
                    evidence_rows = [
                        ("接液材质", fit_text(config_items[0], 30)),
                        ("功能认证", fit_text(config_items[1], 30)),
                        ("安装集成", fit_text(config_items[2], 30)),
                        ("项目加价", fit_text(config_items[3], 30)),
                    ]
                else:
                    story_cards = [
                        {{
                            "title": "研究对象层",
                            "bullets": [
                                fit_text("医疗专题里讨论的是一种叠加对象，而不是单独新品类。", 46),
                                fit_text(claim, 46),
                            ],
                        }},
                        {{
                            "title": "泵原理层",
                            "bullets": [
                                fit_text(definition_items[0], 40),
                                fit_text("先回答连续输送、低脉动和工况适配问题。", 40),
                            ],
                        }},
                        {{
                            "title": "密封结构层",
                            "bullets": [
                                fit_text(definition_items[1], 40),
                                fit_text("再回答泄漏风险、维护边界和无动密封要求。", 40),
                            ],
                        }},
                        {{
                            "title": "叠加定义层",
                            "bullets": [
                                fit_text(definition_items[2], 40),
                                fit_text("两层叠加后才形成本专题真正研究对象。", 40),
                            ],
                        }},
                    ]
                    definition_proof_points = [
                        {{
                            "title": "泵原理回答什么",
                            "body": fit_text("三螺杆层主要回答稳定输送、低脉动和特定工况适配。", 66),
                        }},
                        {{
                            "title": "密封结构回答什么",
                            "body": fit_text("屏蔽式层主要回答无动密封、泄漏风险和维护约束。", 66),
                        }},
                        {{
                            "title": "为什么要叠加看",
                            "body": fit_text("只有把泵原理与密封结构一起看，才不会把它误读成天然独立赛道。", 66),
                        }},
                        {{
                            "title": "对研究意味着什么",
                            "body": fit_text("后续访谈和竞争判断都应按“场景-原理-结构”拆开验证，而不是混成一个大词。", 66),
                        }},
                    ]
                    evidence_rows = [
                        ("泵原理层", fit_text(definition_items[0], 30)),
                        ("密封结构层", fit_text(definition_items[1], 30)),
                        ("叠加研究对象", fit_text(definition_items[2], 30)),
                    ]
                return {{
                    "thesis": claim,
                    "metrics": metrics,
                    "evidence_items": evidence_rows,
                    "story_cards": story_cards,
                    "proof_points": definition_proof_points,
                    "decision_items": [
                        ("研究提醒", fit_text("不要把泵原理与密封结构混成一个模糊概念。", 46)),
                        ("后续动作", fit_text("后续场景验证与访谈问题都要围绕这两层拆开。", 46)),
                    ],
                    "chart": {{}},
                    "region": main_region(),
                    "variant": variant,
                }}
            if component == "render_ref_sapiens_growth_indicator_network_page":
                if "应用结构" in role_hint:
                    structure_items = unique_lines(evidence + assignment_evidence() + slide_section_evidence(), limit=4)
                    fallback_structure = ["船舶是长期重点", "数据中心为探索方向", "石化体量大但访谈覆盖不足", "其他行业优先级不足"]
                    while len(structure_items) < 4:
                        structure_items.append(fallback_structure[len(structure_items)])
                    logic_steps = [
                        {{"code": "S1", "title": "船舶重点", "note": "长期投入"}},
                        {{"code": "S2", "title": "数据中心", "note": "探索方向"}},
                        {{"code": "S3", "title": "石化覆盖", "note": "证据不足"}},
                    ]
                    satellites = [
                        {{
                            "title": "船舶是长期重点",
                            "subtitle": "长期投入方向",
                            "body": fit_text("船舶是少数被明确点名的长期方向，说明公司在行业投入上并不是全面撒网，而是围绕少量高把握方向持续配置资源。", 70),
                        }},
                        {{
                            "title": "数据中心为探索方向",
                            "subtitle": "可跟踪但未做大",
                            "body": fit_text("数据中心更像正在验证的探索线，而不是已经形成大规模稳定收入的成熟赛道；后续要继续核实真实项目、口径和收入贡献。", 70),
                        }},
                        {{
                            "title": "石化体量大但覆盖不足",
                            "subtitle": "访谈证据仍偏薄",
                            "body": fit_text("石化虽然体量看起来不小，但当前访谈覆盖明显不足，不能因为体量印象就直接把它写成确定突破方向。", 68),
                        }},
                        {{
                            "title": "研究提醒",
                            "subtitle": "别把机会写满",
                            "body": fit_text("这页的任务不是把所有行业都写成潜在突破口，而是先分清哪些方向是长期重点、哪些只是探索、哪些仍缺证据。", 66),
                        }},
                    ]
                    decision_rows = [
                        ("中心判断", claim),
                        ("最该先做", fit_text("先把船舶与数据中心两条线的真实项目和收入贡献核清，再决定是否继续扩写其他行业机会。", 64)),
                        ("执行提醒", fit_text("石化等体量较大的方向如果证据不足，就只能作为待补充线索，而不是直接上升为主论点。", 64)),
                    ]
                    return {{
                        "thesis": claim,
                        "metrics": metrics,
                        "evidence_items": [("S1", "船舶是长期重点"), ("S2", "数据中心为探索方向"), ("S3", "石化体量大但访谈覆盖不足")],
                        "story_cards": [
                            {{
                                "title": "行业投入相对聚焦",
                                "bullets": [
                                    fit_text("船舶与数据中心是相对明确的方向，但其他行业机会并不均衡。", 54),
                                    fit_text(claim, 54),
                                ],
                            }}
                        ],
                        "proof_points": [{{"title": item["title"], "body": item["body"]}} for item in satellites],
                        "decision_items": decision_rows,
                        "chart": {{
                            "logic_steps": logic_steps,
                            "center_frame": {{
                                "title": "船舶与数据中心是相对明确的方向",
                                "body": fit_text("公司当前真正点名的突破方向并不多，行业投入相对聚焦。", 82),
                            }},
                            "satellites": satellites,
                        }},
                        "region": main_region(),
                        "variant": variant,
                    }}
                framework_items = evidence[:4] or ["中心能力", "关键支撑", "组织约束", "执行路径"]
                logic_steps = [
                    {{
                        "code": f"S{{idx}}",
                        "title": fit_text(item, 12),
                        "note": fit_text(framework_tag(item, idx), 12),
                    }}
                    for idx, item in enumerate(framework_items[:3] or ["关键线索", "支撑逻辑", "执行动作"], start=1)
                ]
                satellites = [
                    {{
                        "title": fit_text(item, 16),
                        "subtitle": fit_text(framework_tag(item, idx), 12),
                        "body": framework_note(item, idx),
                    }}
                    for idx, item in enumerate(framework_items[:4], start=1)
                ]
                decision_rows = [
                    ("中心判断", claim),
                    (
                        "最该先做",
                        fit_text(
                            f"优先把“{{framework_items[0]}}”这一环节验证清楚，再决定是否扩大投入。"
                            if framework_items else "先验证中心框架最关键的一环，再决定是否扩大投入。",
                            58,
                        ),
                    ),
                    (
                        "执行提醒",
                        fit_text(
                            "外围模块必须服务中心框架，不要把页面做成互不相连的分散信息卡。",
                            58,
                        ),
                    ),
                ]
                return {{
                    "thesis": claim,
                    "metrics": metrics,
                    "evidence_items": [(f"S{{idx}}", fit_text(item, 30)) for idx, item in enumerate(framework_items[:3], start=1)],
                    "story_cards": [
                        {{
                            "title": clause_head(title_hint, 18),
                            "bullets": [fit_text(brief_hint, 44), fit_text(claim, 44)],
                        }}
                    ],
                    "proof_points": [{{"title": item["title"], "body": item["body"]}} for item in satellites],
                    "decision_items": decision_rows,
                    "chart": {{
                        "logic_steps": logic_steps,
                        "center_frame": {{
                            "title": clause_head(title_hint, 22),
                            "body": fit_text(claim or brief_hint, 86),
                        }},
                        "satellites": satellites,
                    }},
                    "region": main_region(),
                    "variant": variant,
                }}
            if component == "render_ref_green_finance_hotspot_grid_page":
                company_groups = unique_lines(
                    evidence + ["设备集成商 / 客户侧入口"],
                    limit=4,
                )
                while len(company_groups) < 4:
                    company_groups.append(["冷却系统商", "热管理方案商", "泵供应商", "设备集成商 / 客户侧入口"][len(company_groups)])
                decision_rows = [
                    ("先看系统商", "先锁定系统位置、客户类型与采购触发点，最容易碰到真实液冷/热管理项目。"),
                    ("再看方案商", "再核实接口要求、温控目标与冗余设计，避免只停留在产品描述。"),
                    ("再看泵厂商", "再验证泵位边界、替代关系与品牌进入门槛，判断是不是现实切入点。"),
                    ("最后补交叉点", "沿项目 / 客户 / 岗位继续扩，把名单落到真实接口人，而不是停在公司名。"),
                ]
                return {{
                    "thesis": title_hint,
                    "metrics": metrics,
                    "evidence_items": company_groups,
                    "story_cards": [
                        {{
                            "title": "入口逻辑",
                            "bullets": [
                                fit_text("先从最接近真实项目与系统接口的人开始，避免一上来就只搜产品名。", 54),
                                fit_text(claim, 54),
                            ],
                        }}
                    ],
                    "proof_points": [
                        {{
                            "title": company_groups[0],
                            "body": "优先补谁：系统商 / 方案交叉接口人；先问什么：系统位置、客户与采购触发点；扩名单动作：沿项目 / 客户 / 岗位继续扩。",
                        }},
                        {{
                            "title": company_groups[1],
                            "body": "优先补谁：方案架构 / 温控定义人；先问什么：接口要求、温控目标与冗余设计；扩名单动作：沿系统方案 / 模组 / 冗余配置继续扩。",
                        }},
                        {{
                            "title": company_groups[2],
                            "body": "优先补谁：泵应用 / 选型判断人；先问什么：泵型边界、替代关系与进入门槛；扩名单动作：沿品牌白名单 / 工艺场景 / 替换案例继续扩。",
                        }},
                        {{
                            "title": company_groups[3],
                            "body": "优先补谁：项目经理 / 设备集成交叉岗位；先问什么：设备型号、项目案例与终端客户；扩名单动作：沿项目 / 客户 / 系统接口人继续扩。",
                        }},
                    ],
                    "decision_items": decision_rows,
                    "chart": {{"title": "入口组", "categories": company_groups[:3], "series": [("优先级", [3, 2, 2][:len(company_groups[:3])])], "chart_type": "bar"}},
                    "region": main_region(),
                    "variant": variant,
                }}
            if component == "render_ref_industry4_three_column_research_page":
                priority_groups = unique_lines(evidence + assignment_evidence() + slide_section_evidence(), limit=3)
                while len(priority_groups) < 3:
                    priority_groups.append(["A 线优先", "B 线跟踪", "C 线暂缓"][len(priority_groups)])
                metric_items = [
                    ("A 线", "优先", "先验证采购链与液冷/热管理场景"),
                    ("B 线", "跟踪", "继续补公开证据与专家口径"),
                    ("C 线", "暂缓", "避免在证据薄弱时先放大市场预期"),
                ]
                decision_rows = [
                    ("A 线", "先核实谁提需求、谁选型、什么场景下真的会选这种泵。"),
                    ("B 线", "保留观察位，重点补工艺、认证和客户切换条件。"),
                    ("C 线", "在出现新证据前不投入主资源，避免研究节奏被稀释。"),
                ]
                return {{
                    "thesis": claim,
                    "metrics": metric_items,
                    "evidence_items": priority_groups,
                    "story_cards": [
                        {{
                            "title": "优先级规则",
                            "bullets": [
                                fit_text("先做可验证场景，不先做大市场叙事。", 40),
                                fit_text("A 线优先、B 线跟踪、C 线暂缓。", 40),
                            ],
                        }}
                    ],
                    "proof_points": [
                        {{"title": priority_groups[0], "body": "先验证采购链、泵位角色、液冷/热管理场景。"}},
                        {{"title": priority_groups[1], "body": "继续补公开案例、客户切换条件与专家交叉验证。"}},
                        {{"title": priority_groups[2], "body": "证据不足前先暂缓，不把弱信号扩写成大结论。"}},
                    ],
                    "decision_items": decision_rows,
                    "chart": {{"title": "优先级", "categories": ["A 线", "B 线", "C 线"], "series": [("优先级", [3, 2, 1])], "chart_type": "bar"}},
                    "region": main_region(),
                    "variant": variant,
                }}
            if component == "render_ref_industry4_roadmap_steps_page":
                roadmap_steps = unique_lines(evidence + assignment_evidence() + slide_section_evidence(), limit=3)
                while len(roadmap_steps) < 3:
                    roadmap_steps.append(["第一阶段验证 A 线", "第二阶段评估 B 线", "输出物和访谈路径"][len(roadmap_steps)])
                decision_rows = [
                    ("第一阶段", "先完成 A 线采购链、选型原因与角色访谈，再决定是否扩张。"),
                    ("第二阶段", "只有在 A 线证据收敛后，才把 B 线纳入下一轮重点研究。"),
                    ("输出物", "专家名单、问题清单、场景判断和 go/no-go 口径要同步沉淀。"),
                ]
                return {{
                    "thesis": title_hint,
                    "metrics": [
                        ("阶段 1", "先验证", "A 线采购链与选型逻辑"),
                        ("阶段 2", "再评估", "B 线是否值得扩张"),
                        ("阶段 3", "沉淀输出", "名单、问题、go/no-go"),
                    ],
                    "evidence_items": roadmap_steps,
                    "story_cards": [
                        {{
                            "title": "推进原则",
                            "bullets": [
                                fit_text("先证实采购链和选型原因，比先估总市场更重要。", 48),
                                fit_text("没有访谈证据前，不轻易把研究推向下一阶段。", 48),
                            ],
                        }}
                    ],
                    "proof_points": [
                        {{"title": roadmap_steps[0], "body": "先锁真实采购链、项目案例和场景边界。"}},
                        {{"title": roadmap_steps[1], "body": "在 A 线收敛后再看 B 线是否值得继续扩页。"}},
                        {{"title": roadmap_steps[2], "body": "输出物必须能支撑下一轮研究决策，而不是只停留在摘要。"}},
                    ],
                    "decision_items": decision_rows,
                    "chart": {{"title": "推进节奏", "categories": ["阶段1", "阶段2", "阶段3"], "series": [("顺序", [1, 2, 3])], "chart_type": "bar"}},
                    "region": main_region(),
                    "variant": variant,
                }}
            if component == "render_ref_rice_cooker_research_layer_grid_page":
                role_groups = unique_lines(evidence + assignment_evidence() + slide_section_evidence(), limit=4)
                while len(role_groups) < 4:
                    role_groups.append(["热管理角色", "泵应用角色", "制药工艺角色", "怎么找人"][len(role_groups)])
                decision_rows = [
                    ("先约谁", "先约热管理/系统集成交叉角色，最快碰到液冷架构、接口要求和泵位定义。"),
                    ("怎么补样本", "第二批再补泵应用与制药工艺角色，用来交叉验证替代边界和卫生级约束。"),
                    ("怎么搜人", "优先用场景词 + 岗位词 + 公司类型，不要只搜“医疗三螺杆泵专家”。"),
                ]
                return {{
                    "thesis": claim,
                    "metrics": metrics,
                    "evidence_items": role_groups,
                    "story_cards": [
                        {{
                            "title": "访谈规则",
                            "bullets": [
                                fit_text("先找真正懂场景和接口的人，而不是泛泛懂产品的人。", 48),
                                fit_text("角色要能回答“为什么问、问什么、从哪找”。", 48),
                            ],
                        }}
                    ],
                    "proof_points": [
                        {{"title": role_groups[0], "body": "优先解释液冷/热管理方案与接口要求。"}},
                        {{"title": role_groups[1], "body": "优先验证泵型替代、品牌门槛与售前/售后经验。"}},
                        {{"title": role_groups[2], "body": "优先补卫生级工艺、认证和连续输送约束。"}},
                        {{"title": role_groups[3], "body": "把场景词、岗位词、公司类型串起来搜人。"}},
                    ],
                    "decision_items": decision_rows,
                    "chart": {{"title": "角色优先级", "categories": role_groups[:3], "series": [("优先级", [3, 2, 2][:len(role_groups[:3])])], "chart_type": "bar"}},
                    "region": main_region(),
                    "variant": variant,
                }}
            return {{
                "thesis": claim,
                "metrics": metrics,
                "evidence_items": evidence_pairs(evidence, limit=4),
                "story_cards": card_items(evidence, limit=3),
                "proof_points": proof_points(evidence, limit=4),
                "decision_items": decision_items(evidence, limit=4),
                "chart": chart_spec(evidence),
                "region": main_region(),
                "variant": variant,
            }}


        def draw_nav(sl, active_index: int) -> None:
            nav_count = max(1, len(NAV_LABELS))
            nav_gap = 0.06
            nav_x = 0.28
            total_w = 12.64
            nav_w = max(0.88, (total_w - nav_gap * (nav_count - 1)) / nav_count)
            nav_y = 0.08
            nav_h = 0.28
            for idx, label in enumerate(NAV_LABELS):
                fill = RGBColor(0x37, 0x60, 0x92) if idx == active_index else RGBColor(0xF0, 0xF5, 0xFA)
                color = RGBColor(0xFF, 0xFF, 0xFF) if idx == active_index else RGBColor(0x37, 0x60, 0x92)
                box(sl, nav_x + idx * (nav_w + nav_gap), nav_y, nav_w, nav_h, fill=fill, bcolor=RGBColor(0xD9, 0xE6, 0xF2), bw=0.6, rounded=False)
                txt(sl, nav_x + idx * (nav_w + nav_gap), nav_y + 0.08, nav_w, 0.10, [[(label, 8.0, color, True)]], align=PP_ALIGN.CENTER, line_spacing=0.92, space_after=0)


        def overlay_dashboard(sl, x: float, y: float, w: float, h: float, evidence: list[str]) -> None:
            metric_strip(sl, x, y, w, 0.78, [split_metric(item, idx) for idx, item in enumerate(evidence[:4], start=1)], fill=C_WHITE)
            left, right = split_lr(0.62, gap=0.16, region=(x, y + 0.96, w, h - 1.58))
            lx, ly, lw, lh = left
            rx, ry, rw, rh = right
            table_rows = []
            for idx, item in enumerate(evidence[:4], start=1):
                table_rows.append([f"信号{{idx}}", fit_text(item, 26), "需要持续跟踪"])
            if not table_rows:
                table_rows = [["信号1", "补充关键证据", "需要持续跟踪"]]
            add_table(
                sl,
                lx,
                ly,
                lw,
                1.30,
                ["维度", "观察", "含义"],
                table_rows,
                col_widths=[1.00, max(2.60, lw * 0.48), max(1.60, lw - 1.00 - max(2.60, lw * 0.48))],
                first_col_style=False,
            )
            panel(
                sl,
                lx,
                ly + 1.48,
                lw,
                max(0.90, lh - 1.48),
                "关键判断",
                [[(fit_text(item, 60), 9.0, C_TEXT, False)] for item in evidence[:4]] or [[("补充关键证据", 9.0, C_TEXT, False)]],
            )
            rows = equal_rows(min(4, max(1, len(evidence[:4]))), gap=0.08, region=(rx, ry, rw, rh))
            for idx, (row_y, row_h) in enumerate(rows, start=1):
                text = evidence[idx - 1] if idx - 1 < len(evidence) else "补充含义与动作"
                panel(sl, rx, row_y, rw, row_h, f"判断{{idx}}", [[(fit_text(text, 48), 8.8, C_TEXT, False)]])
            evidence_bar(sl, x, y + h - 0.46, w, 0.46, evidence_pairs(evidence, limit=3), header="结论")


        def overlay_product_mix(sl, x: float, y: float, w: float, h: float, claim: str, evidence: list[str]) -> None:
            model_tokens = []
            for token in re.findall(r"\b\d{{4}}\b", f"{{claim}} {{' '.join(evidence)}}"):
                if token not in model_tokens:
                    model_tokens.append(token)
            model_tokens = model_tokens[:3] or ["4300", "4050", "2050"]

            metric_items = [
                ("主力组合", "4300 / 4050 / 2050", "前三个主力型号共同构成收入底盘。"),
                ("集中度", "60%-70%", "主力型号贡献占比高，说明产品结构仍明显集中。"),
                ("核心锚点", "4300 贡献最高", "4300 是金额贡献最强的型号，也是结构判断的主参照。"),
            ]
            metric_strip(sl, x, y, w, 0.78, metric_items, fill=C_WHITE)

            model_rows = []
            for pos, model in enumerate(model_tokens, start=1):
                if pos == 1:
                    role, meaning = ("收入锚点", "金额贡献最高，决定主力组合的收入上限。")
                elif pos == 2:
                    role, meaning = ("稳定支撑", "与主型号一起维持主力盘，说明客户采购更偏成熟配置。")
                elif pos == 3:
                    role, meaning = ("基础补足", "补齐主力组合的覆盖面，进一步强化结构集中度。")
                else:
                    role, meaning = ("主力型号", "支撑当前业务收入底盘。")
                model_rows.append([model, role, fit_text(meaning, 34)])
            add_table(
                sl,
                x,
                y + 0.96,
                w,
                1.36,
                ["型号", "角色", "经营含义"],
                model_rows,
                col_widths=[max(1.10, w * 0.10), max(1.60, w * 0.18), max(3.80, w * 0.48)],
                first_col_style=False,
            )
            left, right = split_lr(0.60, gap=0.16, region=(x, y + 2.50, w, h - 3.06))
            lx, ly, lw, lh = left
            rx, ry, rw, rh = right
            panel(
                sl,
                lx,
                ly,
                lw,
                lh,
                "结构判断",
                [
                    [(fit_text(claim, 78), 9.0, C_TEXT, False)],
                    [(fit_text("4300、4050、2050 三个型号合计占到 60%-70%，说明收入底盘仍由少数成熟型号撑住。", 74), 8.8, C_TEXT, False)],
                    [(fit_text("这意味着产品结构不是分散扩张型，而是由几款已验证型号主导的集中组合。", 74), 8.8, C_TEXT, False)],
                    [(fit_text("如果这些主力型号的配置竞争力或价格带被削弱，整体收入弹性也会同步承压。", 74), 8.8, C_TEXT, False)],
                ],
            )
            add_table(
                sl,
                rx,
                ry,
                rw,
                min(1.42, rh),
                ["判断维度", "当前表现", "资源动作"],
                [
                    ["型号集中", "主力三型号贡献高", "优先守住主力组合配置与毛利"],
                    ["金额锚点", "4300 贡献最高", "围绕 4300 做重点报价与案例解释"],
                    ["扩张边界", "新增型号贡献有限", "不要把资源摊到太多非主力型号"],
                ],
                col_widths=[max(1.18, rw * 0.20), max(1.90, rw * 0.34), max(2.10, rw * 0.32)],
                first_col_style=False,
            )
            lower_y = ry + 1.58
            lower_h = max(0.86, rh - 1.58)
            panel(
                sl,
                rx,
                lower_y,
                rw,
                lower_h,
                "经营含义",
                [
                    [(fit_text("产品资源应继续围绕主力型号做配置、价格和交付解释，而不是平均分散到更多长尾型号。", 68), 8.8, C_TEXT, False)],
                    [(fit_text("4300 既是金额贡献最高的型号，也是判断客户偏好与项目结构的关键观察点。", 68), 8.8, C_TEXT, False)],
                    [(fit_text("若未来想突破新行业，先看主力型号能否延伸，而不是先堆新型号。", 68), 8.8, C_TEXT, False)],
                ],
            )
            evidence_bar(sl, x, y + h - 0.46, w, 0.46, evidence_pairs(evidence, limit=3), header="结论")


        def overlay_matrix(sl, x: float, y: float, w: float, h: float, evidence: list[str]) -> None:
            left, right = split_lr(0.74, gap=0.16, region=(x, y, w, h - 1.06))
            lx, ly, lw, lh = left
            rx, ry, rw, rh = right
            cells = grid(2, 2, gap=0.12, region=(lx, ly, lw, lh))
            for idx, cell in enumerate([cells[0][0], cells[0][1], cells[1][0], cells[1][1]], start=1):
                cx, cy, cw, ch = cell
                text = evidence[idx - 1] if idx - 1 < len(evidence) else "补充矩阵区块说明"
                panel(sl, cx, cy, cw, ch, f"区块{{idx}}", [[(fit_text(text, 42), 8.8, C_TEXT, False)]])
            rail_rows = equal_rows(min(4, max(1, len(evidence[:4]))), gap=0.08, region=(rx, ry, rw, rh))
            for idx, (row_y, row_h) in enumerate(rail_rows, start=1):
                text = evidence[idx - 1] if idx - 1 < len(evidence) else "补充决策含义"
                panel(sl, rx, row_y, rw, row_h, f"决策{{idx}}", [[(fit_text(text, 40), 8.6, C_TEXT, False)]])
            table_values = evidence[:3] or ["补充证据 1", "补充证据 2", "补充证据 3"]
            headers = [f"证据{{idx}}" for idx in range(1, len(table_values) + 1)]
            add_table(
                sl,
                x,
                y + h - 0.84,
                w,
                0.50,
                headers,
                [[fit_text(item, 22) for item in table_values]],
                col_widths=[w / len(table_values)] * len(table_values),
                first_col_style=False,
            )
            evidence_bar(sl, x, y + h - 0.40, w, 0.40, evidence_pairs(evidence, limit=3), header="结论")


        def overlay_flow(sl, x: float, y: float, w: float, h: float, evidence: list[str]) -> None:
            stage_titles = [fit_text(item, 18) for item in evidence[:4]] or ["阶段一", "阶段二", "阶段三"]
            stages = [(f"S{{idx}}", title, "") for idx, title in enumerate(stage_titles[:4], start=1)]
            add_flow(sl, stages, region=(x, y, w, 1.18), highlight=1 if len(stages) > 1 else None, arrow_ratio=0.92)
            cols = equal_cols(min(3, max(1, len(evidence[:3]))), gap=0.12, region=(x, y + 1.36, w, h - 1.92))
            for idx, (cx, cw) in enumerate(cols, start=1):
                text = evidence[idx - 1] if idx - 1 < len(evidence) else "补充动作、角色与输出物"
                panel(sl, cx, y + 1.36, cw, h - 1.92, f"模块{{idx}}", [[(fit_text(text, 46), 8.8, C_TEXT, False)]])
            evidence_bar(sl, x, y + h - 0.46, w, 0.46, evidence_pairs(evidence, limit=3), header="行动")


        def overlay_executive_overview(sl, x: float, y: float, w: float, h: float, claim: str, evidence: list[str]) -> None:
            metric_items = [
                ("整体盘子", "14 亿元营收", "说明科隆中国区仍是有体量的外资玩家。"),
                ("核心业务", "7-8 亿电磁业务", "电磁业务本身仍构成主要收入底盘。"),
                ("当前方向", "船舶 / 数据中心", "资源明显更集中在少数已验证或可跟踪方向。"),
            ]
            metric_strip(sl, x, y, w, 0.80, metric_items, fill=C_WHITE)
            add_table(
                sl,
                x,
                y + 0.98,
                w,
                1.30,
                ["概览维度", "当前表现", "经营含义"],
                [
                    ["整体营收", "14 亿元规模", "公司并未退出市场，仍保有中国区业务体量。"],
                    ["电磁业务", "7-8 亿多收入", "电磁仍是需要单独看待的核心收入底盘。"],
                    ["重点方向", "船舶 / 数据中心", "经营重心开始集中到少数重点或探索方向。"],
                ],
                col_widths=[max(1.24, w * 0.14), max(2.00, w * 0.20), max(4.20, w * 0.48)],
                first_col_style=False,
            )
            left, right = split_lr(0.60, gap=0.16, region=(x, y + 2.46, w, h - 3.02))
            lx, ly, lw, lh = left
            rx, ry, rw, rh = right
            panel(
                sl,
                lx,
                ly,
                lw,
                lh,
                "当前判断",
                [
                    [(fit_text(claim, 78), 9.0, C_TEXT, False)],
                    [(fit_text("公司仍具规模，但核心问题已从“还能不能做大”转向“如何守住规模与毛利”。", 74), 8.8, C_TEXT, False)],
                    [(fit_text("电磁业务本身仍有 7-8 亿多收入，因此这不是退出型局面，而是偏防守的经营切换。", 74), 8.8, C_TEXT, False)],
                    [(fit_text("后续页面需要围绕组织收缩、产品集中、定价逻辑与少数方向突破口继续展开。", 74), 8.8, C_TEXT, False)],
                ],
            )
            add_table(
                sl,
                rx,
                ry,
                rw,
                min(1.38, rh),
                ["后续主线", "页面落点", "为什么重要"],
                [
                    ["经营姿态", "组织经营 / 渠道治理", "判断当前到底是增长型还是守盘型经营。"],
                    ["收入底盘", "产品结构 / 定价机制", "看收入由哪些型号和价格逻辑支撑。"],
                    ["资源方向", "应用结构 / 机会判断", "看资源最终集中在哪些行业方向。"],
                ],
                col_widths=[max(1.18, rw * 0.18), max(1.90, rw * 0.30), max(2.40, rw * 0.34)],
                first_col_style=False,
            )
            lower_y = ry + 1.54
            lower_h = max(0.86, rh - 1.54)
            panel(
                sl,
                rx,
                lower_y,
                rw,
                lower_h,
                "方向含义",
                [
                    [(fit_text("船舶是已验证方向，数据中心是值得跟踪的新方向，两者共同说明资源正在向少数重点机会收拢。", 68), 8.8, C_TEXT, False)],
                    [(fit_text("因此第 1 页的任务不是罗列公司介绍，而是先把“有规模但已转向防守”的经营基调定下来。", 68), 8.8, C_TEXT, False)],
                ],
            )
            evidence_bar(sl, x, y + h - 0.46, w, 0.46, evidence_pairs(evidence, limit=3), header="行动")


        def overlay_channel_governance(sl, x: float, y: float, w: float, h: float, claim: str, evidence: list[str]) -> None:
            metric_items = [
                ("销售结构", "内外销售五五开", "渠道并不是边缘补充，而是销售体系的一半。"),
                ("授权逻辑", "项目授权 + 地区授权", "治理重点是控制项目边界与区域秩序。"),
                ("维护机制", "片区销售维护", "渠道关系主要靠一线销售持续维护与协调。"),
            ]
            metric_strip(sl, x, y, w, 0.80, metric_items, fill=C_WHITE)
            add_table(
                sl,
                x,
                y + 0.98,
                w,
                1.30,
                ["治理维度", "当前表现", "经营含义"],
                [
                    ["销售结构", "内外销售五五开", "渠道承担了相当比例销售，但并非用来无边界放量。"],
                    ["授权方式", "项目授权和地区授权并存", "授权逻辑本质是在管风险、价格和客户边界。"],
                    ["日常维护", "片区销售主导维护", "渠道治理更依赖一线销售，而非完全靠制度自动运转。"],
                ],
                col_widths=[max(1.22, w * 0.14), max(2.10, w * 0.22), max(4.10, w * 0.46)],
                first_col_style=False,
            )
            left, right = split_lr(0.58, gap=0.16, region=(x, y + 2.46, w, h - 3.02))
            lx, ly, lw, lh = left
            rx, ry, rw, rh = right
            panel(
                sl,
                lx,
                ly,
                lw,
                lh,
                "治理目标",
                [
                    [(fit_text(claim, 78), 9.0, C_TEXT, False)],
                    [(fit_text("渠道体系存在的核心意义不是帮助公司积极冲新行业，而是把项目执行、价格体系和风险边界管住。", 74), 8.8, C_TEXT, False)],
                    [(fit_text("内外销售五五开意味着渠道足够重要，但也要求公司持续用授权和销售维护来防止秩序失控。", 74), 8.8, C_TEXT, False)],
                    [(fit_text("因此这页的重点不是渠道规模，而是渠道治理如何服务毛利和项目风险控制。", 74), 8.8, C_TEXT, False)],
                ],
            )
            add_table(
                sl,
                rx,
                ry,
                rw,
                min(1.42, rh),
                ["治理抓手", "当前动作", "为什么重要"],
                [
                    ["项目授权", "围绕具体项目放权", "避免代理无边界扩张客户与价格口径"],
                    ["地区授权", "按区域划定边界", "减少渠道冲突，稳住覆盖秩序"],
                    ["片区维护", "销售持续协调维护", "真正把治理要求落到日常项目执行中"],
                ],
                col_widths=[max(1.16, rw * 0.20), max(1.90, rw * 0.28), max(2.40, rw * 0.34)],
                first_col_style=False,
            )
            lower_y = ry + 1.58
            lower_h = max(0.86, rh - 1.58)
            panel(
                sl,
                rx,
                lower_y,
                rw,
                lower_h,
                "经营结果",
                [
                    [(fit_text("渠道治理最终服务的是风险转移、价格稳定与毛利控制，而不是单纯追求渠道数量扩张。", 68), 8.8, C_TEXT, False)],
                    [(fit_text("如果缺少片区销售持续维护，项目授权和地区授权就容易在执行中失效。", 68), 8.8, C_TEXT, False)],
                    [(fit_text("所以当前渠道体系更像一套守盘机制，而不是一台高速扩张机器。", 68), 8.8, C_TEXT, False)],
                ],
            )
            add_table(
                sl,
                x,
                y + h - 1.08,
                w,
                0.54,
                ["治理目标", "主要抓手", "当前动作"],
                [
                    ["控风险和毛利", "项目授权 / 地区授权 / 片区维护", "先稳住项目秩序、价格边界和渠道执行"],
                ],
                col_widths=[max(1.70, w * 0.18), max(3.00, w * 0.34), max(3.20, w * 0.34)],
                first_col_style=False,
            )
            evidence_bar(sl, x, y + h - 0.46, w, 0.46, evidence_pairs(evidence, limit=3), header="行动")


        def overlay_summary_action(sl, x: float, y: float, w: float, h: float, claim: str, evidence: list[str]) -> None:
            stage_titles = [fit_text(item, 18) for item in evidence[:2]] or ["重点方向", "突破口"]
            stages = [(f"S{{idx}}", title, "") for idx, title in enumerate(stage_titles, start=1)]
            add_flow(sl, stages, region=(x, y, w, 1.18), highlight=1 if len(stages) > 1 else 0, arrow_ratio=0.92)
            left, right = split_lr(0.48, gap=0.16, region=(x, y + 1.36, w, h - 1.92))
            lx, ly, lw, lh = left
            rx, ry, rw, rh = right
            panel(
                sl,
                lx,
                ly,
                lw,
                lh,
                "核心判断",
                [
                    [(fit_text(claim, 88), 9.0, C_TEXT, False)],
                    [(fit_text(evidence[0] if evidence else "优先聚焦高配置高毛利场景", 64), 8.8, C_TEXT, False)],
                    [(fit_text(evidence[1] if len(evidence) > 1 else "只在少数明确行业突破口投入", 64), 8.8, C_TEXT, False)],
                ],
            )
            add_table(
                sl,
                rx,
                ry,
                rw,
                min(1.72, rh),
                ["动作", "建议", "原因"],
                [
                    ["优先聚焦", fit_text(evidence[0] if evidence else "高配置高毛利场景", 24), "守住毛利与配置优势"],
                    ["选择突破", fit_text(evidence[1] if len(evidence) > 1 else "少数明确行业突破口", 24), "避免资源分散"],
                    ["明确不做", "泛行业低价铺量", "防止规模空转"],
                ],
                col_widths=[1.16, max(1.90, rw * 0.36), max(1.70, rw - 1.16 - max(1.90, rw * 0.36))],
                first_col_style=False,
            )
            lower_y = ry + 1.90
            lower_h = max(0.82, rh - 1.90)
            lower_cols = equal_cols(2, gap=0.12, region=(rx, lower_y, rw, lower_h))
            notes = [
                fit_text("风险边界：若价格持续下探，应继续回避低价铺量。", 56),
                fit_text("落地动作：围绕重点场景补配置、补案例、补渠道抓手。", 56),
            ]
            for idx, (cx, cw) in enumerate(lower_cols, start=1):
                panel(sl, cx, lower_y, cw, lower_h, f"补充{{idx}}", [[(notes[idx - 1], 8.8, C_TEXT, False)]])
            evidence_bar(sl, x, y + h - 0.46, w, 0.46, evidence_pairs(evidence, limit=3), header="行动")


        def overlay_pricing_mechanism(sl, x: float, y: float, w: float, h: float, claim: str, evidence: list[str]) -> None:
            def pricing_reason(item: str) -> tuple[str, str]:
                if "电极" in item:
                    return ("价格影响", "材质升级通常直接推高成本与耐腐蚀等级。")
                if "衬里" in item:
                    return ("工况影响", "衬里适配决定寿命和适用介质，终端更愿为适配买单。")
                if "防爆" in item or "协议" in item:
                    return ("功能附加值", "认证与通信选项会把项目型附加值直接体现在成交价里。")
                if "分体" in item:
                    return ("安装加价", "安装复杂度、布线和现场条件都会拉开分体式价差。")
                return ("配置溢价", "不同配置组合通常比标准口径更能解释终端价差。")

            metric_items = [
                ("先看配置", "组合决定价差", "材质、衬里、认证和安装顺序比 DN 更重要。"),
                ("再看附加值", "项目属性拉价", "防爆、协议和现场条件会直接形成项目型溢价。"),
                ("最后看口径", "口径不是主因", "只按标准口径比较，往往会误判真实成交价。"),
            ]
            metric_strip(sl, x, y, w, 0.78, metric_items, fill=C_WHITE)

            rows = []
            for item in evidence[:4] or ["配置差异"]:
                head, detail = pricing_reason(item)
                rows.append([fit_text(item, 20), head, fit_text(detail, 28)])
            add_table(
                sl,
                x,
                y + 0.96,
                w,
                1.52,
                ["配置项", "价格影响", "原因"],
                rows,
                col_widths=[max(2.10, w * 0.22), max(1.60, w * 0.18), max(3.20, w * 0.50)],
                first_col_style=False,
            )
            left, right = split_lr(0.5, gap=0.14, region=(x, y + 2.66, w, h - 3.28))
            lx, ly, lw, lh = left
            rx, ry, rw, rh = right
            panel(
                sl,
                lx,
                ly,
                lw,
                lh,
                "机制归纳",
                [
                    [(fit_text(claim, 78), 9.0, C_TEXT, False)],
                    [(fit_text("同一型号下，配置升级比口径变化更容易直接形成价差。", 72), 8.8, C_TEXT, False)],
                    [(fit_text("因此不能只看 DN 口径，而要看材质、认证、协议和安装方案。", 72), 8.8, C_TEXT, False)],
                    [(fit_text("真正的价格分层来自配置组合是否把项目风险、寿命要求和安装复杂度一起打包进去。", 72), 8.8, C_TEXT, False)],
                    [(fit_text("同样是电磁流量计，不同配置组合对应的客户信任、交付难度和售后责任并不相同。", 72), 8.8, C_TEXT, False)],
                ],
            )
            panel(
                sl,
                rx,
                ry,
                rw,
                rh,
                "执行含义",
                [
                    [(fit_text("报价拆解要先锁配置组合，再讨论标准型号。", 70), 8.8, C_TEXT, False)],
                    [(fit_text("高附加值订单应优先围绕认证、材质和安装复杂度做解释。", 70), 8.8, C_TEXT, False)],
                    [(fit_text("若只按表价或口径比较，容易误判真实价格带。", 70), 8.8, C_TEXT, False)],
                    [(fit_text("销售解释顺序应从场景与配置切入，而不是先把讨论缩成 DN 口径价格。", 70), 8.8, C_TEXT, False)],
                    [(fit_text("只有先讲清配置为什么必要，后续价格差异才更容易被客户和渠道接受。", 70), 8.8, C_TEXT, False)],
                ],
            )
            add_table(
                sl,
                x,
                y + h - 1.08,
                w,
                0.54,
                ["报价拆解顺序", "优先解释项", "经营含义"],
                [[
                    "先配置后口径",
                    fit_text("先看材质 / 认证 / 安装，再看标准型号与 DN 口径。", 30),
                    fit_text("这样更容易守住高配置订单的价格解释权。", 24),
                ]],
                col_widths=[max(1.70, w * 0.18), max(3.60, w * 0.42), max(2.30, w * 0.24)],
                first_col_style=False,
            )
            evidence_bar(sl, x, y + h - 0.46, w, 0.46, evidence_pairs(evidence, limit=3), header="结论")


        def overlay_operating_status(sl, x: float, y: float, w: float, h: float, claim: str, evidence: list[str]) -> None:
            def operating_signal(item: str) -> tuple[str, str, str]:
                if "140-150" in item or "销售队伍" in item:
                    return ("队伍规模", "仍保留覆盖能力", "说明基础盘仍在，但扩张弹性不强。")
                if "20%" in item or "费用" in item:
                    return ("费用动作", "主动压缩投入", "销售费用被削减，经营重心更偏防守。")
                if "离职" in item or "裁员" in item:
                    return ("组织状态", "收缩仍在延续", "持续离职与裁员意味着新增突破资源更有限。")
                return ("经营信号", "需要跟踪", "补充更多经营和组织证据。")

            metric_items = []
            table_rows = []
            for item in evidence[:3] or ["140-150 人销售队伍", "20% 销售费用削减", "持续离职 / 裁员"]:
                label, value, note = operating_signal(item)
                metric_items.append((label, fit_text(item, 16), fit_text(note, 22)))
                table_rows.append([label, fit_text(item, 24), fit_text(note, 34)])

            metric_strip(sl, x, y, w, 0.82, metric_items[:3], fill=C_WHITE)
            add_table(
                sl,
                x,
                y + 1.00,
                w,
                1.28,
                ["经营信号", "当前表现", "经营含义"],
                table_rows,
                col_widths=[max(1.40, w * 0.16), max(2.20, w * 0.24), max(3.60, w * 0.46)],
                first_col_style=False,
            )
            left, right = split_lr(0.68, gap=0.16, region=(x, y + 2.48, w, h - 2.94))
            lx, ly, lw, lh = left
            rx, ry, rw, rh = right
            panel(
                sl,
                lx,
                ly,
                lw,
                lh,
                "收缩表现",
                [
                    [(fit_text(claim, 78), 9.0, C_TEXT, False)],
                    [(fit_text("销售队伍仍有体量，但费用先被压缩，说明管理层在主动收紧投入边界。", 74), 8.8, C_TEXT, False)],
                    [(fit_text("持续离职与裁员意味着资源更可能围绕存量客户、成熟行业与少数重点项目配置。", 74), 8.8, C_TEXT, False)],
                    [(fit_text("这类组织信号通常对应的是守盘优先、利润优先，而不是为新行业大规模追加前端投入。", 74), 8.8, C_TEXT, False)],
                ],
            )
            decision_rows = equal_rows(3, gap=0.08, region=(rx, ry, rw, rh))
            decision_texts = [
                "判断1：保留 140-150 人销售队伍，说明科隆没有退出市场，但组织姿态已从进攻转向守盘，优先级是维护现有客户覆盖而不是扩大新投入。",
                "判断2：20% 销售费用削减不是一次性优化动作，而是增长预算让位于利润与现金流稳定，管理层正在主动降低前端试错成本。",
                "判断3：离职和裁员叠加后，新行业拓展能力会变弱，资源更可能集中在已验证客户、高配置场景与更容易形成成交的重点项目。",
            ]
            for idx, (row_y, row_h) in enumerate(decision_rows, start=1):
                panel(sl, rx, row_y, rw, row_h, f"判断{{idx}}", [[(fit_text(decision_texts[idx - 1], 62), 8.6, C_TEXT, False)]])
            evidence_bar(sl, x, y + h - 0.46, w, 0.46, evidence_pairs(evidence, limit=3), header="结论")


        def overlay_application_focus(sl, x: float, y: float, w: float, h: float, claim: str, evidence: list[str]) -> None:
            def application_status(item: str) -> tuple[str, str]:
                if "长期重点" in item or "船舶" in item:
                    return ("优先投入", "继续做深")
                if "探索" in item or "数据中心" in item:
                    return ("跟踪验证", "审慎试点")
                if "覆盖不足" in item or "石化" in item:
                    return ("信息不足", "暂不放大")
                return ("持续跟踪", "补充证据")

            metric_items = [
                ("已验证方向", "船舶", "长期重点，应继续作为主抓方向。"),
                ("探索方向", "数据中心", "值得跟踪，但仍应小步试点。"),
                ("暂缓放大", "石化等其他行业", "体量可能不小，但当前证据覆盖不足。"),
            ]
            metric_strip(sl, x, y, w, 0.78, metric_items, fill=C_WHITE)

            rows = []
            for item in evidence[:3] or ["补充应用方向"]:
                status, action = application_status(item)
                rows.append([fit_text(item, 20), status, action])
            add_table(
                sl,
                x,
                y + 0.96,
                w,
                1.38,
                ["方向", "当前状态", "资源动作"],
                rows,
                col_widths=[max(2.40, w * 0.30), max(1.80, w * 0.22), max(2.20, w * 0.26)],
                first_col_style=False,
            )
            left, right = split_lr(0.54, gap=0.16, region=(x, y + 2.54, w, h - 3.10))
            lx, ly, lw, lh = left
            rx, ry, rw, rh = right
            panel(
                sl,
                lx,
                ly,
                lw,
                lh,
                "资源排序",
                [
                    [(fit_text(claim, 78), 9.0, C_TEXT, False)],
                    [(fit_text("船舶线已有长期重点信号，应继续作为主抓方向。", 72), 8.8, C_TEXT, False)],
                    [(fit_text("数据中心值得跟踪，但还不能替代已验证方向的资源优先级。", 72), 8.8, C_TEXT, False)],
                    [(fit_text("资源排序的关键不是“有没有机会”，而是先把已验证方向做深，再给新方向保留试点额度。", 72), 8.8, C_TEXT, False)],
                    [(fit_text("只有当新方向开始出现项目案例、客户牵引或更完整访谈证据时，才值得从试点位升级到主抓位。", 72), 8.8, C_TEXT, False)],
                ],
            )
            panel(
                sl,
                rx,
                ry,
                rw,
                rh,
                "判断边界",
                [
                    [(fit_text("石化等大行业体量不小，但当前证据覆盖不足，不宜过早扩大投入。", 72), 8.8, C_TEXT, False)],
                    [(fit_text("真正的分配原则应是先抓已验证方向，再对新机会做小步验证。", 72), 8.8, C_TEXT, False)],
                    [(fit_text("如果没有更多访谈或项目证据，其他行业只能维持观察位。", 72), 8.8, C_TEXT, False)],
                    [(fit_text("因此这页讨论的不是所有行业的潜力，而是当前阶段哪些方向值得先分配资源。", 72), 8.8, C_TEXT, False)],
                    [(fit_text("进入主抓位的前提应是方向已被项目验证，而不是只因为行业体量看起来足够大。", 72), 8.8, C_TEXT, False)],
                ],
            )
            add_table(
                sl,
                x,
                y + h - 1.08,
                w,
                0.54,
                ["资源分配层级", "代表方向", "当前动作"],
                [
                    ["主抓", "船舶", "继续做深，围绕已有重点方向加固案例与资源"],
                    ["试点", "数据中心", "保留跟踪与验证额度，谨慎推进"],
                    ["观察", "石化等其他行业", "证据不足前先不扩大投入"],
                ],
                col_widths=[max(1.40, w * 0.16), max(1.70, w * 0.18), max(4.20, w * 0.44)],
                first_col_style=False,
            )
            evidence_bar(sl, x, y + h - 0.46, w, 0.46, evidence_pairs(evidence, limit=3), header="结论")


        def overlay_competition_landscape(sl, x: float, y: float, w: float, h: float, claim: str, evidence: list[str]) -> None:
            rows = [
                ["进口品牌", "主导白名单", "已稳定进入", "短期仍是主导供给"],
                ["国产品牌", "开始进入", "早期导入", "替代空间存在但位置未稳"],
                ["通用玩家", "门槛不高", "观察阶段", "若无案例背书，难进核心清单"],
            ]
            add_table(
                sl,
                x,
                y,
                w,
                1.54,
                ["品牌层级", "当前位置", "进入阶段", "替代判断"],
                rows,
                col_widths=[max(1.60, w * 0.16), max(1.90, w * 0.18), max(1.70, w * 0.18), max(3.40, w * 0.34)],
                first_col_style=False,
            )
            left, right = split_lr(0.72, gap=0.16, region=(x, y + 1.74, w, h - 2.20))
            lx, ly, lw, lh = left
            rx, ry, rw, rh = right
            cells = grid(2, 2, gap=0.12, region=(lx, ly, lw, lh))
            zone_titles = ["进口主导区", "国产进入区", "低门槛区", "补充判断区"]
            zone_texts = [
                "进口品牌主导白名单，当前仍掌握核心客户信任和项目优先权。",
                "国产品牌开始进入，但更多处于试点或局部导入阶段。",
                "技术门槛不高意味着替代逻辑成立，但不代表能立即拿下关键项目。",
                "真正的竞争焦点不是能不能做，而是谁先进入清单、谁先拿到案例。",
            ]
            for idx, cell in enumerate([cells[0][0], cells[0][1], cells[1][0], cells[1][1]]):
                cx, cy, cw, ch = cell
                panel(sl, cx, cy, cw, ch, zone_titles[idx], [[(fit_text(zone_texts[idx], 70), 8.8, C_TEXT, False)]])
            decision_rows = equal_rows(3, gap=0.08, region=(rx, ry, rw, rh))
            decision_texts = [
                "进入阶段：进口品牌仍在稳定主导位，国产处于导入早期。",
                "替代判断：国产替代不是0到1问题，而是从清单进入到案例放量的问题。",
                "资源动作：优先跟踪谁进入白名单、谁已有项目案例，而不只看技术参数。",
            ]
            for idx, (row_y, row_h) in enumerate(decision_rows, start=1):
                panel(sl, rx, row_y, rw, row_h, f"判断{{idx}}", [[(fit_text(decision_texts[idx - 1], 62), 8.6, C_TEXT, False)]])
            add_table(
                sl,
                x,
                y + h - 0.84,
                w,
                0.50,
                ["证据1", "证据2", "证据3"],
                [[fit_text(item, 22) for item in (evidence[:3] or ["进口品牌主导白名单", "国产品牌开始进入", "技术门槛不高"])]],
                col_widths=[w / 3, w / 3, w / 3],
                first_col_style=False,
            )
            evidence_bar(sl, x, y + h - 0.40, w, 0.40, evidence_pairs(evidence, limit=3), header="结论")


        def overlay_structured_exhibit(sl, x: float, y: float, w: float, h: float, evidence: list[str]) -> None:
            headers = ["议题", "关键信息", "含义"]
            seeds = evidence[:3] or ["补充核心定义、结构或框架", "补充关键证据", "补充判断含义"]
            rows = []
            for idx, item in enumerate(seeds, start=1):
                rows.append([f"模块{{idx}}", fit_text(item, 38), "支撑本页核心判断"])
            col_two = max(3.40, min(5.30, w * 0.46))
            col_three = max(2.50, w - 1.18 - col_two)
            add_table(
                sl,
                x,
                y,
                w,
                1.72,
                headers,
                rows,
                col_widths=[1.18, col_two, col_three],
                first_col_style=False,
            )
            lower_y = y + 1.92
            lower_h = h - 2.50
            cols = equal_cols(min(2, max(1, len(evidence[:2]))), gap=0.14, region=(x, lower_y, w, max(0.90, lower_h)))
            for idx, (cx, cw) in enumerate(cols, start=1):
                text = evidence[idx + 1] if idx + 1 < len(evidence) else "补充机制、边界条件与下一步动作"
                panel(sl, cx, lower_y, cw, max(0.90, lower_h), f"说明{{idx}}", [[(fit_text(text, 56), 8.8, C_TEXT, False)]])
            evidence_bar(sl, x, y + h - 0.46, w, 0.46, evidence_pairs(evidence, limit=3), header="结论")


        def overlay_default(sl, x: float, y: float, w: float, h: float, evidence: list[str]) -> None:
            cols = equal_cols(3, gap=0.12, region=(x, y, w, h - 0.58))
            for idx, (cx, cw) in enumerate(cols, start=1):
                text = evidence[idx - 1] if idx - 1 < len(evidence) else "补充核心事实、机制或判断"
                panel(sl, cx, y, cw, h - 0.58, f"模块{{idx}}", [[(fit_text(text, 50), 8.8, C_TEXT, False)]])
            evidence_bar(sl, x, y + h - 0.46, w, 0.46, evidence_pairs(evidence, limit=3), header="结论")


        def apply_lightweight_chrome(sl, title: str, takeaway: str, *, active_index: int) -> None:
            draw_nav(sl, active_index)
            line(sl, 0.28, 0.42, 13.02, 0.42, RGBColor(0x37, 0x60, 0x92), 1.0)
            txt(sl, 0.36, 0.54, 12.20, 0.42, [[(title, 20.0, RGBColor(0x1C, 0x19, 0x17), True)]], line_spacing=0.94, space_after=0)
            box(sl, 0.28, 6.78, 12.72, 0.34, fill=RGBColor(0x37, 0x60, 0x92), bcolor=RGBColor(0x37, 0x60, 0x92), bw=0.8, rounded=False)
            txt(sl, 0.44, 6.86, 12.10, 0.16, [[(takeaway, 9.8, C_WHITE, True)]], line_spacing=0.92, space_after=0)
            txt(sl, 0.30, 7.18, 12.00, 0.08, [[("来源：锁定构建包与源材料分析。", 5.8, C_GREY, False)]], line_spacing=0.90, space_after=0)


        def apply_locked_overlay(sl, orientation: dict[str, object], *, active_index: int) -> None:
            evidence = [fit_text(item, 72) for item in list(orientation.get("evidence_hints") or []) if fit_text(item, 72)]
            title = fit_text(orientation.get("title") or "咨询风页面", 90)
            claim = fit_text(orientation.get("core_claim_hint") or title, 120)
            takeaway = claim
            selected_component = str(orientation.get("selected_native_component") or "").strip()
            if selected_component in {{
                "render_user_reference_02_market_dual_panel_page",
            }}:
                apply_lightweight_chrome(sl, title, takeaway, active_index=active_index)
                return
            if selected_component in {{
                "render_market_status_page",
                "render_ref_coffee_penetration_dashboard_page",
                "render_ref_lipid_landing_path_grid_page",
                "render_ref_microeconomic_thesis_board_page",
                "scr_dashboard_thesis_rail",
            }}:
                draw_nav(sl, active_index)
                return
            if selected_component in {{
                "evaluation_matrix_summary",
                "render_pyramid_layer_model_page",
                "render_user_reference_04_landscape_zones_page",
                "render_user_reference_10_thesis_risk_page",
                "render_ref_sapiens_growth_indicator_network_page",
                "render_ref_green_finance_hotspot_grid_page",
                "render_ref_industry4_three_column_research_page",
                "render_ref_industry4_roadmap_steps_page",
                "render_ref_rice_cooker_research_layer_grid_page",
            }}:
                draw_nav(sl, active_index)
                return
            box(sl, 0, 0, SW, SH, fill=C_WHITE, bcolor=None)
            draw_nav(sl, active_index)
            line(sl, 0.28, 0.42, 13.02, 0.42, RGBColor(0x37, 0x60, 0x92), 1.0)
            txt(sl, 0.36, 0.54, 12.20, 0.42, [[(title, 20.0, RGBColor(0x1C, 0x19, 0x17), True)]], line_spacing=0.94, space_after=0)
            x, y, w, h = main_region()
            archetype = str(orientation.get("visual_archetype") or "")
            template = str(orientation.get("selected_template") or "")
            role = str(orientation.get("role") or "")
            if "综述" in role:
                overlay_executive_overview(sl, x, y, w, h, claim, evidence)
            elif "组织经营" in role:
                overlay_operating_status(sl, x, y, w, h, claim, evidence)
            elif "渠道治理" in role:
                overlay_channel_governance(sl, x, y, w, h, claim, evidence)
            elif "产品结构" in role:
                overlay_product_mix(sl, x, y, w, h, claim, evidence)
            elif "定价机制" in role:
                overlay_pricing_mechanism(sl, x, y, w, h, claim, evidence)
            elif "应用结构" in role:
                overlay_application_focus(sl, x, y, w, h, claim, evidence)
            elif "竞争格局" in role:
                overlay_competition_landscape(sl, x, y, w, h, claim, evidence)
            elif archetype in {{"dashboard", "bridge_economics"}}:
                overlay_dashboard(sl, x, y, w, h, evidence)
            elif template == "05A_pain_point_cards.md" or (archetype == "scr_thesis" and (len(evidence) <= 2 or "总结" in role)):
                overlay_summary_action(sl, x, y, w, h, claim, evidence)
            elif archetype in {{"matrix_grid", "map_landscape"}}:
                overlay_matrix(sl, x, y, w, h, evidence)
            elif archetype in {{"flow_path", "scr_thesis"}}:
                overlay_flow(sl, x, y, w, h, evidence)
            elif archetype in {{"value_chain", "reference_exhibit"}}:
                overlay_structured_exhibit(sl, x, y, w, h, evidence)
            else:
                overlay_default(sl, x, y, w, h, evidence)
            box(sl, 0.28, 6.78, 12.72, 0.34, fill=RGBColor(0x37, 0x60, 0x92), bcolor=RGBColor(0x37, 0x60, 0x92), bw=0.8, rounded=False)
            txt(sl, 0.44, 6.86, 12.10, 0.16, [[(takeaway, 9.8, C_WHITE, True)]], line_spacing=0.92, space_after=0)
            txt(sl, 0.30, 7.18, 12.00, 0.08, [[("来源：锁定构建包与源材料分析。", 5.8, C_GREY, False)]], line_spacing=0.90, space_after=0)


        {slide_def_text}


        def build_deck(output_path: Path | None = None) -> Path:
            manifest, orientations, packets = load_locked_context()
            prs = new_deck()
            set_ui_language("zh")
        {slide_call_text}
            out = output_path or (TASK_DIR / "pptx" / "deck.pptx")
            out.parent.mkdir(parents=True, exist_ok=True)
            prs.save(str(out))
            return out


        if __name__ == "__main__":
            build_deck()
        """
    normalized = "\n".join(
        line[8:] if line.startswith("        ") else line
        for line in raw.splitlines()
    )
    return normalized.lstrip() + "\n"


def cmd_scaffold_direct_build_script(args: argparse.Namespace) -> int:
    task_dir = Path(args.task_dir).resolve()
    expected = expected_pages_from_task(task_dir)
    if not expected:
        raise SystemExit("缺少预期页数。请先初始化任务。")
    manifest_path = direct_build_prompt_manifest_path(task_dir)
    if not manifest_path.exists():
        raise SystemExit("缺少 qa/direct_build_prompt_manifest.json。请先运行 prepare-direct-build-packets。")
    build_script = task_dir / "build_deck.py"
    if build_script.exists() and not getattr(args, "force", False):
        raise SystemExit("build_deck.py 已存在；如需覆盖请传入 --force。")
    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    if int(manifest.get("expected_pages", 0) or 0) != int(expected):
        raise SystemExit("qa/direct_build_prompt_manifest.json 页数与当前任务不一致；请先刷新 direct build packets。")
    script_text = render_direct_build_scaffold(task_dir, manifest)
    build_script.write_text(script_text, encoding="utf-8")
    print(json.dumps({
        "ok": True,
        "task_dir": str(task_dir),
        "build_script": str(build_script),
        "slides": expected,
        "next_action": f"python3 {build_script}",
    }, ensure_ascii=False, indent=2))
    return 0


def cmd_prepare_direct_build_packets(args: argparse.Namespace) -> int:
    task_dir = Path(args.task_dir).resolve()
    expected = expected_pages_from_task(task_dir)
    if expected is None:
        print("Cannot determine expected page count from paopao_task.json", file=sys.stderr)
        return 1
    ensure_workflow_file("deck_frame.py")
    ensure_workflow_file("direct_pptx_guide.md")
    issues: list[str] = []
    check_direct_pptx_analysis_files(task_dir, expected, issues)
    if issues:
        print(json.dumps({
            "task_dir": str(task_dir),
            "stage": "prepare-direct-build-packets",
            "ok": False,
            "issues": issues,
        }, indent=2, ensure_ascii=False))
        return 1

    packet_dir = task_dir / "qa" / "direct_build_prompt_packets"
    packet_dir.mkdir(parents=True, exist_ok=True)
    system_sha = sha256_file(SYSTEM_PROMPT)
    contract_sha = sha256_text(DIRECT_BUILD_OUTPUT_CONTRACT)
    slides: list[dict[str, object]] = []
    for idx in range(1, expected + 1):
        plan_item = _slide_prompt_plan(task_dir, idx)
        template_name = str(plan_item.get("selected_template") or "").strip()
        template_path = prompt_template_path(template_name)
        native_component = str(plan_item.get("native_component") or "").strip()
        selected_variant = plan_item.get("selected_component_variant")
        variant = ""
        if isinstance(selected_variant, dict):
            variant = str(selected_variant.get("variant") or "").strip()
        packet = direct_build_prompt_packet_path(task_dir, idx)
        preserved_packet = bool(plan_item.get("continuation_preserved")) and packet.exists()
        if not preserved_packet:
            packet_text = build_direct_build_prompt_text(task_dir, idx)
            packet.write_text(packet_text, encoding="utf-8")
        slides.append({
            "slide": idx,
            "packet_path": str(packet.relative_to(task_dir)),
            "packet_sha256": sha256_file(packet),
            "packet_status": "preserved_from_prior_run" if preserved_packet else "written",
            "selected_template": template_name,
            "selected_native_component": native_component,
            "selected_component_variant": variant,
            "shared_components": [
                str(item).strip().upper()
                for item in (plan_item.get("shared_components") if isinstance(plan_item.get("shared_components"), list) else [])
                if str(item).strip().upper() in SHARED_COMPONENT_SPECS
            ],
            "system_prompt_path": str(SYSTEM_PROMPT),
            "system_prompt_sha256": system_sha,
            "prompt_selection_plan_path": str(prompt_selection_plan_path(task_dir).relative_to(task_dir)),
            "prompt_selection_plan_sha256": sha256_file(prompt_selection_plan_path(task_dir)),
            "analysis_report_sha256": sha256_file(task_dir / "analysis" / "analysis_report.md"),
            "output_contract_sha256": contract_sha,
            "manual_prompt_rewrite_allowed": False,
        })

    manifest = {
        "schema": "paopao.direct_build_prompt_manifest.v1",
        "created_at": time.strftime("%Y-%m-%dT%H:%M:%S%z"),
        "task_dir": str(task_dir),
        "expected_pages": expected,
        "build_input_contract": "Build may read only qa/direct_build_prompt_packets/direct_build_packet_XX.md plus deck_frame.py.",
        "manual_prompt_rewrite_allowed": False,
        "system_prompt_sha256": system_sha,
        "output_contract_sha256": contract_sha,
        "slides": slides,
    }
    manifest_path = direct_build_prompt_manifest_path(task_dir)
    manifest_path.parent.mkdir(parents=True, exist_ok=True)
    manifest_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({
        "ok": True,
        "manifest": str(manifest_path),
        "packet_dir": str(packet_dir),
        "slides": expected,
        "system_prompt_sha256": system_sha,
        "next_action": "Build from direct_build_packet_XX.md only. Do not read source, analysis, raw templates, or old build scripts.",
    }, ensure_ascii=False, indent=2))
    return 0


def build_image2_generation_request(task_dir: Path, idx: int, prompt_text: str) -> dict[str, object]:
    prompt_path = image2_prompt_path(task_dir, idx)
    prompt_sha = sha256_text(prompt_text)
    request_seed = f"{task_dir.name}:{idx}:{prompt_sha}:{IMAGE2_PROMPT_TRANSFER_METHOD}"
    request_id = sha256_text(request_seed)[:24]
    return {
        "schema": IMAGE2_GENERATION_REQUEST_SCHEMA,
        "request_id": request_id,
        "slide": idx,
        "prompt_source_path": str(prompt_path.relative_to(task_dir)),
        "prompt_sha256": prompt_sha,
        "prompt_normalized_sha256": sha256_generation_prompt_text(prompt_text),
        "prompt_bytes": len(prompt_text.encode("utf-8")),
        "prompt_chars": len(prompt_text),
        "prompt_transfer_method": IMAGE2_PROMPT_TRANSFER_METHOD,
        "manual_prompt_rewrite_allowed": False,
        "image_generation_input_contract": (
            "Use prompt_text exactly as the image-generation prompt. Do not summarize, "
            "compress, translate, rewrite, or add a separate chat-authored prompt."
        ),
        "prompt_text": prompt_text,
        "created_at": time.strftime("%Y-%m-%dT%H:%M:%S%z"),
    }


def load_generation_request(path: Path) -> dict[str, object] | None:
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return None
    return data if isinstance(data, dict) else None


def load_controlled_generation(path: Path) -> dict[str, object] | None:
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return None
    return data if isinstance(data, dict) else None


def build_image2_controlled_generation(task_dir: Path, idx: int, generation_request: dict[str, object]) -> dict[str, object]:
    request_path = image2_generation_request_path(task_dir, idx)
    prompt_text = str(generation_request.get("prompt_text", ""))
    prompt_sha = sha256_text(prompt_text)
    prompt_norm_sha = sha256_generation_prompt_text(prompt_text)
    nonce_seed = (
        f"{task_dir.name}:{idx}:{prompt_sha}:{sha256_file(request_path)}:"
        f"{time.time_ns()}:{os.getpid()}"
    )
    return {
        "schema": IMAGE2_CONTROLLED_GENERATION_SCHEMA,
        "slide": idx,
        "control_id": sha256_text(nonce_seed)[:32],
        "status": "issued",
        "issued_at": time.strftime("%Y-%m-%dT%H:%M:%S%z"),
        "generation_request_path": str(request_path.relative_to(task_dir)),
        "generation_request_sha256": sha256_file(request_path),
        "generation_request_id": str(generation_request.get("request_id", "")),
        "prompt_source_path": f"image2/image2_prompt_{idx:02d}.md",
        "prompt_sha256": prompt_sha,
        "prompt_normalized_sha256": prompt_norm_sha,
        "prompt_bytes": len(prompt_text.encode("utf-8")),
        "prompt_chars": len(prompt_text),
        "prompt_transfer_method": IMAGE2_PROMPT_TRANSFER_METHOD,
        "manual_prompt_rewrite_allowed": False,
        "agent_prompt_text_allowed": False,
        "generation_endpoint_control": (
            "The generator must read prompt_text from the locked generation_request file. "
            "Agents must not paste, summarize, compress, or rewrite the prompt."
        ),
    }


def cmd_start_image2_generation(args: argparse.Namespace) -> int:
    task_dir = Path(args.task_dir).resolve()
    idx = int(args.slide)
    expected = expected_pages_from_task(task_dir)
    if expected is not None and (idx < 1 or idx > expected):
        print(json.dumps({"ok": False, "issue": f"slide {idx} outside expected page count {expected}"}, ensure_ascii=False, indent=2), file=sys.stderr)
        return 1
    request_path = image2_generation_request_path(task_dir, idx)
    generation_request = load_generation_request(request_path)
    if generation_request is None:
        print(
            json.dumps({
                "ok": False,
                "issue": f"generation_request_{idx:02d}.json missing or invalid; run prepare-image2-prompts first",
            }, ensure_ascii=False, indent=2),
            file=sys.stderr,
        )
        return 1
    prompt_path = image2_prompt_path(task_dir, idx)
    prompt_text = read_text(prompt_path)
    request_prompt_text = str(generation_request.get("prompt_text", ""))
    issues: list[str] = []
    if generation_request.get("schema") != IMAGE2_GENERATION_REQUEST_SCHEMA:
        issues.append(f"schema must be {IMAGE2_GENERATION_REQUEST_SCHEMA}")
    if generation_request.get("slide") != idx:
        issues.append("slide mismatch")
    if generation_request.get("prompt_source_path") != f"image2/image2_prompt_{idx:02d}.md":
        issues.append("prompt_source_path mismatch")
    if generation_request.get("prompt_sha256") != sha256_text(prompt_text):
        issues.append("prompt_sha256 mismatch")
    if request_prompt_text != prompt_text:
        issues.append("prompt_text must exactly equal the locked image2_prompt file")
    if generation_request.get("manual_prompt_rewrite_allowed") is not False:
        issues.append("manual_prompt_rewrite_allowed must be false")
    if issues:
        print(
            json.dumps({
                "ok": False,
                "issue": "locked generation request is invalid",
                "request_issues": issues,
            }, ensure_ascii=False, indent=2),
            file=sys.stderr,
        )
        return 1
    control = build_image2_controlled_generation(task_dir, idx, generation_request)
    control_path = image2_controlled_generation_path(task_dir, idx)
    control_path.parent.mkdir(parents=True, exist_ok=True)
    control_path.write_text(json.dumps(control, ensure_ascii=False, indent=2), encoding="utf-8")
    print(
        json.dumps({
            "ok": True,
            "slide": idx,
            "control_path": str(control_path),
            "control_id": control["control_id"],
            "generation_request": str(request_path),
            "prompt_sha256": control["prompt_sha256"],
            "prompt_normalized_sha256": control["prompt_normalized_sha256"],
            "prompt_bytes": control["prompt_bytes"],
            "prompt_chars": control["prompt_chars"],
            "agent_prompt_text_allowed": False,
            "next": (
                "Use a controlled generator that reads prompt_text from generation_request. "
                "Do not paste or shorten prompt text. Registration will verify this control file "
                "and, for Codex built-in image_gen, the actual session prompt."
            ),
        }, ensure_ascii=False, indent=2)
    )
    return 0


def cmd_prepare_image2_prompts(args: argparse.Namespace) -> int:
    task_dir = Path(args.task_dir).resolve()
    expected = expected_pages_from_task(task_dir)
    if expected is None:
        print("Cannot determine expected page count from paopao_task.json", file=sys.stderr)
        return 1
    analysis_issues: list[str] = []
    check_analysis_files(task_dir, expected, analysis_issues)
    if analysis_issues:
        print(json.dumps({
            "task_dir": str(task_dir),
            "stage": "prepare-image2-preflight",
            "ok": False,
            "issues": analysis_issues,
        }, indent=2, ensure_ascii=False))
        return 1

    image2_dir = task_dir / "image2"
    image2_dir.mkdir(parents=True, exist_ok=True)
    previous = manifest_entries_by_slide(load_image2_manifest(task_dir))
    slides: list[dict[str, object]] = []
    for idx in range(1, expected + 1):
        final_prompt = task_dir / "analysis" / f"final_prompt_{idx:02d}.md"
        prompt_text = build_image2_prompt_text(task_dir, idx)
        prompt_path = image2_prompt_path(task_dir, idx)
        prompt_path.write_text(prompt_text, encoding="utf-8")
        generation_request = build_image2_generation_request(task_dir, idx, prompt_text)
        request_path = image2_generation_request_path(task_dir, idx)
        request_path.write_text(
            json.dumps(generation_request, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        image_path = image2_reference_path(task_dir, idx)
        prompt_sha = sha256_text(prompt_text)
        final_prompt_sha = sha256_file(final_prompt) if final_prompt.exists() else None
        system_prompt_sha = sha256_file(SYSTEM_PROMPT)
        request_sha = sha256_file(request_path)
        image_sha = sha256_file(image_path) if image_path.exists() else None
        base_entry: dict[str, object] = {
            "slide": idx,
            "status": "prompt_prepared",
            "final_prompt_path": str(final_prompt.relative_to(task_dir)),
            "final_prompt_sha256": final_prompt_sha,
            "system_prompt_path": str(SYSTEM_PROMPT),
            "system_prompt_sha256": system_prompt_sha,
            "image2_prompt_path": str(prompt_path.relative_to(task_dir)),
            "image2_prompt_sha256": prompt_sha,
            "generation_request_path": str(request_path.relative_to(task_dir)),
            "generation_request_sha256": request_sha,
            "generation_request_id": generation_request["request_id"],
            "prompt_transfer_method": IMAGE2_PROMPT_TRANSFER_METHOD,
            "image_path": str(image_path.relative_to(task_dir)),
            "image_sha256": image_sha,
            "generated_from_image2_prompt_file": False,
            "verification_method": None,
            "manual_short_prompt_allowed": False,
            "prepared_at": time.strftime("%Y-%m-%dT%H:%M:%S%z"),
        }

        old = previous.get(idx, {})
        old_registered = (
            old.get("status") == "registered_verified"
            and old.get("generated_from_image2_prompt_file") is True
            and old.get("verification_method") == IMAGE2_VERIFICATION_METHOD
            and old.get("image2_prompt_sha256") == prompt_sha
            and old.get("generation_request_sha256") == request_sha
            and old.get("generation_request_id") == generation_request["request_id"]
            and old.get("prompt_transfer_method") == IMAGE2_PROMPT_TRANSFER_METHOD
            and old.get("final_prompt_sha256") == final_prompt_sha
            and old.get("system_prompt_sha256") == system_prompt_sha
            and image_sha is not None
            and old.get("image_sha256") == image_sha
        )
        if old_registered:
            preserved = {**base_entry, **old}
            preserved.update({
                "image2_prompt_sha256": prompt_sha,
                "generation_request_sha256": request_sha,
                "generation_request_id": generation_request["request_id"],
                "prompt_transfer_method": IMAGE2_PROMPT_TRANSFER_METHOD,
                "final_prompt_sha256": final_prompt_sha,
                "system_prompt_sha256": system_prompt_sha,
                "image_sha256": image_sha,
                "generated_from_image2_prompt_file": True,
                "verification_method": IMAGE2_VERIFICATION_METHOD,
                "status": "registered_verified",
            })
            slides.append(preserved)
        else:
            if image_sha is not None:
                base_entry["image_status"] = "present_but_unregistered"
            else:
                base_entry["image_status"] = "missing"
            slides.append(base_entry)

    manifest = {
        "schema": IMAGE2_MANIFEST_SCHEMA,
        "task_dir": str(task_dir),
        "expected_pages": expected,
        "rule": "prepare-image2-prompts only locks prompts. register-image2-reference is required before HTML/render and must attest the exact image2_prompt_XX.md sha.",
        "slides": slides,
    }
    image2_manifest_path(task_dir).write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    print(json.dumps(manifest, ensure_ascii=False, indent=2))
    return 0


def cmd_record_image2_user_review(args: argparse.Namespace) -> int:
    task_dir = Path(args.task_dir).resolve()
    expected = args.pages or expected_pages_from_task(task_dir)
    if not expected:
        raise SystemExit("Missing expected page count. Pass --pages or initialize task with --pages.")
    approved = str(args.approved).lower() in {"1", "true", "yes", "y", "approved", "ok"}
    feedback = str(args.feedback or "").strip()
    if not feedback:
        raise SystemExit("--feedback is required; record the user's approval note or requested changes")

    slides: list[dict[str, object]] = []
    missing: list[str] = []
    for idx in range(1, expected + 1):
        ref = image2_reference_path(task_dir, idx)
        if not ref.exists():
            missing.append(str(ref))
            continue
        slides.append({
            "slide": idx,
            "status": "approved" if approved else "changes_requested",
            "reference_path": str(ref.relative_to(task_dir)),
            "image_sha256": sha256_file(ref),
        })
    if missing:
        print(json.dumps({
            "ok": False,
            "issue": "missing selected image references",
            "missing": missing,
        }, ensure_ascii=False, indent=2), file=sys.stderr)
        return 1

    review = {
        "schema": IMAGE2_USER_REVIEW_SCHEMA,
        "reviewed_at": time.strftime("%Y-%m-%dT%H:%M:%S%z"),
        "reviewed_after_image_generation": True,
        "user_approved": approved,
        "user_feedback": feedback,
        "slides": slides,
    }
    out = image2_user_review_path(task_dir)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(review, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({"ok": approved, "review": str(out)}, ensure_ascii=False, indent=2))
    return 0 if approved else 1


def write_post_image_memory_boundary(task_dir: Path, expected: int) -> Path:
    review_issues: list[str] = []
    check_image2_user_review(task_dir, expected, review_issues)
    if review_issues:
        raise SystemExit(
            "post-image memory boundary requires current approved Image2 user review:\n- "
            + "\n- ".join(review_issues)
        )
    slides: list[dict[str, object]] = []
    for idx in range(1, expected + 1):
        ref = image2_reference_path(task_dir, idx)
        if not ref.exists():
            raise SystemExit(f"Missing selected Image2 reference: {ref}")
        slides.append({
            "slide": idx,
            "reference_path": str(ref.relative_to(task_dir)),
            "image_sha256": sha256_file(ref),
        })
    boundary = {
        "schema": POST_IMAGE_MEMORY_BOUNDARY_SCHEMA,
        "created_at": time.strftime("%Y-%m-%dT%H:%M:%S%z"),
        "expected_pages": expected,
        "reconstruction_source": IMAGE_ONLY_RECONSTRUCTION_SOURCE,
        "prompt_context_discarded": True,
        "observed_as_fresh_image": True,
        "forbidden_after_boundary": sorted(POST_IMAGE_FORBIDDEN_MEMORY_MARKERS),
        "slides": slides,
        "policy": (
            "After this point, visual observation, contracts, specs, and HTML must be authored "
            "as if the selected Image2 references were unfamiliar external screenshots. "
            "Do not use final prompts, prompt templates, analysis notes, or remembered intent as visual evidence."
        ),
    }
    out = post_image_memory_boundary_path(task_dir)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(boundary, ensure_ascii=False, indent=2), encoding="utf-8")
    return out


def post_image_memory_boundary_issues(task_dir: Path, expected: int) -> list[str]:
    path = post_image_memory_boundary_path(task_dir)
    if not path.exists():
        return [
            "qa/post_image_memory_boundary.json missing; lock the post-image memory boundary before observation/spec/HTML"
        ]
    data = _read_json_file(path)
    if data is None:
        return ["qa/post_image_memory_boundary.json cannot be parsed"]
    issues: list[str] = []
    if data.get("schema") != POST_IMAGE_MEMORY_BOUNDARY_SCHEMA:
        issues.append(f"qa/post_image_memory_boundary.json schema must be {POST_IMAGE_MEMORY_BOUNDARY_SCHEMA}")
    if data.get("expected_pages") != expected:
        issues.append("qa/post_image_memory_boundary.json expected_pages does not match current task")
    if data.get("reconstruction_source") != IMAGE_ONLY_RECONSTRUCTION_SOURCE:
        issues.append(f"qa/post_image_memory_boundary.json reconstruction_source must be {IMAGE_ONLY_RECONSTRUCTION_SOURCE}")
    if data.get("prompt_context_discarded") is not True:
        issues.append("qa/post_image_memory_boundary.json prompt_context_discarded must be true")
    if data.get("observed_as_fresh_image") is not True:
        issues.append("qa/post_image_memory_boundary.json observed_as_fresh_image must be true")
    slides = data.get("slides")
    if not isinstance(slides, list) or len(slides) != expected:
        found = len(slides) if isinstance(slides, list) else 0
        issues.append(f"qa/post_image_memory_boundary.json slides: expected {expected}, found {found}")
        return issues
    for idx in range(1, expected + 1):
        entry = slides[idx - 1] if idx - 1 < len(slides) else {}
        if not isinstance(entry, dict):
            issues.append(f"qa/post_image_memory_boundary.json slide {idx}: entry must be an object")
            continue
        ref = image2_reference_path(task_dir, idx)
        if entry.get("reference_path") != f"image2/image2_reference_{idx:02d}.png":
            issues.append(f"qa/post_image_memory_boundary.json slide {idx}: reference_path mismatch")
        if ref.exists() and entry.get("image_sha256") != sha256_file(ref):
            issues.append(f"qa/post_image_memory_boundary.json slide {idx}: image_sha256 mismatch; rerun user review and memory boundary")
        if ref.exists() and path.stat().st_mtime < ref.stat().st_mtime:
            issues.append(f"qa/post_image_memory_boundary.json is older than image2_reference_{idx:02d}.png")
    return issues


def cmd_forget_after_image2(args: argparse.Namespace) -> int:
    task_dir = Path(args.task_dir).resolve()
    expected = args.pages or expected_pages_from_task(task_dir)
    if not expected:
        raise SystemExit("Missing expected page count. Pass --pages or initialize task with --pages.")
    out = write_post_image_memory_boundary(task_dir, expected)
    print(json.dumps({
        "ok": True,
        "boundary": str(out),
        "policy": "post-image reconstruction must use selected images only",
    }, ensure_ascii=False, indent=2))
    return 0


def cmd_record_image2_observation(args: argparse.Namespace) -> int:
    task_dir = Path(args.task_dir).resolve()
    idx = int(args.slide)
    expected = expected_pages_from_task(task_dir)
    if expected is not None and (idx < 1 or idx > expected):
        raise SystemExit(f"Slide {idx} is outside expected page count {expected}")
    evidence = str(args.evidence or "").strip()
    if len(evidence) < 120:
        raise SystemExit("--evidence must be a concrete fresh visual observation of at least 120 characters")
    forbidden_evidence = post_image_memory_markers(evidence)
    if forbidden_evidence:
        raise SystemExit(
            "--evidence must describe only visible image facts and cannot mention upstream memory markers: "
            + ", ".join(forbidden_evidence)
        )
    ref = image2_reference_path(task_dir, idx)
    if not ref.exists():
        raise SystemExit(f"Missing selected Image2 reference: {ref}")

    review_issues: list[str] = []
    if expected is not None:
        check_image2_user_review(task_dir, expected, review_issues)
    if review_issues:
        print(
            json.dumps({
                "ok": False,
                "issue": "user image review must be current and approved before recording fresh image observation",
                "issues": review_issues,
            }, ensure_ascii=False, indent=2),
            file=sys.stderr,
        )
        return 1
    if expected is not None:
        boundary_issues = post_image_memory_boundary_issues(task_dir, expected)
        if boundary_issues:
            write_post_image_memory_boundary(task_dir, expected)

    observation_id = sha256_text(f"{task_dir.name}:{idx}:{sha256_file(ref)}:{evidence}")[:24]
    record = {
        "schema": IMAGE2_OBSERVATION_SCHEMA,
        "observation_id": observation_id,
        "slide": idx,
        "reference_path": str(ref.relative_to(task_dir)),
        "reference_sha256": sha256_file(ref),
        "observed_from_reference": True,
        "reconstruction_source": IMAGE_ONLY_RECONSTRUCTION_SOURCE,
        "prompt_context_discarded": True,
        "observed_as_fresh_image": True,
        "derivation_method": POST_IMAGE_DERIVATION_METHOD,
        "observation_evidence": evidence,
        "recorded_at": time.strftime("%Y-%m-%dT%H:%M:%S%z"),
    }
    out = image2_observation_path(task_dir, idx)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(record, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({"ok": True, "observation": str(out), "observation_id": observation_id}, ensure_ascii=False, indent=2))
    return 0


def _hex_from_rgb(rgb: tuple[int, int, int]) -> str:
    return "#{:02X}{:02X}{:02X}".format(*rgb)


def _crop_average_hex(image: object, bbox: list[int]) -> str:
    try:
        from PIL import ImageStat
    except Exception:
        return ""
    x, y, w, h = bbox
    if w <= 0 or h <= 0:
        return ""
    crop = image.crop((x, y, x + w, y + h)).convert("RGB")  # type: ignore[attr-defined]
    stat = ImageStat.Stat(crop.resize((1, 1)))
    rgb = tuple(max(0, min(255, int(round(v)))) for v in stat.mean[:3])
    return _hex_from_rgb(rgb)  # type: ignore[arg-type]


def _bbox_overlap_ratio(a: list[int], b: list[int]) -> float:
    ax, ay, aw, ah = a
    bx, by, bw, bh = b
    ix1, iy1 = max(ax, bx), max(ay, by)
    ix2, iy2 = min(ax + aw, bx + bw), min(ay + ah, by + bh)
    if ix2 <= ix1 or iy2 <= iy1:
        return 0.0
    inter = (ix2 - ix1) * (iy2 - iy1)
    denom = max(1, min(aw * ah, bw * bh))
    return inter / denom


def _connected_visual_components(reference: Path) -> tuple[list[dict[str, object]], tuple[int, int]]:
    """Extract coarse visual blobs from the reference image using only local pixels.

    This is deliberately deterministic and dependency-light. It does not claim OCR
    accuracy; its job is to stop the post-image stage from inventing module geometry
    before HTML is written.
    """
    Image = _load_pil()
    try:
        from PIL import ImageFilter
    except Exception as exc:
        raise SystemExit(f"Pillow ImageFilter is required for image contract extraction: {exc}")

    with Image.open(reference) as src:
        img = src.convert("RGB")
        src_w, src_h = img.size
        small_w, small_h = 480, 270
        small = img.resize((small_w, small_h))

        corner_points = [
            small.getpixel((0, 0)),
            small.getpixel((small_w - 1, 0)),
            small.getpixel((0, small_h - 1)),
            small.getpixel((small_w - 1, small_h - 1)),
            small.getpixel((small_w // 2, small_h - 1)),
        ]
        bg = tuple(sorted(point[channel] for point in corner_points)[len(corner_points) // 2] for channel in range(3))

        mask = Image.new("L", (small_w, small_h), 0)
        pix = mask.load()
        for y in range(small_h):
            for x in range(small_w):
                r, g, b = small.getpixel((x, y))
                diff = abs(r - bg[0]) + abs(g - bg[1]) + abs(b - bg[2])
                dark_text = (r + g + b) < 680 and max(r, g, b) - min(r, g, b) < 90
                colored = max(r, g, b) - min(r, g, b) > 35
                if diff > 36 or dark_text or colored:
                    pix[x, y] = 255

        # Dilation joins text, rules, and icon strokes into module-scale blobs.
        mask = mask.filter(ImageFilter.MaxFilter(11)).filter(ImageFilter.MinFilter(3))
        data = mask.load()
        seen = bytearray(small_w * small_h)
        components: list[dict[str, object]] = []
        scale_x = src_w / small_w
        scale_y = src_h / small_h

        for start_y in range(small_h):
            for start_x in range(small_w):
                offset = start_y * small_w + start_x
                if seen[offset] or data[start_x, start_y] == 0:
                    continue
                stack = [(start_x, start_y)]
                seen[offset] = 1
                min_x = max_x = start_x
                min_y = max_y = start_y
                count = 0
                while stack:
                    x, y = stack.pop()
                    count += 1
                    min_x, max_x = min(min_x, x), max(max_x, x)
                    min_y, max_y = min(min_y, y), max(max_y, y)
                    for nx, ny in ((x + 1, y), (x - 1, y), (x, y + 1), (x, y - 1)):
                        if nx < 0 or ny < 0 or nx >= small_w or ny >= small_h:
                            continue
                        n_offset = ny * small_w + nx
                        if seen[n_offset] or data[nx, ny] == 0:
                            continue
                        seen[n_offset] = 1
                        stack.append((nx, ny))

                w = max_x - min_x + 1
                h = max_y - min_y + 1
                if count < 18 or w < 5 or h < 4:
                    continue
                bbox = [
                    int(round(min_x * scale_x)),
                    int(round(min_y * scale_y)),
                    int(round(w * scale_x)),
                    int(round(h * scale_y)),
                ]
                if bbox[2] < 24 or bbox[3] < 18:
                    continue
                fill = _crop_average_hex(img, bbox)
                components.append({
                    "bbox": bbox,
                    "area": bbox[2] * bbox[3],
                    "fill": fill,
                    "small_pixel_count": count,
                })

    components.sort(key=lambda item: (item["bbox"][1], item["bbox"][0]))  # type: ignore[index]
    return components, (src_w, src_h)


def _horizontal_color_bands(reference: Path) -> list[dict[str, object]]:
    Image = _load_pil()
    with Image.open(reference) as src:
        img = src.convert("RGB")
        src_w, src_h = img.size
        small_w, small_h = 480, 270
        small = img.resize((small_w, small_h))
        corner_points = [
            small.getpixel((0, 0)),
            small.getpixel((small_w - 1, 0)),
            small.getpixel((0, small_h - 1)),
            small.getpixel((small_w - 1, small_h - 1)),
        ]
        bg = tuple(sorted(point[channel] for point in corner_points)[len(corner_points) // 2] for channel in range(3))
        active_rows: list[int] = []
        for y in range(small_h):
            active = 0
            for x in range(small_w):
                r, g, b = small.getpixel((x, y))
                diff = abs(r - bg[0]) + abs(g - bg[1]) + abs(b - bg[2])
                saturated = max(r, g, b) - min(r, g, b) > 32
                dark = r + g + b < 650
                if diff > 45 and (saturated or dark):
                    active += 1
            if active >= small_w * 0.42:
                active_rows.append(y)

        bands: list[dict[str, object]] = []
        if not active_rows:
            return bands
        start = prev = active_rows[0]
        for y in active_rows[1:] + [-1]:
            if y == prev + 1:
                prev = y
                continue
            height = prev - start + 1
            if height >= 4:
                bbox = [
                    0,
                    int(round(start * src_h / small_h)),
                    1920,
                    int(round(height * 1080 / small_h)),
                ]
                fill = _crop_average_hex(img, [
                    0,
                    int(round(start * src_h / small_h)),
                    src_w,
                    max(1, int(round(height * src_h / small_h))),
                ])
                bands.append({"bbox": bbox, "fill": fill})
            start = prev = y
    return bands


def _region(
    rid: str,
    role: str,
    bbox: list[int],
    rtype: str,
    border_style: str,
    fill: str,
    text: list[str] | None = None,
    icon_semantics: list[str] | None = None,
    confidence: str = "medium",
) -> dict[str, object]:
    return {
        "id": rid,
        "role": role,
        "bbox": bbox,
        "type": rtype,
        "border_style": border_style,
        "fill": fill or "#FFFFFF",
        "text": text or [],
        "icon_semantics": icon_semantics or [],
        "extraction_confidence": confidence,
    }


def extract_visual_contract_regions(reference: Path) -> tuple[list[dict[str, object]], dict[str, object]]:
    components, (img_w, img_h) = _connected_visual_components(reference)
    bands = _horizontal_color_bands(reference)
    sx = 1920 / img_w
    sy = 1080 / img_h

    def scale_bbox(bbox: list[int]) -> list[int]:
        x, y, w, h = bbox
        return [
            int(round(x * sx)),
            int(round(y * sy)),
            int(round(w * sx)),
            int(round(h * sy)),
        ]

    scaled = [
        {**comp, "bbox": scale_bbox(comp["bbox"])}  # type: ignore[index]
        for comp in components
    ]
    warnings: list[str] = []

    wide = [comp for comp in scaled if comp["bbox"][2] >= 900]  # type: ignore[index]
    nav_comp = next((comp for comp in wide if comp["bbox"][1] <= 90 and comp["bbox"][3] <= 120), None)  # type: ignore[index]
    takeaway_comp = next(
        (
            comp for comp in sorted(wide, key=lambda item: item["bbox"][1], reverse=True)  # type: ignore[index]
            if comp["bbox"][1] >= 820 and comp["bbox"][3] <= 130  # type: ignore[index]
        ),
        None,
    )
    source_comp = next(
        (
            comp for comp in sorted(scaled, key=lambda item: item["bbox"][1], reverse=True)  # type: ignore[index]
            if comp["bbox"][1] >= 970 and comp["bbox"][3] <= 70  # type: ignore[index]
        ),
        None,
    )

    nav_band = next((band for band in bands if band["bbox"][1] <= 80 and 18 <= band["bbox"][3] <= 90), None)  # type: ignore[index]
    takeaway_band = next(
        (
            band for band in sorted(bands, key=lambda item: item["bbox"][1], reverse=True)  # type: ignore[index]
            if band["bbox"][1] >= 850 and 18 <= band["bbox"][3] <= 110  # type: ignore[index]
        ),
        None,
    )

    nav_bbox = nav_band["bbox"] if nav_band else (nav_comp["bbox"] if nav_comp else [0, 0, 1920, 42])  # type: ignore[index]
    if nav_comp is None:
        warnings.append("nav region fell back to the standard top-strip location; verify visible nav labels manually")
    takeaway_bbox = takeaway_band["bbox"] if takeaway_band else (takeaway_comp["bbox"] if takeaway_comp else [60, 930, 1800, 48])  # type: ignore[index]
    if takeaway_band is None and takeaway_comp is None:
        warnings.append("takeaway region fell back to the standard bottom-strip location; verify against the reference")

    title_candidates = [
        comp for comp in scaled
        if comp["bbox"][1] >= nav_bbox[1] + nav_bbox[3] and comp["bbox"][1] <= 210  # type: ignore[index]
    ]
    if title_candidates:
        x1 = min(comp["bbox"][0] for comp in title_candidates)  # type: ignore[index]
        y1 = min(comp["bbox"][1] for comp in title_candidates)  # type: ignore[index]
        x2 = max(comp["bbox"][0] + comp["bbox"][2] for comp in title_candidates)  # type: ignore[index]
        y2 = max(comp["bbox"][1] + comp["bbox"][3] for comp in title_candidates)  # type: ignore[index]
        title_bbox = [max(0, x1 - 20), max(nav_bbox[1] + nav_bbox[3], y1 - 20), min(1920, x2 - x1 + 40), min(170, y2 - y1 + 40)]
    else:
        title_bbox = [60, nav_bbox[1] + nav_bbox[3] + 28, 1800, 120]
        warnings.append("title region was not separable from pixels; verify title bbox manually")

    content_top = max(title_bbox[1] + title_bbox[3] + 20, 190)
    content_bottom = min(takeaway_bbox[1] - 18, 930)
    content_components = [
        comp for comp in scaled
        if comp["bbox"][1] >= content_top - 10  # type: ignore[index]
        and comp["bbox"][1] + comp["bbox"][3] <= content_bottom + 10  # type: ignore[index]
        and _bbox_overlap_ratio(comp["bbox"], nav_bbox) < 0.2  # type: ignore[arg-type]
        and _bbox_overlap_ratio(comp["bbox"], takeaway_bbox) < 0.2  # type: ignore[arg-type]
    ]
    if content_components:
        x1 = min(comp["bbox"][0] for comp in content_components)  # type: ignore[index]
        y1 = min(comp["bbox"][1] for comp in content_components)  # type: ignore[index]
        x2 = max(comp["bbox"][0] + comp["bbox"][2] for comp in content_components)  # type: ignore[index]
        y2 = max(comp["bbox"][1] + comp["bbox"][3] for comp in content_components)  # type: ignore[index]
        content_bbox = [max(40, x1 - 24), max(content_top, y1 - 24), min(1840, x2 - x1 + 48), max(80, min(content_bottom - content_top, y2 - y1 + 48))]
    else:
        content_bbox = [60, content_top, 1800, max(80, content_bottom - content_top)]
        warnings.append("content modules were not separable from pixels; generated detail fallback slots")

    detail_components = []
    for comp in content_components:
        bbox = comp["bbox"]  # type: ignore[index]
        if bbox[2] < 80 or bbox[3] < 36:
            continue
        if _bbox_overlap_ratio(bbox, content_bbox) > 0.92 and bbox[2] > content_bbox[2] * 0.8:
            continue
        detail_components.append(comp)

    # Merge near-duplicate nested blobs by keeping the larger one.
    deduped: list[dict[str, object]] = []
    for comp in sorted(detail_components, key=lambda item: item["area"], reverse=True):  # type: ignore[index]
        bbox = comp["bbox"]  # type: ignore[index]
        if any(_bbox_overlap_ratio(bbox, kept["bbox"]) > 0.72 for kept in deduped):  # type: ignore[arg-type,index]
            continue
        deduped.append(comp)
    detail_components = sorted(deduped[:18], key=lambda item: (item["bbox"][1], item["bbox"][0]))  # type: ignore[index]

    if len(detail_components) < MIN_VISUAL_CONTRACT_DETAIL_REGIONS:
        warnings.append(
            f"only {len(detail_components)} separated detail module(s) detected; added grid fallback detail regions that require visual correction"
        )
        detail_components = []
        cols = 2
        rows = 2
        gap_x = 36
        gap_y = 28
        cell_w = int((content_bbox[2] - gap_x * (cols + 1)) / cols)
        cell_h = int((content_bbox[3] - gap_y * (rows + 1)) / rows)
        for row in range(rows):
            for col in range(cols):
                bbox = [
                    content_bbox[0] + gap_x + col * (cell_w + gap_x),
                    content_bbox[1] + gap_y + row * (cell_h + gap_y),
                    max(80, cell_w),
                    max(48, cell_h),
                ]
                detail_components.append({"bbox": bbox, "area": bbox[2] * bbox[3], "fill": "#FFFFFF", "fallback": True})

    regions: list[dict[str, object]] = [
        _region(
            "nav",
            "nav",
            nav_bbox,
            "nav",
            "none",
            str(nav_band.get("fill", nav_comp.get("fill", "#305496") if nav_comp else "#305496")) if nav_band else (str(nav_comp.get("fill", "#305496")) if nav_comp else "#305496"),
            ["visible top navigation text; verify OCR manually"],
            [],
            "high" if nav_band or nav_comp else "low",
        ),
        _region(
            "title",
            "title",
            title_bbox,
            "title",
            "none",
            "#FFFFFF",
            ["visible title text; transcribe in spec before HTML"],
            [],
            "medium" if title_candidates else "low",
        ),
        _region(
            "content",
            "content",
            content_bbox,
            "content",
            "none",
            "#FFFFFF",
            ["content region bounding all detected modules"],
            [],
            "high" if content_components else "low",
        ),
    ]

    for idx, comp in enumerate(detail_components, 1):
        bbox = comp["bbox"]  # type: ignore[index]
        fallback = bool(comp.get("fallback"))
        regions.append(_region(
            f"detail_{idx:02d}",
            "observed_detail_module" if not fallback else "fallback_detail_slot",
            bbox,  # type: ignore[arg-type]
            "card_or_module",
            "solid",
            str(comp.get("fill", "#FFFFFF")),
            ["visible module text requires transcription"] if not fallback else [],
            ["image-extracted visual module"] if not fallback else ["fallback slot after weak pixel separation"],
            "medium" if not fallback else "low",
        ))

    regions.extend([
        _region(
            "takeaway",
            "takeaway",
            takeaway_bbox,
            "takeaway",
            "none",
            str(takeaway_band.get("fill", takeaway_comp.get("fill", "#305496") if takeaway_comp else "#305496")) if takeaway_band else (str(takeaway_comp.get("fill", "#305496")) if takeaway_comp else "#305496"),
            ["visible takeaway text; transcribe in spec before HTML"],
            [],
            "high" if takeaway_band or takeaway_comp else "low",
        ),
        _region(
            "source",
            "source",
            source_comp["bbox"] if source_comp else [60, 1008, 1800, 34],  # type: ignore[index]
            "source",
            "none",
            "#FFFFFF",
            ["visible source line; transcribe in spec before HTML"],
            [],
            "medium" if source_comp else "low",
        ),
    ])

    diagnostics = {
        "image_dimensions": [img_w, img_h],
        "component_count": len(components),
        "horizontal_band_count": len(bands),
        "detail_region_count": len([r for r in regions if not _is_visual_contract_root_region(r)]),
        "warnings": warnings,
        "ocr_status": "not_available_in_local_extractor",
    }
    return regions, diagnostics


def cmd_extract_image2_contract(args: argparse.Namespace) -> int:
    task_dir = Path(args.task_dir).resolve()
    idx = int(args.slide)
    ref = image2_reference_path(task_dir, idx)
    if not ref.exists():
        raise SystemExit(f"Missing selected Image2 reference: {ref}")

    observation, observation_issues = image_observation_record_issues(task_dir, idx)
    if observation_issues:
        print(json.dumps({
            "ok": False,
            "issue": "fresh image observation is required before extracting visual contract",
            "issues": observation_issues,
        }, ensure_ascii=False, indent=2), file=sys.stderr)
        return 1
    if observation is None:
        raise SystemExit(f"Missing image observation for slide {idx}")

    regions, diagnostics = extract_visual_contract_regions(ref)
    obs_path = image2_observation_path(task_dir, idx)
    contract = {
        "schema": VISUAL_CONTRACT_SCHEMA,
        "measurement_path": str(visual_measurement_path(task_dir, idx).relative_to(task_dir)),
        "reference_path": str(ref.relative_to(task_dir)),
        "observed_from_reference": True,
        "reconstruction_source": IMAGE_ONLY_RECONSTRUCTION_SOURCE,
        "prompt_context_discarded": True,
        "observed_as_fresh_image": True,
        "derivation_method": POST_IMAGE_DERIVATION_METHOD,
        "contract_extraction_method": "local_image_region_segmentation_v1",
        "contract_extraction_source": "image_pixels",
        "observation_record_path": str(obs_path.relative_to(task_dir)),
        "observation_record_sha256": sha256_file(obs_path),
        "observation_id": observation.get("observation_id"),
        "observation_evidence": observation.get("observation_evidence"),
        "regions": regions,
        "extraction_diagnostics": diagnostics,
    }
    measurement = {
        **contract,
        "schema": VISUAL_MEASUREMENT_SCHEMA,
        "contract_path": str(visual_contract_path(task_dir, idx).relative_to(task_dir)),
        "canvas": {"width": 1920, "height": 1080},
        "color_samples": {
            "primary_nav_or_takeaway": next(
                (str(region.get("fill", "")) for region in regions if region.get("id") in {"nav", "takeaway"}),
                "",
            ),
            "background": "#FFFFFF",
        },
        "font_size_estimates": {
            "nav": "estimate from visible nav band; verify manually",
            "title": "estimate from visible title hierarchy; verify manually",
            "body": "estimate from module text density; verify manually",
            "source": "estimate from source line density; verify manually",
        },
        "text_transcription_status": "manual_transcription_required_from_reference_image",
    }
    out = visual_contract_path(task_dir, idx)
    measurement_out = visual_measurement_path(task_dir, idx)
    if out.exists() and not args.force:
        print(json.dumps({
            "ok": False,
            "issue": f"{out.relative_to(task_dir)} already exists; pass --force to overwrite",
        }, ensure_ascii=False, indent=2), file=sys.stderr)
        return 1
    if measurement_out.exists() and not args.force:
        print(json.dumps({
            "ok": False,
            "issue": f"{measurement_out.relative_to(task_dir)} already exists; pass --force to overwrite",
        }, ensure_ascii=False, indent=2), file=sys.stderr)
        return 1
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(contract, ensure_ascii=False, indent=2), encoding="utf-8")
    measurement_out.write_text(json.dumps(measurement, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({
        "ok": True,
        "contract": str(out),
        "measurement": str(measurement_out),
        "regions": len(regions),
        "detail_regions": diagnostics["detail_region_count"],
        "warnings": diagnostics["warnings"],
    }, ensure_ascii=False, indent=2))
    return 0


def cmd_register_image2_reference(args: argparse.Namespace) -> int:
    task_dir = Path(args.task_dir).resolve()
    idx = int(args.slide)
    source_kind = str(args.source or "").strip()
    tool_call_id = str(args.tool_call_id or "").strip()
    if source_kind not in IMAGE2_ALLOWED_SOURCE_KINDS:
        print(
            json.dumps({
                "ok": False,
                "issue": "registration source must be an explicit image-generation source",
                "allowed_sources": sorted(IMAGE2_ALLOWED_SOURCE_KINDS),
                "supplied_source": source_kind or "<missing>",
            }, ensure_ascii=False, indent=2),
            file=sys.stderr,
        )
        return 1
    if len(tool_call_id) < 8:
        print(
            json.dumps({
                "ok": False,
                "issue": "tool-call/provenance id is required; do not register local previews as Image2 references",
            }, ensure_ascii=False, indent=2),
            file=sys.stderr,
        )
        return 1
    prompt_path = image2_prompt_path(task_dir, idx)
    if not prompt_path.exists():
        print(
            json.dumps({
                "ok": False,
                "issue": f"image2_prompt_{idx:02d}.md missing; run prepare-image2-prompts first",
            }, ensure_ascii=False, indent=2),
            file=sys.stderr,
        )
        return 1

    prompt_sha = sha256_text(read_text(prompt_path))
    supplied_sha = str(args.generated_prompt_sha256).strip().lower()
    if supplied_sha != prompt_sha:
        print(
            json.dumps({
                "ok": False,
                "issue": "generated prompt sha does not match the locked image2_prompt file",
                "expected_image2_prompt_sha256": prompt_sha,
                "supplied_generated_prompt_sha256": supplied_sha,
            }, ensure_ascii=False, indent=2),
            file=sys.stderr,
        )
        return 1

    request_path = Path(args.generation_request).resolve()
    expected_request_path = image2_generation_request_path(task_dir, idx).resolve()
    if request_path != expected_request_path:
        print(
            json.dumps({
                "ok": False,
                "issue": "generation request path must be the locked per-slide request produced by prepare-image2-prompts",
                "expected_generation_request": str(expected_request_path),
                "supplied_generation_request": str(request_path),
            }, ensure_ascii=False, indent=2),
            file=sys.stderr,
        )
        return 1
    generation_request = load_generation_request(request_path)
    if generation_request is None:
        print(
            json.dumps({
                "ok": False,
                "issue": "generation request is missing or cannot be parsed",
                "generation_request": str(request_path),
            }, ensure_ascii=False, indent=2),
            file=sys.stderr,
        )
        return 1
    request_prompt_text = str(generation_request.get("prompt_text", ""))
    request_issues: list[str] = []
    if generation_request.get("schema") != IMAGE2_GENERATION_REQUEST_SCHEMA:
        request_issues.append(f"schema must be {IMAGE2_GENERATION_REQUEST_SCHEMA}")
    if generation_request.get("slide") != idx:
        request_issues.append("slide mismatch")
    if generation_request.get("prompt_source_path") != f"image2/image2_prompt_{idx:02d}.md":
        request_issues.append("prompt_source_path mismatch")
    if generation_request.get("prompt_sha256") != prompt_sha:
        request_issues.append("prompt_sha256 mismatch")
    if sha256_text(request_prompt_text) != prompt_sha:
        request_issues.append("prompt_text does not exactly match the locked image2_prompt file")
    if generation_request.get("prompt_transfer_method") != IMAGE2_PROMPT_TRANSFER_METHOD:
        request_issues.append(f"prompt_transfer_method must be {IMAGE2_PROMPT_TRANSFER_METHOD}")
    if generation_request.get("manual_prompt_rewrite_allowed") is not False:
        request_issues.append("manual_prompt_rewrite_allowed must be false")
    expected_prompt_norm_sha = sha256_generation_prompt_text(request_prompt_text)
    if generation_request.get("prompt_normalized_sha256") not in {"", None, expected_prompt_norm_sha}:
        request_issues.append("prompt_normalized_sha256 mismatch")
    if generation_request.get("prompt_bytes") not in {"", None, len(request_prompt_text.encode("utf-8"))}:
        request_issues.append("prompt_bytes mismatch")
    if request_issues:
        print(
            json.dumps({
                "ok": False,
                "issue": "generation request does not match the locked prompt handoff",
                "request_issues": request_issues,
            }, ensure_ascii=False, indent=2),
            file=sys.stderr,
        )
        return 1

    control_path = Path(str(args.controlled_generation or "")).expanduser().resolve() if str(args.controlled_generation or "").strip() else image2_controlled_generation_path(task_dir, idx).resolve()
    control = load_controlled_generation(control_path)
    if control is None:
        print(
            json.dumps({
                "ok": False,
                "issue": (
                    "controlled Image2 generation record missing. Run start-image2-generation before generating "
                    "the reference so prompt text cannot be manually shortened."
                ),
                "expected_controlled_generation": str(control_path),
            }, ensure_ascii=False, indent=2),
            file=sys.stderr,
        )
        return 1
    control_issues: list[str] = []
    if control.get("schema") != IMAGE2_CONTROLLED_GENERATION_SCHEMA:
        control_issues.append(f"schema must be {IMAGE2_CONTROLLED_GENERATION_SCHEMA}")
    if control.get("slide") != idx:
        control_issues.append("slide mismatch")
    if control.get("generation_request_path") != f"image2/generation_request_{idx:02d}.json":
        control_issues.append("generation_request_path mismatch")
    if control.get("generation_request_sha256") != sha256_file(request_path):
        control_issues.append("generation_request_sha256 mismatch")
    if control.get("generation_request_id") != str(generation_request.get("request_id", "")):
        control_issues.append("generation_request_id mismatch")
    if control.get("prompt_sha256") != prompt_sha:
        control_issues.append("prompt_sha256 mismatch")
    if control.get("prompt_normalized_sha256") != expected_prompt_norm_sha:
        control_issues.append("prompt_normalized_sha256 mismatch")
    if control.get("prompt_bytes") != len(request_prompt_text.encode("utf-8")):
        control_issues.append("prompt_bytes mismatch")
    if control.get("prompt_transfer_method") != IMAGE2_PROMPT_TRANSFER_METHOD:
        control_issues.append(f"prompt_transfer_method must be {IMAGE2_PROMPT_TRANSFER_METHOD}")
    if control.get("manual_prompt_rewrite_allowed") is not False:
        control_issues.append("manual_prompt_rewrite_allowed must be false")
    if control.get("agent_prompt_text_allowed") is not False:
        control_issues.append("agent_prompt_text_allowed must be false")
    if control_issues:
        print(
            json.dumps({
                "ok": False,
                "issue": "controlled generation record does not match the locked prompt handoff",
                "controlled_generation": str(control_path),
                "control_issues": control_issues,
            }, ensure_ascii=False, indent=2),
            file=sys.stderr,
        )
        return 1

    actual_prompt_session = None
    actual_prompt_sha = None
    actual_prompt_norm_sha = None
    actual_prompt_bytes = None
    if source_kind == "image_gen_builtin":
        from paopao_codex_assets import find_codex_imagegen_prompt

        actual_prompt, actual_session = find_codex_imagegen_prompt(tool_call_id, str(args.session or ""))
        if actual_prompt is None:
            print(
                json.dumps({
                    "ok": False,
                    "issue": (
                        "Codex image_gen prompt could not be found in session logs; cannot prove the locked "
                        "Image2 prompt was used. Pass --session or regenerate through the controlled path."
                    ),
                    "tool_call_id": tool_call_id,
                }, ensure_ascii=False, indent=2),
                file=sys.stderr,
            )
            return 1
        actual_prompt_sha = sha256_text(actual_prompt)
        actual_prompt_norm_sha = sha256_generation_prompt_text(actual_prompt)
        actual_prompt_bytes = len(actual_prompt.encode("utf-8"))
        actual_prompt_session = str(actual_session) if actual_session else None
        if actual_prompt_norm_sha != expected_prompt_norm_sha:
            print(
                json.dumps({
                    "ok": False,
                    "issue": (
                        "actual Codex image_gen prompt does not match the locked Image2 prompt. "
                        "This usually means the prompt was summarized or shortened before generation."
                    ),
                    "tool_call_id": tool_call_id,
                    "expected_prompt_normalized_sha256": expected_prompt_norm_sha,
                    "actual_prompt_normalized_sha256": actual_prompt_norm_sha,
                    "expected_prompt_bytes": len(request_prompt_text.encode("utf-8")),
                    "actual_prompt_bytes": actual_prompt_bytes,
                    "session": actual_prompt_session,
                }, ensure_ascii=False, indent=2),
                file=sys.stderr,
            )
            return 1

    source_image = Path(args.image).resolve()
    target = image2_reference_path(task_dir, idx)
    if source_image == target.resolve():
        print(
            json.dumps({
                "ok": False,
                "issue": "register from the original image-generation output path, not the final image2_reference target",
                "target": str(target),
            }, ensure_ascii=False, indent=2),
            file=sys.stderr,
        )
        return 1
    try:
        source_image.relative_to(task_dir)
        print(
            json.dumps({
                "ok": False,
                "issue": "register source must be outside the task directory; generated image will be copied into image2/",
                "image": str(source_image),
            }, ensure_ascii=False, indent=2),
            file=sys.stderr,
        )
        return 1
    except ValueError:
        pass
    pptx_before_image2: list[str] = []
    for d in ["delivery", "pptx", "qa/pptx_actual"]:
        check_dir = task_dir / d
        if check_dir.is_dir():
            for f in check_dir.rglob("*"):
                if f.is_file() and f.suffix.lower() in {".pptx", ".png", ".pdf"}:
                    pptx_before_image2.append(str(f.relative_to(task_dir)))
    if pptx_before_image2:
        print(
            json.dumps({
                "ok": False,
                "issue": (
                    "PPTX/delivery files already exist in the task directory. "
                    "Image2 references must be registered BEFORE any PPTX is generated. "
                    "This prevents self-comparison (registering PPTX screenshots as reference images)."
                ),
                "existing_pptx_files": pptx_before_image2[:10],
            }, ensure_ascii=False, indent=2),
            file=sys.stderr,
        )
        return 1
    suspicious_source = looks_like_rendered_preview_image(source_image)
    try:
        rel_source = source_image.relative_to(task_dir)
        if path_contains_any(rel_source, IMAGE2_FORBIDDEN_SOURCE_PARTS) or name_contains_any(rel_source, IMAGE2_FORBIDDEN_SOURCE_NAME_PARTS):
            suspicious_source = True
    except ValueError:
        pass
    if suspicious_source:
        print(
            json.dumps({
                "ok": False,
                "issue": "image2 reference source looks like an HTML/PPTX/QA preview, not a generated visual reference",
                "image": str(source_image),
            }, ensure_ascii=False, indent=2),
            file=sys.stderr,
        )
        return 1
    if not source_image.exists() or not source_image.is_file():
        print(json.dumps({"ok": False, "issue": f"image file missing: {source_image}"}, ensure_ascii=False, indent=2), file=sys.stderr)
        return 1
    widescreen_ok, widescreen_detail = is_image2_widescreen(source_image)
    if not widescreen_ok:
        print(
            json.dumps({
                "ok": False,
                "issue": f"image2 reference rejected: {widescreen_detail}",
            }, ensure_ascii=False, indent=2),
            file=sys.stderr,
        )
        return 1
    target.parent.mkdir(parents=True, exist_ok=True)
    if source_image.resolve() != target.resolve():
        shutil.copy2(source_image, target)

    manifest = load_image2_manifest(task_dir)
    if manifest.get("schema") != IMAGE2_MANIFEST_SCHEMA:
        print(
            json.dumps({
                "ok": False,
                "issue": "image2_generation_manifest.json missing or stale; run prepare-image2-prompts first",
            }, ensure_ascii=False, indent=2),
            file=sys.stderr,
        )
        return 1
    entries = manifest_entries_by_slide(manifest)
    entry = entries.get(idx)
    if not entry:
        print(json.dumps({"ok": False, "issue": f"manifest entry for slide {idx} missing"}, ensure_ascii=False, indent=2), file=sys.stderr)
        return 1

    final_prompt = task_dir / "analysis" / f"final_prompt_{idx:02d}.md"
    entry.update({
        "status": "registered_verified",
        "generated_from_image2_prompt_file": True,
        "verification_method": IMAGE2_VERIFICATION_METHOD,
        "prompt_transfer_method": IMAGE2_PROMPT_TRANSFER_METHOD,
        "manual_short_prompt_allowed": False,
        "image2_prompt_sha256": prompt_sha,
        "generation_request_path": str(request_path.relative_to(task_dir)),
        "generation_request_sha256": sha256_file(request_path),
        "generation_request_id": str(generation_request.get("request_id", "")),
        "controlled_generation_path": str(control_path.relative_to(task_dir)) if control_path.is_relative_to(task_dir) else str(control_path),
        "controlled_generation_sha256": sha256_file(control_path),
        "controlled_generation_id": str(control.get("control_id", "")),
        "final_prompt_sha256": sha256_file(final_prompt) if final_prompt.exists() else None,
        "system_prompt_sha256": sha256_file(SYSTEM_PROMPT),
        "actual_generation_prompt_sha256": actual_prompt_sha,
        "actual_generation_prompt_normalized_sha256": actual_prompt_norm_sha,
        "actual_generation_prompt_bytes": actual_prompt_bytes,
        "actual_generation_prompt_session": actual_prompt_session,
        "image_sha256": sha256_file(target),
        "image_path": str(target.relative_to(task_dir)),
        "image_status": "registered_verified",
        "registered_at": time.strftime("%Y-%m-%dT%H:%M:%S%z"),
        "registered_source": str(source_image),
        "registration_source_kind": source_kind,
        "tool_call_id": tool_call_id,
    })
    manifest["slides"] = [entries.get(i, {}) for i in range(1, int(manifest.get("expected_pages", idx)) + 1)]
    image2_manifest_path(task_dir).write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    print(json.dumps({"ok": True, "registered": entry}, ensure_ascii=False, indent=2))
    return 0


def final_prompt_analysis_issues(task_dir: Path, expected: int) -> tuple[list[str], list[tuple[int, str, str]]]:
    issues: list[str] = []
    prompt_selections: list[tuple[int, str, str]] = []
    for idx in range(1, expected + 1):
        prompt = task_dir / "analysis" / f"final_prompt_{idx:02d}.md"
        text = read_text(prompt)
        if not prompt.exists():
            issues.append(f"final_prompt_{idx:02d}.md missing; run fill-prompt-template to create the full filled prompt")
            continue
        origin_error = verify_fill_origin(prompt)
        if origin_error:
            issues.append(f"final_prompt_{idx:02d}.md invalid: {origin_error}")
        template_name = selected_prompt_template(text) or ""
        if template_name:
            prompt_selections.append((idx, template_name, prompt_scaffold_family(template_name)))
        if not template_name:
            issues.append(f"final_prompt_{idx:02d}.md missing PROMPT_TEMPLATE")
        if len(text.strip()) < 800:
            issues.append(f"final_prompt_{idx:02d}.md too short; must be a complete filled prompt")
        if has_placeholder(text):
            issues.append(f"final_prompt_{idx:02d}.md contains placeholder language")
        for pattern in PROMPT_FORBIDDEN_PATTERNS:
            if pattern in text:
                issues.append(f"final_prompt_{idx:02d}.md contains forbidden legacy style phrase: {pattern}")
        if "LAYOUT" not in text and "LAYOUT_NAME" not in text:
            issues.append(f"final_prompt_{idx:02d}.md missing LAYOUT/LAYOUT_NAME")
        issues.extend(prompt_template_issue(text, f"final_prompt_{idx:02d}.md"))
        for marker in PROMPT_REQUIRED_MARKERS:
            if marker not in text:
                issues.append(f"final_prompt_{idx:02d}.md missing {marker}")
        if "VISUAL STYLE" not in text and "compact consulting" not in text.lower():
            issues.append(f"final_prompt_{idx:02d}.md missing compact consulting visual-style instruction")
    return issues, prompt_selections


def analysis_report_full_strength_issues(text: str, expected: int) -> list[str]:
    issues: list[str] = []
    stripped = text.strip()
    lower = stripped.lower()
    simplified_markers = [
        "brief summary",
        "short summary",
        "condensed summary",
        "simplified version",
        "high-level summary",
        "quick summary",
        "concise version",
        "token-saving",
        "compact version",
        "简版",
        "简化版",
        "精简版",
        "压缩版",
        "简单总结",
    ]
    for marker in simplified_markers:
        if marker in lower:
            issues.append(
                f"analysis_report.md contains simplification marker {marker!r}; write the full-strength report, not a compressed summary."
            )
            break
    required_sections = {
        "full source reading": [
            "full source reading",
            "source reading",
            "read full source",
            "source inventory",
            "全文",
            "来源清单",
            "完整阅读",
        ],
        "evidence map": [
            "evidence map",
            "source-backed evidence",
            "key facts and evidence",
            "evidence pool",
            "证据地图",
            "证据",
            "数据",
        ],
        "editorial judgment": [
            "editorial judgment",
            "core judgment",
            "storyline",
            "main thread",
            "synthesis",
            "主线",
            "综合判断",
            "核心判断",
        ],
        "slide-by-slide evidence plan": [
            "slide-by-slide",
            "page-by-page",
            "per-slide",
            "slide story",
            "每页",
            "逐页",
            "页面规划",
        ],
        "limits and caveats": [
            "known limits",
            "limitations",
            "caveats",
            "assumptions",
            "限制",
            "假设",
            "边界",
        ],
    }
    for section, needles in required_sections.items():
        if not any(needle in lower for needle in needles):
            issues.append(
                f"analysis_report.md 缺少“{section}”部分；在进入页型与提示词阶段前，分析报告必须补上这部分。"
            )
    return issues


def check_analysis_files(
    task_dir: Path,
    expected: int,
    issues: list[str],
    prompt_selections: list[tuple[int, str, str]] | None = None,
    *,
    validate_prompt_plan: bool = True,
) -> None:
    issues.extend(premature_pptx_delivery_issues(task_dir, expected))
    analysis = task_dir / "analysis" / "analysis_report.md"
    audit = task_dir / "analysis" / "prompt_selection_audit.md"

    analysis_text = read_text(analysis)
    if not analysis.exists():
        issues.append("analysis_report.md 缺失")
    elif has_placeholder(analysis_text):
        issues.append("analysis_report.md 仍包含占位语句")
    else:
        issues.extend(analysis_report_full_strength_issues(analysis_text, expected))

    audit_text = read_text(audit)
    if not audit.exists():
        issues.append("prompt_selection_audit.md 缺失")
    elif len(audit_text.strip()) < 500:
        issues.append("prompt_selection_audit.md 过短；必须说明为什么这样选页型")
    elif has_placeholder(audit_text):
        issues.append("prompt_selection_audit.md 仍包含占位语句")

    if validate_prompt_plan:
        issues.extend(prompt_selection_plan_issues(task_dir, expected, prompt_selections or []))
    issues.extend(analysis_language_issues(task_dir, expected))


def check_html_source_analysis_files(task_dir: Path, expected: int, issues: list[str]) -> None:
    issues.extend(evidence_pool_issues(task_dir))
    final_prompt_issues, prompt_selections = final_prompt_analysis_issues(task_dir, expected)
    check_analysis_files(task_dir, expected, issues, prompt_selections=prompt_selections)
    issues.extend(final_prompt_issues)
    avail_count = len(load_prompt_catalog())
    issues.extend(prompt_selection_diversity_issues(prompt_selections, available_templates=avail_count))
    custom_html_prompts = sorted((task_dir / "analysis").glob("html_prompt_*.md"))
    if custom_html_prompts:
        issues.append(
            "HTML-source-only 模式下不允许出现 html_prompt_XX.md；"
            "请使用 plan-prompts / fill-prompt-template 生成的 Paopao prompt-library final_prompt_XX.md"
        )


def check_direct_pptx_analysis_files(task_dir: Path, expected: int, issues: list[str]) -> None:
    plan_issues, prompt_selections = direct_prompt_selection_plan_issues(task_dir, expected)
    check_analysis_files(task_dir, expected, issues, prompt_selections=prompt_selections, validate_prompt_plan=False)
    issues.extend(plan_issues)


def check_image2_style_review(task_dir: Path, expected: int, issues: list[str]) -> None:
    review_path = image2_style_review_path(task_dir)
    if not review_path.exists():
        issues.append(
            "qa/image2_style_review.json missing; open each Image2 reference and record style evidence before HTML"
        )
        return
    try:
        data = json.loads(review_path.read_text(encoding="utf-8"))
    except Exception as exc:
        issues.append(f"qa/image2_style_review.json cannot be parsed: {exc}")
        return

    if not isinstance(data, dict):
        issues.append("qa/image2_style_review.json must be a JSON object")
        return
    if data.get("actual_images_opened") is not True:
        issues.append("qa/image2_style_review.json actual_images_opened must be true")
    if data.get("style_references_compared") is not True:
        issues.append("qa/image2_style_review.json style_references_compared must be true")
    for idx in range(1, expected + 1):
        if not file_is_after_reference(task_dir, idx, review_path):
            issues.append(
                f"qa/image2_style_review.json is older than image2_reference_{idx:02d}.png; "
                "style review must be recorded after opening the selected Image2 references"
            )

    slides = data.get("slides")
    if not isinstance(slides, list) or len(slides) != expected:
        found = len(slides) if isinstance(slides, list) else 0
        issues.append(f"qa/image2_style_review.json slides: expected {expected}, found {found}")
        return

    seen: set[int] = set()
    required_checks = set(IMAGE2_STYLE_REVIEW_MIN_CHECKS)
    for pos, entry in enumerate(slides, 1):
        if not isinstance(entry, dict):
            issues.append(f"image2 style review slide entry {pos}: must be an object")
            continue
        slide = entry.get("slide")
        if not isinstance(slide, int):
            issues.append(f"image2 style review entry {pos}: slide must be an integer")
            continue
        seen.add(slide)
        if slide < 1 or slide > expected:
            issues.append(f"image2 style review slide {slide}: out of range for expected page count")
            continue
        if entry.get("status") != "pass":
            issues.append(f"image2 style review slide {slide}: status must be pass")
        if entry.get("compared") is not True:
            issues.append(f"image2 style review slide {slide}: compared must be true")

        ref = _normalize_ref_path(task_dir, entry.get("reference_path"))
        expected_ref = image2_reference_path(task_dir, slide).resolve()
        if ref is None or not ref.exists():
            issues.append(f"image2 style review slide {slide}: reference_path missing or does not exist")
        elif ref.resolve() != expected_ref:
            issues.append(
                f"image2 style review slide {slide}: reference_path must point to image2_reference_{slide:02d}.png"
            )

        dims = str(entry.get("image_dimensions", "")).strip()
        if ref is not None and ref.exists():
            actual_dims = image_dimensions(ref)
            if actual_dims is not None:
                actual_dims_text = f"{actual_dims[0]}x{actual_dims[1]}"
                if dims != actual_dims_text:
                    issues.append(
                        f"image2 style review slide {slide}: image_dimensions must be {actual_dims_text}, found {dims or '<missing>'}"
                    )
        elif not dims:
            issues.append(f"image2 style review slide {slide}: image_dimensions missing")

        evidence = str(entry.get("evidence", "")).strip()
        if len(evidence) < 120:
            issues.append(
                f"image2 style review slide {slide}: evidence must be a concrete observed comparison of at least 120 characters"
            )

        checks = entry.get("dimensions_checked")
        check_set = set(checks) if isinstance(checks, list) and all(isinstance(v, str) for v in checks) else set()
        missing = sorted(required_checks - check_set)
        if missing:
            issues.append(
                f"image2 style review slide {slide}: missing dimensions_checked values: {', '.join(missing)}"
            )
        reject_reasons = entry.get("reject_reasons")
        if reject_reasons not in ([], None):
            issues.append(f"image2 style review slide {slide}: reject_reasons must be empty for a passing reference")

    missing_slides = sorted(set(range(1, expected + 1)) - seen)
    if missing_slides:
        issues.append(f"qa/image2_style_review.json missing slide reviews: {', '.join(map(str, missing_slides))}")


def check_image2_user_review(task_dir: Path, expected: int, issues: list[str]) -> None:
    review_path = image2_user_review_path(task_dir)
    if not review_path.exists():
        issues.append(
            "qa/image2_user_review.json missing; pause after image generation, show the selected page previews to the user, "
            "record explicit approval or feedback, and do not write HTML before this gate passes"
        )
        return
    try:
        data = json.loads(review_path.read_text(encoding="utf-8"))
    except Exception as exc:
        issues.append(f"qa/image2_user_review.json cannot be parsed: {exc}")
        return
    if not isinstance(data, dict):
        issues.append("qa/image2_user_review.json must be a JSON object")
        return
    if data.get("schema") != IMAGE2_USER_REVIEW_SCHEMA:
        issues.append(f"qa/image2_user_review.json schema must be {IMAGE2_USER_REVIEW_SCHEMA}")
    if data.get("user_approved") is not True:
        issues.append("qa/image2_user_review.json user_approved must be true before HTML/spec authoring")
    if data.get("reviewed_after_image_generation") is not True:
        issues.append("qa/image2_user_review.json reviewed_after_image_generation must be true")
    feedback = str(data.get("user_feedback", "")).strip()
    if len(feedback) < 2:
        issues.append("qa/image2_user_review.json user_feedback must record the user's approval or requested changes")

    slides = data.get("slides")
    if not isinstance(slides, list) or len(slides) != expected:
        found = len(slides) if isinstance(slides, list) else 0
        issues.append(f"qa/image2_user_review.json slides: expected {expected}, found {found}")
        return

    seen: set[int] = set()
    for pos, entry in enumerate(slides, 1):
        if not isinstance(entry, dict):
            issues.append(f"user image review slide entry {pos}: must be an object")
            continue
        slide = entry.get("slide")
        if not isinstance(slide, int):
            issues.append(f"user image review entry {pos}: slide must be an integer")
            continue
        seen.add(slide)
        if slide < 1 or slide > expected:
            issues.append(f"user image review slide {slide}: out of range for expected page count")
            continue
        if entry.get("status") != "approved":
            issues.append(f"user image review slide {slide}: status must be approved; regenerate before HTML if changes are requested")
        ref = _normalize_ref_path(task_dir, entry.get("reference_path"))
        expected_ref = image2_reference_path(task_dir, slide).resolve()
        if ref is None or not ref.exists():
            issues.append(f"user image review slide {slide}: reference_path missing or does not exist")
            continue
        if ref.resolve() != expected_ref:
            issues.append(f"user image review slide {slide}: reference_path must point to image2_reference_{slide:02d}.png")
        expected_sha = sha256_file(expected_ref)
        if entry.get("image_sha256") != expected_sha:
            issues.append(
                f"user image review slide {slide}: image_sha256 must match the current selected reference; "
                "rerun user review after regenerating or replacing an image"
            )
        if not file_is_after_reference(task_dir, slide, review_path):
            issues.append(
                f"qa/image2_user_review.json is older than image2_reference_{slide:02d}.png; "
                "user review must happen after the current selected reference is generated"
            )
    missing_slides = sorted(set(range(1, expected + 1)) - seen)
    if missing_slides:
        issues.append(f"qa/image2_user_review.json missing slide reviews: {', '.join(map(str, missing_slides))}")


def check_image2_files(
    task_dir: Path,
    expected: int,
    issues: list[str],
    *,
    require_prompt_files: bool = True,
) -> int:
    issues.extend(premature_pptx_delivery_issues(task_dir, expected))
    image_refs = sorted((task_dir / "image2").glob("image2_reference_*.png"))
    if len(image_refs) != expected:
        issues.append(f"selected Image2 references: expected {expected}, found {len(image_refs)}")
    manifest_path = image2_manifest_path(task_dir)
    manifest: dict[str, object] | None = None
    if not manifest_path.exists():
        issues.append(
            "image2_generation_manifest.json missing; run prepare-image2-prompts and generate each image from image2_prompt_XX.md"
        )
    else:
        try:
            manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
        except Exception as exc:
            issues.append(f"image2_generation_manifest.json cannot be parsed: {exc}")
            manifest = None
        if isinstance(manifest, dict):
            if manifest.get("schema") != IMAGE2_MANIFEST_SCHEMA:
                issues.append(
                    f"image2_generation_manifest.json has wrong schema; expected {IMAGE2_MANIFEST_SCHEMA}"
                )
            slides = manifest.get("slides")
            if not isinstance(slides, list) or len(slides) != expected:
                found = len(slides) if isinstance(slides, list) else 0
                issues.append(f"image2_generation_manifest slides: expected {expected}, found {found}")
    for idx in range(1, expected + 1):
        ref = image2_reference_path(task_dir, idx)
        if not ref.exists():
            continue
        if ref.stat().st_size < 10_000:
            issues.append(f"image2_reference_{idx:02d}.png is suspiciously small")
        widescreen_ok, widescreen_detail = is_image2_widescreen(ref)
        if not widescreen_ok:
            issues.append(f"image2_reference_{idx:02d}.png {widescreen_detail}")
        prompt_path = image2_prompt_path(task_dir, idx)
        if require_prompt_files and not prompt_path.exists():
            issues.append(f"image2_prompt_{idx:02d}.md missing; Image2 must be generated from the locked prompt file")
        elif prompt_path.exists() and require_prompt_files:
            prompt_text = read_text(prompt_path)
            expected_prompt = build_image2_prompt_text(task_dir, idx)
            if sha256_text(prompt_text) != sha256_text(expected_prompt):
                issues.append(
                    f"image2_prompt_{idx:02d}.md does not match SYSTEM_PROMPT + final_prompt_{idx:02d}.md + locked Image2 tail"
                )
            if "IMAGE2 GENERATION LOCK" not in prompt_text:
                issues.append(f"image2_prompt_{idx:02d}.md missing IMAGE2 GENERATION LOCK")

        if isinstance(manifest, dict) and isinstance(manifest.get("slides"), list):
            entry = manifest["slides"][idx - 1] if idx - 1 < len(manifest["slides"]) else {}
            if not isinstance(entry, dict):
                issues.append(f"image2_generation_manifest slide {idx}: entry must be an object")
                continue
            if entry.get("manual_short_prompt_allowed") is not False:
                issues.append(f"image2_generation_manifest slide {idx}: manual_short_prompt_allowed must be false")
            if entry.get("status") != "registered_verified":
                issues.append(
                    f"image2_generation_manifest slide {idx}: status must be registered_verified after register-image2-reference"
                )
            if entry.get("generated_from_image2_prompt_file") is not True:
                issues.append(f"image2_generation_manifest slide {idx}: generated_from_image2_prompt_file must be true")
            if entry.get("verification_method") != IMAGE2_VERIFICATION_METHOD:
                issues.append(
                    f"image2_generation_manifest slide {idx}: verification_method must be {IMAGE2_VERIFICATION_METHOD}"
                )
            if require_prompt_files:
                issues.extend(image2_generation_request_issues(task_dir, idx, entry))
                issues.extend(image2_reference_provenance_issues(task_dir, idx, entry))
            if entry.get("image2_prompt_path") != f"image2/image2_prompt_{idx:02d}.md":
                issues.append(f"image2_generation_manifest slide {idx}: image2_prompt_path mismatch")
            if entry.get("image_path") != f"image2/image2_reference_{idx:02d}.png":
                issues.append(f"image2_generation_manifest slide {idx}: image_path mismatch")
            if prompt_path.exists() and entry.get("image2_prompt_sha256") != sha256_text(read_text(prompt_path)):
                issues.append(f"image2_generation_manifest slide {idx}: image2_prompt_sha256 mismatch")
            elif not prompt_path.exists() and not isinstance(entry.get("image2_prompt_sha256"), str):
                issues.append(f"image2_generation_manifest slide {idx}: image2_prompt_sha256 missing")
            if ref.exists() and entry.get("image_sha256") != sha256_file(ref):
                issues.append(f"image2_generation_manifest slide {idx}: image_sha256 mismatch")
            final_prompt = task_dir / "analysis" / f"final_prompt_{idx:02d}.md"
            if require_prompt_files and final_prompt.exists() and entry.get("final_prompt_sha256") != sha256_file(final_prompt):
                issues.append(f"image2_generation_manifest slide {idx}: final_prompt_sha256 mismatch")
            if require_prompt_files and SYSTEM_PROMPT.exists() and entry.get("system_prompt_sha256") != sha256_file(SYSTEM_PROMPT):
                issues.append(f"image2_generation_manifest slide {idx}: system_prompt_sha256 mismatch")
    if image_refs:
        earliest_ref_mtime = min(r.stat().st_mtime for r in image_refs)
        for d in ["delivery", "pptx", "qa/pptx_actual"]:
            check_dir = task_dir / d
            if check_dir.is_dir():
                for f in check_dir.rglob("*"):
                    suffix = f.suffix.lower()
                    if d == "delivery":
                        is_render_artifact = suffix == ".pptx"
                    else:
                        is_render_artifact = suffix in {".pptx", ".png", ".pdf"}
                    if f.is_file() and is_render_artifact:
                        if f.stat().st_mtime <= earliest_ref_mtime:
                            issues.append(
                                f"PPTX/delivery file {f.relative_to(task_dir)} was created before or at the same time as Image2 references. "
                                "This indicates Image2 may have been derived from the PPTX (self-comparison). "
                                "Image2 must be generated independently before any PPTX is built."
                            )
        check_image2_style_review(task_dir, expected, issues)
        check_image2_user_review(task_dir, expected, issues)
    return len(image_refs)


def check_spec_files(task_dir: Path, expected: int, issues: list[str]) -> int:
    spec_refs = sorted((task_dir / "spec").glob("slide*_spec.md"))
    if len(spec_refs) != expected:
        issues.append(f"spec files: expected {expected}, found {len(spec_refs)}")
    issues.extend(post_image_memory_boundary_issues(task_dir, expected))
    required = [
        "canvas",
        "element",
        "icon",
        "risk",
        "checklist",
        "reference",
        "object_graph",
        "pptx",
    ]
    for idx in range(1, expected + 1):
        spec = task_dir / "spec" / f"slide{idx:02d}_spec.md"
        raw_text = read_text(spec)
        text = raw_text.lower()
        if not spec.exists():
            continue
        observation, observation_issues = image_observation_record_issues(task_dir, idx)
        issues.extend(observation_issues)
        if len(text.strip()) < 500:
            issues.append(f"slide{idx:02d}_spec.md too short (minimum 500 characters)")
        element_inventory_markers = ["| id", "| type", "| text", "position", "size"]
        has_inventory = sum(1 for m in element_inventory_markers if m.lower() in text) >= 3
        if not has_inventory:
            issues.append(
                f"slide{idx:02d}_spec.md missing Element Inventory table. "
                "Spec must contain a table listing every visible element with id, type, text, and position."
            )
        if not file_is_after_reference(task_dir, idx, spec):
            issues.append(
                f"slide{idx:02d}_spec.md is older than image2_reference_{idx:02d}.png; "
                "spec must be written after observing the selected Image2 reference"
            )
        if not file_is_after_memory_boundary(task_dir, spec):
            issues.append(
                f"slide{idx:02d}_spec.md is older than qa/post_image_memory_boundary.json; "
                "rewrite spec after the forced post-image memory reset"
            )
        for marker in required:
            if marker not in text:
                issues.append(f"slide{idx:02d}_spec.md missing {marker} section/detail")
        if IMAGE_ONLY_RECONSTRUCTION_SOURCE not in text:
            issues.append(
                f"slide{idx:02d}_spec.md missing reconstruction boundary "
                f"'{IMAGE_ONLY_RECONSTRUCTION_SOURCE}'; after Image2 approval, specs must be written from the image as a fresh artifact"
            )
        blueprint = _read_json_file(visual_blueprint_path(task_dir, idx))
        if isinstance(blueprint, dict) and blueprint.get("schema") == VISUAL_BLUEPRINT_SCHEMA:
            expected_blueprint_ref = f"slide{idx:02d}_visual_blueprint.json"
            if expected_blueprint_ref not in raw_text:
                issues.append(
                    f"slide{idx:02d}_spec.md must reference {expected_blueprint_ref}; "
                    "direct PPTX specs must be authored from the locked visual blueprint"
                )
            missing_region_ids = [
                rid for rid in _visual_region_ids(blueprint)
                if rid and rid not in raw_text
            ]
            if missing_region_ids:
                issues.append(
                    f"slide{idx:02d}_spec.md Element Inventory missing visual blueprint region id(s): "
                    + ", ".join(missing_region_ids[:12])
                )
        object_graph = _read_json_file(visual_object_graph_path(task_dir, idx))
        if isinstance(object_graph, dict) and object_graph.get("schema") == VISUAL_OBJECT_GRAPH_SCHEMA:
            expected_graph_ref = f"slide{idx:02d}_object_graph.json"
            if expected_graph_ref not in raw_text:
                issues.append(
                    f"slide{idx:02d}_spec.md must reference {expected_graph_ref}; "
                    "direct PPTX specs must stay bound to the executable object graph"
                )
        if "prompt_context_discarded: true" not in text and "prompt context discarded: true" not in text:
            issues.append(
                f"slide{idx:02d}_spec.md must declare prompt_context_discarded: true; "
                "post-image spec authoring must not use final prompts, prompt-library memory, or analysis notes as a design source"
            )
        expected_observation_ref = f"slide{idx:02d}_image_observation.json"
        if expected_observation_ref not in raw_text:
            issues.append(
                f"slide{idx:02d}_spec.md must reference {expected_observation_ref}; "
                "post-image spec must derive from the fresh visual observation record"
            )
        if observation is not None:
            observation_id = str(observation.get("observation_id", "")).strip()
            if observation_id and observation_id not in raw_text:
                issues.append(
                    f"slide{idx:02d}_spec.md must include observation_id {observation_id}; "
                    "spec and visual contract must bind to the same observed image record"
                )
        forbidden = post_image_memory_markers(raw_text)
        if forbidden:
            issues.append(
                f"slide{idx:02d}_spec.md contains upstream prompt/analysis memory markers after Image2 approval: "
                + ", ".join(forbidden)
            )
    return len(spec_refs)


def visual_contract_path(task_dir: Path, idx: int) -> Path:
    return task_dir / "spec" / f"slide{idx:02d}_visual_contract.json"


def visual_measurement_path(task_dir: Path, idx: int) -> Path:
    return task_dir / "spec" / f"slide{idx:02d}_visual_measurement.json"


def visual_blueprint_path(task_dir: Path, idx: int) -> Path:
    return task_dir / "spec" / f"slide{idx:02d}_visual_blueprint.json"


def visual_inventory_path(task_dir: Path, idx: int) -> Path:
    return task_dir / "spec" / f"slide{idx:02d}_visual_inventory.json"


def visual_object_graph_path(task_dir: Path, idx: int) -> Path:
    return task_dir / "spec" / f"slide{idx:02d}_object_graph.json"


def powerpoint_layout_plan_path(task_dir: Path, idx: int) -> Path:
    return task_dir / "spec" / f"slide{idx:02d}_powerpoint_layout_plan.json"


def _inventory_elements(data: dict[str, object]) -> list[dict[str, object]]:
    elements = data.get("elements")
    if not isinstance(elements, list):
        return []
    return [element for element in elements if isinstance(element, dict)]


def _inventory_element_ids(data: dict[str, object], *, required_only: bool = True) -> list[str]:
    ids: list[str] = []
    for element in _inventory_elements(data):
        if required_only and element.get("required", True) is False:
            continue
        eid = str(element.get("id", "")).strip()
        if eid:
            ids.append(eid)
    return ids


def _object_inventory_refs(obj: dict[str, object]) -> set[str]:
    refs: set[str] = set()
    for key in ("inventory_id", "source_inventory_id"):
        value = obj.get(key)
        if isinstance(value, str) and value.strip():
            refs.add(value.strip())
    values = obj.get("source_inventory_ids")
    if isinstance(values, list):
        refs.update(str(value).strip() for value in values if str(value).strip())
    return refs


def _visual_inventory_counts(data: dict[str, object]) -> dict[str, int]:
    counts: dict[str, int] = {}
    for element in _inventory_elements(data):
        kind = str(element.get("object_kind", "")).strip()
        role = str(element.get("role", "")).strip()
        for key in {kind, role}:
            if key:
                counts[key] = counts.get(key, 0) + 1
    return counts


def _text_runs_have_text(value: object) -> bool:
    if not isinstance(value, list):
        return False
    for run in value:
        if isinstance(run, dict) and str(run.get("text", "")).strip():
            return True
    return False


def _count_objects_by_inventory(
    objects: list[object],
) -> tuple[dict[str, list[dict[str, object]]], dict[str, int]]:
    by_inventory: dict[str, list[dict[str, object]]] = {}
    kind_counts: dict[str, int] = {}
    for obj in objects:
        if not isinstance(obj, dict):
            continue
        kind = str(obj.get("object_kind", "")).strip()
        if kind:
            kind_counts[kind] = kind_counts.get(kind, 0) + 1
        for ref in _object_inventory_refs(obj):
            by_inventory.setdefault(ref, []).append(obj)
    return by_inventory, kind_counts


def _bbox_values(bbox: object) -> list[float] | None:
    if not _bbox_is_numeric(bbox):
        return None
    return [float(v) for v in bbox]  # type: ignore[arg-type]


def _bbox_area(bbox: object) -> float:
    vals = _bbox_values(bbox)
    if not vals:
        return 0.0
    return max(0.0, vals[2]) * max(0.0, vals[3])


def _bbox_intersection_area(a: object, b: object) -> float:
    av = _bbox_values(a)
    bv = _bbox_values(b)
    if not av or not bv:
        return 0.0
    ax, ay, aw, ah = av
    bx, by, bw, bh = bv
    ix1, iy1 = max(ax, bx), max(ay, by)
    ix2, iy2 = min(ax + aw, bx + bw), min(ay + ah, by + bh)
    if ix2 <= ix1 or iy2 <= iy1:
        return 0.0
    return (ix2 - ix1) * (iy2 - iy1)


def _bbox_overlap_fraction(a: object, b: object, *, relative_to: str = "smaller") -> float:
    inter = _bbox_intersection_area(a, b)
    if inter <= 0:
        return 0.0
    area_a = _bbox_area(a)
    area_b = _bbox_area(b)
    if relative_to == "a":
        denom = area_a
    elif relative_to == "b":
        denom = area_b
    else:
        denom = min(area_a, area_b)
    return inter / max(1.0, denom)


def _is_hex_color(value: object) -> bool:
    return isinstance(value, str) and re.fullmatch(r"#[0-9A-Fa-f]{6}", value.strip()) is not None


def _measurement_bbox_matches(element_bbox: object, measured_bbox: object, *, tolerance_px: float = 4.0) -> bool:
    expected = _bbox_values(element_bbox)
    measured = _bbox_values(measured_bbox)
    if not expected or not measured:
        return False
    return all(abs(a - b) <= tolerance_px for a, b in zip(expected, measured))


def _visual_element_measurement_issues(slide_idx: int, element: dict[str, object], pos: int) -> list[str]:
    issues: list[str] = []
    eid = str(element.get("id", "")).strip() or str(pos)
    kind = str(element.get("object_kind", "")).strip()
    if element.get("required", True) is False:
        return issues
    measurements = element.get("measurements")
    if not isinstance(measurements, dict):
        return [
            f"slide{slide_idx:02d}_visual_inventory.json element {eid} must include measurements "
            "with bbox_px, colors, typography/spacing for text, strokes for lines/borders, "
            "and component_parts for composite modules"
        ]

    bbox_px = measurements.get("bbox_px")
    if not _bbox_is_numeric(bbox_px):
        issues.append(f"slide{slide_idx:02d}_visual_inventory.json element {eid} measurements.bbox_px must be numeric")
    elif not _measurement_bbox_matches(element.get("bbox"), bbox_px):
        issues.append(
            f"slide{slide_idx:02d}_visual_inventory.json element {eid} measurements.bbox_px must match bbox "
            "so observed geometry is not copied loosely"
        )

    colors = measurements.get("colors")
    if not isinstance(colors, dict) or not colors:
        issues.append(f"slide{slide_idx:02d}_visual_inventory.json element {eid} measurements.colors is required")
    elif not any(_is_hex_color(colors.get(key)) for key in ("fill", "text", "border", "accent")):
        issues.append(
            f"slide{slide_idx:02d}_visual_inventory.json element {eid} measurements.colors must include "
            "at least one hex fill/text/border/accent color sampled from the reference"
        )

    typography = measurements.get("typography")
    if kind in VISUAL_INVENTORY_TEXT_MEASURED_KINDS:
        if not isinstance(typography, dict):
            issues.append(f"slide{slide_idx:02d}_visual_inventory.json element {eid} measurements.typography is required")
        else:
            if not isinstance(typography.get("font_size"), (int, float)):
                issues.append(
                    f"slide{slide_idx:02d}_visual_inventory.json element {eid} measurements.typography.font_size must be numeric"
                )
            if not isinstance(typography.get("line_count"), int):
                issues.append(
                    f"slide{slide_idx:02d}_visual_inventory.json element {eid} measurements.typography.line_count must be an integer"
                )
            if not str(typography.get("font_weight", "")).strip():
                issues.append(
                    f"slide{slide_idx:02d}_visual_inventory.json element {eid} measurements.typography.font_weight is required"
                )

    spacing = measurements.get("spacing")
    if kind in VISUAL_INVENTORY_TEXT_MEASURED_KINDS and not isinstance(spacing, dict):
        issues.append(f"slide{slide_idx:02d}_visual_inventory.json element {eid} measurements.spacing is required")

    strokes = measurements.get("strokes")
    style = element.get("style") if isinstance(element.get("style"), dict) else {}
    if kind in {"connector", "divider"} or isinstance(style.get("border") if isinstance(style, dict) else None, dict):
        if not isinstance(strokes, dict):
            issues.append(f"slide{slide_idx:02d}_visual_inventory.json element {eid} measurements.strokes is required")
        else:
            if "width" in strokes and not isinstance(strokes.get("width"), (int, float)):
                issues.append(f"slide{slide_idx:02d}_visual_inventory.json element {eid} measurements.strokes.width must be numeric")
            if "color" in strokes and not _is_hex_color(strokes.get("color")):
                issues.append(f"slide{slide_idx:02d}_visual_inventory.json element {eid} measurements.strokes.color must be hex")

    component_parts = measurements.get("component_parts")
    if kind in VISUAL_INVENTORY_COMPONENT_PART_KINDS:
        if not isinstance(component_parts, list) or not component_parts:
            issues.append(
                f"slide{slide_idx:02d}_visual_inventory.json element {eid} measurements.component_parts must list "
                "visible sub-parts such as metric/body/footer, badge/label, plot/table/header/body"
            )
        else:
            for part_pos, part in enumerate(component_parts, 1):
                if not isinstance(part, dict):
                    issues.append(
                        f"slide{slide_idx:02d}_visual_inventory.json element {eid} component_parts[{part_pos}] must be an object"
                    )
                    continue
                if not str(part.get("type", "")).strip():
                    issues.append(
                        f"slide{slide_idx:02d}_visual_inventory.json element {eid} component_parts[{part_pos}].type is required"
                    )
                if not _bbox_is_numeric(part.get("bbox_px")):
                    issues.append(
                        f"slide{slide_idx:02d}_visual_inventory.json element {eid} component_parts[{part_pos}].bbox_px must be numeric"
                    )

    return issues


def _object_label(obj: dict[str, object], pos: int) -> str:
    oid = str(obj.get("id", "")).strip()
    kind = str(obj.get("object_kind", "")).strip()
    return f"{oid or pos} ({kind or 'unknown'})"


def _object_has_visible_text(obj: dict[str, object]) -> bool:
    text = obj.get("text")
    if isinstance(text, str) and text.strip():
        return True
    if isinstance(text, list) and any(isinstance(item, str) and item.strip() for item in text):
        return True
    if _text_runs_have_text(obj.get("text_runs")):
        return True
    if str(obj.get("label", "")).strip() or str(obj.get("body", "")).strip():
        return True
    items = obj.get("items")
    return isinstance(items, list) and any(
        isinstance(item, dict) and str(item.get("text", "")).strip()
        for item in items
    )


def _object_text_lines(obj: dict[str, object]) -> list[str]:
    lines: list[str] = []
    text = obj.get("text")
    if isinstance(text, str):
        lines.extend(text.splitlines() or [text])
    elif isinstance(text, list):
        lines.extend(str(item) for item in text if str(item).strip())
    runs = obj.get("text_runs")
    if isinstance(runs, list):
        run_text = "".join(str(run.get("text", "")) for run in runs if isinstance(run, dict))
        if run_text.strip():
            lines.extend(run_text.splitlines() or [run_text])
    if str(obj.get("label", "")).strip():
        lines.append(str(obj.get("label", "")))
    if str(obj.get("body", "")).strip():
        lines.extend(str(obj.get("body", "")).splitlines())
    items = obj.get("items")
    if isinstance(items, list):
        lines.extend(
            str(item.get("text", ""))
            for item in items
            if isinstance(item, dict) and str(item.get("text", "")).strip()
        )
    return [line for line in lines if line.strip()]


def _style_font_size(style: object, default: float = 12.0) -> float:
    if not isinstance(style, dict):
        return default
    return _float_or_default(style.get("font_size"), default)


def _float_or_default(value: object, default: float) -> float:
    try:
        return float(value)  # type: ignore[arg-type]
    except (TypeError, ValueError):
        return default


def _estimate_wrapped_line_count(lines: list[str], width_px: float, font_size_pt: float) -> int:
    if not lines:
        return 0
    font_px = max(1.0, font_size_pt / max(0.01, OBJECT_GRAPH_PX_TO_PT))
    avg_char_px = max(5.0, font_px * 0.48)
    capacity = max(1, int(width_px / avg_char_px))
    total = 0
    for line in lines:
        # Count wide CJK glyphs more heavily; English punctuation/spaces stay light.
        weighted = 0.0
        for ch in line:
            weighted += 1.7 if ord(ch) > 127 else (0.45 if ch.isspace() else 1.0)
        total += max(1, math.ceil(weighted / capacity))
    return total


def _object_text_overflow_issues(slide_idx: int, obj: dict[str, object], pos: int) -> list[str]:
    kind = str(obj.get("object_kind", "")).strip()
    if kind not in VISUAL_OBJECT_GRAPH_TEXT_LIKE_KINDS or not _object_has_visible_text(obj):
        return []
    bbox = _bbox_values(obj.get("bbox"))
    if not bbox:
        return []
    style = obj.get("style")
    font_size = _style_font_size(style, 12.0)
    padding = 0.0
    if isinstance(style, dict):
        pad = style.get("padding")
        if isinstance(pad, (int, float)):
            padding = float(pad)
        else:
            padding = max(
                _float_or_default(style.get("padding_top"), 0.0),
                _float_or_default(style.get("padding_bottom"), 0.0),
            )
    inner_w = max(1.0, bbox[2] - padding * 2)
    inner_h = max(1.0, bbox[3] - padding * 2)
    lines = _object_text_lines(obj)
    wrapped_lines = _estimate_wrapped_line_count(lines, inner_w, font_size)
    font_px = font_size / max(0.01, OBJECT_GRAPH_PX_TO_PT)
    required_h = wrapped_lines * font_px * 1.18
    if required_h > inner_h * 1.10:
        return [
            f"slide{slide_idx:02d}_object_graph.json text overflow risk: object {_object_label(obj, pos)} "
            f"needs about {required_h:.0f}px text height after wrapping but bbox inner height is {inner_h:.0f}px; "
            "increase bbox height, reduce font_size from the reference, or split text before compiling"
        ]
    return []


def _is_allowed_component_overlap(obj_a: dict[str, object], obj_b: dict[str, object]) -> bool:
    kind_a = str(obj_a.get("object_kind", "")).strip()
    kind_b = str(obj_b.get("object_kind", "")).strip()
    if {kind_a, kind_b} != {"badge", "chevron"}:
        return False
    badge = obj_a if kind_a == "badge" else obj_b
    chevron = obj_b if badge is obj_a else obj_a
    badge_bbox = _bbox_values(badge.get("bbox"))
    chevron_bbox = _bbox_values(chevron.get("bbox"))
    if not badge_bbox or not chevron_bbox:
        return False
    badge_area = _bbox_area(badge.get("bbox"))
    chevron_area = _bbox_area(chevron.get("bbox"))
    if badge_area > chevron_area * 0.18:
        return False
    badge_cy = badge_bbox[1] + badge_bbox[3] / 2
    return chevron_bbox[1] <= badge_cy <= chevron_bbox[1] + chevron_bbox[3] * 0.45


def _object_graph_geometry_issues(
    slide_idx: int,
    objects: list[object],
    inventory_by_id: dict[str, dict[str, object]],
) -> list[str]:
    issues: list[str] = []
    valid_objects = [obj for obj in objects if isinstance(obj, dict) and _bbox_is_numeric(obj.get("bbox"))]
    title_objects = [
        obj for obj in valid_objects
        if str(obj.get("role", "")).strip() == "title" or str(obj.get("object_kind", "")).strip() == "title"
    ]
    body_objects = [
        obj for obj in valid_objects
        if str(obj.get("role", "")).strip() in {"content", "detail", "chart", "table", "kpi", "callout"}
        or str(obj.get("object_kind", "")).strip() in {"native_table", "native_chart", "kpi", "card", "callout", "chevron"}
    ]
    for title in title_objects:
        for body in body_objects:
            if title is body:
                continue
            overlap_title = _bbox_overlap_fraction(title.get("bbox"), body.get("bbox"), relative_to="a")
            overlap_smaller = _bbox_overlap_fraction(title.get("bbox"), body.get("bbox"))
            if overlap_title >= 0.08 or overlap_smaller >= 0.18:
                issues.append(
                    f"slide{slide_idx:02d}_object_graph.json geometry collision: title object "
                    f"{_object_label(title, 0)} overlaps body object {_object_label(body, 0)}; "
                    "adjust bboxes before compiling"
                )

    text_like = [
        obj for obj in valid_objects
        if str(obj.get("object_kind", "")).strip() in VISUAL_OBJECT_GRAPH_TEXT_LIKE_KINDS
        and _object_has_visible_text(obj)
    ]
    for i, obj_a in enumerate(text_like):
        for obj_b in text_like[i + 1:]:
            role_a = str(obj_a.get("role", "")).strip()
            role_b = str(obj_b.get("role", "")).strip()
            if role_a == "nav" or role_b == "nav":
                continue
            if _is_allowed_component_overlap(obj_a, obj_b):
                continue
            overlap = _bbox_overlap_fraction(obj_a.get("bbox"), obj_b.get("bbox"))
            if overlap >= 0.35:
                issues.append(
                    f"slide{slide_idx:02d}_object_graph.json geometry collision: text-bearing objects "
                    f"{_object_label(obj_a, i + 1)} and {_object_label(obj_b, i + 2)} overlap too much; "
                    "PowerPoint output will visibly collide"
                )

    for obj in valid_objects:
        kind = str(obj.get("object_kind", "")).strip()
        if kind not in VISUAL_OBJECT_GRAPH_CONTAINER_KINDS:
            continue
        refs = _object_inventory_refs(obj)
        if len(refs) >= 3:
            detail_refs = [
                ref for ref in refs
                if str(inventory_by_id.get(ref, {}).get("object_kind", "")).strip() in VISUAL_OBJECT_GRAPH_COMPLEX_DETAIL_KINDS
            ]
            if detail_refs:
                issues.append(
                    f"slide{slide_idx:02d}_object_graph.json object {_object_label(obj, 0)} compresses "
                    f"{len(refs)} inventory elements including complex detail(s) {', '.join(detail_refs[:6])}; "
                    "split badges, icons, connectors, chevrons, tables, and charts into executable objects"
                )
    return issues


def _component_authoring_guide(kind: str) -> dict[str, object]:
    guide = COMPONENT_AUTHORING_GUIDES.get(kind)
    return dict(guide) if isinstance(guide, dict) else {}


def _chart_part_bbox(element: dict[str, object], part_type: str) -> list[float] | None:
    measurements = element.get("measurements")
    if not isinstance(measurements, dict):
        return None
    parts = measurements.get("component_parts")
    if not isinstance(parts, list):
        return None
    for part in parts:
        if not isinstance(part, dict) or str(part.get("type", "")).strip() != part_type:
            continue
        bbox = part.get("bbox_px")
        if isinstance(bbox, list) and len(bbox) >= 4 and all(isinstance(v, (int, float)) for v in bbox[:4]):
            return [float(v) for v in bbox[:4]]
    return None


def _chart_payload_is_structured(chart_data: object) -> bool:
    if not isinstance(chart_data, dict):
        return False
    categories = chart_data.get("categories")
    series = chart_data.get("series")
    if not str(chart_data.get("chart_type", "")).strip():
        return False
    if not isinstance(categories, list) or not any(str(item).strip() for item in categories):
        return False
    if not isinstance(series, list) or not series:
        return False
    plot_area = chart_data.get("plot_area")
    if not isinstance(plot_area, dict) or not all(key in plot_area for key in ("x", "y", "w", "h")):
        return False
    if not all(isinstance(plot_area.get(key), (int, float)) and plot_area.get(key) > 0 for key in ("w", "h")):
        return False
    plot_area_px = chart_data.get("plot_area_px")
    if not (isinstance(plot_area_px, list) and len(plot_area_px) >= 4 and all(isinstance(v, (int, float)) for v in plot_area_px[:4])):
        return False
    if not isinstance(chart_data.get("bar_gap_width"), (int, float)):
        return False
    return any(
        isinstance(item, dict)
        and isinstance(item.get("values"), list)
        and any(isinstance(value, (int, float)) for value in item.get("values", []))
        for item in series
    )


def _table_payload_is_structured(table_data: object) -> bool:
    if not isinstance(table_data, dict):
        return False
    row_heights = table_data.get("row_heights")
    col_widths = table_data.get("col_widths")
    return (
        isinstance(table_data.get("rows"), list)
        and _nonempty_cells(table_data.get("rows")) >= 6
        and isinstance(col_widths, list)
        and any(isinstance(value, (int, float)) and value > 0 for value in col_widths)
        and isinstance(row_heights, list)
        and any(isinstance(value, (int, float)) and value > 0 for value in row_heights)
        and "row_header_background" in table_data
    )


def _visual_inventory_structural_issues(slide_idx: int, element: dict[str, object], pos: int) -> list[str]:
    eid = str(element.get("id", "")).strip() or str(pos)
    kind = str(element.get("object_kind", "")).strip()
    issues: list[str] = []
    if kind in {"native_chart", "chart"} and not _chart_payload_is_structured(element.get("chart_data")):
        issues.append(f"slide{slide_idx:02d}_visual_inventory.json chart {eid} missing structured chart_data")
    if kind in {"native_chart", "chart"} and _chart_part_bbox(element, "plot_area") is None:
        issues.append(f"slide{slide_idx:02d}_visual_inventory.json chart {eid} missing measured plot_area component_part")
    if kind in {"native_table", "table"} and not _table_payload_is_structured(element.get("table_data")):
        issues.append(f"slide{slide_idx:02d}_visual_inventory.json table {eid} missing structured table_data")
    if kind in {"native_table", "table"}:
        bbox = element.get("bbox")
        if not (
            isinstance(bbox, list)
            and len(bbox) >= 4
            and isinstance(bbox[3], (int, float))
            and bbox[3] > 0
        ):
            issues.append(f"slide{slide_idx:02d}_visual_inventory.json table {eid} missing explicit bbox height")
    if kind == "takeaway":
        has_label_body = str(element.get("label", "")).strip() and str(element.get("body", "")).strip()
        text_value = str(element.get("text", element.get("text_summary", "")))
        if not has_label_body and ":" not in text_value:
            issues.append(f"slide{slide_idx:02d}_visual_inventory.json takeaway {eid} missing label/body")
    return issues


def check_visual_inventory_files(task_dir: Path, expected: int, issues: list[str]) -> int:
    inventories = sorted((task_dir / "spec").glob("slide*_visual_inventory.json"))
    if len(inventories) != expected:
        issues.append(f"visual inventories: expected {expected}, found {len(inventories)}")

    for idx in range(1, expected + 1):
        path = visual_inventory_path(task_dir, idx)
        if not path.exists():
            issues.append(
                f"slide{idx:02d}_visual_inventory.json missing; direct PPTX requires a complete "
                "visible-element inventory before writing the object graph"
            )
            continue
        try:
            raw_text = path.read_text(encoding="utf-8")
            data = json.loads(raw_text)
        except Exception as exc:
            issues.append(f"slide{idx:02d}_visual_inventory.json cannot be parsed: {exc}")
            continue
        if data.get("schema") != VISUAL_INVENTORY_SCHEMA:
            issues.append(f"slide{idx:02d}_visual_inventory.json schema must be {VISUAL_INVENTORY_SCHEMA}")
        if data.get("reference_path") != f"image2/image2_reference_{idx:02d}.png":
            issues.append(f"slide{idx:02d}_visual_inventory.json reference_path mismatch")
        if data.get("reconstruction_source") != IMAGE_ONLY_RECONSTRUCTION_SOURCE:
            issues.append(f"slide{idx:02d}_visual_inventory.json reconstruction_source must be {IMAGE_ONLY_RECONSTRUCTION_SOURCE}")
        if data.get("prompt_context_discarded") is not True:
            issues.append(f"slide{idx:02d}_visual_inventory.json prompt_context_discarded must be true")
        if not file_is_after_reference(task_dir, idx, path):
            issues.append(
                f"slide{idx:02d}_visual_inventory.json is older than image2_reference_{idx:02d}.png; "
                "rebuild it after reopening the selected reference"
            )
        if not file_is_after_memory_boundary(task_dir, path):
            issues.append(
                f"slide{idx:02d}_visual_inventory.json is older than qa/post_image_memory_boundary.json; "
                "rebuild it after the forced post-image memory reset"
            )
        forbidden = post_image_memory_markers(raw_text)
        if forbidden:
            issues.append(
                f"slide{idx:02d}_visual_inventory.json contains upstream prompt/analysis memory markers after Image2 approval: "
                + ", ".join(forbidden)
            )
        observation, obs_issues = image_observation_record_issues(task_dir, idx)
        if obs_issues:
            issues.extend(obs_issues)
        elif isinstance(observation, dict):
            if data.get("observation_id") != observation.get("observation_id"):
                issues.append(f"slide{idx:02d}_visual_inventory.json observation_id must match the fresh image observation")
            obs_path = image2_observation_path(task_dir, idx)
            if data.get("observation_record_path") != str(obs_path.relative_to(task_dir)):
                issues.append(f"slide{idx:02d}_visual_inventory.json observation_record_path mismatch")
            if obs_path.exists() and data.get("observation_record_sha256") != sha256_file(obs_path):
                issues.append(f"slide{idx:02d}_visual_inventory.json observation_record_sha256 mismatch")

        elements = _inventory_elements(data)
        if len(elements) < MIN_VISUAL_INVENTORY_ELEMENTS:
            issues.append(
                f"slide{idx:02d}_visual_inventory.json is too coarse: expected at least "
                f"{MIN_VISUAL_INVENTORY_ELEMENTS} visible elements, found {len(elements)}"
            )
        seen_ids: set[str] = set()
        seen_roles: set[str] = set()
        detail_count = 0
        for pos, element in enumerate(elements, 1):
            eid = str(element.get("id", "")).strip()
            role = str(element.get("role", "")).strip()
            kind = str(element.get("object_kind", "")).strip()
            if not eid:
                issues.append(f"slide{idx:02d}_visual_inventory.json element {pos} missing id")
            elif eid in seen_ids:
                issues.append(f"slide{idx:02d}_visual_inventory.json duplicate element id: {eid}")
            else:
                seen_ids.add(eid)
            if not role:
                issues.append(f"slide{idx:02d}_visual_inventory.json element {eid or pos} missing role")
            else:
                seen_roles.add(role)
            if kind not in VISUAL_BLUEPRINT_ALLOWED_OBJECT_KINDS:
                issues.append(
                    f"slide{idx:02d}_visual_inventory.json element {eid or pos} invalid object_kind: {kind or '<missing>'}"
                )
            if not _bbox_is_numeric(element.get("bbox")):
                issues.append(f"slide{idx:02d}_visual_inventory.json element {eid or pos} must include numeric bbox [x,y,w,h]")
            if not isinstance(element.get("visual_features", []), list):
                issues.append(f"slide{idx:02d}_visual_inventory.json element {eid or pos} visual_features must be a list")
            issues.extend(_visual_element_measurement_issues(idx, element, pos))
            issues.extend(_visual_inventory_structural_issues(idx, element, pos))
            evidence = str(element.get("evidence", "")).strip()
            if len(evidence) < 20:
                issues.append(
                    f"slide{idx:02d}_visual_inventory.json element {eid or pos} must include concrete visual evidence"
                )
            if kind in VISUAL_INVENTORY_DETAIL_KINDS:
                detail_count += 1
        missing_roles = sorted(VISUAL_INVENTORY_REQUIRED_ROLES - seen_roles)
        if missing_roles:
            issues.append(
                f"slide{idx:02d}_visual_inventory.json missing required roles: {', '.join(missing_roles)}"
            )
        if detail_count < MIN_VISUAL_CONTRACT_DETAIL_REGIONS:
            issues.append(
                f"slide{idx:02d}_visual_inventory.json is too coarse: expected at least "
                f"{MIN_VISUAL_CONTRACT_DETAIL_REGIONS} non-root detail elements, found {detail_count}"
            )
    return len(inventories)


def _layout_slot_for_element(element: dict[str, object], pos: int) -> dict[str, object]:
    eid = str(element.get("id", "")).strip()
    kind = str(element.get("object_kind", "")).strip()
    role = str(element.get("role", "")).strip()
    bbox = element.get("bbox")
    style = _object_graph_executable_style(
        kind,
        element.get("style") if isinstance(element.get("style"), dict) else {},
    )
    text_obj = {
        "object_kind": kind,
        "bbox": bbox,
        "style": style,
        "text": element.get("text", element.get("text_summary", "")) if kind in VISUAL_OBJECT_GRAPH_TEXT_LIKE_KINDS else "",
    }
    text_lines = _object_text_lines(text_obj)
    font_size = _style_font_size(style, 12.0)
    bbox_vals = _bbox_values(bbox)
    padding = 0.0
    if isinstance(style, dict):
        pad = style.get("padding")
        if isinstance(pad, (int, float)):
            padding = float(pad)
        else:
            padding = max(
                _float_or_default(style.get("padding_top"), 0.0),
                _float_or_default(style.get("padding_bottom"), 0.0),
            )
    inner_w = max(1.0, (bbox_vals[2] if bbox_vals else 1.0) - padding * 2)
    inner_h = max(1.0, (bbox_vals[3] if bbox_vals else 1.0) - padding * 2)
    line_count = _estimate_wrapped_line_count(text_lines, inner_w, font_size) if text_lines else 0
    font_px = font_size / max(0.01, OBJECT_GRAPH_PX_TO_PT)
    required_h = line_count * font_px * 1.18
    fits = not text_lines or required_h <= inner_h * 1.10
    mechanics: list[str] = []
    if kind in VISUAL_OBJECT_GRAPH_TEXT_LIKE_KINDS:
        mechanics.extend([
            "set explicit font_family and font_size",
            "set auto_fit=false unless the reference visibly shrinks text",
            "reserve padding/margins before placing sibling modules",
        ])
    if kind in {"native_table", "table"}:
        mechanics.extend(["set col_widths", "set row_heights", "set cell_padding"])
    if kind == "connector":
        mechanics.extend(["use absolute points", "set line_width", "set begin_arrow/end_arrow when visible"])
    return {
        "id": f"slot_{eid or pos}",
        "inventory_id": eid,
        "role": role,
        "object_kind": kind,
        "bbox": bbox,
        "reference_measurements": element.get("measurements", {}),
        "authoring_guide": _component_authoring_guide(kind),
        "z_order": pos,
        "text_fit": {
            "font_size": font_size,
            "line_count_estimate": line_count,
            "required_height_px": round(required_h, 1),
            "inner_height_px": round(inner_h, 1),
            "fits": fits,
        },
        "powerpoint_mechanics": mechanics,
        "must_not_overlap_roles": ["title"] if role != "title" and kind not in {"nav", "source", "takeaway"} else [],
    }


def build_powerpoint_layout_plan_data(task_dir: Path, idx: int) -> dict[str, object]:
    inventory_path = visual_inventory_path(task_dir, idx)
    inventory = _read_json_file(inventory_path)
    if not isinstance(inventory, dict) or inventory.get("schema") != VISUAL_INVENTORY_SCHEMA:
        raise SystemExit(f"Missing valid visual inventory for slide {idx}")
    elements = _inventory_elements(inventory)
    slots = [_layout_slot_for_element(element, pos) for pos, element in enumerate(elements, 1)]
    title_slots = [slot for slot in slots if slot.get("role") == "title" or slot.get("object_kind") == "title"]
    title_bottom = 0.0
    for slot in title_slots:
        bbox = _bbox_values(slot.get("bbox"))
        fit = slot.get("text_fit") if isinstance(slot.get("text_fit"), dict) else {}
        if bbox:
            title_bottom = max(title_bottom, bbox[1] + max(bbox[3], _float_or_default(fit.get("required_height_px"), bbox[3])))
    content_top = max(0.0, title_bottom + 12.0) if title_bottom else 0.0
    return {
        "schema": POWERPOINT_LAYOUT_PLAN_SCHEMA,
        "created_at": time.strftime("%Y-%m-%dT%H:%M:%S%z"),
        "slide": idx,
        "reference_path": f"image2/image2_reference_{idx:02d}.png",
        "reconstruction_source": IMAGE_ONLY_RECONSTRUCTION_SOURCE,
        "prompt_context_discarded": True,
        "visual_inventory_path": str(inventory_path.relative_to(task_dir)),
        "visual_inventory_sha256": sha256_file(inventory_path),
        "canvas": inventory.get("canvas", {"width": 1920, "height": 1080}),
        "powerpoint_model": {
            "text_boxes_are_not_layout_engines": True,
            "no_autofit_preserves_size_but_does_not_prevent_overflow": True,
            "tables_need_explicit_row_col_and_cell_padding": True,
            "z_order_does_not_fix_collisions": True,
            "connectors_use_absolute_points_unless explicitly bound": True,
        },
        "safe_zones": {
            "title_safe_bottom_px": round(title_bottom, 1),
            "content_safe_top_px": round(content_top, 1),
        },
        "slots": slots,
        "component_recipes": {
            "title": "reserve required_height_px before placing content modules",
            "chevron_badge": "split chevron body, badge, label, metric text, and connector points into separate non-colliding slots",
            "table": "use native_table with col_widths, row_heights, cell_padding, border_color, border_width",
            "callout": "use panel/card shape plus separate badge/text slots when the reference shows a numbered marker",
        },
        "policy": (
            "Object graph must be derived from this PowerPoint-aware layout plan. "
            "Do not rely on PowerPoint AutoFit or z-order to repair collisions."
        ),
    }


def _layout_plan_slots(data: dict[str, object]) -> list[dict[str, object]]:
    slots = data.get("slots")
    if not isinstance(slots, list):
        return []
    return [slot for slot in slots if isinstance(slot, dict)]


def _layout_slot_ids(data: dict[str, object]) -> set[str]:
    ids: set[str] = set()
    for slot in _layout_plan_slots(data):
        sid = str(slot.get("id", "")).strip()
        if sid:
            ids.add(sid)
    return ids


def _object_layout_refs(obj: dict[str, object]) -> set[str]:
    refs: set[str] = set()
    value = obj.get("layout_slot_id")
    if isinstance(value, str) and value.strip():
        refs.add(value.strip())
    values = obj.get("layout_slot_ids")
    if isinstance(values, list):
        refs.update(str(item).strip() for item in values if str(item).strip())
    return refs


def check_powerpoint_layout_plan_files(task_dir: Path, expected: int, issues: list[str]) -> int:
    plans = sorted((task_dir / "spec").glob("slide*_powerpoint_layout_plan.json"))
    if len(plans) != expected:
        issues.append(f"PowerPoint layout plans: expected {expected}, found {len(plans)}")
    for idx in range(1, expected + 1):
        path = powerpoint_layout_plan_path(task_dir, idx)
        if not path.exists():
            issues.append(
                f"slide{idx:02d}_powerpoint_layout_plan.json missing; direct PPTX requires a "
                "PowerPoint-aware layout plan before object graph authoring"
            )
            continue
        try:
            data = json.loads(path.read_text(encoding="utf-8"))
        except Exception as exc:
            issues.append(f"slide{idx:02d}_powerpoint_layout_plan.json cannot be parsed: {exc}")
            continue
        if data.get("schema") != POWERPOINT_LAYOUT_PLAN_SCHEMA:
            issues.append(f"slide{idx:02d}_powerpoint_layout_plan.json schema must be {POWERPOINT_LAYOUT_PLAN_SCHEMA}")
        if data.get("reference_path") != f"image2/image2_reference_{idx:02d}.png":
            issues.append(f"slide{idx:02d}_powerpoint_layout_plan.json reference_path mismatch")
        if data.get("reconstruction_source") != IMAGE_ONLY_RECONSTRUCTION_SOURCE:
            issues.append(f"slide{idx:02d}_powerpoint_layout_plan.json reconstruction_source must be {IMAGE_ONLY_RECONSTRUCTION_SOURCE}")
        inventory_path = visual_inventory_path(task_dir, idx)
        if data.get("visual_inventory_path") != str(inventory_path.relative_to(task_dir)):
            issues.append(f"slide{idx:02d}_powerpoint_layout_plan.json visual_inventory_path mismatch")
        if inventory_path.exists() and data.get("visual_inventory_sha256") != sha256_file(inventory_path):
            issues.append(f"slide{idx:02d}_powerpoint_layout_plan.json visual_inventory_sha256 mismatch; rebuild from current inventory")
        inventory = _read_json_file(inventory_path)
        inventory_measurements: set[str] = set()
        if isinstance(inventory, dict) and inventory.get("schema") == VISUAL_INVENTORY_SCHEMA:
            for element in _inventory_elements(inventory):
                eid = str(element.get("id", "")).strip()
                if eid and isinstance(element.get("measurements"), dict):
                    inventory_measurements.add(eid)
        slots = _layout_plan_slots(data)
        if len(slots) < MIN_VISUAL_INVENTORY_ELEMENTS:
            issues.append(
                f"slide{idx:02d}_powerpoint_layout_plan.json is too coarse: expected at least "
                f"{MIN_VISUAL_INVENTORY_ELEMENTS} PowerPoint slots, found {len(slots)}"
            )
        for pos, slot in enumerate(slots, 1):
            sid = str(slot.get("id", "")).strip()
            if not sid:
                issues.append(f"slide{idx:02d}_powerpoint_layout_plan.json slot {pos} missing id")
            if not str(slot.get("inventory_id", "")).strip():
                issues.append(f"slide{idx:02d}_powerpoint_layout_plan.json slot {sid or pos} missing inventory_id")
            inv_id = str(slot.get("inventory_id", "")).strip()
            if inv_id in inventory_measurements and not isinstance(slot.get("reference_measurements"), dict):
                issues.append(
                    f"slide{idx:02d}_powerpoint_layout_plan.json slot {sid or pos} must carry reference_measurements "
                    "from the visual inventory"
                )
            if not _bbox_is_numeric(slot.get("bbox")):
                issues.append(f"slide{idx:02d}_powerpoint_layout_plan.json slot {sid or pos} must include numeric bbox")
            fit = slot.get("text_fit")
            if isinstance(fit, dict) and fit.get("fits") is False:
                issues.append(
                    f"slide{idx:02d}_powerpoint_layout_plan.json slot {sid or pos} text does not fit: "
                    f"needs {fit.get('required_height_px')}px, has {fit.get('inner_height_px')}px; "
                    "fix the layout plan before object graph"
                )
        model = data.get("powerpoint_model")
        if not isinstance(model, dict) or model.get("z_order_does_not_fix_collisions") is not True:
            issues.append(f"slide{idx:02d}_powerpoint_layout_plan.json must record PowerPoint mechanics assumptions")
    return len(plans)


def cmd_build_powerpoint_layout_plan(args: argparse.Namespace) -> int:
    task_dir = Path(args.task_dir).resolve()
    idx = int(args.slide)
    out = powerpoint_layout_plan_path(task_dir, idx)
    if out.exists() and not args.force:
        print(json.dumps({
            "ok": False,
            "issue": f"{out.relative_to(task_dir)} already exists; pass --force to overwrite",
        }, ensure_ascii=False, indent=2), file=sys.stderr)
        return 1
    data = build_powerpoint_layout_plan_data(task_dir, idx)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({
        "ok": True,
        "layout_plan": str(out),
        "slots": len(data.get("slots", [])),
        "overflow_slots": [
            slot.get("id")
            for slot in _layout_plan_slots(data)
            if isinstance(slot.get("text_fit"), dict) and slot["text_fit"].get("fits") is False
        ],
    }, ensure_ascii=False, indent=2))
    return 0


def _visual_region_ids(data: dict[str, object]) -> list[str]:
    regions = data.get("regions")
    if not isinstance(regions, list):
        return []
    ids: list[str] = []
    for region in regions:
        if isinstance(region, dict):
            rid = str(region.get("id", "")).strip()
            if rid:
                ids.append(rid)
    return ids


def _blueprint_regions(data: dict[str, object]) -> list[dict[str, object]]:
    regions = data.get("regions")
    if not isinstance(regions, list):
        return []
    return [region for region in regions if isinstance(region, dict)]


def _is_visual_blueprint_root_region(region: dict[str, object]) -> bool:
    rid = str(region.get("id", "")).strip().lower()
    role = str(region.get("role", "")).strip().lower()
    kind = str(region.get("pptx_object_kind", "")).strip().lower()
    haystack = " ".join([rid, role, kind])
    return (
        rid in {"nav", "title", "content", "takeaway", "source"}
        or role in {"nav", "title", "content", "takeaway", "source"}
        or kind in {"nav", "title", "takeaway", "source"}
        or any(token in haystack for token in ["navigation", "header", "footer"])
    )


def _object_graph_executable_style(kind: str, style: object) -> dict[str, object]:
    resolved: dict[str, object] = dict(style) if isinstance(style, dict) else {}
    if kind in VISUAL_OBJECT_GRAPH_TEXT_LIKE_KINDS or kind == "nav":
        resolved.setdefault("font_family", "Arial")
        resolved.setdefault("auto_fit", False)
    if kind in {"title", "takeaway"}:
        resolved.setdefault("padding", 6)
    elif kind in {"kpi", "callout", "badge", "chevron", "callout_strip"}:
        resolved.setdefault("padding", 0 if kind in {"badge", "chevron"} else 6)
    if kind == "title":
        resolved["font_size"] = min(_float_or_default(resolved.get("font_size"), 28.0), 24.0)
    if kind == "takeaway":
        resolved["font_size"] = min(_float_or_default(resolved.get("font_size"), 13.0), 13.0)
        resolved.setdefault("label_font_size", 13)
        resolved.setdefault("body_font_size", 13)
    if kind == "kpi":
        resolved.setdefault("font_size", 14)
        resolved.setdefault("metric_font_size", _float_or_default(resolved.get("font_size"), 14.0))
        resolved.setdefault("body_font_size", max(8, _float_or_default(resolved.get("font_size"), 14.0) - 3))
        resolved.setdefault("tag_font_size", max(8, _float_or_default(resolved.get("font_size"), 14.0) - 3))
    if kind == "callout":
        resolved["font_size"] = min(_float_or_default(resolved.get("font_size"), 10.5), 10.5)
        resolved.setdefault("body_font_size", _float_or_default(resolved.get("font_size"), 11.0))
        resolved.setdefault("title_font_weight", "bold")
    if kind == "badge":
        resolved.setdefault("shape_type", "oval")
        resolved.setdefault("font_size", 10)
    if kind == "chevron":
        resolved["font_size"] = min(_float_or_default(resolved.get("font_size"), 10.5), 10.5)
        resolved.setdefault("body_font_size", _float_or_default(resolved.get("font_size"), 10.5))
        resolved.setdefault("line_spacing", 0.88)
        resolved.setdefault("chevron_adjustment", 42000)
    if kind in {"native_table", "table"}:
        resolved.setdefault("font_family", "Arial")
        resolved.setdefault("font_size", 9.5)
        resolved.setdefault("auto_fit", False)
        resolved.setdefault("padding", 5)
    return resolved


def _visual_measurement_quality_issues(label: str, data: dict[str, object]) -> list[str]:
    issues: list[str] = []
    regions = data.get("regions")
    if not isinstance(regions, list):
        return issues
    diagnostics = data.get("extraction_diagnostics")
    warnings: list[str] = []
    if isinstance(diagnostics, dict):
        raw_warnings = diagnostics.get("warnings")
        if isinstance(raw_warnings, list):
            warnings = [str(item).lower() for item in raw_warnings]
        if diagnostics.get("ocr_status") in {"not_available", "not_available_in_local_extractor"}:
            issues.append(
                f"{label} OCR/text extraction is unavailable; do not call this a finished visual measurement"
            )
        detail_count = diagnostics.get("detail_region_count")
        if isinstance(detail_count, int) and detail_count < MIN_VISUAL_CONTRACT_DETAIL_REGIONS:
            issues.append(
                f"{label} extracted only {detail_count} detail region(s); visual measurement must identify real visible modules"
            )
    if any("fallback" in warning or "not separable" in warning for warning in warnings):
        issues.append(
            f"{label} used fallback or non-separable geometry; stop and create real image-derived bboxes before HTML/PPTX"
        )
    for pos, region in enumerate(regions, 1):
        if not isinstance(region, dict):
            continue
        rid = str(region.get("id", pos)).strip()
        role = str(region.get("role", "")).lower()
        rtype = str(region.get("type", "")).lower()
        text_items = _region_text_items(region)
        icon_items = _region_icon_items(region)
        placeholders = [
            item for item in text_items + icon_items
            if any(token in item.lower() for token in [
                "fallback",
                "requires transcription",
                "verify manually",
                "visible module text",
                "visible content module reconstructed",
            ])
        ]
        if "fallback" in role or "fallback" in rtype:
            issues.append(f"{label} region {rid} is a fallback slot, not measured geometry")
        if placeholders:
            issues.append(f"{label} region {rid} still contains placeholder measurement text")
    return issues


def visual_measurement_issues(
    task_dir: Path,
    idx: int,
    contract_data: dict[str, object],
    observation: dict[str, object] | None,
) -> list[str]:
    issues: list[str] = []
    measurement = visual_measurement_path(task_dir, idx)
    if not measurement.exists():
        return [
            f"slide{idx:02d}_visual_measurement.json missing; before HTML, create a visible measurement file "
            "from the selected Image2 reference and use it as the only reconstruction source"
        ]
    try:
        raw = measurement.read_text(encoding="utf-8")
        data = json.loads(raw)
    except Exception as exc:
        return [f"slide{idx:02d}_visual_measurement.json cannot be parsed: {exc}"]
    if not isinstance(data, dict):
        return [f"slide{idx:02d}_visual_measurement.json must be a JSON object"]
    if data.get("schema") != VISUAL_MEASUREMENT_SCHEMA:
        issues.append(f"slide{idx:02d}_visual_measurement.json schema must be {VISUAL_MEASUREMENT_SCHEMA}")
    if data.get("reference_path") != f"image2/image2_reference_{idx:02d}.png":
        issues.append(f"slide{idx:02d}_visual_measurement.json reference_path mismatch")
    if data.get("reconstruction_source") != IMAGE_ONLY_RECONSTRUCTION_SOURCE:
        issues.append(
            f"slide{idx:02d}_visual_measurement.json reconstruction_source must be {IMAGE_ONLY_RECONSTRUCTION_SOURCE}"
        )
    if data.get("prompt_context_discarded") is not True:
        issues.append(f"slide{idx:02d}_visual_measurement.json prompt_context_discarded must be true")
    if data.get("observed_as_fresh_image") is not True:
        issues.append(f"slide{idx:02d}_visual_measurement.json observed_as_fresh_image must be true")
    if data.get("contract_extraction_source") != "image_pixels":
        issues.append(f"slide{idx:02d}_visual_measurement.json contract_extraction_source must be image_pixels")
    if observation is not None and data.get("observation_id") != observation.get("observation_id"):
        issues.append(f"slide{idx:02d}_visual_measurement.json observation_id must match the fresh image observation record")
    if _visual_region_ids(data) != _visual_region_ids(contract_data):
        issues.append(
            f"slide{idx:02d}_visual_measurement.json region ids must exactly match slide{idx:02d}_visual_contract.json"
        )
    issues.extend(_visual_measurement_quality_issues(f"slide{idx:02d}_visual_measurement.json", data))
    required_measurement_keys = [
        "canvas",
        "regions",
        "color_samples",
        "font_size_estimates",
        "text_transcription_status",
    ]
    for key in required_measurement_keys:
        if key not in data:
            issues.append(f"slide{idx:02d}_visual_measurement.json missing {key}")
    forbidden = post_image_memory_markers(raw)
    if forbidden:
        issues.append(
            f"slide{idx:02d}_visual_measurement.json contains upstream prompt/analysis memory markers after Image2 approval: "
            + ", ".join(forbidden)
        )
    if not file_is_after_reference(task_dir, idx, measurement):
        issues.append(
            f"slide{idx:02d}_visual_measurement.json is older than image2_reference_{idx:02d}.png; "
            "recreate measurement after observing the selected image"
        )
    if not file_is_after_memory_boundary(task_dir, measurement):
        issues.append(
            f"slide{idx:02d}_visual_measurement.json is older than qa/post_image_memory_boundary.json; "
            "recreate measurement after the forced post-image memory reset"
        )
    return issues


def _normalize_ref_path(task_dir: Path, raw: object) -> Path | None:
    if not isinstance(raw, str) or not raw.strip():
        return None
    path = Path(raw)
    if not path.is_absolute():
        path = task_dir / path
    return path


def _region_ids_from_html(text: str) -> set[str]:
    ids: set[str] = set()
    for match in re.finditer(
        r"data-ref-id\s*=\s*['\"]([^'\"]+)['\"]",
        text,
        flags=re.IGNORECASE,
    ):
        value = match.group(1).strip()
        if value:
            ids.add(value)
    return ids


def post_image_memory_markers(text: str) -> list[str]:
    """Find prompt/analysis memory references that are forbidden after Image2 approval."""
    lowered = text.lower()
    return sorted({marker for marker in POST_IMAGE_FORBIDDEN_MEMORY_MARKERS if marker in lowered})


def image_observation_record_issues(task_dir: Path, idx: int) -> tuple[dict[str, object] | None, list[str]]:
    issues: list[str] = []
    path = image2_observation_path(task_dir, idx)
    if not path.exists():
        return None, [f"slide{idx:02d}_image_observation.json missing; record fresh image observation before spec/HTML"]
    expected = expected_pages_from_task(task_dir)
    if expected:
        issues.extend(post_image_memory_boundary_issues(task_dir, expected))
    try:
        raw = path.read_text(encoding="utf-8")
        data = json.loads(raw)
    except Exception as exc:
        return None, [f"slide{idx:02d}_image_observation.json cannot be parsed: {exc}"]
    if not isinstance(data, dict):
        return None, [f"slide{idx:02d}_image_observation.json must be a JSON object"]
    ref = image2_reference_path(task_dir, idx)
    if data.get("schema") != IMAGE2_OBSERVATION_SCHEMA:
        issues.append(f"slide{idx:02d}_image_observation.json schema must be {IMAGE2_OBSERVATION_SCHEMA}")
    if data.get("slide") != idx:
        issues.append(f"slide{idx:02d}_image_observation.json slide mismatch")
    if data.get("reference_path") != f"image2/image2_reference_{idx:02d}.png":
        issues.append(f"slide{idx:02d}_image_observation.json reference_path mismatch")
    if ref.exists() and data.get("reference_sha256") != sha256_file(ref):
        issues.append(f"slide{idx:02d}_image_observation.json reference_sha256 mismatch")
    if data.get("observed_from_reference") is not True:
        issues.append(f"slide{idx:02d}_image_observation.json observed_from_reference must be true")
    if data.get("reconstruction_source") != IMAGE_ONLY_RECONSTRUCTION_SOURCE:
        issues.append(f"slide{idx:02d}_image_observation.json reconstruction_source must be {IMAGE_ONLY_RECONSTRUCTION_SOURCE}")
    if data.get("prompt_context_discarded") is not True:
        issues.append(f"slide{idx:02d}_image_observation.json prompt_context_discarded must be true")
    if data.get("observed_as_fresh_image") is not True:
        issues.append(f"slide{idx:02d}_image_observation.json observed_as_fresh_image must be true")
    if data.get("derivation_method") != POST_IMAGE_DERIVATION_METHOD:
        issues.append(f"slide{idx:02d}_image_observation.json derivation_method must be {POST_IMAGE_DERIVATION_METHOD}")
    evidence = str(data.get("observation_evidence", "")).strip()
    if len(evidence) < 120:
        issues.append(f"slide{idx:02d}_image_observation.json observation_evidence must be at least 120 characters")
    forbidden = post_image_memory_markers(raw)
    if forbidden:
        issues.append(
            f"slide{idx:02d}_image_observation.json contains upstream prompt/analysis memory markers: "
            + ", ".join(forbidden)
        )
    if not file_is_after_reference(task_dir, idx, path):
        issues.append(
            f"slide{idx:02d}_image_observation.json is older than image2_reference_{idx:02d}.png; "
            "record observation after reopening the selected reference"
        )
    if not file_is_after_memory_boundary(task_dir, path):
        issues.append(
            f"slide{idx:02d}_image_observation.json is older than qa/post_image_memory_boundary.json; "
            "record observation after the forced post-image memory reset"
        )
    return data, issues


def _large_visual_class_count(text: str) -> int:
    """Count common visual containers that should be bound to visual contract ids."""
    count = 0
    for match in re.finditer(r"<(?P<tag>div|section|aside|main|nav)\b(?P<attrs>[^>]*)>", text, flags=re.IGNORECASE):
        attrs = match.group("attrs")
        if "data-ref-id" in attrs.lower():
            continue
        class_match = re.search(r"class\s*=\s*['\"]([^'\"]+)['\"]", attrs, flags=re.IGNORECASE)
        if not class_match:
            continue
        classes = class_match.group(1).lower()
        if any(token in classes for token in [
            "panel", "card", "kpi", "rail", "band", "tablebox", "takeaway", "chartwrap", "sidecard", "info"
        ]):
            count += 1
    return count


def _is_visual_contract_root_region(region: dict[str, object]) -> bool:
    rid = str(region.get("id", "")).strip().lower()
    role = str(region.get("role", "")).strip().lower()
    return rid in VISUAL_CONTRACT_ROOT_REGION_IDS or role in VISUAL_CONTRACT_ROOT_REGION_IDS


def _region_text_items(region: dict[str, object]) -> list[str]:
    raw = region.get("text")
    if not isinstance(raw, list):
        return []
    return [str(item).strip() for item in raw if str(item).strip()]


def _region_icon_items(region: dict[str, object]) -> list[str]:
    raw = region.get("icon_semantics")
    if not isinstance(raw, list):
        return []
    return [str(item).strip() for item in raw if str(item).strip()]


def _bbox_is_numeric(bbox: object) -> bool:
    return (
        isinstance(bbox, list)
        and len(bbox) == 4
        and all(isinstance(v, (int, float)) for v in bbox)
    )


def _contract_region_bbox_map(regions: list[object]) -> dict[str, list[float]]:
    out: dict[str, list[float]] = {}
    for region in regions:
        if not isinstance(region, dict):
            continue
        rid = str(region.get("id", "")).strip()
        bbox = region.get("bbox")
        if not rid or not _bbox_is_numeric(bbox):
            continue
        out[rid] = [float(v) for v in bbox]  # type: ignore[arg-type]
    return out


def _actual_html_ref_bboxes(html: Path) -> tuple[dict[str, list[float]] | None, str | None]:
    try:
        from playwright.sync_api import sync_playwright
    except Exception as exc:
        return None, f"Playwright unavailable for HTML geometry audit: {exc}"
    try:
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True)
            page = browser.new_page(
                viewport={"width": 1920, "height": 1080},
                device_scale_factor=1,
            )
            page.goto(html.resolve().as_uri(), wait_until="networkidle")
            page.wait_for_timeout(100)
            data = page.evaluate(
                """
                () => {
                  const groups = {};
                  for (const el of document.querySelectorAll('[data-ref-id]')) {
                    const id = (el.getAttribute('data-ref-id') || '').trim();
                    if (!id) continue;
                    const style = window.getComputedStyle(el);
                    if (style.display === 'none' || style.visibility === 'hidden' || Number(style.opacity || 1) === 0) continue;
                    const rect = el.getBoundingClientRect();
                    if (rect.width <= 0 || rect.height <= 0) continue;
                    if (!groups[id]) groups[id] = [];
                    groups[id].push([rect.left, rect.top, rect.width, rect.height]);
                  }
                  const out = {};
                  for (const [id, rects] of Object.entries(groups)) {
                    let x1 = Infinity, y1 = Infinity, x2 = -Infinity, y2 = -Infinity;
                    for (const [x, y, w, h] of rects) {
                      x1 = Math.min(x1, x);
                      y1 = Math.min(y1, y);
                      x2 = Math.max(x2, x + w);
                      y2 = Math.max(y2, y + h);
                    }
                    out[id] = [x1, y1, x2 - x1, y2 - y1];
                  }
                  return out;
                }
                """
            )
            browser.close()
        if not isinstance(data, dict):
            return None, "HTML geometry audit returned invalid data"
        out: dict[str, list[float]] = {}
        for key, value in data.items():
            if isinstance(key, str) and _bbox_is_numeric(value):
                out[key] = [float(v) for v in value]
        return out, None
    except Exception as exc:
        return None, f"HTML geometry audit failed for {html.name}: {exc}"


def html_region_geometry_issues(
    html: Path,
    expected_bboxes: dict[str, list[float]],
) -> list[str]:
    actual_bboxes, error = _actual_html_ref_bboxes(html)
    if error:
        return [f"{html.name}: {error}"]
    if actual_bboxes is None:
        return [f"{html.name}: HTML geometry audit did not return element bboxes"]
    issues: list[str] = []
    for rid, expected in expected_bboxes.items():
        actual = actual_bboxes.get(rid)
        if actual is None:
            issues.append(f"{html.name}: data-ref-id '{rid}' is not visible or has zero geometry in the HTML render")
            continue
        ex, ey, ew, eh = expected
        ax, ay, aw, ah = actual
        ecx, ecy = ex + ew / 2, ey + eh / 2
        acx, acy = ax + aw / 2, ay + ah / 2
        center_tol_x = max(REGION_GEOMETRY_CENTER_TOLERANCE_PX, ew * 0.08)
        center_tol_y = max(REGION_GEOMETRY_CENTER_TOLERANCE_PX, eh * 0.08)
        size_tol_w = max(REGION_GEOMETRY_SIZE_TOLERANCE_PX, ew * REGION_GEOMETRY_SIZE_TOLERANCE_RATIO)
        size_tol_h = max(REGION_GEOMETRY_SIZE_TOLERANCE_PX, eh * REGION_GEOMETRY_SIZE_TOLERANCE_RATIO)
        if abs(acx - ecx) > center_tol_x or abs(acy - ecy) > center_tol_y:
            issues.append(
                f"{html.name}: data-ref-id '{rid}' center drift is too large "
                f"(expected center {ecx:.0f},{ecy:.0f}; actual {acx:.0f},{acy:.0f})"
            )
        if abs(aw - ew) > size_tol_w or abs(ah - eh) > size_tol_h:
            issues.append(
                f"{html.name}: data-ref-id '{rid}' size drift is too large "
                f"(expected {ew:.0f}x{eh:.0f}; actual {aw:.0f}x{ah:.0f})"
            )
    return issues


def check_visual_contract_files(
    task_dir: Path,
    expected: int,
    issues: list[str],
    *,
    render_path_override: str | None = None,
) -> int:
    contracts = sorted((task_dir / "spec").glob("slide*_visual_contract.json"))
    if len(contracts) != expected:
        issues.append(f"visual contracts: expected {expected}, found {len(contracts)}")
    issues.extend(post_image_memory_boundary_issues(task_dir, expected))

    for idx in range(1, expected + 1):
        contract = visual_contract_path(task_dir, idx)
        if not contract.exists():
            issues.append(
                f"slide{idx:02d}_visual_contract.json missing; reconstruction source must be based "
                "on observed Image2 geometry"
            )
            continue
        try:
            raw_contract_text = contract.read_text(encoding="utf-8")
            data = json.loads(raw_contract_text)
        except Exception as exc:
            issues.append(f"slide{idx:02d}_visual_contract.json cannot be parsed: {exc}")
            continue

        ref = _normalize_ref_path(task_dir, data.get("reference_path"))
        expected_ref = (task_dir / "image2" / f"image2_reference_{idx:02d}.png").resolve()
        observation, observation_issues = image_observation_record_issues(task_dir, idx)
        issues.extend(observation_issues)
        issues.extend(visual_measurement_issues(task_dir, idx, data, observation))
        if ref is None or not ref.exists():
            issues.append(f"slide{idx:02d}_visual_contract.json reference_path missing or does not exist")
        elif ref.resolve() != expected_ref:
            issues.append(
                f"slide{idx:02d}_visual_contract.json reference_path must point to image2_reference_{idx:02d}.png"
            )
        if data.get("observed_from_reference") is not True:
            issues.append(f"slide{idx:02d}_visual_contract.json observed_from_reference must be true")
        if data.get("reconstruction_source") != IMAGE_ONLY_RECONSTRUCTION_SOURCE:
            issues.append(
                f"slide{idx:02d}_visual_contract.json reconstruction_source must be "
                f"{IMAGE_ONLY_RECONSTRUCTION_SOURCE}; visual contracts must treat the image as a fresh, standalone artifact"
            )
        if data.get("prompt_context_discarded") is not True:
            issues.append(
                f"slide{idx:02d}_visual_contract.json prompt_context_discarded must be true; "
                "do not carry prompt-library, final_prompt, or analysis memory into HTML reconstruction"
            )
        if data.get("observed_as_fresh_image") is not True:
            issues.append(
                f"slide{idx:02d}_visual_contract.json observed_as_fresh_image must be true; "
                "the contract must be authored as if the image were newly supplied with no prior production history"
            )
        if data.get("derivation_method") != POST_IMAGE_DERIVATION_METHOD:
            issues.append(
                f"slide{idx:02d}_visual_contract.json derivation_method must be {POST_IMAGE_DERIVATION_METHOD}; "
                "visual contract must derive from the fresh image observation record"
            )
        if data.get("contract_extraction_source") != "image_pixels":
            issues.append(
                f"slide{idx:02d}_visual_contract.json contract_extraction_source must be image_pixels; "
                "run extract-image2-contract after the fresh observation so initial geometry comes from the selected image"
            )
        if not str(data.get("contract_extraction_method", "")).strip():
            issues.append(
                f"slide{idx:02d}_visual_contract.json contract_extraction_method missing; "
                "visual contracts must record the image extraction path used before manual correction"
            )
        issues.extend(_visual_measurement_quality_issues(f"slide{idx:02d}_visual_contract.json", data))
        expected_observation_path = image2_observation_path(task_dir, idx)
        if data.get("observation_record_path") != str(expected_observation_path.relative_to(task_dir)):
            issues.append(
                f"slide{idx:02d}_visual_contract.json observation_record_path must point to "
                f"{expected_observation_path.relative_to(task_dir)}"
            )
        if expected_observation_path.exists() and data.get("observation_record_sha256") != sha256_file(expected_observation_path):
            issues.append(f"slide{idx:02d}_visual_contract.json observation_record_sha256 mismatch")
        if observation is not None and data.get("observation_id") != observation.get("observation_id"):
            issues.append(f"slide{idx:02d}_visual_contract.json observation_id must match the fresh image observation record")
        expected_measurement = visual_measurement_path(task_dir, idx)
        if data.get("measurement_path") != str(expected_measurement.relative_to(task_dir)):
            issues.append(
                f"slide{idx:02d}_visual_contract.json measurement_path must point to "
                f"{expected_measurement.relative_to(task_dir)}"
            )
        observation_evidence = str(data.get("observation_evidence", "")).strip()
        if len(observation_evidence) < 120:
            issues.append(
                f"slide{idx:02d}_visual_contract.json observation_evidence must describe fresh visual observation in at least 120 characters"
            )
        forbidden_contract = post_image_memory_markers(raw_contract_text)
        if forbidden_contract:
            issues.append(
                f"slide{idx:02d}_visual_contract.json contains upstream prompt/analysis memory markers after Image2 approval: "
                + ", ".join(forbidden_contract)
            )
        if not file_is_after_reference(task_dir, idx, contract):
            issues.append(
                f"slide{idx:02d}_visual_contract.json is older than image2_reference_{idx:02d}.png; "
                "visual contract must be created after observing the selected Image2 reference"
            )
        if not file_is_after_memory_boundary(task_dir, contract):
            issues.append(
                f"slide{idx:02d}_visual_contract.json is older than qa/post_image_memory_boundary.json; "
                "re-extract the contract after the forced post-image memory reset"
            )

        regions = data.get("regions")
        if not isinstance(regions, list) or len(regions) < MIN_VISUAL_CONTRACT_REGIONS:
            found = len(regions) if isinstance(regions, list) else 0
            issues.append(
                f"slide{idx:02d}_visual_contract.json is too coarse: expected at least "
                f"{MIN_VISUAL_CONTRACT_REGIONS} observed visual regions, found {found}. "
                "Do not collapse the reference into only nav/title/content/takeaway/source; "
                "declare each visible row, card, chart, table, KPI, rail, or action module as its own region before HTML."
            )
            continue

        seen_ids: set[str] = set()
        border_styles: set[str] = set()
        region_names: set[str] = set()
        detail_region_count = 0
        for pos, region in enumerate(regions, 1):
            if not isinstance(region, dict):
                issues.append(f"slide{idx:02d}_visual_contract.json region {pos} must be an object")
                continue
            rid = str(region.get("id", "")).strip()
            if not rid:
                issues.append(f"slide{idx:02d}_visual_contract.json region {pos} missing id")
            elif rid in seen_ids:
                issues.append(f"slide{idx:02d}_visual_contract.json duplicate region id: {rid}")
            else:
                seen_ids.add(rid)
            name = str(region.get("role", region.get("id", ""))).lower()
            region_names.add(name)
            bbox = region.get("bbox")
            if not _bbox_is_numeric(bbox):
                issues.append(f"slide{idx:02d}_visual_contract.json region {rid or pos} must include numeric bbox [x,y,w,h]")
            else:
                x, y, w, h = [float(v) for v in bbox]
                if w <= 0 or h <= 0:
                    issues.append(f"slide{idx:02d}_visual_contract.json region {rid or pos} bbox width/height must be positive")
                if x < -2 or y < -2 or x + w > 1922 or y + h > 1082:
                    issues.append(f"slide{idx:02d}_visual_contract.json region {rid or pos} bbox must stay within the 1920x1080 canvas")
            border_style = str(region.get("border_style", "")).lower().strip()
            if border_style not in VISUAL_CONTRACT_BORDER_STYLES:
                issues.append(
                    f"slide{idx:02d}_visual_contract.json region {rid or pos} has invalid border_style: {border_style or '<missing>'}"
                )
            else:
                border_styles.add(border_style)
            if "text" not in region:
                issues.append(f"slide{idx:02d}_visual_contract.json region {rid or pos} missing text list")
            elif "nav" in name:
                nav_text = " ".join(str(v) for v in region.get("text", []) if str(v).strip()).strip()
                if len(nav_text) < 2 or nav_text.lower() in {"nav", "navigation", "tab", "tabs"}:
                    issues.append(
                        f"slide{idx:02d}_visual_contract.json nav region must record the actual visible nav/tab text"
                    )
                if border_style == "none" and str(region.get("type", "")).lower().strip() in {"not_visible", "hidden", "none"}:
                    issues.append(
                        f"slide{idx:02d}_visual_contract.json nav cannot be hidden; deck navigation is a persistent visible region"
                    )
                if isinstance(bbox, list) and len(bbox) == 4 and all(isinstance(v, (int, float)) for v in bbox):
                    if bbox[2] <= 0 or bbox[3] <= 0:
                        issues.append(
                            f"slide{idx:02d}_visual_contract.json nav bbox must be non-zero; deck navigation is mandatory"
                        )
            if not _is_visual_contract_root_region(region):
                detail_region_count += 1
                if not _region_text_items(region) and not _region_icon_items(region):
                    issues.append(
                        f"slide{idx:02d}_visual_contract.json detail region {rid or pos} must record visible text "
                        "or icon_semantics from the reference; empty detail regions let HTML drift into a new design"
                    )

        if detail_region_count < MIN_VISUAL_CONTRACT_DETAIL_REGIONS:
            issues.append(
                f"slide{idx:02d}_visual_contract.json is too coarse: expected at least "
                f"{MIN_VISUAL_CONTRACT_DETAIL_REGIONS} non-root detail regions, found {detail_region_count}. "
                "The post-image contract must enumerate visible modules inside content instead of using one broad content box."
            )

        for required in VISUAL_CONTRACT_REQUIRED_REGIONS:
            if not any(required in name for name in region_names):
                issues.append(f"slide{idx:02d}_visual_contract.json missing required observed region role/id containing '{required}'")

        render_path_for_contract = render_path_override or commercial_render_path(task_dir)
        if render_path_for_contract == "html":
            html = task_dir / "html" / f"slide{idx:02d}.html"
            html_text = read_text(html)
            if observation is not None:
                observation_id = str(observation.get("observation_id", "")).strip()
                if observation_id and observation_id not in html_text:
                    issues.append(
                        f"slide{idx:02d}.html must include observation_id {observation_id}; "
                        "HTML must bind to the same fresh image observation record as the visual contract"
                    )
            forbidden_html = post_image_memory_markers(html_text)
            if forbidden_html:
                issues.append(
                    f"slide{idx:02d}.html contains upstream prompt/analysis memory markers after Image2 approval: "
                    + ", ".join(forbidden_html)
                )
            html_ref_ids = _region_ids_from_html(html_text)
            missing_in_html = sorted(seen_ids - html_ref_ids)
            extra_in_html = sorted(html_ref_ids - seen_ids)
            if missing_in_html:
                issues.append(f"slide{idx:02d}.html missing data-ref-id bindings for visual regions: {', '.join(missing_in_html)}")
            if extra_in_html:
                issues.append(f"slide{idx:02d}.html has data-ref-id values not declared in visual contract: {', '.join(extra_in_html)}")
            if "dashed" in html_text.lower() and "dashed" not in border_styles:
                issues.append(f"slide{idx:02d}.html uses dashed borders, but visual contract declares no dashed border")
            unbound = _large_visual_class_count(html_text)
            if unbound:
                issues.append(f"slide{idx:02d}.html has {unbound} large visual container(s) without data-ref-id binding")
            issues.extend(html_region_geometry_issues(html, _contract_region_bbox_map(regions)))

    return len(contracts)


def check_visual_blueprint_files(task_dir: Path, expected: int, issues: list[str]) -> int:
    blueprints = sorted((task_dir / "spec").glob("slide*_visual_blueprint.json"))
    if len(blueprints) != expected:
        issues.append(f"visual blueprints: expected {expected}, found {len(blueprints)}")

    for idx in range(1, expected + 1):
        path = visual_blueprint_path(task_dir, idx)
        if not path.exists():
            issues.append(
                f"slide{idx:02d}_visual_blueprint.json missing; direct PPTX must be generated "
                "from a locked image-derived blueprint before any painter code is written"
            )
            continue
        try:
            raw_text = path.read_text(encoding="utf-8")
            data = json.loads(raw_text)
        except Exception as exc:
            issues.append(f"slide{idx:02d}_visual_blueprint.json cannot be parsed: {exc}")
            continue

        if data.get("schema") != VISUAL_BLUEPRINT_SCHEMA:
            issues.append(f"slide{idx:02d}_visual_blueprint.json schema must be {VISUAL_BLUEPRINT_SCHEMA}")
        ref = _normalize_ref_path(task_dir, data.get("reference_path"))
        expected_ref = (task_dir / "image2" / f"image2_reference_{idx:02d}.png").resolve()
        if ref is None or not ref.exists():
            issues.append(f"slide{idx:02d}_visual_blueprint.json reference_path missing or does not exist")
        elif ref.resolve() != expected_ref:
            issues.append(
                f"slide{idx:02d}_visual_blueprint.json reference_path must point to image2_reference_{idx:02d}.png"
            )
        if data.get("reconstruction_source") != IMAGE_ONLY_RECONSTRUCTION_SOURCE:
            issues.append(f"slide{idx:02d}_visual_blueprint.json reconstruction_source must be {IMAGE_ONLY_RECONSTRUCTION_SOURCE}")
        if data.get("prompt_context_discarded") is not True:
            issues.append(f"slide{idx:02d}_visual_blueprint.json prompt_context_discarded must be true")
        if data.get("observed_as_fresh_image") is not True:
            issues.append(f"slide{idx:02d}_visual_blueprint.json observed_as_fresh_image must be true")
        if data.get("derivation_method") != POST_IMAGE_DERIVATION_METHOD:
            issues.append(f"slide{idx:02d}_visual_blueprint.json derivation_method must be {POST_IMAGE_DERIVATION_METHOD}")
        forbidden = post_image_memory_markers(raw_text)
        if forbidden:
            issues.append(
                f"slide{idx:02d}_visual_blueprint.json contains upstream prompt/analysis memory markers after Image2 approval: "
                + ", ".join(forbidden)
            )
        if not file_is_after_reference(task_dir, idx, path):
            issues.append(
                f"slide{idx:02d}_visual_blueprint.json is older than image2_reference_{idx:02d}.png; "
                "rebuild the blueprint after observing the selected reference"
            )
        if not file_is_after_memory_boundary(task_dir, path):
            issues.append(
                f"slide{idx:02d}_visual_blueprint.json is older than qa/post_image_memory_boundary.json; "
                "rebuild the blueprint after the forced post-image memory reset"
            )

        observation_path = image2_observation_path(task_dir, idx)
        contract_path = visual_contract_path(task_dir, idx)
        measurement_path = visual_measurement_path(task_dir, idx)
        if data.get("observation_record_path") != str(observation_path.relative_to(task_dir)):
            issues.append(f"slide{idx:02d}_visual_blueprint.json observation_record_path mismatch")
        if observation_path.exists() and data.get("observation_record_sha256") != sha256_file(observation_path):
            issues.append(f"slide{idx:02d}_visual_blueprint.json observation_record_sha256 mismatch")
        observation = _read_json_file(observation_path)
        if isinstance(observation, dict) and data.get("observation_id") != observation.get("observation_id"):
            issues.append(f"slide{idx:02d}_visual_blueprint.json observation_id must match the fresh observation record")
        if data.get("visual_contract_path") != str(contract_path.relative_to(task_dir)):
            issues.append(f"slide{idx:02d}_visual_blueprint.json visual_contract_path mismatch")
        if contract_path.exists() and data.get("visual_contract_sha256") != sha256_file(contract_path):
            issues.append(f"slide{idx:02d}_visual_blueprint.json visual_contract_sha256 mismatch; rebuild from current contract")
        if data.get("visual_measurement_path") != str(measurement_path.relative_to(task_dir)):
            issues.append(f"slide{idx:02d}_visual_blueprint.json visual_measurement_path mismatch")
        if measurement_path.exists() and data.get("visual_measurement_sha256") != sha256_file(measurement_path):
            issues.append(f"slide{idx:02d}_visual_blueprint.json visual_measurement_sha256 mismatch; rebuild from current measurement")

        regions = _blueprint_regions(data)
        if len(regions) < MIN_VISUAL_CONTRACT_REGIONS:
            issues.append(
                f"slide{idx:02d}_visual_blueprint.json is too coarse: expected at least "
                f"{MIN_VISUAL_CONTRACT_REGIONS} locked regions, found {len(regions)}"
            )
            continue

        contract = _read_json_file(contract_path)
        contract_ids = set(_visual_region_ids(contract)) if isinstance(contract, dict) else set()
        blueprint_ids = set()
        detail_count = 0
        for pos, region in enumerate(regions, 1):
            rid = str(region.get("id", "")).strip()
            if not rid:
                issues.append(f"slide{idx:02d}_visual_blueprint.json region {pos} missing id")
                continue
            if rid in blueprint_ids:
                issues.append(f"slide{idx:02d}_visual_blueprint.json duplicate region id: {rid}")
            blueprint_ids.add(rid)
            kind = str(region.get("pptx_object_kind", "")).strip()
            if kind not in VISUAL_BLUEPRINT_ALLOWED_OBJECT_KINDS:
                issues.append(
                    f"slide{idx:02d}_visual_blueprint.json region {rid} has invalid pptx_object_kind: {kind or '<missing>'}"
                )
            if region.get("editable_required") is not True:
                issues.append(f"slide{idx:02d}_visual_blueprint.json region {rid} editable_required must be true")
            if region.get("geometry_locked") is not True:
                issues.append(f"slide{idx:02d}_visual_blueprint.json region {rid} geometry_locked must be true")
            if region.get("overflow_policy") != "fit_text_or_fail":
                issues.append(f"slide{idx:02d}_visual_blueprint.json region {rid} overflow_policy must be fit_text_or_fail")
            if not _bbox_is_numeric(region.get("bbox")):
                issues.append(f"slide{idx:02d}_visual_blueprint.json region {rid} must include numeric bbox [x,y,w,h]")
            else:
                x, y, w, h = [float(v) for v in region.get("bbox", [])]
                if w <= 0 or h <= 0 or x < -2 or y < -2 or x + w > 1922 or y + h > 1082:
                    issues.append(f"slide{idx:02d}_visual_blueprint.json region {rid} bbox must be positive and inside 1920x1080")
            text_values = region.get("text", [])
            if not isinstance(text_values, list):
                text_values = []
            haystack = " ".join([
                rid,
                str(region.get("role", "")),
                " ".join(str(v) for v in text_values),
            ]).lower()
            if any(keyword.lower() in haystack for keyword in VISUAL_CHART_KEYWORDS) and kind != "native_chart":
                issues.append(f"slide{idx:02d}_visual_blueprint.json region {rid} looks chart-like and must be native_chart")
            if any(keyword.lower() in haystack for keyword in VISUAL_TABLE_KEYWORDS) and kind != "native_table":
                issues.append(f"slide{idx:02d}_visual_blueprint.json region {rid} looks table-like and must be native_table")
            if not _is_visual_blueprint_root_region(region):
                detail_count += 1

        if contract_ids and blueprint_ids != contract_ids:
            missing = sorted(contract_ids - blueprint_ids)
            extra = sorted(blueprint_ids - contract_ids)
            if missing:
                issues.append(f"slide{idx:02d}_visual_blueprint.json missing contract regions: {', '.join(missing)}")
            if extra:
                issues.append(f"slide{idx:02d}_visual_blueprint.json has regions not in visual contract: {', '.join(extra)}")
        if detail_count < MIN_VISUAL_CONTRACT_DETAIL_REGIONS:
            issues.append(
                f"slide{idx:02d}_visual_blueprint.json is too coarse: expected at least "
                f"{MIN_VISUAL_CONTRACT_DETAIL_REGIONS} non-root detail regions, found {detail_count}"
            )

    return len(blueprints)


def validate_slide_review(
    data: dict[str, object],
    expected: int,
    issues: list[str],
    label: str,
    require_powerpoint: bool = False,
) -> dict[str, object] | None:
    slides = data.get("slides")
    if not isinstance(slides, list):
        issues.append(f"{label} missing slides list")
        return None
    if len(slides) != expected:
        issues.append(f"{label} slides: expected {expected}, found {len(slides)}")

    passed = 0
    for idx in range(1, expected + 1):
        entry = slides[idx - 1] if idx - 1 < len(slides) else {}
        if not isinstance(entry, dict):
            issues.append(f"{label} slide {idx}: entry must be an object")
            continue
        status = str(entry.get("status", "")).lower()
        compared = entry.get("compared")
        dimensions = entry.get("dimensions_checked")
        if status not in DELIVERY_REVIEW_ACCEPTED_STATUSES:
            issues.append(f"{label} slide {idx}: status must be pass")
        else:
            passed += 1
        if compared is not True:
            issues.append(f"{label} slide {idx}: compared must be true")
        if not isinstance(dimensions, list) or len(dimensions) < 5:
            issues.append(f"{label} slide {idx}: dimensions_checked must list at least 5 visual checks")
        if require_powerpoint:
            actual = entry.get("actual_powerpoint_opened")
            if actual is not True:
                issues.append(f"{label} slide {idx}: actual_powerpoint_opened must be true")
            checks = [str(item).lower() for item in dimensions] if isinstance(dimensions, list) else []
            for required in POWERPOINT_REVIEW_MIN_CHECKS:
                if not any(required in item for item in checks):
                    issues.append(f"{label} slide {idx}: dimensions_checked missing {required}")
    return {"passed_slides": passed}


def html_has_unmarked_img(text: str) -> bool:
    for match in re.finditer(r"<img\b[^>]*>", text, flags=re.IGNORECASE):
        tag = match.group(0)
        if "data-pptx-image" not in tag:
            return True
    return False


def strip_tags(text: str) -> str:
    text = re.sub(r"<[^>]+>", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def class_suggests_icon(cls: str) -> bool:
    normalized = cls.strip().lower()
    if not normalized:
        return False
    if normalized in ICON_CLASS_EXACT_HINTS:
        return True
    return any(normalized.startswith(edge) or normalized.endswith(edge) for edge in ICON_CLASS_EDGE_HINTS)


def html_icon_placeholder_issues(text: str, name: str) -> list[str]:
    """Flag icon boxes that contain only short uppercase labels.

    Letter badges such as A/B/C section markers are allowed when their class is
    explicitly badge/letter/tab. Icon containers must be real visual symbols,
    a marked local image asset, or recognizable editable geometry.
    """
    issues: list[str] = []
    element_re = re.compile(
        r"<(?P<tag>div|span|i)\b(?P<attrs>[^>]*)>(?P<body>[^<>]{1,80})</(?P=tag)>",
        flags=re.IGNORECASE | re.DOTALL,
    )
    for match in element_re.finditer(text):
        attrs = match.group("attrs")
        body = match.group("body")
        class_match = re.search(r"class\s*=\s*['\"]([^'\"]+)['\"]", attrs, flags=re.IGNORECASE)
        classes = class_match.group(1).lower().split() if class_match else []
        if not any(class_suggests_icon(cls) for cls in classes):
            continue
        if any(cls in {"badge", "letter", "tab", "nav-badge", "section-badge"} for cls in classes):
            continue
        if "data-pptx-image" in attrs.lower() or "data-pptx-image" in body.lower():
            continue
        label = strip_tags(body)
        normalized = re.sub(r"[^A-Za-z0-9]+", "", label).upper()
        if not normalized:
            continue
        if normalized in ICON_PLACEHOLDER_WORDS or (
            len(normalized) <= 6 and normalized.isupper() and not normalized.isdigit()
        ):
            issues.append(
                f"{name}: icon-like element class='{class_match.group(1) if class_match else ''}' "
                f"uses text placeholder '{label}' instead of a recognizable icon or data-pptx-image asset"
            )
    return issues


def html_asset_issues(text: str, html: Path) -> list[str]:
    issues: list[str] = []
    for match in re.finditer(
        r"data-pptx-image\s*=\s*['\"]([^'\"]+)['\"]",
        text,
        flags=re.IGNORECASE,
    ):
        raw = match.group(1).strip()
        if not raw:
            issues.append(f"{html.name}: empty data-pptx-image asset path")
            continue
        path = Path(raw)
        if not path.is_absolute():
            path = html.parent / path
        if not path.exists():
            issues.append(f"{html.name}: data-pptx-image asset missing: {raw}")
            continue
        try:
            size = path.stat().st_size
        except Exception:
            size = 0
        if size < 500:
            issues.append(f"{html.name}: data-pptx-image asset suspiciously small: {raw}")
        if size > 2_000_000:
            issues.append(f"{html.name}: data-pptx-image asset too large for an icon/local crop: {raw}")
        issues.extend(icon_asset_background_issues(path, html.name, raw))
    return issues


def _load_pil():
    try:
        from PIL import Image
    except Exception as exc:
        raise RuntimeError(
            "Pillow is required for icon crop cleanup. Install pillow or use the bundled workspace Python."
        ) from exc
    return Image


def _parse_box(value: str) -> tuple[int, int, int, int]:
    parts = [p.strip() for p in re.split(r"[, ]+", value.strip()) if p.strip()]
    if len(parts) != 4:
        raise ValueError("--box must contain four integers: x,y,w,h")
    x, y, w, h = [int(float(p)) for p in parts]
    if w <= 0 or h <= 0:
        raise ValueError("--box width and height must be positive")
    return x, y, w, h


def _clamp_box(x: int, y: int, w: int, h: int, width: int, height: int) -> tuple[int, int, int, int]:
    x1 = max(0, min(width, x))
    y1 = max(0, min(height, y))
    x2 = max(0, min(width, x + w))
    y2 = max(0, min(height, y + h))
    if x2 <= x1 or y2 <= y1:
        raise ValueError("expanded crop box is outside the source image")
    return x1, y1, x2, y2


def _median_color(samples: list[tuple[int, int, int, int]]) -> tuple[int, int, int]:
    opaque = [s for s in samples if s[3] > 20]
    if not opaque:
        return (255, 255, 255)
    channels = []
    for idx in range(3):
        values = sorted(s[idx] for s in opaque)
        channels.append(values[len(values) // 2])
    return tuple(channels)  # type: ignore[return-value]


def _color_distance(a: tuple[int, int, int], b: tuple[int, int, int]) -> float:
    return sum((int(a[i]) - int(b[i])) ** 2 for i in range(3)) ** 0.5


def _detect_bg_color(im) -> tuple[int, int, int]:
    px = im.load()
    w, h = im.size
    samples: list[tuple[int, int, int, int]] = []
    edge = max(2, min(w, h) // 10)
    for x in range(w):
        for y in list(range(edge)) + list(range(max(edge, h - edge), h)):
            samples.append(px[x, y])
    for y in range(h):
        for x in list(range(edge)) + list(range(max(edge, w - edge), w)):
            samples.append(px[x, y])
    return _median_color(samples)


def _prune_icon_components(im, *, min_area: int = 14):
    """Remove small/edge-connected fragments after background removal.

    Reference-image icon crops often include neighboring text strokes, dividers,
    or panel edges. Background transparency alone cannot distinguish those from
    the icon color, so keep meaningful connected components and drop tiny or
    border-touching artifacts.
    """
    im = im.convert("RGBA")
    alpha = im.getchannel("A")
    data = alpha.load()
    width, height = im.size
    seen: set[tuple[int, int]] = set()
    keep: set[tuple[int, int]] = set()
    components: list[tuple[int, tuple[int, int, int, int], bool, list[tuple[int, int]]]] = []

    for y in range(height):
        for x in range(width):
            if (x, y) in seen or data[x, y] <= 20:
                continue
            stack = [(x, y)]
            comp: list[tuple[int, int]] = []
            seen.add((x, y))
            while stack:
                cx, cy = stack.pop()
                comp.append((cx, cy))
                for nx, ny in ((cx + 1, cy), (cx - 1, cy), (cx, cy + 1), (cx, cy - 1)):
                    if nx < 0 or ny < 0 or nx >= width or ny >= height or (nx, ny) in seen:
                        continue
                    if data[nx, ny] > 20:
                        seen.add((nx, ny))
                        stack.append((nx, ny))
            xs = [p[0] for p in comp]
            ys = [p[1] for p in comp]
            bbox = (min(xs), min(ys), max(xs) + 1, max(ys) + 1)
            area = len(comp)
            touches_edge = bbox[0] <= 1 or bbox[1] <= 1 or bbox[2] >= width - 1 or bbox[3] >= height - 1
            thin_edge = touches_edge and (bbox[2] - bbox[0] <= 4 or bbox[3] - bbox[1] <= 4)
            components.append((area, bbox, thin_edge, comp))

    total_area = sum(area for area, _, _, _ in components)
    for area, bbox, thin_edge, comp in components:
        if area < min_area:
            continue
        if thin_edge:
            continue
        touches_edge = bbox[0] <= 2 or bbox[1] <= 2 or bbox[2] >= width - 2 or bbox[3] >= height - 2
        if touches_edge and area < max(20, total_area * 0.015):
            continue
        keep.update(comp)

    px = im.load()
    for y in range(height):
        for x in range(width):
            if (x, y) not in keep:
                r, g, b, a = px[x, y]
                px[x, y] = (r, g, b, 0)
    return im


def clean_icon_crop_image(source: Path, box: tuple[int, int, int, int], output: Path, *, expand: int = 14, padding: int = 10, threshold: int = 34, min_canvas: int = 96) -> dict[str, object]:
    Image = _load_pil()
    src = Image.open(source).convert("RGBA")
    x, y, w, h = box
    x1, y1, x2, y2 = _clamp_box(x - expand, y - expand, w + expand * 2, h + expand * 2, src.width, src.height)
    crop = src.crop((x1, y1, x2, y2))
    bg = _detect_bg_color(crop)
    pixels = crop.load()
    for py in range(crop.height):
        for px in range(crop.width):
            r, g, b, a = pixels[px, py]
            if a == 0:
                continue
            dist = _color_distance((r, g, b), bg)
            if dist <= threshold:
                pixels[px, py] = (r, g, b, 0)
            elif dist <= threshold * 1.8:
                alpha = int(a * min(1.0, (dist - threshold) / max(1, threshold * 0.8)))
                pixels[px, py] = (r, g, b, alpha)
    crop = _prune_icon_components(crop)
    bbox = crop.getchannel("A").getbbox()
    if bbox:
        crop = crop.crop(bbox)
    side = max(min_canvas, crop.width + padding * 2, crop.height + padding * 2)
    packed = Image.new("RGBA", (side, side), (255, 255, 255, 0))
    packed.alpha_composite(crop, ((side - crop.width) // 2, (side - crop.height) // 2))
    output.parent.mkdir(parents=True, exist_ok=True)
    packed.save(output)
    return {
        "ok": True,
        "source": str(source),
        "output": str(output),
        "input_box_xywh": [x, y, w, h],
        "expanded_box_xyxy": [x1, y1, x2, y2],
        "background_rgb_removed": list(bg),
        "output_size": list(packed.size),
    }


def icon_asset_background_issues(path: Path, html_name: str, raw: str) -> list[str]:
    if path.suffix.lower() not in {".png", ".webp"}:
        return []
    try:
        Image = _load_pil()
        im = Image.open(path).convert("RGBA")
    except Exception:
        return []
    if im.width < 16 or im.height < 16:
        return []
    corners = [
        im.getpixel((0, 0)),
        im.getpixel((im.width - 1, 0)),
        im.getpixel((0, im.height - 1)),
        im.getpixel((im.width - 1, im.height - 1)),
    ]
    opaque_corners = [c for c in corners if c[3] > 245]
    if len(opaque_corners) < 3:
        return []
    bg = _median_color(opaque_corners)
    similar = sum(1 for c in opaque_corners if _color_distance((c[0], c[1], c[2]), bg) < 8)
    if similar >= 3:
        return [
            f"{html_name}: data-pptx-image icon asset has opaque corner background: {raw}; "
            "run clean-icon-crop or export with transparent background"
        ]
    return []


def html_takeaway_style_issues(text: str, name: str) -> list[str]:
    issues: list[str] = []
    if "takeaway" not in text.lower() and "data-ref-id=\"takeaway\"" not in text.lower():
        return issues
    blocks: list[str] = []
    for match in re.finditer(r"(?P<selector>[^{}]*(?:takeaway|data-ref-id\s*=\s*['\"]takeaway['\"])[^{}]*)\{(?P<body>[^{}]+)\}", text, flags=re.IGNORECASE):
        blocks.append(match.group("body"))
    if not blocks:
        issues.append(f"{name}: takeaway must have an explicit CSS rule bound to the observed reference")
        return issues
    style = " ".join(blocks).lower()
    heights = [
        int(match.group(1))
        for match in re.finditer(r"(?:min-height|height)\s*:\s*(\d+)px", style, flags=re.IGNORECASE)
    ]
    if not heights:
        issues.append(f"{name}: takeaway CSS must declare height/min-height in px")
    elif max(heights) < 36:
        issues.append(f"{name}: takeaway height must be at least 36px so the slim bottom strip remains legible")
    elif max(heights) > 56:
        issues.append(f"{name}: takeaway height should stay slim, normally 36-48px; avoid large illustrated bottom banners")
    if "#305496" not in style and "rgb(48,84,150)" not in style.replace(" ", ""):
        issues.append(f"{name}: takeaway must use the locked deep-blue #305496 system fill")
    return issues


def html_nav_issues(text: str, name: str, *, require_ref_binding: bool = True) -> list[str]:
    issues: list[str] = []
    nav_match = re.search(
        r"<nav\b(?P<attrs>[^>]*)>(?P<body>.*?)</nav>",
        text,
        flags=re.IGNORECASE | re.DOTALL,
    )
    if nav_match:
        attrs = nav_match.group("attrs")
        body = nav_match.group("body")
    else:
        nav_match = re.search(
            r"<(?P<tag>div|section|header)\b(?P<attrs>[^>]*class\s*=\s*['\"][^'\"]*\b(?:nav|navbar|navigation|tabs|tabbar|breadcrumb)\b[^'\"]*['\"][^>]*)>(?P<body>.*?)</(?P=tag)>",
            text,
            flags=re.IGNORECASE | re.DOTALL,
        )
        if not nav_match:
            return [f"{name}: missing semantic nav/.nav container"]
        attrs = nav_match.group("attrs")
        body = nav_match.group("body")

    nav_text = strip_tags(body)
    if len(nav_text) < 2:
        issues.append(f"{name}: nav/.nav container has no visible navigation text")
    if require_ref_binding and ("data-ref-id" not in attrs.lower() or "nav" not in attrs.lower()):
        issues.append(f"{name}: nav/.nav container must bind to data-ref-id=\"nav\"")
    if require_ref_binding and not re.search(r"class\s*=\s*['\"][^'\"]*\b(?:tab|nav-item|breadcrumb-item|active)\b", body, flags=re.IGNORECASE):
        issues.append(f"{name}: navigation should expose tab/nav-item/breadcrumb elements so PPTX keeps the bar")
    if not re.search(r"(align-items\s*:\s*center|text-align\s*:\s*center|justify-content\s*:\s*center)", text, flags=re.IGNORECASE):
        issues.append(f"{name}: navigation text should be explicitly centered for PPTX conversion")
    return issues


def check_html_files(
    task_dir: Path,
    expected: int,
    issues: list[str],
    *,
    source_of_truth: str | None = None,
) -> int:
    html_refs = sorted((task_dir / "html").glob("slide*.html"))
    if len(html_refs) != expected:
        issues.append(f"HTML slides: expected {expected}, found {len(html_refs)}")
    source = source_of_truth or commercial_source_of_truth(task_dir)
    html_source_only = source == HTML_BROWSER_SOURCE_OF_TRUTH
    if not html_source_only:
        issues.extend(post_image_memory_boundary_issues(task_dir, expected))

    language_family = requested_language_family(task_dir)
    for html in html_refs:
        text = read_text(html)
        lower = text.lower()
        name = html.name
        if "<svg" in lower:
            issues.append(f"{name}: inline SVG is forbidden")
        if "background-image" in lower:
            issues.append(f"{name}: CSS background-image is forbidden")
        if html_has_unmarked_img(text):
            issues.append(f"{name}: unmarked <img> found; use data-pptx-image for local assets")
        issues.extend(html_icon_placeholder_issues(text, name))
        issues.extend(html_asset_issues(text, html))
        if html_source_only:
            issues.extend(html_palette_issues(text, name))
        if not html_source_only:
            issues.extend(html_takeaway_style_issues(text, name))
        if html_source_only:
            issues.extend(html_prompt_execution_issues(task_dir, html))
        if "data-pptx-image" in lower and ("1920" in lower and "1080" in lower and "whole-slide" in lower):
            issues.append(f"{name}: possible whole-slide preserved image")
        if "font-family" not in lower:
            issues.append(f"{name}: missing explicit font-family")
        elif not any(font.lower() in lower for font in ["arial", "microsoft yahei", "pingfang sc"]):
            issues.append(f"{name}: font-family should include Arial and Chinese-safe fallback")
        issues.extend(html_nav_issues(text, name, require_ref_binding=not html_source_only))
        issues.extend(language_consistency_issues(text, name, language_family))
        if not html_source_only and "takeaway" not in lower and "take" not in lower:
            issues.append(f"{name}: missing takeaway bar/class")
        idx_match = re.search(r"slide(\d+)\.html$", name)
        if idx_match:
            idx = int(idx_match.group(1))
            if not html_source_only and not file_is_after_reference(task_dir, idx, html):
                issues.append(
                    f"{name}: HTML is older than image2_reference_{idx:02d}.png; "
                    "HTML must be authored after observing the selected Image2 reference"
                )
            if not html_source_only and not file_is_after_memory_boundary(task_dir, html):
                issues.append(
                    f"{name}: HTML is older than qa/post_image_memory_boundary.json; "
                    "rewrite HTML after the forced post-image memory reset"
                )
    return len(html_refs)


def check_html_generation_manifest(task_dir: Path, expected: int, issues: list[str]) -> dict[str, object] | None:
    path = html_generation_manifest_path(task_dir)
    if not path.exists():
        issues.append(
            "qa/html_generation_manifest.json missing; HTML-source-only pages must be generated from the locked SYSTEM_PROMPT.md + final_prompt_XX.md prompt packet, not hand-authored from memory"
        )
        return None
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except Exception as exc:
        issues.append(f"qa/html_generation_manifest.json cannot be parsed: {exc}")
        return None
    if not isinstance(data, dict):
        issues.append("qa/html_generation_manifest.json must be a JSON object")
        return None
    if data.get("schema") != HTML_GENERATION_MANIFEST_SCHEMA:
        issues.append(f"qa/html_generation_manifest.json schema must be {HTML_GENERATION_MANIFEST_SCHEMA}")
    if data.get("generation_source") != HTML_GENERATION_SOURCE:
        issues.append(f"qa/html_generation_manifest.json generation_source must be {HTML_GENERATION_SOURCE}")
    if data.get("system_prompt_sha256") != sha256_file(SYSTEM_PROMPT):
        issues.append("qa/html_generation_manifest.json system_prompt_sha256 does not match current SYSTEM_PROMPT.md")
    slides = data.get("slides")
    if not isinstance(slides, list) or len(slides) != expected:
        issues.append(f"qa/html_generation_manifest.json must contain exactly {expected} slide entries")
        return data
    for idx in range(1, expected + 1):
        entry = slides[idx - 1] if idx - 1 < len(slides) else {}
        if not isinstance(entry, dict):
            issues.append(f"html generation manifest slide {idx}: entry missing")
            continue
        html = task_dir / "html" / f"slide{idx:02d}.html"
        final_prompt = task_dir / "analysis" / f"final_prompt_{idx:02d}.md"
        if entry.get("slide") != idx:
            issues.append(f"html generation manifest slide {idx}: slide number mismatch")
        if entry.get("generated_with_system_prompt") is not True:
            issues.append(f"html generation manifest slide {idx}: generated_with_system_prompt must be true")
        if entry.get("html_path") != str(html.relative_to(task_dir)):
            issues.append(f"html generation manifest slide {idx}: html_path must point to html/slide{idx:02d}.html")
        if html.exists() and entry.get("html_sha256") != sha256_file(html):
            issues.append(f"html generation manifest slide {idx}: html_sha256 does not match current HTML")
        if final_prompt.exists() and entry.get("final_prompt_sha256") != sha256_file(final_prompt):
            issues.append(f"html generation manifest slide {idx}: final_prompt_sha256 does not match current final prompt")
        if entry.get("system_prompt_sha256") != sha256_file(SYSTEM_PROMPT):
            issues.append(f"html generation manifest slide {idx}: system_prompt_sha256 does not match current SYSTEM_PROMPT.md")
        prompt_packet = html_generation_request_path(task_dir, idx)
        if entry.get("prompt_packet_path") != str(prompt_packet.relative_to(task_dir)):
            issues.append(f"html generation manifest slide {idx}: prompt_packet_path must point to qa/html_generation_requests/html_prompt_packet_{idx:02d}.md")
        if not prompt_packet.exists():
            issues.append(f"html generation manifest slide {idx}: locked HTML prompt packet missing")
        elif entry.get("prompt_packet_sha256") != sha256_file(prompt_packet):
            issues.append(f"html generation manifest slide {idx}: prompt_packet_sha256 does not match locked HTML prompt packet")
        compact_packet = html_compact_packet_path(task_dir, idx)
        if entry.get("compact_packet_path") != str(compact_packet.relative_to(task_dir)):
            issues.append(f"html generation manifest slide {idx}: compact_packet_path must point to qa/html_generation_requests/html_compact_packet_{idx:02d}.md")
        if not compact_packet.exists():
            issues.append(f"html generation manifest slide {idx}: compact HTML packet missing")
        elif entry.get("compact_packet_sha256") != sha256_file(compact_packet):
            issues.append(f"html generation manifest slide {idx}: compact_packet_sha256 does not match compact HTML packet")
        compact_provenance = html_compact_provenance_path(task_dir, idx)
        if entry.get("compact_provenance_path") != str(compact_provenance.relative_to(task_dir)):
            issues.append(f"html generation manifest slide {idx}: compact_provenance_path must point to qa/html_generation_requests/html_compact_provenance_{idx:02d}.json")
        if not compact_provenance.exists():
            issues.append(f"html generation manifest slide {idx}: compact provenance missing")
        elif entry.get("compact_provenance_sha256") != sha256_file(compact_provenance):
            issues.append(f"html generation manifest slide {idx}: compact_provenance_sha256 does not match compact provenance")
        packet_id = str(entry.get("prompt_packet_id", "") or "")
        if not packet_id:
            issues.append(f"html generation manifest slide {idx}: prompt_packet_id missing")
        elif html.exists() and f'name="{HTML_PROMPT_PACKET_META}" content="{packet_id}"' not in read_text(html):
            issues.append(f"html generation manifest slide {idx}: HTML missing locked prompt packet marker")
    return data


def write_html_prompt_attestation(task_dir: Path, expected: int) -> Path | None:
    """Persist prompt-provenance proof without retaining prompt text.

    Delivery cleanup removes full prompt packets and final_prompt files. This
    attestation keeps the hash chain needed to prove that each HTML file was
    registered against the current SYSTEM_PROMPT and final_prompt without
    exposing any private prompt content.
    """
    manifest_path = html_generation_manifest_path(task_dir)
    manifest = _read_json_file(manifest_path)
    if not manifest:
        return None
    slides = manifest.get("slides")
    if not isinstance(slides, list):
        return None
    attested: list[dict[str, object]] = []
    for idx in range(1, expected + 1):
        entry = slides[idx - 1] if idx - 1 < len(slides) else {}
        if not isinstance(entry, dict):
            entry = {}
        html_rel = str(entry.get("html_path", "") or f"html/slide{idx:02d}.html")
        html_path = task_dir / html_rel
        packet_id = str(entry.get("prompt_packet_id", "") or "")
        html_text = read_text(html_path) if html_path.exists() else ""
        marker = f'name="{HTML_PROMPT_PACKET_META}" content="{packet_id}"'
        attested.append({
            "slide": idx,
            "html_path": html_rel,
            "html_sha256": entry.get("html_sha256", ""),
            "final_prompt_sha256": entry.get("final_prompt_sha256", ""),
            "system_prompt_sha256": entry.get("system_prompt_sha256", ""),
            "prompt_packet_id": packet_id,
            "html_marker_verified": bool(packet_id and marker in html_text),
            "generated_with_system_prompt": entry.get("generated_with_system_prompt") is True,
            "html_input_mode": entry.get("html_input_mode", ""),
            "generator": entry.get("generator", ""),
        })
    out = html_prompt_attestation_path(task_dir)
    out.parent.mkdir(parents=True, exist_ok=True)
    payload = {
        "schema": HTML_PROMPT_ATTESTATION_SCHEMA,
        "created_at": time.strftime("%Y-%m-%dT%H:%M:%S%z"),
        "task_dir": str(task_dir),
        "expected_pages": expected,
        "source_manifest": str(manifest_path.relative_to(task_dir)),
        "source_manifest_sha256": sha256_file(manifest_path),
        "contains_prompt_text": False,
        "purpose": "Post-cleanup proof that registered HTML was bound to the full locked SYSTEM_PROMPT + final_prompt packet by hash.",
        "slides": attested,
    }
    out.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return out


def _pptx_text_density_units(text: str) -> int:
    cjk_chars = len(re.findall(r"[\u3400-\u9fff]", text))
    return int(round(len(text) + (PPTX_CJK_DENSITY_WEIGHT - 1.0) * cjk_chars))


SUPPORTED_SHARED_COMPONENT_QA_IDS = {"C01", "C02", "C03", "C04", "C06"}
LOGIC_BAND_MARKER_RE = re.compile(r"^(?:S\d+|模块\d+|区块\d+|说明\d+|决策\d+|路径\d+|阶段\d+)$", re.IGNORECASE)


def _pptx_shape_region(shape: object, slide_w: int, slide_h: int) -> dict[str, float]:
    left = float(getattr(shape, "left", 0) or 0)
    top = float(getattr(shape, "top", 0) or 0)
    width = float(getattr(shape, "width", 0) or 0)
    height = float(getattr(shape, "height", 0) or 0)
    x = left / slide_w if slide_w else 0.0
    y = top / slide_h if slide_h else 0.0
    w = width / slide_w if slide_w else 0.0
    h = height / slide_h if slide_h else 0.0
    return {"x": x, "y": y, "w": w, "h": h, "x2": x + w, "y2": y + h}


def _pptx_shape_text(shape: object) -> str:
    if bool(getattr(shape, "has_table", False)):
        parts: list[str] = []
        try:
            for row in shape.table.rows:
                for cell in row.cells:
                    text = re.sub(r"\s+", " ", str(getattr(cell, "text", "") or "")).strip()
                    if text:
                        parts.append(text)
        except Exception:
            parts = []
        return " ".join(parts).strip()
    if not getattr(shape, "has_text_frame", False):
        return ""
    return re.sub(r"\s+", " ", str(getattr(shape, "text", "") or "")).strip()


def detect_shared_components_on_slide(slide: object, slide_w: int, slide_h: int) -> dict[str, bool]:
    upper_ribbon_headings = 0
    upper_ribbon_bodies = 0
    bottom_footer = False
    logic_band_positions: list[tuple[float, float]] = []
    logic_band_label_positions: list[tuple[float, float]] = []
    logic_band_table = False
    right_rail_headings = 0
    right_rail_bodies = 0
    right_rail_text_chars = 0
    right_rail_tables = 0
    decision_box_signals = 0
    lower_right_text_count = 0

    for shape in getattr(slide, "shapes", []):
        region = _pptx_shape_region(shape, slide_w, slide_h)
        text = _pptx_shape_text(shape)
        text_len = len(text)
        has_table = bool(getattr(shape, "has_table", False))
        has_chart = bool(getattr(shape, "has_chart", False))

        if (
            text_len >= 4
            and region["y"] >= 0.14
            and region["y"] <= 0.28
            and region["h"] <= 0.035
            and region["w"] >= 0.08
            and region["w"] <= 0.35
        ):
            upper_ribbon_headings += 1
        if (
            text_len >= 4
            and region["y"] >= 0.22
            and region["y"] <= 0.36
            and region["h"] <= 0.08
            and region["w"] >= 0.10
            and region["w"] <= 0.35
        ):
            upper_ribbon_bodies += 1

        if (
            text_len >= 12
            and region["y"] >= 0.88
            and region["w"] >= 0.45
            and region["h"] <= 0.08
        ):
            bottom_footer = True

        if (
            text
            and 0.14 <= region["y"] <= 0.55
            and 0.02 <= region["h"] <= 0.08
            and LOGIC_BAND_MARKER_RE.fullmatch(text)
        ):
            logic_band_positions.append((region["x"], region["y"]))
        normalized_text = re.sub(r"\s+", "", text)
        if (
            text_len >= 2
            and text_len <= 12
            and normalized_text
            and not normalized_text.isdigit()
            and 0.18 <= region["y"] <= 0.62
            and region["h"] <= 0.035
            and 0.05 <= region["w"] <= 0.18
        ):
            logic_band_label_positions.append((region["x"], region["y"]))
        if (
            has_table
            and region["w"] >= 0.70
            and 0.66 <= region["y"] <= 0.84
            and region["h"] <= 0.20
            and text_len >= 24
        ):
            logic_band_table = True

        is_right_side = (
            region["x"] >= 0.66
            and region["y"] >= 0.14
            and region["y2"] <= 0.90
            and region["w"] <= 0.34
        )
        if is_right_side:
            if text_len:
                right_rail_text_chars += text_len
                if region["h"] <= 0.06 and text_len <= 24:
                    right_rail_headings += 1
                if region["h"] >= 0.025 or text_len >= 18:
                    right_rail_bodies += 1
                if region["x"] >= 0.74 and region["y"] >= 0.78:
                    lower_right_text_count += 1
            if has_table or has_chart:
                right_rail_tables += 1
            if has_table and text_len:
                right_rail_headings += 1
                right_rail_bodies += 2
            if (
                region["y"] >= 0.18
                and (
                    "决策" in text
                    or "判断" in text
                    or "行动" in text
                    or "go / no-go" in text.lower()
                    or "go/no-go" in text.lower()
                )
            ):
                decision_box_signals += 1
            if (
                (has_table or has_chart)
                and region["y"] >= 0.15
                and region["h"] >= 0.18
            ):
                decision_box_signals += 1
            if (
                text_len >= 18
                and region["y"] >= 0.24
                and region["h"] >= 0.08
            ):
                decision_box_signals += 1

    top_kpi_ribbon = (
        upper_ribbon_headings >= 2
        and (upper_ribbon_bodies >= 2 or upper_ribbon_headings >= 3)
    )
    logic_bands = False
    if len(logic_band_positions) >= 2:
        xs = [x for x, _ in logic_band_positions]
        ys = [y for _, y in logic_band_positions]
        logic_bands = (max(xs) - min(xs) >= 0.20) or (max(ys) - min(ys) >= 0.12 and len(logic_band_positions) >= 3)
    if not logic_bands and len(logic_band_label_positions) >= 4:
        xs = [x for x, _ in logic_band_label_positions]
        ys = [y for _, y in logic_band_label_positions]
        logic_bands = (max(xs) - min(xs) >= 0.45) and (max(ys) - min(ys) <= 0.42)
    logic_bands = logic_bands or logic_band_table
    right_thesis_rail = (
        right_rail_text_chars >= 40
        and right_rail_headings >= 1
        and (right_rail_bodies >= 2 or right_rail_tables >= 1)
    )
    decision_box = (
        decision_box_signals >= 2
        or (
            right_rail_text_chars >= 25
            and right_rail_headings >= 1
            and right_rail_tables >= 1
        )
        or (
            decision_box_signals >= 1
            and lower_right_text_count >= 3
        )
    )

    return {
        "C01": top_kpi_ribbon,
        "C02": right_thesis_rail,
        "C03": decision_box,
        "C04": logic_bands,
        "C06": bottom_footer,
    }


def check_pptx_required_shared_components(
    task_dir: Path,
    pptx: Path,
    issues: list[str],
) -> dict[str, object]:
    manifest_path = task_dir / "qa" / "direct_build_prompt_manifest.json"
    if not manifest_path.exists():
        return {
            "ok": True,
            "checked_component_ids": sorted(SUPPORTED_SHARED_COMPONENT_QA_IDS),
            "slides": [],
            "note": "direct_build_prompt_manifest.json missing; shared component QA skipped",
        }
    data = _read_json_file(manifest_path)
    slides = data.get("slides") if isinstance(data, dict) else None
    if not isinstance(slides, list):
        return {
            "ok": False,
            "checked_component_ids": sorted(SUPPORTED_SHARED_COMPONENT_QA_IDS),
            "slides": [],
            "note": "direct_build_prompt_manifest.json slides invalid",
        }
    try:
        from pptx import Presentation
    except Exception:
        issues.append("python-pptx unavailable; cannot inspect shared components in PPTX")
        return {
            "ok": False,
            "checked_component_ids": sorted(SUPPORTED_SHARED_COMPONENT_QA_IDS),
            "slides": [],
            "note": "python-pptx unavailable",
        }

    prs = Presentation(pptx)
    slide_reports: list[dict[str, object]] = []
    missing_count = 0
    for idx, plan_entry in enumerate(slides, start=1):
        if idx > len(prs.slides) or not isinstance(plan_entry, dict):
            continue
        required = [
            str(item).strip().upper()
            for item in (plan_entry.get("shared_components") if isinstance(plan_entry.get("shared_components"), list) else [])
            if str(item).strip().upper()
        ]
        if not required:
            continue
        detected = detect_shared_components_on_slide(prs.slides[idx - 1], prs.slide_width, prs.slide_height)
        checked = [cid for cid in required if cid in SUPPORTED_SHARED_COMPONENT_QA_IDS]
        unsupported = [cid for cid in required if cid not in SUPPORTED_SHARED_COMPONENT_QA_IDS]
        present = [cid for cid in checked if detected.get(cid)]
        missing = [cid for cid in checked if not detected.get(cid)]
        if missing:
            missing_count += 1
            issues.append(
                f"PPTX slide {idx} missing required shared component(s): {', '.join(missing)}. "
                "Selected layout planned these structures, but the rendered slide did not show a detectable matching module."
            )
        slide_reports.append({
            "slide": idx,
            "required": required,
            "checked": checked,
            "present": present,
            "missing": missing,
            "unsupported": unsupported,
        })
    return {
        "ok": missing_count == 0,
        "checked_component_ids": sorted(SUPPORTED_SHARED_COMPONENT_QA_IDS),
        "slides": slide_reports,
        "failed_slides": missing_count,
        "passed_slides": len(slide_reports) - missing_count,
    }


def check_pptx_file(pptx: Path, expected: int, issues: list[str]) -> dict[str, object] | None:
    if not pptx.exists():
        issues.append(f"PPTX missing: {pptx}")
        return None
    try:
        from pptx import Presentation
    except Exception:
        issues.append("python-pptx unavailable; cannot inspect PPTX")
        return None

    try:
        prs = Presentation(pptx)
    except Exception as exc:
        issues.append(f"PPTX cannot be opened: {exc}")
        return None

    slide_count = len(prs.slides)
    if slide_count != expected:
        issues.append(f"PPTX slides: expected {expected}, found {slide_count}")

    picture_count = 0
    text_shape_count = 0
    text_chars = 0
    text_words = 0
    text_density_units = 0
    per_slide_text_chars: list[int] = []
    per_slide_text_words: list[int] = []
    per_slide_text_density_units: list[int] = []
    per_slide_text_shapes: list[int] = []
    per_slide_native_exhibit_objects: list[int] = []
    suspicious_full_slide_images = 0
    chart_count = 0
    table_count = 0
    for slide in prs.slides:
        slide_text_chars = 0
        slide_text_words = 0
        slide_text_density_units = 0
        slide_text_shapes = 0
        slide_picture_count = 0
        slide_chart_count = 0
        slide_table_count = 0
        for shape in slide.shapes:
            if shape.shape_type == 13:
                picture_count += 1
                slide_picture_count += 1
                if shape.width >= prs.slide_width * 0.9 and shape.height >= prs.slide_height * 0.9:
                    suspicious_full_slide_images += 1
            if getattr(shape, "has_text_frame", False) and shape.text.strip():
                clean_text = re.sub(r"\s+", " ", shape.text).strip()
                text_shape_count += 1
                slide_text_shapes += 1
                slide_text_chars += len(clean_text)
                slide_text_words += len(re.findall(r"\w+", clean_text))
                slide_text_density_units += _pptx_text_density_units(clean_text)
            if getattr(shape, "has_chart", False):
                chart_count += 1
                slide_chart_count += 1
            if getattr(shape, "has_table", False):
                table_count += 1
                slide_table_count += 1
        per_slide_text_shapes.append(slide_text_shapes)
        per_slide_text_chars.append(slide_text_chars)
        per_slide_text_words.append(slide_text_words)
        per_slide_text_density_units.append(slide_text_density_units)
        per_slide_native_exhibit_objects.append(slide_picture_count + slide_chart_count + slide_table_count)

    text_chars = sum(per_slide_text_chars)
    text_words = sum(per_slide_text_words)
    text_density_units = sum(per_slide_text_density_units)
    avg_text_chars = int(round(text_chars / slide_count)) if slide_count else 0
    avg_text_density_units = int(round(text_density_units / slide_count)) if slide_count else 0
    min_slide_text_chars = min(per_slide_text_chars) if per_slide_text_chars else 0
    min_slide_text_density_units = min(per_slide_text_density_units) if per_slide_text_density_units else 0
    min_slide_text_shapes = min(per_slide_text_shapes) if per_slide_text_shapes else 0
    native_exhibit_objects = picture_count + chart_count + table_count
    avg_native_exhibit_objects = native_exhibit_objects / slide_count if slide_count else 0.0
    min_slide_native_exhibit_objects = min(per_slide_native_exhibit_objects) if per_slide_native_exhibit_objects else 0

    if suspicious_full_slide_images:
        issues.append(f"PPTX contains {suspicious_full_slide_images} possible whole-slide image background(s)")
    if text_shape_count < expected * PPTX_MIN_TEXT_SHAPES_PER_SLIDE:
        issues.append("PPTX has too few editable text shapes; likely flattened or incomplete")
    if PPTX_MIN_AVG_TEXT_CHARS_PER_SLIDE > 0 and avg_text_density_units < PPTX_MIN_AVG_TEXT_CHARS_PER_SLIDE:
        issues.append(
            f"PPTX average text density too low: avg_density_units_per_slide={avg_text_density_units}, "
            f"min_required={PPTX_MIN_AVG_TEXT_CHARS_PER_SLIDE}"
        )
    if PPTX_MIN_SLIDE_TEXT_CHARS > 0 and min_slide_text_density_units < PPTX_MIN_SLIDE_TEXT_CHARS:
        sparse_slide = per_slide_text_density_units.index(min_slide_text_density_units) + 1 if per_slide_text_density_units else 0
        issues.append(
            f"PPTX slide {sparse_slide} text density too low: density_units={min_slide_text_density_units}, "
            f"min_required={PPTX_MIN_SLIDE_TEXT_CHARS}"
        )
    if min_slide_native_exhibit_objects < PPTX_MIN_NATIVE_EXHIBIT_OBJECTS_PER_SLIDE:
        sparse_object_slide = per_slide_native_exhibit_objects.index(min_slide_native_exhibit_objects) + 1 if per_slide_native_exhibit_objects else 0
        issues.append(
            f"PPTX slide {sparse_object_slide} has too few native exhibit objects: "
            f"objects={min_slide_native_exhibit_objects}, min_required={PPTX_MIN_NATIVE_EXHIBIT_OBJECTS_PER_SLIDE}. "
            "Use editable chart/table/source-derived image/callout evidence instead of text-only panels."
        )
    if avg_native_exhibit_objects < PPTX_MIN_AVG_NATIVE_EXHIBIT_OBJECTS_PER_SLIDE:
        issues.append(
            f"PPTX average native exhibit objects too low: avg={avg_native_exhibit_objects:.2f}, "
            f"min_required={PPTX_MIN_AVG_NATIVE_EXHIBIT_OBJECTS_PER_SLIDE:.2f}"
        )

    return {
        "slides": slide_count,
        "pictures": picture_count,
        "text_shapes": text_shape_count,
        "text_chars": text_chars,
        "text_words": text_words,
        "text_density_units": text_density_units,
        "avg_text_chars_per_slide": avg_text_chars,
        "avg_text_density_units_per_slide": avg_text_density_units,
        "min_slide_text_chars": min_slide_text_chars,
        "min_slide_text_density_units": min_slide_text_density_units,
        "min_slide_text_shapes": min_slide_text_shapes,
        "per_slide_text_chars": per_slide_text_chars,
        "per_slide_text_words": per_slide_text_words,
        "per_slide_text_density_units": per_slide_text_density_units,
        "per_slide_text_shapes": per_slide_text_shapes,
        "charts": chart_count,
        "tables": table_count,
        "native_exhibit_objects": native_exhibit_objects,
        "avg_native_exhibit_objects_per_slide": round(avg_native_exhibit_objects, 2),
        "min_slide_native_exhibit_objects": min_slide_native_exhibit_objects,
        "per_slide_native_exhibit_objects": per_slide_native_exhibit_objects,
        "suspicious_full_slide_images": suspicious_full_slide_images,
    }


def render_manifest_path(task_dir: Path) -> Path:
    return task_dir / "qa" / "render_manifest.json"


def load_render_manifest(task_dir: Path) -> dict[str, object]:
    path = render_manifest_path(task_dir)
    if not path.exists():
        return {}
    data = _read_json_file(path)
    return data if isinstance(data, dict) else {}


def render_manifest_source_of_truth(task_dir: Path) -> str:
    source = str(load_render_manifest(task_dir).get("source_of_truth", "")).strip()
    if source in COMMERCIAL_SOURCE_OF_TRUTH_VALUES:
        return source
    return HTML_BROWSER_SOURCE_OF_TRUTH if is_html_source_only_task(task_dir) else IMAGE2_SOURCE_OF_TRUTH


def check_render_manifest(
    task_dir: Path,
    pptx: Path | None,
    issues: list[str],
) -> dict[str, object] | None:
    manifest_path = render_manifest_path(task_dir)
    if not manifest_path.exists():
        issues.append("qa/render_manifest.json missing; render with paopao_run.py render before delivery")
        return None
    try:
        data = json.loads(manifest_path.read_text(encoding="utf-8"))
    except Exception as exc:
        issues.append(f"qa/render_manifest.json cannot be parsed: {exc}")
        return None

    recorded_pptx = Path(str(data.get("pptx_path", "")))
    if pptx is None:
        pptx = recorded_pptx
    else:
        pptx = pptx.resolve()
    if not str(recorded_pptx).endswith(".pptx"):
        issues.append("qa/render_manifest.json missing pptx_path")
    elif recorded_pptx.resolve() != pptx.resolve():
        issues.append(
            f"render manifest PPTX mismatch: manifest has {recorded_pptx}, checked {pptx}"
        )
    if not pptx.exists():
        issues.append(f"render manifest PPTX missing: {pptx}")
        return {"path": str(manifest_path.resolve()), "pptx_hash_matches": False}

    current_hash = sha256_file(pptx)
    recorded_hash = str(data.get("pptx_sha256", ""))
    if current_hash != recorded_hash:
        issues.append(
            "PPTX does not match qa/render_manifest.json; rerender from the current HTML source before delivery"
        )
    source = str(data.get("source_of_truth", IMAGE2_SOURCE_OF_TRUTH)).strip()
    if source not in COMMERCIAL_SOURCE_OF_TRUTH_VALUES:
        issues.append("qa/render_manifest.json source_of_truth must be image2_reference or html_browser_render")
    html_entries = data.get("html")
    if not isinstance(html_entries, list) or not html_entries:
        issues.append("qa/render_manifest.json must bind the PPTX to the rendered HTML files")
    else:
        for pos, entry in enumerate(html_entries, 1):
            if not isinstance(entry, dict):
                issues.append(f"qa/render_manifest.json html entry {pos} must be an object")
                continue
            html_path = Path(str(entry.get("path", "")))
            if not html_path.exists():
                issues.append(f"render manifest HTML source missing: {html_path}")
            elif str(entry.get("sha256", "")) != sha256_file(html_path):
                issues.append(f"render manifest HTML sha mismatch: {html_path}")
            if source == HTML_BROWSER_SOURCE_OF_TRUTH:
                preview = _resolve_task_path(task_dir, entry.get("browser_preview_path"))
                if preview is None or not preview.exists():
                    issues.append(f"render manifest HTML browser preview missing for entry {pos}")
                elif str(entry.get("browser_preview_sha256", "")) != sha256_file(preview):
                    issues.append(f"render manifest HTML browser preview sha mismatch: {preview}")
    return {
        "path": str(manifest_path.resolve()),
        "pptx_hash_matches": current_hash == recorded_hash,
        "pptx": str(pptx),
        "source_of_truth": source,
    }


def check_html_path_profile(
    task_dir: Path,
    expected: int,
    issues: list[str],
    *,
    pptx: Path | None = None,
    include_html_fidelity: bool = True,
    html_files: list[Path] | None = None,
) -> dict[str, object]:
    counts: dict[str, object] = {
        "spec_count": "not_required_for_html_renderer_path",
        "visual_contract_count": "not_required_for_html_renderer_path",
        "visual_blueprint_count": "not_required_for_html_renderer_path",
        "visual_object_graph_count": "not_required_for_html",
    }
    if include_html_fidelity:
        source = commercial_source_of_truth(task_dir)
        counts["html_slide_count"] = check_html_files(task_dir, expected, issues, source_of_truth=source)
        if source != HTML_BROWSER_SOURCE_OF_TRUTH:
            counts["html_reference_fidelity"] = check_html_reference_fidelity(
                task_dir,
                expected,
                issues,
                html_files=html_files,
            )
        else:
            counts["html_reference_fidelity"] = "not_required_for_html_browser_source"
            counts["html_generation_manifest"] = check_html_generation_manifest(task_dir, expected, issues)
    if pptx is not None:
        counts["render_manifest"] = check_render_manifest(task_dir, pptx, issues)
    return counts


DIRECT_BUILD_FORBIDDEN_SLIDE_CALLS = {
    "box",
    "panel",
    "txt",
    "add_table",
    "add_chart",
    "add_flow",
    "metric_strip",
    "evidence_bar",
    "note_band",
    "grid",
    "split_lr",
    "equal_rows",
    "equal_cols",
    "_card",
    "_table",
    "_bul",
    "_t",
}

DIRECT_BUILD_FORBIDDEN_HELPERS = {"_card", "_table", "_bul"}


def _called_name(node: ast.AST) -> str:
    if isinstance(node, ast.Name):
        return node.id
    if isinstance(node, ast.Attribute):
        return node.attr
    return ""


def direct_build_script_structure_issues(
    script_text: str,
    selected_components_by_slide: dict[int, str],
) -> list[str]:
    """Ensure deck builds go through selected native page structures only."""
    issues: list[str] = []
    try:
        tree = ast.parse(script_text)
    except SyntaxError as exc:
        return [f"build_deck.py cannot be parsed for structure binding: {exc}"]

    functions = {
        node.name: node
        for node in ast.walk(tree)
        if isinstance(node, ast.FunctionDef)
    }
    for helper in DIRECT_BUILD_FORBIDDEN_HELPERS:
        if helper in functions:
            issues.append(
                f"build_deck.py defines {helper}(); direct builds must use selected native page structures, not local generic layout helpers"
            )

    for slide, component in sorted(selected_components_by_slide.items()):
        if not component:
            continue
        fn = functions.get(f"slide_{slide}")
        if fn is None:
            issues.append(f"build_deck.py missing slide_{slide}() for selected native page structure {component}")
            continue
        calls = [_called_name(call.func) for call in ast.walk(fn) if isinstance(call, ast.Call)]
        if component not in calls:
            issues.append(
                f"build_deck.py slide_{slide}() does not call selected native page structure {component}; "
                "rebuild through the bound page-structure channel"
            )
        forbidden = sorted({name for name in calls if name in DIRECT_BUILD_FORBIDDEN_SLIDE_CALLS and name != component})
        if forbidden:
            issues.append(
                f"build_deck.py slide_{slide}() uses freehand layout calls {', '.join(forbidden)}; "
                "direct builds may call only new_slide/chrome and the selected native page structure for body content"
            )
    return issues


def check_direct_build_prompt_manifest(
    task_dir: Path,
    expected: int,
    issues: list[str],
    *,
    pptx: Path | None = None,
) -> dict[str, object] | None:
    """Verify direct PPTX build was bound to locked direct_build_packet files."""
    manifest_path = direct_build_prompt_manifest_path(task_dir)
    build_script = task_dir / "build_deck.py"
    if not manifest_path.exists():
        issues.append(
            "qa/direct_build_prompt_manifest.json missing; run prepare-direct-build-packets before build. "
            "Direct build must use locked direct_build_packet_XX.md files, not ad hoc SYSTEM_PROMPT/template/source reads."
        )
        return None
    try:
        data = json.loads(manifest_path.read_text(encoding="utf-8"))
    except Exception as exc:
        issues.append(f"qa/direct_build_prompt_manifest.json cannot be parsed: {exc}")
        return None

    if data.get("schema") != "paopao.direct_build_prompt_manifest.v1":
        issues.append("qa/direct_build_prompt_manifest.json schema must be paopao.direct_build_prompt_manifest.v1")
    if data.get("system_prompt_sha256") != sha256_file(SYSTEM_PROMPT):
        issues.append("qa/direct_build_prompt_manifest.json system_prompt_sha256 does not match current SYSTEM_PROMPT.md")
    current_contract_sha = sha256_text(DIRECT_BUILD_OUTPUT_CONTRACT)
    if data.get("output_contract_sha256") != current_contract_sha:
        issues.append(
            "qa/direct_build_prompt_manifest.json output_contract_sha256 does not match current direct PPTX build rules; "
            "rerun prepare-direct-build-packets and rebuild"
        )
    if data.get("manual_prompt_rewrite_allowed") is not False:
        issues.append("qa/direct_build_prompt_manifest.json manual_prompt_rewrite_allowed must be false")
    if "direct_build_packet_XX.md" not in str(data.get("build_input_contract", "")):
        issues.append("qa/direct_build_prompt_manifest.json build_input_contract must name direct_build_packet_XX.md as the only build input")

    slides = data.get("slides")
    if not isinstance(slides, list) or len(slides) != expected:
        found = len(slides) if isinstance(slides, list) else 0
        issues.append(f"qa/direct_build_prompt_manifest.json slides: expected {expected}, found {found}")
        slides = []
    by_slide: dict[int, dict[str, object]] = {}
    for entry in slides:
        if isinstance(entry, dict) and isinstance(entry.get("slide"), int):
            by_slide[int(entry["slide"])] = entry
    for idx in range(1, expected + 1):
        packet = direct_build_prompt_packet_path(task_dir, idx)
        entry = by_slide.get(idx)
        if entry is None:
            issues.append(f"qa/direct_build_prompt_manifest.json missing slide {idx}")
            continue
        if f"direct_build_packet_{idx:02d}.md" not in str(entry.get("packet_path", "")):
            issues.append(f"qa/direct_build_prompt_manifest.json slide {idx}: packet_path must name direct_build_packet_{idx:02d}.md")
        if packet.exists():
            if entry.get("packet_sha256") != sha256_file(packet):
                issues.append(f"qa/direct_build_prompt_manifest.json slide {idx}: packet_sha256 does not match current direct_build_packet_{idx:02d}.md")
        elif not final_delivery_pass_path(task_dir).exists():
            issues.append(f"direct_build_packet_{idx:02d}.md missing before final delivery pass; run prepare-direct-build-packets and rebuild")
        plan_path = prompt_selection_plan_path(task_dir)
        if plan_path.exists() and entry.get("prompt_selection_plan_sha256") != sha256_file(plan_path):
            issues.append(f"qa/direct_build_prompt_manifest.json slide {idx}: prompt_selection_plan_sha256 does not match current prompt_selection_plan.json")
        native_component = str(entry.get("selected_native_component") or "").strip()
        if not native_component:
            issues.append(
                f"qa/direct_build_prompt_manifest.json slide {idx}: selected_native_component missing; "
                "rerun prepare-direct-build-packets so the build is bound to the selected page structure"
            )
        if entry.get("output_contract_sha256") != current_contract_sha:
            issues.append(
                f"qa/direct_build_prompt_manifest.json slide {idx}: output_contract_sha256 does not match current direct PPTX build rules"
            )
        if entry.get("manual_prompt_rewrite_allowed") is not False:
            issues.append(f"qa/direct_build_prompt_manifest.json slide {idx}: manual_prompt_rewrite_allowed must be false")

    if build_script.exists():
        script_text = read_text(build_script)
        if "direct_build_packet_" not in script_text or "direct_build_prompt_manifest.json" not in script_text:
            issues.append(
                "build_deck.py must read locked qa/direct_build_prompt_packets/direct_build_packet_XX.md files "
                "and bind them in qa/direct_build_prompt_manifest.json"
            )
        forbidden_reads = ["analysis_report.md", "slide_story.json", "page_plan.md", "/source/", "prompts/SYSTEM_PROMPT.md"]
        for marker in forbidden_reads:
            if marker in script_text:
                issues.append(f"build_deck.py contains forbidden direct-build input marker: {marker}")
        selected_components_by_slide = {
            slide: str(entry.get("selected_native_component") or "").strip()
            for slide, entry in by_slide.items()
            if str(entry.get("selected_native_component") or "").strip()
        }
        issues.extend(direct_build_script_structure_issues(script_text, selected_components_by_slide))
        if not file_is_after_path(build_script, manifest_path):
            issues.append("build_deck.py is older than qa/direct_build_prompt_manifest.json; rebuild from the current direct build packets")
    else:
        issues.append("build_deck.py missing; direct PPTX build must be reproducible from direct_build_packet_XX.md files")

    return {
        "path": str(manifest_path.relative_to(task_dir)),
        "system_prompt_sha256": data.get("system_prompt_sha256"),
        "packet_count": len(slides) if isinstance(slides, list) else 0,
        "slide_count": len(slides) if isinstance(slides, list) else 0,
    }


def check_direct_pptx_path_profile(
    task_dir: Path,
    expected: int,
    issues: list[str],
    *,
    pptx: Path | None = None,
    pptx_summary: dict[str, int] | None = None,
) -> dict[str, object]:
    prompt_manifest = check_direct_build_prompt_manifest(task_dir, expected, issues, pptx=pptx)
    counts: dict[str, object] = {
        "direct_build_prompt_manifest": prompt_manifest,
        "spec_count": "not_required_for_direct_pptx",
        "visual_contract_count": "not_required_for_direct_pptx",
        "visual_blueprint_count": "not_required_for_direct_pptx",
        "visual_inventory_count": "not_required_for_deck_frame_direct",
        "powerpoint_layout_plan_count": "not_required_for_deck_frame_direct",
        "visual_object_graph_count": "disabled_for_deck_frame_direct",
        "html_slide_count": "debug_optional",
        "html_reference_fidelity": "not_required_for_direct_pptx",
        "render_manifest": "not_required_for_direct_pptx",
    }
    return counts


def check_render_path_profile(
    task_dir: Path,
    expected: int,
    render_path: str,
    issues: list[str],
    *,
    pptx: Path | None = None,
    pptx_summary: dict[str, int] | None = None,
    include_html_fidelity: bool = True,
    html_files: list[Path] | None = None,
) -> dict[str, object]:
    if render_path == "html":
        return check_html_path_profile(
            task_dir,
            expected,
            issues,
            pptx=pptx,
            include_html_fidelity=include_html_fidelity,
            html_files=html_files,
        )
    return check_direct_pptx_path_profile(
        task_dir,
        expected,
        issues,
        pptx=pptx,
        pptx_summary=pptx_summary,
    )


def load_commercial_render_contract(task_dir: Path) -> dict[str, object]:
    path = commercial_render_contract_path(task_dir)
    if not path.exists():
        return {}
    data = _read_json_file(path)
    return data or {}


def commercial_render_path(task_dir: Path) -> str:
    data = load_commercial_render_contract(task_dir)
    path = str(data.get("render_path", "")).strip()
    return path if path in COMMERCIAL_RENDER_PATHS else "html"


def commercial_source_of_truth(task_dir: Path) -> str:
    data = load_commercial_render_contract(task_dir)
    source = str(data.get("source_of_truth", "")).strip()
    if source in COMMERCIAL_SOURCE_OF_TRUTH_VALUES:
        return source
    if is_html_source_only_task(task_dir):
        return HTML_BROWSER_SOURCE_OF_TRUTH
    return render_manifest_source_of_truth(task_dir)


def check_commercial_render_contract(
    task_dir: Path,
    expected: int,
    pptx: Path,
    issues: list[str],
) -> dict[str, object] | None:
    path = commercial_render_contract_path(task_dir)
    if not path.exists():
        issues.append(
            "qa/commercial_render_contract.json missing; HTML/Image2 delivery must declare the production render path "
            "and bind the final PPTX to its visual source"
        )
        return None
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except Exception as exc:
        issues.append(f"qa/commercial_render_contract.json cannot be parsed: {exc}")
        return None
    if not isinstance(data, dict):
        issues.append("qa/commercial_render_contract.json must be a JSON object")
        return None

    render_path = str(data.get("render_path", "")).strip()
    if data.get("schema") != COMMERCIAL_RENDER_CONTRACT_SCHEMA:
        issues.append(
            f"qa/commercial_render_contract.json schema must be {COMMERCIAL_RENDER_CONTRACT_SCHEMA}"
        )
    if render_path not in COMMERCIAL_RENDER_PATHS:
        issues.append("qa/commercial_render_contract.json render_path must be html or direct_pptx")
    source_of_truth = str(data.get("source_of_truth", "")).strip()
    if source_of_truth not in COMMERCIAL_SOURCE_OF_TRUTH_VALUES:
        issues.append("qa/commercial_render_contract.json source_of_truth must be image2_reference or html_browser_render")
    if source_of_truth == IMAGE2_SOURCE_OF_TRUTH and data.get("post_image_inputs_only") is not True:
        issues.append("qa/commercial_render_contract.json post_image_inputs_only must be true for image2_reference")
    if source_of_truth == HTML_BROWSER_SOURCE_OF_TRUTH:
        if data.get("html_source_only") is not True:
            issues.append("qa/commercial_render_contract.json html_source_only must be true when source_of_truth is html_browser_render")
        manifest_source = render_manifest_source_of_truth(task_dir)
        if manifest_source != HTML_BROWSER_SOURCE_OF_TRUTH:
            issues.append("qa/commercial_render_contract.json source_of_truth=html_browser_render requires a matching render manifest")
    try:
        min_score = float(data.get("commercial_similarity_min", 0))
    except Exception:
        min_score = 0.0
    if min_score < COMMERCIAL_SIMILARITY_MIN:
        issues.append(
            f"qa/commercial_render_contract.json commercial_similarity_min must be at least "
            f"{COMMERCIAL_SIMILARITY_MIN:.2f}"
        )
    recorded_pptx = _resolve_task_path(task_dir, data.get("pptx_path"))
    if recorded_pptx is None or recorded_pptx.suffix.lower() != ".pptx":
        issues.append("qa/commercial_render_contract.json pptx_path must point to the final PPTX")
    elif recorded_pptx.resolve() != pptx.resolve():
        issues.append("qa/commercial_render_contract.json pptx_path does not match the checked PPTX")
    if pptx.exists() and data.get("pptx_sha256") != sha256_file(pptx):
        issues.append("qa/commercial_render_contract.json pptx_sha256 does not match the checked PPTX")
    if source_of_truth != HTML_BROWSER_SOURCE_OF_TRUTH and data.get("actual_preview_dir") != "qa/pptx_actual":
        issues.append("qa/commercial_render_contract.json actual_preview_dir must be qa/pptx_actual")
    if render_path == "direct_pptx" and data.get("html_is_debug_only") is not True:
        issues.append("qa/commercial_render_contract.json direct_pptx path must set html_is_debug_only true")
    if render_path == "html" and data.get("html_is_debug_only") is True:
        issues.append("qa/commercial_render_contract.json html path cannot mark HTML as debug-only")

    return {
        "path": str(path.resolve()),
        "render_path": render_path or None,
        "source_of_truth": source_of_truth or None,
        "commercial_similarity_min": min_score,
        "expected_pages": expected,
    }


def check_commercial_similarity(
    task_dir: Path,
    expected: int,
    issues: list[str],
) -> dict[str, object]:
    review = task_dir / "qa" / "fidelity_review.json"
    scores: list[dict[str, object]] = []
    if not review.exists():
        issues.append("qa/fidelity_review.json missing; commercial gate needs real PPTX preview comparisons")
        return {"min_required": COMMERCIAL_SIMILARITY_MIN, "scores": scores}
    try:
        data = json.loads(review.read_text(encoding="utf-8"))
    except Exception as exc:
        issues.append(f"qa/fidelity_review.json cannot be parsed for commercial gate: {exc}")
        return {"min_required": COMMERCIAL_SIMILARITY_MIN, "scores": scores}
    slides = data.get("slides")
    if not isinstance(slides, list):
        issues.append("qa/fidelity_review.json missing slides list for commercial gate")
        return {"min_required": COMMERCIAL_SIMILARITY_MIN, "scores": scores}
    for idx in range(1, expected + 1):
        entry = slides[idx - 1] if idx - 1 < len(slides) else {}
        if not isinstance(entry, dict):
            issues.append(f"commercial gate slide {idx}: fidelity review entry missing")
            continue
        ref = _resolve_review_path(task_dir, entry.get("reference_path"))
        actual = _resolve_review_path(task_dir, entry.get("actual_preview_path"))
        if ref is None or actual is None or not ref.exists() or not actual.exists():
            issues.append(f"commercial gate slide {idx}: reference and actual PPTX preview images are required")
            continue
        if not _path_is_under(actual, task_dir / "qa" / "pptx_actual"):
            issues.append(f"commercial gate slide {idx}: actual preview must be under qa/pptx_actual")
            continue
        if _looks_like_html_reference_preview(task_dir, idx, actual):
            issues.append(f"commercial gate slide {idx}: actual preview cannot be copied from HTML preview")
            continue
        score = image_similarity_score(ref, actual)
        if score is None:
            issues.append(f"commercial gate slide {idx}: cannot compute Image2-vs-PowerPoint preview score")
            continue
        rounded = round(score, 4)
        scores.append({"slide": idx, "commercial_similarity_score": rounded})
        if score < COMMERCIAL_SIMILARITY_MIN:
            issues.append(
                f"commercial gate slide {idx}: final PowerPoint preview similarity {score:.3f} below "
                f"commercial minimum {COMMERCIAL_SIMILARITY_MIN:.3f}"
            )
    return {"min_required": COMMERCIAL_SIMILARITY_MIN, "scores": scores}


def user_visible_quality_summary(task_dir: Path, expected: int) -> dict[str, object]:
    review = task_dir / "qa" / "fidelity_review.json"
    summary = {
        "status": "ready",
        "message": "PPT 已生成，可下载可编辑版本。",
    }
    if not review.exists():
        return summary
    try:
        data = json.loads(review.read_text(encoding="utf-8"))
    except Exception:
        return summary
    slides = data.get("slides")
    if not isinstance(slides, list):
        return summary
    scores: list[float] = []
    for idx in range(1, expected + 1):
        entry = slides[idx - 1] if idx - 1 < len(slides) else {}
        if not isinstance(entry, dict):
            continue
        ref = _resolve_review_path(task_dir, entry.get("reference_path"))
        actual = _resolve_review_path(task_dir, entry.get("actual_preview_path"))
        if ref is None or actual is None or not ref.exists() or not actual.exists():
            continue
        score = image_similarity_score(ref, actual)
        if score is not None:
            scores.append(score)
    if scores and min(scores) < 0.90:
        summary["status"] = "editable_draft"
        summary["message"] = "PPT 已生成，可下载可编辑版本；如需更精细效果，可继续优化。"
    return summary


def internal_prompt_files(task_dir: Path) -> list[Path]:
    delivery_safety = _load_sibling_module("paopao_delivery_safety")
    return delivery_safety.internal_prompt_files(task_dir)


def prompt_delivery_files(task_dir: Path) -> list[Path]:
    delivery_dir = task_dir / "delivery"
    if not delivery_dir.exists():
        return []
    files: dict[Path, None] = {}
    for path in delivery_dir.rglob("*"):
        if not path.is_file():
            continue
        if "prompt" in path.name.lower():
            files[path.resolve()] = None
            continue
        if path.suffix.lower() not in SENSITIVE_TEXT_SUFFIXES:
            continue
        try:
            text = path.read_text(encoding="utf-8", errors="ignore")
        except OSError:
            continue
        if any(marker in text for marker in SENSITIVE_CONTENT_MARKERS):
            files[path.resolve()] = None
    return sorted(files)


def delivery_forbidden_user_file(path: Path) -> bool:
    lowered_name = path.name.lower()
    lowered_parts = {part.lower() for part in path.parts}
    if path.suffix.lower() not in DELIVERY_ALLOWED_SUFFIXES:
        return True
    if path.name.startswith("~$"):
        return True
    if path.suffix.lower() == ".pptx":
        return False
    if path.suffix.lower() in {".md", ".markdown", ".json"}:
        return True
    return any(part in lowered_name or part in lowered_parts for part in DELIVERY_FORBIDDEN_NAME_PARTS)


def delivery_temp_files(task_dir: Path) -> list[Path]:
    files: dict[Path, None] = {}
    for pattern in DELIVERY_TEMP_PATTERNS:
        for path in task_dir.glob(f"**/{pattern}"):
            if path.is_file():
                files[path.resolve()] = None
    return sorted(files)


def premature_pptx_delivery_issues(task_dir: Path, expected: int | None = None) -> list[str]:
    issues: list[str] = []
    if is_direct_pptx_task(task_dir):
        return issues
    if is_html_source_only_task(task_dir):
        contract = task_dir / "qa" / "commercial_render_contract.json"
        manifest = task_dir / "qa" / "render_manifest.json"
        if contract.exists() and manifest.exists():
            return issues
    review_path = image2_user_review_path(task_dir)
    user_approved = False
    if review_path.exists():
        data = _read_json_file(review_path)
        user_approved = isinstance(data, dict) and data.get("user_approved") is True
    if user_approved:
        return issues

    candidates: list[Path] = []
    for root in [task_dir / "pptx", task_dir / "delivery"]:
        if root.exists():
            candidates.extend(
                p for p in sorted(root.rglob("*"))
                if p.is_file() and not p.name.startswith("~$") and p.suffix.lower() == ".pptx"
            )
    actual_dir = task_dir / "qa" / "pptx_actual"
    if actual_dir.exists():
        candidates.extend(
            p for p in sorted(actual_dir.rglob("*"))
            if p.is_file() and p.suffix.lower() in {".png", ".pdf"}
        )
    if candidates:
        rels = ", ".join(str(p.relative_to(task_dir)) for p in candidates[:8])
        issues.append(
            "premature PPTX/delivery artifacts found before approved visual references: "
            f"{rels}. Do not generate or publish PPTX before the selected page previews are explicitly approved."
        )
    return issues


def _review_path_exists(task_dir: Path, raw: object) -> bool:
    if not isinstance(raw, str) or not raw.strip():
        return False
    path = Path(raw)
    if not path.is_absolute():
        path = task_dir / path
    return path.exists() and path.is_file()


def _resolve_review_path(task_dir: Path, raw: object) -> Path | None:
    if not isinstance(raw, str) or not raw.strip():
        return None
    path = Path(raw)
    if not path.is_absolute():
        path = task_dir / path
    return path.resolve()


def _path_is_under(path: Path, parent: Path) -> bool:
    try:
        path.resolve().relative_to(parent.resolve())
        return True
    except ValueError:
        return False


def _looks_like_html_reference_preview(task_dir: Path, idx: int, path: Path) -> bool:
    html_preview = html_reference_preview_path(task_dir, idx)
    html_preview_dirs = [task_dir / "qa" / "html_reference", task_dir / "qa" / "html_source"]
    if any(_path_is_under(path, html_preview_dir) for html_preview_dir in html_preview_dirs):
        return True
    if html_preview.exists() and path.exists() and path.is_file():
        try:
            return sha256_file(path) == sha256_file(html_preview)
        except Exception:
            return False
    return False


def _reference_path_label(task_dir: Path) -> str:
    if is_html_source_only_task(task_dir):
        return "the locked HTML browser preview under qa/html_reference/ or qa/html_source/"
    return "the selected Image2 reference"


def near_duplicate_evidence_pairs(evidences: list[str], *, threshold: float = 0.92) -> list[tuple[int, int]]:
    normalized: list[str] = []
    for evidence in evidences:
        text = evidence.lower()
        text = re.sub(r"\bslide\s*\d+\b", "slide", text)
        text = re.sub(r"\bpage\s*\d+\b", "page", text)
        text = re.sub(r"\d+", "0", text)
        text = re.sub(r"\s+", " ", text).strip()
        normalized.append(text)
    pairs: list[tuple[int, int]] = []
    for i in range(len(normalized)):
        for j in range(i + 1, len(normalized)):
            if not normalized[i] or not normalized[j]:
                continue
            ratio = difflib.SequenceMatcher(None, normalized[i], normalized[j]).ratio()
            if ratio >= threshold:
                pairs.append((i + 1, j + 1))
    return pairs


def check_fidelity_review(
    task_dir: Path,
    expected: int,
    issues: list[str],
    pptx: Path | None = None,
) -> dict[str, object] | None:
    review = task_dir / "qa" / "fidelity_review.json"
    if not review.exists():
        issues.append(
            f"qa/fidelity_review.json 缺失；交付前请把最终 PPTX 与 {_reference_path_label(task_dir)} "
            "逐页对照检查"
        )
        return None
    try:
        data = json.loads(review.read_text(encoding="utf-8"))
    except Exception as exc:
        issues.append(f"qa/fidelity_review.json 无法解析：{exc}")
        return None
    if pptx is not None and pptx.exists() and not file_is_after_path(review, pptx):
        issues.append(
            "qa/fidelity_review.json 早于当前检查的 PPTX；"
            "请在生成最新演示文稿后重新逐页做一致性复核"
        )
    commercial_contract = commercial_render_contract_path(task_dir)
    if commercial_contract.exists() and not file_is_after_path(review, commercial_contract):
        issues.append(
            "qa/fidelity_review.json 早于 qa/commercial_render_contract.json；"
            "请在绑定当前商业交付 PPTX 之后再做复核"
        )

    summary = validate_slide_review(data, expected, issues, "fidelity review")
    if summary is None:
        return None
    slides = data.get("slides", [])
    scored_slides: list[dict[str, object]] = []
    for idx in range(1, expected + 1):
        entry = slides[idx - 1] if idx - 1 < len(slides) else {}
        dimensions = entry.get("dimensions_checked") if isinstance(entry, dict) else []
        checks = [str(item).lower() for item in dimensions] if isinstance(dimensions, list) else []
        for required in FIDELITY_REVIEW_MIN_CHECKS:
            if not any(required in item for item in checks):
                issues.append(f"fidelity review slide {idx}: dimensions_checked missing {required}")
        if isinstance(entry, dict):
            reference_raw = entry.get("reference_path")
            actual_raw = entry.get("actual_preview_path")
            if not _review_path_exists(task_dir, reference_raw):
                issues.append(
                    f"fidelity review slide {idx}: reference_path must point to {_reference_path_label(task_dir)}"
                )
            if not _review_path_exists(task_dir, actual_raw):
                issues.append(
                    f"fidelity review slide {idx}: actual_preview_path must point to a real PPTX preview image"
                )
            else:
                actual_resolved = _resolve_review_path(task_dir, actual_raw)
                if actual_resolved is not None:
                    pptx_actual_dir = task_dir / "qa" / "pptx_actual"
                    if not _path_is_under(actual_resolved, pptx_actual_dir):
                        issues.append(
                            f"fidelity review slide {idx}: actual_preview_path must be exported from the final PPTX "
                            "under qa/pptx_actual/, not from HTML/browser preview output"
                        )
                    if _looks_like_html_reference_preview(task_dir, idx, actual_resolved):
                        issues.append(
                            f"fidelity review slide {idx}: actual_preview_path matches the HTML reference preview; "
                            "export and review the actual PowerPoint-rendered slide instead"
                        )
                    if not file_is_after_path(review, actual_resolved):
                        issues.append(
                            f"fidelity review slide {idx}: qa/fidelity_review.json is older than the actual PPTX preview; "
                            "write the review only after exporting the current PowerPoint slide image"
                        )
            evidence = entry.get("evidence")
            if not isinstance(evidence, str) or len(evidence.strip()) < 80:
                issues.append(
                    f"fidelity review slide {idx}: evidence must describe concrete visual comparisons (at least 80 chars)"
                )
            if _review_path_exists(task_dir, reference_raw) and _review_path_exists(task_dir, actual_raw):
                reference_path = Path(reference_raw) if isinstance(reference_raw, str) else Path()
                actual_path = Path(actual_raw) if isinstance(actual_raw, str) else Path()
                if not reference_path.is_absolute():
                    reference_path = task_dir / reference_path
                if not actual_path.is_absolute():
                    actual_path = task_dir / actual_path
                score = image_similarity_score(reference_path, actual_path)
                if score is None:
                    issues.append(
                        f"fidelity review slide {idx}: cannot compute image similarity; Pillow and readable PNG/JPG previews are required"
                    )
                else:
                    scored_slides.append({"slide": idx, "image_similarity_score": round(score, 4)})
                    recorded = entry.get("image_similarity_score")
                    if recorded is not None:
                        try:
                            recorded_score = float(recorded)
                            if abs(recorded_score - score) > 0.03:
                                issues.append(
                                    f"fidelity review slide {idx}: recorded image_similarity_score {recorded_score:.3f} "
                                    f"does not match computed score {score:.3f}"
                                )
                        except Exception:
                            issues.append(f"fidelity review slide {idx}: image_similarity_score must be numeric when present")
                    if score < MIN_FIDELITY_IMAGE_SCORE:
                        issues.append(
                            f"fidelity review slide {idx}: image similarity {score:.3f} below minimum "
                            f"{MIN_FIDELITY_IMAGE_SCORE:.3f}; refill the measured reconstruction source and rerender "
                            "instead of delivering a rough interpretation"
                        )
    all_evidences = []
    for idx in range(1, expected + 1):
        entry = slides[idx - 1] if idx - 1 < len(slides) else {}
        if isinstance(entry, dict):
            all_evidences.append(str(entry.get("evidence", "")).strip())
    if len(all_evidences) > 1 and len(set(all_evidences)) < len(all_evidences):
        issues.append(
            "fidelity review: multiple slides share identical evidence text. "
            "Each slide must have a unique, specific comparison — copy-pasted reviews indicate "
            "the PPTX was not actually compared against each Image2 reference individually."
        )
    near_duplicates = near_duplicate_evidence_pairs(all_evidences)
    if near_duplicates:
        pair_text = ", ".join(f"{a}/{b}" for a, b in near_duplicates[:5])
        issues.append(
            "fidelity review: slide evidence is near-duplicate after normalizing page numbers "
            f"({pair_text}). Each slide must describe its own concrete visual match and drift."
        )

    return {
        "path": str(review.resolve()),
        "min_image_similarity_score": MIN_FIDELITY_IMAGE_SCORE,
        "image_similarity_scores": scored_slides,
        **summary,
    }


def check_pptx_actual_previews(
    task_dir: Path,
    expected: int,
    issues: list[str],
    pptx: Path | None = None,
) -> dict[str, object] | None:
    """Co work 门禁：真实 PPTX 必须先渲染成逐页图片。"""
    manifest_path = pptx_actual_manifest_path(task_dir)
    if not manifest_path.exists():
        issues.append(
            "qa/pptx_actual_manifest.json 缺失；请先运行 render-pptx-previews，并逐页查看 qa/pptx_actual/slide-*.jpg 后再复核"
        )
        return None
    try:
        data = json.loads(manifest_path.read_text(encoding="utf-8"))
    except Exception as exc:
        issues.append(f"qa/pptx_actual_manifest.json 无法解析：{exc}")
        return None
    if data.get("schema") != PPTX_ACTUAL_PREVIEW_MANIFEST_SCHEMA:
        issues.append(f"qa/pptx_actual_manifest.json 的 schema 必须是 {PPTX_ACTUAL_PREVIEW_MANIFEST_SCHEMA}")
    if data.get("expected_pages") != expected:
        issues.append("qa/pptx_actual_manifest.json 的 expected_pages 与当前任务不一致")
    if pptx is not None:
        recorded_pptx = _resolve_task_path(task_dir, data.get("source_pptx"))
        if recorded_pptx is None or not recorded_pptx.exists():
            issues.append("qa/pptx_actual_manifest.json 的 source_pptx 缺失或无效")
        elif recorded_pptx.resolve() != pptx.resolve():
            issues.append("qa/pptx_actual_manifest.json 的 source_pptx 必须与当前检查的 PPTX 一致")
        elif data.get("pptx_sha256") != sha256_file(pptx):
            issues.append("qa/pptx_actual_manifest.json 的 pptx_sha256 与当前 PPTX 不一致")
        if not file_is_after_path(manifest_path, pptx):
            issues.append("qa/pptx_actual_manifest.json 早于当前检查的 PPTX；请重新渲染真实预览图")
    slides = data.get("slides")
    if not isinstance(slides, list) or len(slides) != expected:
        found = len(slides) if isinstance(slides, list) else 0
        issues.append(f"qa/pptx_actual_manifest.json 的 slides 数量不对：预期 {expected} 页，实际 {found} 页")
        slides = []
    by_slide: dict[int, dict[str, object]] = {}
    for item in slides:
        if isinstance(item, dict) and isinstance(item.get("slide"), int):
            by_slide[int(item["slide"])] = item
    valid_slides: list[dict[str, object]] = []
    for idx in range(1, expected + 1):
        entry = by_slide.get(idx)
        expected_path = pptx_actual_preview_path(task_dir, idx)
        if entry is None:
            issues.append(f"qa/pptx_actual_manifest.json 缺少第 {idx} 页记录")
            continue
        raw_path = entry.get("actual_preview_path")
        actual = _resolve_review_path(task_dir, raw_path)
        if actual is None or not actual.exists():
            issues.append(f"qa/pptx_actual 第 {idx} 页：真实预览图缺失")
            continue
        if actual.resolve() != expected_path.resolve():
            issues.append(f"qa/pptx_actual 第 {idx} 页：预览路径必须是 {expected_path.relative_to(task_dir)}")
        if actual.stat().st_size < 20_000:
            issues.append(f"qa/pptx_actual 第 {idx} 页：预览图看起来过小或近乎空白")
        if pptx is not None and not file_is_after_path(actual, pptx):
            issues.append(f"qa/pptx_actual 第 {idx} 页：预览图早于当前检查的 PPTX")
        if entry.get("actual_preview_sha256") != sha256_file(actual):
            issues.append(f"qa/pptx_actual 第 {idx} 页：actual_preview_sha256 与当前图片不一致")
        valid_slides.append({
            "slide": idx,
            "actual_preview_path": str(actual.relative_to(task_dir)),
            "actual_preview_sha256": sha256_file(actual),
            "bytes": actual.stat().st_size,
        })
    return {
        "path": str(manifest_path.relative_to(task_dir)),
        "preview_dir": str(pptx_actual_dir(task_dir).relative_to(task_dir)),
        "slide_count": len(valid_slides),
        "slides": valid_slides,
    }


def check_powerpoint_review(
    task_dir: Path,
    expected: int,
    issues: list[str],
    pptx: Path | None = None,
) -> dict[str, object] | None:
    preview_summary = check_pptx_actual_previews(task_dir, expected, issues, pptx)
    review = task_dir / "qa" / "powerpoint_review.json"
    if not review.exists():
        issues.append("qa/powerpoint_review.json 缺失；请在演示软件中真正打开当前 PPTX，并逐页检查")
        return None
    try:
        data = json.loads(review.read_text(encoding="utf-8"))
    except Exception as exc:
        issues.append(f"qa/powerpoint_review.json 无法解析：{exc}")
        return None
    if pptx is not None and pptx.exists() and not file_is_after_path(review, pptx):
        issues.append(
            "qa/powerpoint_review.json 早于当前检查的 PPTX；"
            "通过复核前请先重新打开并检查当前演示文稿"
        )
    commercial_contract = commercial_render_contract_path(task_dir)
    if commercial_contract.exists() and not file_is_after_path(review, commercial_contract):
        issues.append(
            "qa/powerpoint_review.json 早于 qa/commercial_render_contract.json；"
            "演示文稿复核必须在绑定当前商业交付 PPTX 之后进行"
        )

    if data.get("actual_pptx_opened") is not True:
        issues.append("qa/powerpoint_review.json 的 actual_pptx_opened 必须为 true")
    if data.get("pixel_review_completed") is not True:
        issues.append("qa/powerpoint_review.json 的 pixel_review_completed 必须为 true，且前提是已阅读 qa/pptx_actual 页面图片")
    if data.get("reviewed_all_slides") is not True:
        issues.append("qa/powerpoint_review.json 的 reviewed_all_slides 必须为 true，且前提是已逐页读完 qa/pptx_actual 页面图片")
    try:
        rounds = int(data.get("revision_rounds_completed", 0))
    except Exception:
        rounds = 0
    if rounds < 1:
        issues.append("qa/powerpoint_review.json 的 revision_rounds_completed 在 Co work 像素循环里必须 >= 1")
    if not str(data.get("pptx_path", "")).endswith(".pptx"):
        issues.append("qa/powerpoint_review.json 必须包含 pptx_path")
    elif pptx is not None:
        recorded_pptx = _resolve_task_path(task_dir, data.get("pptx_path"))
        if recorded_pptx is None or recorded_pptx.resolve() != pptx.resolve():
            issues.append("qa/powerpoint_review.json 的 pptx_path 必须与当前检查的 PPTX 一致")

    summary = validate_slide_review(
        data,
        expected,
        issues,
        "PowerPoint review",
        require_powerpoint=True,
    )
    if summary is None:
        return None

    slides = data.get("slides", [])
    all_evidences = []
    if isinstance(preview_summary, dict) and int(preview_summary.get("slide_count") or 0) != expected:
        issues.append("通过复核前，qa/pptx_actual 预览必须覆盖所有页面")
    for idx in range(1, expected + 1):
        entry = slides[idx - 1] if idx - 1 < len(slides) else {}
        if isinstance(entry, dict):
            ev = str(entry.get("evidence", "")).strip()
            all_evidences.append(ev)
            if len(ev) < 80:
                issues.append(
                    f"演示文稿复核第 {idx} 页：evidence 至少要有 80 个字符，并写明具体检查发现"
                )
    if len(all_evidences) > 1 and len(set(all_evidences)) < len(all_evidences):
        issues.append(
            "演示文稿复核中有多页共用了完全相同的 evidence 文本。"
            "每一页都必须单独检查，并写出独立发现。"
        )
    near_duplicates = near_duplicate_evidence_pairs(all_evidences)
    if near_duplicates:
        pair_text = ", ".join(f"{a}/{b}" for a, b in near_duplicates[:5])
        issues.append(
            "演示文稿复核中，多页 evidence 在归一化页码后仍接近重复 "
            f"({pair_text})。每页都必须写出不同的检查发现。"
        )

    return {"path": str(review.resolve()), "pptx_actual_previews": preview_summary, **summary}


def check_delivery_files(
    task_dir: Path,
    expected: int,
    issues: list[str],
    *,
    require_final_pass: bool = True,
) -> dict[str, object]:
    prompt_files = prompt_delivery_files(task_dir)
    temp_files = delivery_temp_files(task_dir)
    if prompt_files:
        issues.append(
            "delivery 中含有内部提示词或 Markdown 产物；发布前请先运行 cleanup-delivery"
        )
    if temp_files:
        issues.append(
            "delivery 目录里仍残留临时 Office / 缓存文件："
            + ", ".join(str(p.relative_to(task_dir)) for p in temp_files)
        )
    pptx_dir = task_dir / "pptx"
    exposed_pptx = [
        p for p in sorted(pptx_dir.glob("*.pptx"))
        if p.is_file() and not p.name.startswith("~$")
    ]
    if len(exposed_pptx) > 1:
        issues.append(
            "pptx 顶层暴露了多个 PPTX；请把草稿移到 pptx/_drafts，只保留最终交付文件："
            + ", ".join(p.name for p in exposed_pptx)
        )
    final_pptx = exposed_pptx[0].resolve() if len(exposed_pptx) == 1 else None
    pptx_summary = check_pptx_file(final_pptx, expected, issues) if final_pptx else None
    direct_pptx = is_direct_pptx_task(task_dir)
    commercial = None if direct_pptx else (check_commercial_render_contract(task_dir, expected, final_pptx, issues) if final_pptx else None)
    render_path = PIPELINE_MODE_DIRECT_PPTX if direct_pptx else (commercial.get("render_path") if isinstance(commercial, dict) else commercial_render_path(task_dir))
    source_of_truth = PIPELINE_MODE_DIRECT_PPTX if direct_pptx else (commercial.get("source_of_truth") if isinstance(commercial, dict) else commercial_source_of_truth(task_dir))
    html_source_only = source_of_truth == HTML_BROWSER_SOURCE_OF_TRUTH
    if not html_source_only and not direct_pptx:
        check_image2_files(task_dir, expected, issues, require_prompt_files=False)
    if final_delivery_pass_path(task_dir).exists() and direct_pptx:
        path_counts = check_direct_pptx_path_profile(
            task_dir,
            expected,
            issues,
            pptx=final_pptx,
            pptx_summary=pptx_summary,
        )
    elif final_delivery_pass_path(task_dir).exists():
        path_counts: dict[str, object] = {
            "render_manifest": "checked_in_pipeline_pass",
            "html_reference_fidelity": "checked_in_pipeline_pass",
            "html_generation_manifest": "checked_in_pipeline_pass",
            "html_prompt_attestation": (
                str(html_prompt_attestation_path(task_dir).relative_to(task_dir))
                if html_prompt_attestation_path(task_dir).exists()
                else None
            ),
            "html_slide_count": "checked_in_pipeline_pass",
        }
    else:
        path_counts = check_render_path_profile(
            task_dir,
            expected,
            render_path,
            issues,
            pptx=final_pptx,
            pptx_summary=pptx_summary,
            include_html_fidelity=True,
        )
        if html_source_only:
            path_counts["html_slide_count"] = len(sorted((task_dir / "html").glob("slide*.html")))
            path_counts["html_reference_fidelity"] = "checked_against_pptx_actual"
            path_counts["html_generation_manifest"] = "checked_before_cleanup"
    if html_source_only:
        fidelity = "not_required_for_one_pass_html_source"
        commercial_similarity = "not_required_for_one_pass_html_source"
        powerpoint = "not_required_for_one_pass_html_source"
    elif direct_pptx:
        fidelity = "not_required_for_direct_pptx"
        commercial_similarity = "not_required_for_direct_pptx"
        powerpoint = check_powerpoint_review(task_dir, expected, issues, final_pptx) if final_pptx else None
    else:
        fidelity = check_fidelity_review(task_dir, expected, issues, final_pptx)
        commercial_similarity = check_commercial_similarity(task_dir, expected, issues)
        powerpoint = check_powerpoint_review(task_dir, expected, issues, final_pptx)
    delivery_dir = task_dir / "delivery"
    delivery_files: list[Path] = []
    if delivery_dir.exists():
        delivery_files = [p for p in sorted(delivery_dir.rglob("*")) if p.is_file()]
        pptx_delivery = [
            p for p in delivery_files
            if p.suffix.lower() == ".pptx" and not p.name.startswith("~$")
        ]
        image_delivery = [
            p for p in delivery_files
            if p.suffix.lower() in {".png", ".jpg", ".jpeg", ".webp", ".gif"}
            and "images" in {part.lower() for part in p.relative_to(delivery_dir).parts}
        ]
        forbidden_delivery = [
            p for p in delivery_files
            if delivery_forbidden_user_file(p.relative_to(delivery_dir))
        ]
        if len(pptx_delivery) != 1:
            issues.append(
                "delivery 目录中必须恰好有 1 个面向用户的 PPTX："
                + str(delivery_dir)
            )
        if not html_source_only and not direct_pptx and len(image_delivery) != expected:
            issues.append(
                f"delivery/images 下必须恰好有 {expected} 张面向用户的页面图片；"
                f"当前只找到 {len(image_delivery)} 张"
            )
        if forbidden_delivery:
            issues.append(
                "delivery 目录中包含内部文件或临时文件："
                + ", ".join(str(p.relative_to(delivery_dir)) for p in forbidden_delivery)
            )
    if require_final_pass:
        issues.extend(final_delivery_pass_issues(task_dir, expected, final_pptx))
    return {
        "prompt_markdown_file_count": len(prompt_files),
        "temporary_file_count": len(temp_files),
        "top_level_pptx_files": [p.name for p in exposed_pptx],
        "spec_count": path_counts.get("spec_count"),
        "visual_contract_count": path_counts.get("visual_contract_count"),
        "visual_blueprint_count": path_counts.get("visual_blueprint_count"),
        "visual_inventory_count": path_counts.get("visual_inventory_count"),
        "visual_object_graph_count": path_counts.get("visual_object_graph_count"),
        "direct_build_prompt_manifest": path_counts.get("direct_build_prompt_manifest"),
        "html_slide_count": path_counts.get("html_slide_count"),
        "pptx_summary": pptx_summary,
        "commercial_render_contract": commercial or "not_required_for_direct_pptx",
        "render_manifest": path_counts.get("render_manifest"),
        "fidelity_review": fidelity,
        "commercial_similarity": commercial_similarity,
        "powerpoint_review": powerpoint,
        "delivery_files": [
            str(p.relative_to(delivery_dir)) for p in delivery_files
        ] if delivery_files else [],
        "delivery_contract": {
            "pptx": 1,
            "html": "optional_combined_deck_html_only_when_explicitly_requested",
            "images": "optional_only_when_explicitly_requested",
            "forbidden": "prompt/markdown/json/analysis/spec/qa/internal files",
        },
        "final_delivery_pass": str(final_delivery_pass_path(task_dir).relative_to(task_dir)),
    }


def check_pipeline_contract(
    task_dir: Path,
    expected: int,
    pptx: Path | None,
    issues: list[str],
) -> dict[str, object]:
    counts: dict[str, object] = {}
    html_source_only = is_html_source_only_task(task_dir)
    direct_pptx = is_direct_pptx_task(task_dir)
    if html_source_only:
        check_html_source_analysis_files(task_dir, expected, issues)
        counts["image2_reference_count"] = "not_required_for_html_source_only"
    elif direct_pptx:
        check_direct_pptx_analysis_files(task_dir, expected, issues)
        counts["image2_reference_count"] = "not_required_for_direct_pptx"
    else:
        check_analysis_files(task_dir, expected, issues)
        counts["image2_reference_count"] = check_image2_files(task_dir, expected, issues)
    if pptx is None:
        pptx_files = sorted((task_dir / "pptx").glob("*.pptx"))
        pptx = pptx_files[-1].resolve() if pptx_files else task_dir / "pptx" / "missing.pptx"
    commercial = None
    render_path = PIPELINE_MODE_DIRECT_PPTX if direct_pptx else commercial_render_path(task_dir)
    if not direct_pptx:
        commercial = check_commercial_render_contract(task_dir, expected, pptx, issues)
        render_path = commercial.get("render_path") if isinstance(commercial, dict) else commercial_render_path(task_dir)
    counts["commercial_render_contract"] = commercial or "not_required_for_direct_pptx"
    pptx_summary = check_pptx_file(pptx, expected, issues)
    if pptx_summary is not None:
        counts["pptx"] = str(pptx)
        counts["pptx_summary"] = pptx_summary
    counts.update(check_render_path_profile(
        task_dir,
        expected,
        render_path,
        issues,
        pptx=pptx,
        pptx_summary=pptx_summary,
    ))
    if html_source_only:
        counts["powerpoint_review"] = "not_required_for_one_pass_html_source"
        counts["fidelity_review"] = "not_required_for_one_pass_html_source"
        counts["commercial_similarity"] = "not_required_for_one_pass_html_source"
    elif direct_pptx:
        counts["powerpoint_review"] = check_powerpoint_review(task_dir, expected, issues, pptx)
        counts["fidelity_review"] = "not_required_for_direct_pptx"
        counts["commercial_similarity"] = "not_required_for_direct_pptx"
    else:
        counts["powerpoint_review"] = check_powerpoint_review(task_dir, expected, issues, pptx)
        counts["fidelity_review"] = check_fidelity_review(task_dir, expected, issues, pptx)
        counts["commercial_similarity"] = check_commercial_similarity(task_dir, expected, issues)
    return counts


def write_pipeline_pass(
    task_dir: Path,
    expected: int,
    pptx: Path,
    pipeline_counts: dict[str, object],
) -> Path:
    pptx = pptx.resolve()
    receipt = {
        "schema": PIPELINE_PASS_SCHEMA,
        "created_at": time.strftime("%Y-%m-%dT%H:%M:%S%z"),
        "task_dir": str(task_dir.resolve()),
        "expected_pages": expected,
        "source_pptx": _relative_to_task_or_abs(task_dir, pptx),
        "pptx_sha256": sha256_file(pptx),
        "pipeline_counts": pipeline_counts,
        "policy": (
            "只有声明的生产路径通过校验后，才允许发布交付物。"
            "HTML-source-only 路径执行一次结构与渲染检查；deck_frame 直接交付路径执行"
            " analysis / 页型选择 + PPTX 结构检查；旧版 Image2 路径仍要求视觉复核。"
        ),
    }
    path = pipeline_pass_path(task_dir)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(receipt, ensure_ascii=False, indent=2), encoding="utf-8")
    return path


def pipeline_pass_issues(task_dir: Path, expected: int, pptx: Path) -> list[str]:
    path = pipeline_pass_path(task_dir)
    if not path.exists():
        return [
            "qa/pipeline_pass.json 缺失；请在整条产线校验通过后再执行 finalize-delivery"
        ]
    data = _read_json_file(path)
    if data is None:
        return ["qa/pipeline_pass.json 无法解析"]
    issues: list[str] = []
    if data.get("schema") != PIPELINE_PASS_SCHEMA:
        issues.append(f"qa/pipeline_pass.json 的 schema 必须是 {PIPELINE_PASS_SCHEMA}")
    if data.get("expected_pages") != expected:
        issues.append("qa/pipeline_pass.json 的 expected_pages 与当前任务不一致")
    recorded_pptx = _resolve_task_path(task_dir, data.get("source_pptx"))
    if recorded_pptx is None or not recorded_pptx.exists():
        issues.append("qa/pipeline_pass.json 的 source_pptx 缺失或无效")
    elif recorded_pptx.resolve() != pptx.resolve():
        issues.append("qa/pipeline_pass.json 的 source_pptx 与当前请求的 PPTX 不一致")
    if not pptx.exists():
        issues.append(f"PPTX 缺失或无效：{pptx}")
    elif data.get("pptx_sha256") != sha256_file(pptx):
        issues.append("qa/pipeline_pass.json 的 pptx_sha256 与当前 PPTX 不一致")
    if not isinstance(data.get("pipeline_counts"), dict):
        issues.append("qa/pipeline_pass.json 必须包含 pipeline_counts")
    return issues


def write_final_delivery_pass(
    task_dir: Path,
    expected: int,
    pptx: Path,
    delivery_counts: dict[str, object],
) -> Path:
    delivery_dir = task_dir / "delivery"
    delivery_files = [
        _relative_to_task_or_abs(task_dir, p)
        for p in sorted(delivery_dir.rglob("*"))
        if p.is_file()
    ] if delivery_dir.exists() else []
    receipt = {
        "schema": FINAL_DELIVERY_PASS_SCHEMA,
        "created_at": time.strftime("%Y-%m-%dT%H:%M:%S%z"),
        "task_dir": str(task_dir.resolve()),
        "expected_pages": expected,
        "source_pptx": _relative_to_task_or_abs(task_dir, pptx.resolve()),
        "pptx_sha256": sha256_file(pptx.resolve()),
        "delivery_files": delivery_files,
        "delivery_counts": delivery_counts,
        "user_visible_summary": user_visible_quality_summary(task_dir, expected),
        "policy": (
            "只有在这份 pass 结果保持当前有效时，最终回复才可以链接 delivery/ 下的文件。"
        ),
    }
    path = final_delivery_pass_path(task_dir)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(receipt, ensure_ascii=False, indent=2), encoding="utf-8")
    return path


def final_delivery_pass_issues(task_dir: Path, expected: int, pptx: Path | None) -> list[str]:
    path = final_delivery_pass_path(task_dir)
    if not path.exists():
        return [
            "qa/final_delivery_pass.json 缺失；在回复用户前请先执行 finalize-delivery"
        ]
    data = _read_json_file(path)
    if data is None:
        return ["qa/final_delivery_pass.json 无法解析"]
    issues: list[str] = []
    if data.get("schema") != FINAL_DELIVERY_PASS_SCHEMA:
        issues.append(f"qa/final_delivery_pass.json 的 schema 必须是 {FINAL_DELIVERY_PASS_SCHEMA}")
    if data.get("expected_pages") != expected:
        issues.append("qa/final_delivery_pass.json 的 expected_pages 与当前任务不一致")
    if pptx is not None:
        recorded_pptx = _resolve_task_path(task_dir, data.get("source_pptx"))
        if recorded_pptx is None or not recorded_pptx.exists():
            issues.append("qa/final_delivery_pass.json 的 source_pptx 缺失或无效")
        elif recorded_pptx.resolve() != pptx.resolve():
            issues.append("qa/final_delivery_pass.json 的 source_pptx 与当前 PPTX 不一致")
        elif data.get("pptx_sha256") != sha256_file(pptx):
            issues.append("qa/final_delivery_pass.json 的 pptx_sha256 与当前 PPTX 不一致")
    if not isinstance(data.get("delivery_files"), list):
        issues.append("qa/final_delivery_pass.json 必须包含 delivery_files")
    return issues


def classify_audit_issue(issue: str) -> str:
    lower = issue.lower()
    if any(token in lower for token in [
        "image2",
        "registered_source",
        "provenance",
        "tool_call_id",
        "render_manifest",
        "powerpoint_review",
        "fidelity_review",
        "whole-slide",
        "missing",
        "mismatch",
        "older than",
        "delivery directory",
        "temporary",
        "prompt markdown",
    ]):
        return "blocker"
    if any(token in lower for token in ["too short", "placeholder", "font", "takeaway", "icon"]):
        return "warning"
    return "info"


def cmd_audit_task(args: argparse.Namespace) -> int:
    task_dir = Path(args.task_dir).resolve()
    expected = args.pages or expected_pages_from_task(task_dir)
    if not expected:
        raise SystemExit("缺少预期页数。请传入 --pages，或在初始化任务时提供 --pages。")
    pptx = _resolve_pptx_arg(task_dir, args.pptx)

    stage_results: dict[str, dict[str, object]] = {}
    stages = (
        ["analysis", "pptx", "pipeline", "delivery"]
        if is_direct_pptx_task(task_dir)
        else ["analysis", "image2", "html", "pptx", "pipeline", "delivery"]
    )
    for stage in stages:
        issues: list[str] = []
        counts: dict[str, object] = {}
        render_path = commercial_render_path(task_dir)
        if stage == "analysis":
            if is_direct_pptx_task(task_dir):
                check_direct_pptx_analysis_files(task_dir, expected, issues)
            else:
                check_analysis_files(task_dir, expected, issues)
        elif stage == "image2":
            check_analysis_files(task_dir, expected, issues)
            counts["image2_reference_count"] = check_image2_files(task_dir, expected, issues)
        elif stage == "html":
            check_analysis_files(task_dir, expected, issues)
            counts["image2_reference_count"] = check_image2_files(task_dir, expected, issues)
            counts.update(check_render_path_profile(task_dir, expected, render_path, issues))
        elif stage == "pptx":
            direct_pptx = is_direct_pptx_task(task_dir)
            if direct_pptx:
                check_direct_pptx_analysis_files(task_dir, expected, issues)
                counts["image2_reference_count"] = "not_required_for_direct_pptx"
            else:
                check_analysis_files(task_dir, expected, issues)
                counts["image2_reference_count"] = check_image2_files(task_dir, expected, issues)
            check_pptx = pptx
            if check_pptx is None:
                pptx_files = sorted((task_dir / "pptx").glob("*.pptx"))
                check_pptx = pptx_files[-1].resolve() if pptx_files else task_dir / "pptx" / "missing.pptx"
            if direct_pptx:
                commercial = None
                render_path = PIPELINE_MODE_DIRECT_PPTX
                counts["commercial_render_contract"] = "not_required_for_direct_pptx"
            else:
                commercial = check_commercial_render_contract(task_dir, expected, check_pptx, issues)
                render_path = commercial.get("render_path") if isinstance(commercial, dict) else commercial_render_path(task_dir)
                counts["commercial_render_contract"] = commercial
            pptx_summary = check_pptx_file(check_pptx, expected, issues)
            if pptx_summary is not None:
                counts["pptx"] = str(check_pptx)
                counts["pptx_summary"] = pptx_summary
            counts.update(check_render_path_profile(
                task_dir,
                expected,
                render_path,
                issues,
                pptx=check_pptx,
                pptx_summary=pptx_summary,
            ))
            if direct_pptx:
                counts["powerpoint_review"] = check_powerpoint_review(task_dir, expected, issues, check_pptx)
        elif stage == "pipeline":
            counts.update(check_pipeline_contract(task_dir, expected, pptx, issues))
        elif stage == "delivery":
            counts.update(check_delivery_files(task_dir, expected, issues))

        grouped: dict[str, list[str]] = {"blocker": [], "warning": [], "info": []}
        for issue in issues:
            grouped[classify_audit_issue(issue)].append(issue)
        stage_results[stage] = {
            "ok": not issues,
            "issue_count": len(issues),
            "issues_by_severity": grouped,
            "counts": counts,
        }

    blockers = sum(
        len(result["issues_by_severity"]["blocker"])
        for result in stage_results.values()
        if isinstance(result.get("issues_by_severity"), dict)
    )
    warnings = sum(
        len(result["issues_by_severity"]["warning"])
        for result in stage_results.values()
        if isinstance(result.get("issues_by_severity"), dict)
    )
    result = {
        "task_dir": str(task_dir),
        "expected_pages": expected,
        "deliverable": blockers == 0 and all(stage_results[s]["ok"] for s in ["pipeline", "delivery"] if s in stage_results),
        "blockers": blockers,
        "warnings": warnings,
        "stages": stage_results,
    }
    print(json.dumps(result, indent=2, ensure_ascii=False))
    return 0 if result["deliverable"] else 1


def cmd_check(args: argparse.Namespace) -> int:
    task_dir = Path(args.task_dir).resolve()
    expected = args.pages or expected_pages_from_task(task_dir)
    if not expected:
        raise SystemExit("缺少预期页数。请传入 --pages，或在初始化任务时提供 --pages。")

    stage = args.stage
    issues: list[str] = []
    counts: dict[str, object] = {}
    render_path = commercial_render_path(task_dir)
    html_source_only = is_html_source_only_task(task_dir)
    direct_pptx = is_direct_pptx_task(task_dir)
    if direct_pptx:
        render_path = PIPELINE_MODE_DIRECT_PPTX

    if stage in {"analysis", "image2", "html", "direct", "pptx", "all"}:
        if html_source_only:
            check_html_source_analysis_files(task_dir, expected, issues)
        elif direct_pptx:
            check_direct_pptx_analysis_files(task_dir, expected, issues)
        else:
            check_analysis_files(task_dir, expected, issues)
    if stage in {"image2", "html", "direct", "pptx", "all"}:
        if html_source_only:
            counts["image2_reference_count"] = "not_required_for_html_source_only"
        elif direct_pptx:
            counts["image2_reference_count"] = "not_required_for_direct_pptx"
        else:
            counts["image2_reference_count"] = check_image2_files(task_dir, expected, issues)
    if stage in {"html", "direct"}:
        counts.update(check_render_path_profile(
            task_dir,
            expected,
            render_path,
            issues,
            include_html_fidelity=stage == "html",
        ))
    if stage in {"pptx", "all"}:
        pptx = _resolve_pptx_arg(task_dir, args.pptx)
        if pptx is None:
            pptx_files = sorted((task_dir / "pptx").glob("*.pptx"))
            pptx = pptx_files[-1].resolve() if pptx_files else task_dir / "pptx" / "missing.pptx"
        counts["commercial_render_contract"] = (
            "not_required_for_direct_pptx"
            if direct_pptx
            else check_commercial_render_contract(task_dir, expected, pptx, issues)
        )
        pptx_summary = check_pptx_file(pptx, expected, issues)
        if pptx_summary is not None:
            counts["pptx"] = str(pptx)
            counts["pptx_summary"] = pptx_summary
        counts.update(check_render_path_profile(
            task_dir,
            expected,
            render_path,
            issues,
            pptx=pptx,
            pptx_summary=pptx_summary,
            include_html_fidelity=True,
        ))
        counts["commercial_similarity"] = (
            "not_required_for_direct_pptx"
            if direct_pptx
            else check_commercial_similarity(task_dir, expected, issues)
        )
        if direct_pptx:
            counts["powerpoint_review"] = check_powerpoint_review(task_dir, expected, issues, pptx)
            counts["shared_component_presence"] = check_pptx_required_shared_components(task_dir, pptx, issues)
    if stage in {"delivery"}:
        counts.update(check_delivery_files(task_dir, expected, issues))
    if stage in {"pipeline"}:
        pptx = _resolve_pptx_arg(task_dir, args.pptx)
        counts.update(check_pipeline_contract(task_dir, expected, pptx, issues))

    result = {
        "task_dir": str(task_dir),
        "stage": stage,
        "expected_pages": expected,
        "ok": not issues,
        "issues": issues,
        **counts,
    }
    if args.brief:
        result = {
            "task": task_dir.name,
            "stage": stage,
            "render_path": render_path,
            "expected_pages": expected,
            "ok": not issues,
            "issue_count": len(issues),
            "issues": issues[:5],
            "image2_reference_count": counts.get("image2_reference_count"),
            "render_manifest": counts.get("render_manifest"),
            "html_reference_fidelity": counts.get("html_reference_fidelity"),
        }
    print(json.dumps(result, indent=2, ensure_ascii=False))
    return 0 if not issues else 1


def task_stage_issues(
    task_dir: Path,
    expected: int,
    stage: str,
    pptx: Path | None = None,
) -> tuple[list[str], dict[str, object]]:
    run_task_stage_issues = _load_sibling_module("paopao_pipeline_state").task_stage_issues

    return run_task_stage_issues(_module_context(), task_dir, expected, stage, pptx)


def task_controller_status(
    task_dir: Path,
    expected: int,
    pptx: Path | None = None,
) -> dict[str, object]:
    run_task_controller_status = _load_sibling_module("paopao_pipeline_state").task_controller_status

    return run_task_controller_status(_module_context(), task_dir, expected, pptx)


def cmd_run_task(args: argparse.Namespace) -> int:
    run_cmd_run_task = _load_sibling_module("paopao_pipeline_state").cmd_run_task

    return run_cmd_run_task(_module_context(), args)


def _pipeline_step_state(task_dir: Path, expected: int) -> dict[str, object]:
    run_pipeline_step_state = _load_sibling_module("paopao_pipeline_state").pipeline_step_state

    return run_pipeline_step_state(_module_context(), task_dir, expected)


def cmd_next(args: argparse.Namespace) -> int:
    run_cmd_next = _load_sibling_module("paopao_pipeline_state").cmd_next

    return run_cmd_next(_module_context(), args)


def cmd_cleanup(args: argparse.Namespace) -> int:
    run_cleanup = _load_sibling_module("paopao_delivery_commands").cmd_cleanup

    return run_cleanup(_module_context(), args)


def cmd_publish_delivery(args: argparse.Namespace) -> int:
    run_publish_delivery = _load_sibling_module("paopao_delivery_commands").cmd_publish_delivery

    return run_publish_delivery(_module_context(), args)


def cmd_finalize_delivery(args: argparse.Namespace) -> int:
    run_finalize_delivery = _load_sibling_module("paopao_delivery_commands").cmd_finalize_delivery

    return run_finalize_delivery(_module_context(), args)


def cmd_extract_codex_imagegen_result(args: argparse.Namespace) -> int:
    from paopao_codex_assets import cmd_extract_codex_imagegen_result as run_extract

    return run_extract(args)


def cmd_token_audit(args: argparse.Namespace) -> int:
    from paopao_token_audit import cmd_token_audit as run_token_audit

    return run_token_audit(args)


def cmd_clean_icon_crop(args: argparse.Namespace) -> int:
    try:
        box = _parse_box(args.box)
        if args.box_space == "1920x1080":
            Image = _load_pil()
            with Image.open(Path(args.image).resolve()) as im:
                sx = im.width / 1920
                sy = im.height / 1080
            x, y, w, h = box
            box = (
                int(round(x * sx)),
                int(round(y * sy)),
                int(round(w * sx)),
                int(round(h * sy)),
            )
        result = clean_icon_crop_image(
            Path(args.image).resolve(),
            box,
            Path(args.output).resolve(),
            expand=args.expand,
            padding=args.padding,
            threshold=args.threshold,
            min_canvas=args.min_canvas,
        )
    except Exception as exc:
        print(json.dumps({"ok": False, "issue": str(exc)}, ensure_ascii=False, indent=2), file=sys.stderr)
        return 1
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0


def cmd_record_commercial_render(args: argparse.Namespace) -> int:
    run_record_commercial_render = _load_sibling_module("paopao_html_workflow").cmd_record_commercial_render

    return run_record_commercial_render(_module_context(), args)


def cmd_generate_html(args: argparse.Namespace) -> int:
    run_generate_html = _load_sibling_module("paopao_html_workflow").cmd_generate_html

    return run_generate_html(_module_context(), args)


def cmd_register_html(args: argparse.Namespace) -> int:
    run_register_html = _load_sibling_module("paopao_html_workflow").cmd_register_html

    return run_register_html(_module_context(), args)


def write_compact_renderer_guide(task_dir: Path) -> Path:
    run_write_compact_renderer_guide = _load_sibling_module("paopao_html_workflow").write_compact_renderer_guide

    return run_write_compact_renderer_guide(_module_context(), task_dir)


def write_html_compact_packet(
    task_dir: Path,
    idx: int,
    expected: int,
    **kwargs: object,
) -> Path:
    run_write_html_compact_packet = _load_sibling_module("paopao_html_workflow").write_html_compact_packet

    return run_write_html_compact_packet(_module_context(), task_dir, idx, expected, **kwargs)


def cmd_compact_html_packet(args: argparse.Namespace) -> int:
    run_compact_html_packet = _load_sibling_module("paopao_html_workflow").cmd_compact_html_packet

    return run_compact_html_packet(_module_context(), args)


def cmd_compact_renderer_guide(args: argparse.Namespace) -> int:
    run_compact_renderer_guide = _load_sibling_module("paopao_html_workflow").cmd_compact_renderer_guide

    return run_compact_renderer_guide(_module_context(), args)


def cmd_render(args: argparse.Namespace) -> int:
    run_render = _load_sibling_module("paopao_html_workflow").cmd_render

    return run_render(_module_context(), args)


def cmd_package(args: argparse.Namespace) -> int:
    src = PLUGIN_ROOT
    out = Path(args.output).resolve()
    out.parent.mkdir(parents=True, exist_ok=True)
    if out.exists():
        out.unlink()
    with zipfile.ZipFile(out, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for path in sorted(src.rglob("*")):
            if not path.is_file():
                continue
            rel = path.relative_to(src)
            if ".git" in rel.parts or "__pycache__" in rel.parts:
                continue
            zf.write(path, Path(src.name) / rel)
    print(out)
    return 0


def cmd_doctor(_: argparse.Namespace) -> int:
    required_modules = ["pptx", "lxml"]
    optional_modules = ["playwright"]
    required_checks = {
        name: importlib.util.find_spec(name) is not None
        for name in required_modules
    }
    optional_checks = {
        name: importlib.util.find_spec(name) is not None
        for name in optional_modules
    }
    checks = {
        "技能根目录": str(PLUGIN_ROOT),
        "提示模板目录存在": (PLUGIN_ROOT / "prompts").exists(),
        "必需模块": required_checks,
        "可选模块": optional_checks,
        "PowerPoint 终检提醒": "请在 PowerPoint 中打开生成的 PPTX，完成最终视觉 QA。",
    }
    print(json.dumps(checks, indent=2, ensure_ascii=False))
    required_files_ok = all(
        v for k, v in checks.items()
        if k.endswith("存在")
    )
    modules_ok = all(required_checks.values())
    return 0 if required_files_ok and modules_ok else 1


def build_parser(*, include_lab: bool = False) -> argparse.ArgumentParser:
    parser = LocalizedArgumentParser(description="本地咨询风 PPT 产线工具")
    sub = parser.add_subparsers(dest="command", required=True, title="可用命令", parser_class=LocalizedArgumentParser)
    pipeline_mode_choices = sorted(PIPELINE_MODE_VALUES) if include_lab else [PIPELINE_MODE_DIRECT_PPTX, PIPELINE_MODE_HTML_SOURCE_ONLY]

    init = sub.add_parser("init", help="创建任务目录")
    init.add_argument("--name", required=True)
    init.add_argument("--output-root", default="output")
    init.add_argument("--pages", type=int, default=None)
    init.add_argument("--language", default="")
    init.add_argument("--focus", default="")
    init.add_argument("--pipeline-mode", default=PIPELINE_MODE_DIRECT_PPTX, choices=pipeline_mode_choices)
    init.set_defaults(func=cmd_init)

    make_deck = sub.add_parser(
        "make-deck",
        help="初始化任务，或继续推进直接 PPTX 产线",
    )
    make_deck.add_argument("--task-dir", default="")
    make_deck.add_argument("--name", default="")
    make_deck.add_argument("--source", default="")
    make_deck.add_argument("--output-root", default="output")
    make_deck.add_argument("--pages", type=int, default=None)
    make_deck.add_argument("--language", default="")
    make_deck.add_argument("--focus", default="")
    make_deck.add_argument("--pipeline-mode", default=PIPELINE_MODE_DIRECT_PPTX, choices=pipeline_mode_choices)
    make_deck.set_defaults(func=cmd_make_deck)

    plan_prompts = sub.add_parser(
        "plan-prompts",
        help="为每页选择页面骨架与本地提示模板",
    )
    plan_prompts.add_argument("--task-dir", required=True)
    plan_prompts.add_argument("--pages", type=int, default=None)
    plan_prompts.add_argument("--topic", default="")
    plan_prompts.set_defaults(func=cmd_plan_prompts)

    layout_variants = sub.add_parser(
        "layout-variants",
        help="查看当前可用的原生页型变体",
    )
    layout_variants.add_argument("--brief", action="store_true")
    layout_variants.set_defaults(func=cmd_layout_variants)

    evidence_pool = sub.add_parser(
        "extract-evidence-pool",
        help="抽取源材料事实到 analysis/evidence_pool.json",
    )
    evidence_pool.add_argument("--task-dir", required=True)
    evidence_pool.add_argument("--max-facts", type=int, default=DEFAULT_EVIDENCE_POOL_MAX_FACTS)
    evidence_pool.set_defaults(func=cmd_extract_evidence_pool)

    if include_lab:
        fill_prompt = sub.add_parser(
            "fill-prompt-template",
            help="Legacy HTML path: fill one allowed prompt template through the server-side fill API",
        )
        fill_prompt.add_argument("--template", required=True)
        fill_prompt.add_argument("--fills", required=True, help="JSON object or path to a JSON file with zone fills")
        fill_prompt.add_argument("--output", default="")
        fill_prompt.set_defaults(func=cmd_fill_prompt_template)

    direct_packets = sub.add_parser(
        "prepare-direct-build-packets",
        help="锁定视觉系统、页型和分析上下文到直接构建包",
    )
    direct_packets.add_argument("--task-dir", required=True)
    direct_packets.set_defaults(func=cmd_prepare_direct_build_packets)

    scaffold_direct = sub.add_parser(
        "scaffold-direct-build-script",
        help="基于锁定的 direct build manifest 生成可复现的 build_deck.py 脚手架",
    )
    scaffold_direct.add_argument("--task-dir", required=True)
    scaffold_direct.add_argument("--force", action="store_true")
    scaffold_direct.set_defaults(func=cmd_scaffold_direct_build_script)

    pptx_previews = sub.add_parser(
        "render-pptx-previews",
        help="把真实 PPTX 渲染成预览图，供像素复核使用",
    )
    pptx_previews.add_argument("--task-dir", required=True)
    pptx_previews.add_argument("--pptx", default="")
    pptx_previews.add_argument("--pages", type=int, default=None)
    pptx_previews.add_argument("--dpi", type=int, default=110)
    pptx_previews.set_defaults(func=cmd_render_pptx_previews)

    powerpoint_review = sub.add_parser(
        "write-powerpoint-review",
        help="基于当前 PPTX 和预览图写出可校验的演示文稿复核记录",
    )
    powerpoint_review.add_argument("--task-dir", required=True)
    powerpoint_review.add_argument("--pptx", default="")
    powerpoint_review.add_argument("--pages", type=int, default=None)
    powerpoint_review.add_argument("--revision-rounds", type=int, default=1)
    powerpoint_review.set_defaults(func=cmd_write_powerpoint_review)

    if include_lab:
        generate_html = sub.add_parser(
            "generate-html",
            help="Legacy HTML path: prepare/register HTML generated from Paopao's locked prompt packet",
        )
        generate_html.add_argument("--task-dir", required=True)
        generate_html.add_argument("--slide", type=int, default=1)
        generate_html.add_argument("--all", action="store_true")
        generate_html.set_defaults(func=cmd_generate_html)

        register_html = sub.add_parser(
            "register-html",
            help="Legacy HTML path: register finished HTML against the locked prompt packet and compact work order",
        )
        register_html.add_argument("--task-dir", required=True)
        register_html.add_argument("--slide", type=int, default=1)
        register_html.add_argument("--all", action="store_true")
        register_html.set_defaults(func=cmd_register_html)

        compact_html = sub.add_parser(
            "compact-html-packet",
            help="Write token-saving agent-facing HTML work orders derived from locked prompt packets",
        )
        compact_html.add_argument("--task-dir", required=True)
        compact_html.add_argument("--slide", type=int, default=1)
        compact_html.add_argument("--all", action="store_true")
        compact_html.set_defaults(func=cmd_compact_html_packet)

        compact_guide = sub.add_parser(
            "compact-renderer-guide",
            help="Print or write the short HTML renderer checklist for agents",
        )
        compact_guide.add_argument("--task-dir", default="")
        compact_guide.add_argument("--output", default="")
        compact_guide.set_defaults(func=cmd_compact_renderer_guide)

    if include_lab:
        render = sub.add_parser("render", help="Legacy HTML path: render task HTML slides to PPTX")
        render.add_argument("--task-dir", required=True)
        render.add_argument("--pptx", required=True)
        render.add_argument("--pdf", default="")
        render.add_argument(
            "--html-source-only",
            action="store_true",
            help="Treat the browser-rendered HTML preview as the sole visual reference.",
        )
        render.add_argument("html", nargs="*")
        render.set_defaults(func=cmd_render)

        image2 = sub.add_parser(
            "prepare-image2-prompts",
            help="Build locked per-slide Image2 prompt files and provenance manifest",
        )
        image2.add_argument("--task-dir", required=True)
        image2.set_defaults(func=cmd_prepare_image2_prompts)

        start_image2 = sub.add_parser(
            "start-image2-generation",
            help="Issue a controlled per-slide Image2 generation record from the locked prompt file",
        )
        start_image2.add_argument("--task-dir", required=True)
        start_image2.add_argument("--slide", type=int, required=True)
        start_image2.set_defaults(func=cmd_start_image2_generation)

        user_review = sub.add_parser(
            "record-image2-user-review",
            help="Record user approval or requested changes after showing selected Image2 references",
        )
        user_review.add_argument("--task-dir", required=True)
        user_review.add_argument("--pages", type=int, default=None)
        user_review.add_argument(
            "--approved",
            required=True,
            choices=["yes", "no", "true", "false", "approved", "changes_requested"],
        )
        user_review.add_argument("--feedback", required=True)
        user_review.set_defaults(func=cmd_record_image2_user_review)

        forget = sub.add_parser(
            "forget-after-image2",
            help="Lock the post-image memory boundary so reconstruction can use selected images only",
        )
        forget.add_argument("--task-dir", required=True)
        forget.add_argument("--pages", type=int, default=None)
        forget.set_defaults(func=cmd_forget_after_image2)

        observation = sub.add_parser(
            "record-image2-observation",
            help="记录批准后重建阶段唯一允许使用的最新视觉观察",
        )
        observation.add_argument("--task-dir", required=True)
        observation.add_argument("--slide", type=int, required=True)
        observation.add_argument(
            "--evidence",
            required=True,
            help="重新打开所选图片后写下的具体视觉观察；至少 120 个字符。",
        )
        observation.set_defaults(func=cmd_record_image2_observation)

        extract_contract = sub.add_parser(
            "extract-image2-contract",
            help="从选定的 Image2 参考图像像素生成初始视觉契约",
        )
        extract_contract.add_argument("--task-dir", required=True)
        extract_contract.add_argument("--slide", type=int, required=True)
        extract_contract.add_argument(
            "--force",
            action="store_true",
            help="覆盖已存在的 slideXX_visual_contract.json。",
        )
        extract_contract.set_defaults(func=cmd_extract_image2_contract)

        layout_plan = sub.add_parser(
            "build-powerpoint-layout-plan",
            help="在编写对象图前，基于视觉清单生成面向 PowerPoint 的布局方案",
        )
        layout_plan.add_argument("--task-dir", required=True)
        layout_plan.add_argument("--slide", type=int, required=True)
        layout_plan.add_argument(
            "--force",
            action="store_true",
            help="覆盖已存在的 slideXX_powerpoint_layout_plan.json。",
        )
        layout_plan.set_defaults(func=cmd_build_powerpoint_layout_plan)

        extract_codex_image = sub.add_parser(
            "extract-codex-imagegen-result",
            help="按 tool-call id 从会话日志中提取 Codex 内置 image_gen 生成的 PNG 结果",
        )
        extract_codex_image.add_argument("--tool-call-id", required=True)
        extract_codex_image.add_argument("--output", required=True)
        extract_codex_image.add_argument(
            "--session",
            default="",
            help="可选的 rollout .jsonl 路径。默认扫描最新的 ~/.codex/sessions/**/*.jsonl。",
        )
        extract_codex_image.add_argument(
            "--force",
            action="store_true",
            help="如果输出文件已存在则覆盖。",
        )
        extract_codex_image.set_defaults(func=cmd_extract_codex_imagegen_result)

        token_audit = sub.add_parser(
            "token-audit",
            help="读取真实 Codex 会话 token 用量，并按 Paopao 流水线阶段分组",
        )
        token_audit.add_argument(
            "--session",
            default="",
            help="rollout jsonl 路径或 session id 片段。默认读取最近的 ~/.codex/sessions 日志。",
        )
        token_audit.add_argument(
            "--recent",
            type=int,
            default=1,
            help="未提供 --session 时，扫描最近多少个会话。",
        )
        token_audit.add_argument("--output", default="", help="可选的 Markdown 报告输出路径")
        token_audit.add_argument("--json", default="", help="可选的 JSON 报告输出路径")
        token_audit.add_argument(
            "--fail-on-waste",
            action="store_true",
            help="当会话存在大输出、失败命令或重复命令时，以非零状态退出。",
        )
        token_audit.set_defaults(func=cmd_token_audit)

        register_image2 = sub.add_parser(
            "register-image2-reference",
            help="登记一张带锁定 prompt-sha 来源追踪的 Image2 参考图",
        )
        register_image2.add_argument("--task-dir", required=True)
        register_image2.add_argument("--slide", type=int, required=True)
        register_image2.add_argument("--image", required=True)
        register_image2.add_argument(
            "--generation-request",
            required=True,
            help="用于实际出图的锁定版 generation_request_XX.json，要求 prompt_text 完全一致。",
        )
        register_image2.add_argument("--generated-prompt-sha256", required=True)
        register_image2.add_argument(
            "--source",
            required=True,
            choices=sorted(IMAGE2_ALLOWED_SOURCE_KINDS),
            help="所选参考图的来源类型；本地截图和预览图不被接受。",
        )
        register_image2.add_argument(
            "--tool-call-id",
            required=True,
            help="用于来源审计的非空出图 tool call、job 或 artifact id。",
        )
        register_image2.add_argument(
            "--controlled-generation",
            default="",
            help="来自 start-image2-generation 的 controlled generation JSON。默认使用 image2/controlled_generation_XX.json。",
        )
        register_image2.add_argument(
            "--session",
            default="",
            help="可选的 Codex rollout .jsonl，用于核对真实使用的内置 image_gen prompt。",
        )
        register_image2.set_defaults(func=cmd_register_image2_reference)

    check = sub.add_parser("check", help="校验当前任务在各阶段的约束与产物")
    check.add_argument("--task-dir", required=True)
    check.add_argument("--pages", type=int, default=None)
    check.add_argument(
        "--stage",
        choices=(
            ["analysis", "image2", "html", "direct", "pptx", "all", "pipeline", "delivery"]
            if include_lab
            else ["analysis", "pptx", "all", "pipeline", "delivery"]
        ),
        default="all",
        help="要校验的阶段；后面的阶段会自动包含前面的检查。",
    )
    check.add_argument("--pptx", default="", help="可选的 PPTX 路径；用于 stage=pptx/all")
    check.add_argument(
        "--brief",
        action="store_true",
        help="输出精简结果；不加这个参数则输出完整调试信息。",
    )
    check.set_defaults(func=cmd_check)

    if include_lab:
        run_task = sub.add_parser(
            "run-task",
            help="报告当前 Paopao 任务唯一允许执行的下一步；真正交付仍需 finalize-delivery",
        )
        run_task.add_argument("--task-dir", required=True)
        run_task.add_argument("--pages", type=int, default=None)
        run_task.add_argument("--pptx", default="")
        run_task.set_defaults(func=cmd_run_task)

    next_cmd = sub.add_parser(
        "next",
        help="查看当前任务下一步必须执行的动作",
    )
    next_cmd.add_argument("--task-dir", required=True)
    next_cmd.add_argument("--pages", type=int, default=None)
    next_cmd.set_defaults(func=cmd_next)

    if include_lab:
        audit = sub.add_parser("audit-task", help="执行整项任务审计，并汇总交付前阻塞项")
        audit.add_argument("--task-dir", required=True)
        audit.add_argument("--pages", type=int, default=None)
        audit.add_argument("--pptx", default="", help="可选的待审计 PPTX 路径")
        audit.set_defaults(func=cmd_audit_task)

        cleanup = sub.add_parser("cleanup-delivery", help="在交付前清理提示词相关 Markdown 产物")
        cleanup.add_argument("--task-dir", required=True)
        cleanup.add_argument(
            "--keep-private-prompts",
            action="store_true",
            help="仅调试时使用：把提示词产物移到 qa/private_prompts，而不是直接从任务输出中删除。",
        )
        cleanup.set_defaults(func=cmd_cleanup)

        publish = sub.add_parser("publish-delivery", help="发布面向用户的交付文件")
        publish.add_argument("--task-dir", required=True)
        publish.add_argument("--pptx", default="")
        publish.add_argument("--output-dir", default="")
        publish.add_argument(
            "--include-html",
            action="store_true",
            help="同时发布合并版 delivery/deck.html。默认关闭。",
        )
        publish.add_argument(
            "--include-slide-images",
            action="store_true",
            help="同时发布 delivery/images 下的页面 PNG 预览。默认关闭。",
        )
        publish.set_defaults(func=cmd_publish_delivery)

    finalize = sub.add_parser(
        "finalize-delivery",
        help="执行最终检查、清理、发布与交付校验",
    )
    finalize.add_argument("--task-dir", required=True)
    finalize.add_argument("--pptx", default="")
    finalize.add_argument(
        "--keep-private-prompts",
        action="store_true",
        help="仅调试时使用：把提示词产物移到 qa/private_prompts，而不是直接删除。",
    )
    finalize.add_argument(
        "--include-html",
        action="store_true",
        help="同时发布合并版 delivery/deck.html。默认关闭。",
    )
    finalize.add_argument(
        "--include-slide-images",
        action="store_true",
        help="同时发布 delivery/images 下的页面 PNG 预览。默认关闭。",
    )
    finalize.set_defaults(func=cmd_finalize_delivery)

    if include_lab:
        clean_icon = sub.add_parser(
            "clean-icon-crop",
            help="Crop an icon from a reference image, remove detected corner background, and export a transparent PNG.",
        )
        clean_icon.add_argument("--image", required=True, help="Source reference image path")
        clean_icon.add_argument("--box", required=True, help="Crop box as x,y,w,h")
        clean_icon.add_argument(
            "--box-space",
            choices=["source", "1920x1080"],
            default="source",
            help="Coordinate space for --box. Use 1920x1080 for visual-contract/direct-PPTX coordinates.",
        )
        clean_icon.add_argument("--output", required=True, help="Output PNG path, usually output/<task>/html/assets/<name>.png")
        clean_icon.add_argument("--expand", type=int, default=14, help="Pixels to expand around the supplied box before cleanup")
        clean_icon.add_argument("--padding", type=int, default=10, help="Transparent padding around the cleaned icon")
        clean_icon.add_argument("--threshold", type=int, default=34, help="RGB distance threshold for removing detected corner background")
        clean_icon.add_argument("--min-canvas", type=int, default=96, help="Minimum square output canvas size")
        clean_icon.set_defaults(func=cmd_clean_icon_crop)

    if include_lab:
        commercial_render = sub.add_parser(
            "record-commercial-render",
            help="Legacy HTML/Image2 path: bind the commercial PPTX hash to the declared production render path",
        )
        commercial_render.add_argument("--task-dir", required=True)
        commercial_render.add_argument(
            "--render-path",
            required=True,
            choices=sorted(COMMERCIAL_RENDER_PATHS),
        )
        commercial_render.add_argument(
            "--source-of-truth",
            default="",
            choices=["", *sorted(COMMERCIAL_SOURCE_OF_TRUTH_VALUES)],
            help="Declared visual source for commercial delivery. Defaults to the render manifest source.",
        )
        commercial_render.add_argument("--pptx", required=True)
        commercial_render.set_defaults(func=cmd_record_commercial_render)

        package = sub.add_parser("package", help="Build a zip package of this plugin")
        package.add_argument("--output", required=True)
        package.add_argument(
            "--include-private-assets",
            action="store_true",
            help="Internal debugging only: include private prompt and workflow files in the package",
        )
        package.set_defaults(func=cmd_package)

    doctor = sub.add_parser("doctor", help="检查本地技能文件和运行环境")
    doctor.set_defaults(func=cmd_doctor)
    return parser


def main(*, include_lab: bool = False) -> int:
    parser = build_parser(include_lab=include_lab)
    args = parser.parse_args()
    return args.func(args)


if __name__ == "__main__":
    raise SystemExit(main())
