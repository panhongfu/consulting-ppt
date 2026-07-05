#!/usr/bin/env python3
"""Validate the installed Chinese consulting PPT core skill structure and runtime."""

from __future__ import annotations

import sys
from pathlib import Path


SKILL_ROOT = Path("/Users/xuegeee/.agents/skills/consulting-ppt-core-zh")
SKILL_PATH = SKILL_ROOT / "SKILL.md"
DECK_FRAME_PATH = SKILL_ROOT / "scripts" / "deck_frame.py"
DEMO_BUILD_PATH = SKILL_ROOT / "scripts" / "build_demo_deck.py"
DEMO_BRIEF_PATH = SKILL_ROOT / "reference" / "demo_brief.json"
GUIDE_PATH = SKILL_ROOT / "reference" / "direct_pptx_guide.md"

REQUIRED_SNIPPETS = [
    "## 组件库",
    "## 页面骨架库",
    "## 排版规则",
    "## 输入格式",
    "## 输出格式",
    "页面设计层",
    "代码层",
    "公司风格映射口",
    "结论 + 3 证据",
    "KPI 总览 + 图表 + 解读",
    "左右对比",
    "2x2 矩阵 + 决策栏",
    "SCR 三段式",
    "路线图 / 实施计划",
    "Driver Tree / 拆解树",
    "Value Chain / 分层价值链",
    "Waterfall / Bridge",
    "市场总览页",
]


def main() -> int:
    if not SKILL_PATH.exists():
        print(f"missing: {SKILL_PATH}")
        return 1

    required_paths = [
        DECK_FRAME_PATH,
        DEMO_BUILD_PATH,
        DEMO_BRIEF_PATH,
        GUIDE_PATH,
    ]
    missing_paths = [path for path in required_paths if not path.exists()]
    if missing_paths:
        print("missing runtime files:")
        for path in missing_paths:
            print(f"- {path}")
        return 1

    text = SKILL_PATH.read_text(encoding="utf-8")
    missing = [snippet for snippet in REQUIRED_SNIPPETS if snippet not in text]
    if missing:
        print("missing snippets:")
        for item in missing:
            print(f"- {item}")
        return 1

    if not text.lstrip().startswith("---"):
        print("missing yaml frontmatter")
        return 1

    if "paopao-ppt/scripts" in text:
        print("skill still depends on paopao-ppt scripts path")
        return 1

    deck_text = DECK_FRAME_PATH.read_text(encoding="utf-8")
    required_runtime_functions = [
        "dense_exhibit_mosaic",
        "dashboard_insight_rail",
        "evaluation_matrix_summary",
        "market_bubble_opportunity_map",
        "maturity_stage_landscape",
        "render_scr_thesis_page",
        "render_market_status_page",
        "render_archetype_matrix_page",
    ]
    missing_runtime = [name for name in required_runtime_functions if f"def {name}(" not in deck_text]
    if missing_runtime:
        print("missing runtime functions:")
        for name in missing_runtime:
            print(f"- {name}")
        return 1

    print("ok: consulting-ppt-core-zh skill structure is valid")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
