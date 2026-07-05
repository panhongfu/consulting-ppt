import importlib.util
import sys
import unittest
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
RUNNER = ROOT / "scripts" / "paopao_run.py"
sys.path.insert(0, str(ROOT / "scripts"))

spec = importlib.util.spec_from_file_location("paopao_run_for_story_tests", RUNNER)
assert spec and spec.loader
paopao_run = importlib.util.module_from_spec(spec)
spec.loader.exec_module(paopao_run)


class PromptStorySelectionTests(unittest.TestCase):
    def test_prompt_story_text_keeps_title_and_core_claim(self) -> None:
        story = {
            "role": "总结建议",
            "brief": "收束前文，给出渠道、竞争与行业打法启示。",
            "title": "在价格走低与组织收缩并存的背景下，科隆更应聚焦高配置场景与明确突破行业",
            "core_claim": "科隆更应守住高配置与高毛利场景，并围绕少数明确行业突破口推进。",
        }

        text = paopao_run.prompt_story_text(story, "")

        self.assertIn("聚焦高配置场景", text)
        self.assertIn("高毛利场景", text)

    def test_summary_priority_story_prefers_strategy_quadrant_over_market_driver_rail(self) -> None:
        catalog = paopao_run.load_prompt_catalog()
        by_template = {item["template"]: item for item in catalog}
        story = {
            "role": "总结建议",
            "brief": "收束前文，给出渠道、竞争与行业打法启示。",
            "title": "在价格走低与组织收缩并存的背景下，科隆更应聚焦高配置场景与明确突破行业",
            "core_claim": "科隆更应守住高配置与高毛利场景，并围绕少数明确行业突破口推进。",
        }
        story_text = paopao_run.prompt_story_text(story, "")

        used_true_layouts = {
            "render_ref_atour_supply_demand_dashboard_page",
            "render_ref_real_estate_power_table_page",
            "render_ref_industry4_roadmap_steps_page",
            "render_user_reference_05_three_growth_engines_page",
        }
        used_native_components = {
            "render_ref_atour_supply_demand_dashboard_page": 1,
            "render_ref_real_estate_power_table_page": 1,
            "render_ref_industry4_roadmap_steps_page": 1,
            "render_user_reference_05_three_growth_engines_page": 1,
        }
        used_families = {"dashboard", "large-grid", "process-flow", "three-column"}
        used_grammars = {"metric-dashboard", "matrix-table", "flow", "column-cards"}
        used_visual_archetypes = {"scr_thesis": 1, "bridge_economics": 1, "flow_path": 1, "dashboard": 1}

        quadrant_score, _ = paopao_run.prompt_candidate_score(
            by_template["06E_strategic_options_quadrant.md"],
            story_text,
            5,
            5,
            {},
            set(),
            used_true_layouts,
            used_native_components,
            used_families,
            used_grammars,
            used_visual_archetypes,
            "three-column",
            "column-cards",
            "dashboard",
            0,
            1,
            2,
            1,
        )
        driver_rail_score, _ = paopao_run.prompt_candidate_score(
            by_template["03B_market_driver_rail.md"],
            story_text,
            5,
            5,
            {},
            set(),
            used_true_layouts,
            used_native_components,
            used_families,
            used_grammars,
            used_visual_archetypes,
            "three-column",
            "column-cards",
            "dashboard",
            0,
            1,
            2,
            1,
        )

        self.assertGreater(quadrant_score, driver_rail_score)

    def test_strategy_quadrant_is_not_bucketed_as_generic_cellular_grid(self) -> None:
        catalog = paopao_run.load_prompt_catalog()
        by_template = {item["template"]: item for item in catalog}

        repetition_class = paopao_run.prompt_layout_repetition_class(
            by_template["06E_strategic_options_quadrant.md"]
        )

        self.assertNotEqual(repetition_class, paopao_run.GRIDLIKE_LAYOUT_BUCKET)

    def test_explicit_story_template_hints_resolve_to_local_templates(self) -> None:
        cases = [
            (
                {
                    "role": "定义分类",
                    "brief": "请使用 render_pyramid_layer_model_page 做定义和分层说明。",
                },
                "12A_definition_classification_pyramid.md",
            ),
            (
                {
                    "role": "政策演进",
                    "brief": "这一页更像 render_policy_impact_page，按阶段演进来写。",
                },
                "10B_policy_timeline_impact.md",
            ),
            (
                {
                    "role": "产业链",
                    "brief": "请用 render_ref_outdoor_value_chain_grid_page 做价值链分层。",
                },
                "07B_value_chain_layer_map.md",
            ),
            (
                {
                    "role": "市场状态",
                    "brief": "更接近 render_market_status_page 的单图洞察页。",
                },
                "14G_single_chart_insight_rail.md",
            ),
            (
                {
                    "role": "方案对比",
                    "brief": "请用 render_user_reference_02_market_dual_panel_page 做左右对比。",
                },
                "01F_dual_column_comparison.md",
            ),
            (
                {
                    "role": "机制框架",
                    "brief": "更像 render_ref_sapiens_growth_indicator_network_page 的中心框架+卫星说明页。",
                },
                "19A_center_framework_satellite.md",
            ),
        ]

        catalog = paopao_run.load_prompt_catalog()
        templates = {item["template"] for item in catalog}

        for story, expected in cases:
            with self.subTest(expected=expected):
                hinted = paopao_run.explicit_story_template_hint(story)
                self.assertEqual(hinted, expected)
                self.assertIn(hinted, templates)

    def test_prompt_catalog_expands_to_twenty_core_templates(self) -> None:
        catalog = paopao_run.load_prompt_catalog()

        self.assertGreaterEqual(len(catalog), 20)

    def test_compare_story_prefers_dual_column_comparison_over_table_summary(self) -> None:
        catalog = paopao_run.load_prompt_catalog()
        by_template = {item["template"]: item for item in catalog}
        story = {
            "role": "方案对比",
            "brief": "需要把两种进入路径做左右镜像对比，比较认证门槛、利润质量和渠道适配，不要做宽表堆字段。",
            "title": "高配置行业突破与泛行业铺量并不是同一种打法，前者利润更稳但进入门槛更高",
            "core_claim": "更应优先聚焦认证门槛清晰、利润质量更高的行业突破路径，而不是泛行业低价铺量。",
        }
        story_text = paopao_run.prompt_story_text(story, "")

        dual_score, _ = paopao_run.prompt_candidate_score(
            by_template["01F_dual_column_comparison.md"],
            story_text,
            3,
            6,
            {},
            set(),
            set(),
            {},
            set(),
            set(),
            {},
            "",
            "",
            "",
            0,
            1,
            2,
            1,
        )
        table_score, _ = paopao_run.prompt_candidate_score(
            by_template["04C_comparison_table_with_summary.md"],
            story_text,
            3,
            6,
            {},
            set(),
            set(),
            {},
            set(),
            set(),
            {},
            "",
            "",
            "",
            0,
            1,
            2,
            1,
        )

        self.assertGreater(dual_score, table_score)

    def test_framework_story_prefers_center_framework_satellite_over_growth_engines(self) -> None:
        catalog = paopao_run.load_prompt_catalog()
        by_template = {item["template"]: item for item in catalog}
        story = {
            "role": "机制框架",
            "brief": "需要用一个中心框架串联六个关键因素，并在四周补充收益、风险、组织要求和实施约束，不适合做三列支柱页。",
            "title": "智能化转型的关键不在单点投入，而在于中心能力框架能否带动组织、产品和交付协同",
            "core_claim": "应把平台能力作为中心框架，再用外围模块解释组织、产品、客户和风险约束。",
        }
        story_text = paopao_run.prompt_story_text(story, "")

        framework_score, _ = paopao_run.prompt_candidate_score(
            by_template["19A_center_framework_satellite.md"],
            story_text,
            4,
            7,
            {},
            set(),
            set(),
            {},
            set(),
            set(),
            {},
            "",
            "",
            "",
            0,
            1,
            2,
            1,
        )
        engines_score, _ = paopao_run.prompt_candidate_score(
            by_template["05C_three_growth_engines.md"],
            story_text,
            4,
            7,
            {},
            set(),
            set(),
            {},
            set(),
            set(),
            {},
            "",
            "",
            "",
            0,
            1,
            2,
            1,
        )

        self.assertGreater(framework_score, engines_score)

    def test_new_templates_expose_shared_component_contracts(self) -> None:
        catalog = paopao_run.load_prompt_catalog()
        by_template = {item["template"]: item for item in catalog}

        self.assertEqual(
            by_template["01F_dual_column_comparison.md"]["shared_components"],
            ["C03", "C06"],
        )
        self.assertEqual(
            by_template["19A_center_framework_satellite.md"]["shared_components"],
            ["C02", "C04", "C06"],
        )

    def test_value_chain_template_gets_base_component_variant(self) -> None:
        catalog = paopao_run.load_prompt_catalog()
        by_template = {item["template"]: item for item in catalog}
        value_chain = by_template["07B_value_chain_layer_map.md"]

        selected_variant = paopao_run.selected_component_variant(
            value_chain["native_component"],
            value_chain["template"],
            3,
            set(),
            set(),
            "",
            True,
        )

        self.assertEqual(selected_variant.get("variant"), "base")


if __name__ == "__main__":
    unittest.main()
