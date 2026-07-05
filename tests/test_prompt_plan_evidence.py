import importlib.util
import json
import sys
import tempfile
import unittest
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
RUNNER = ROOT / "scripts" / "paopao_run.py"
sys.path.insert(0, str(ROOT / "scripts"))

spec = importlib.util.spec_from_file_location("paopao_run_for_tests", RUNNER)
assert spec and spec.loader
paopao_run = importlib.util.module_from_spec(spec)
spec.loader.exec_module(paopao_run)


class PromptPlanEvidenceTests(unittest.TestCase):
    def test_select_prompt_plan_preserves_krohne_five_page_benchmark_mix(self) -> None:
        task_dir = ROOT / "output" / "krohne-interview-5p"

        plan = paopao_run.select_prompt_plan(task_dir, expected=5, topic="科隆电磁流量计专家访谈纪要")
        chosen = [slide["selected_template"] for slide in plan["slides"]]

        self.assertEqual(
            chosen,
            [
                "14G_single_chart_insight_rail.md",
                "11F_decomposition_sizing_bridge.md",
                "07B_value_chain_layer_map.md",
                "05B_landscape_zone_grid.md",
                "05A_pain_point_cards.md",
            ],
        )

    def test_load_slide_story_backfills_page_evidence_from_analysis_report(self) -> None:
        with tempfile.TemporaryDirectory(prefix="paopao-slide-story-") as tmp:
            task_dir = Path(tmp)
            analysis_dir = task_dir / "analysis"
            analysis_dir.mkdir(parents=True, exist_ok=True)

            (analysis_dir / "slide_story.json").write_text(
                json.dumps(
                    {
                        "slides": [
                            {
                                "slide": 4,
                                "role": "机会判断",
                                "title": "数据中心液冷带来新增需求，但当前市场仍小、价格敏感且以进口品牌为主导",
                                "brief": "给出一个克制的机会判断，而不是过度乐观的赛道叙事。",
                                "core_claim": "数据中心是值得跟踪的新机会，但目前规模有限、价格竞争激烈、技术门槛并不高。",
                            }
                        ]
                    },
                    ensure_ascii=False,
                ),
                encoding="utf-8",
            )
            (analysis_dir / "analysis_report.md").write_text(
                """## 四、本次 5 页页面建议

### 第 4 页：数据中心机会判断

角色：

- 这页不要把数据中心写成“爆发式机会”，而要写成“值得跟踪但尚不成熟的机会赛道”。

建议结论标题：

- 数据中心液冷带来新增需求，但当前市场仍小、价格敏感且由进口品牌主导

应包含的证据：

- DN150-DN700
- 测水场景可用 2000 系列
- 白名单以外资品牌为主，国产品牌开始进入
- 科隆两三千万级收入
- 市场规模讨论为两亿元级别，但需要注明未经严格验证
""",
                encoding="utf-8",
            )

            story = paopao_run.load_slide_story(task_dir)

            self.assertIn(4, story)
            self.assertEqual(
                story[4]["evidence"],
                [
                    "DN150-DN700",
                    "测水场景可用 2000 系列",
                    "白名单以外资品牌为主，国产品牌开始进入",
                    "科隆两三千万级收入",
                    "市场规模讨论为两亿元级别，但需要注明未经严格验证",
                ],
            )

    def test_build_slide_orientation_carries_shared_component_contract(self) -> None:
        plan_item = {
            "slide": 7,
            "role": "机制框架",
            "title": "影像/放疗设备液冷最值得优先深挖，因为技术适配与采购链条都更容易被验证",
            "brief": "需要一个中心框架串联技术匹配、公开证据、采购链、关键角色和验证路径。",
            "core_claim": "A 线优势不仅在技术上更匹配，还在于可以更快找到真正做泵选型的人。",
            "evidence": ["技术适配", "公开证据", "采购链角色", "验证路径"],
            "visual_brief": "",
            "layout_bucket": "ref_sapiens_growth_indicator_network",
            "visual_grammar": "complex-exhibit",
            "visual_archetype": "dashboard",
            "selected_component_variant": {"variant": "base"},
            "shared_components": ["C02", "C04", "C06"],
        }

        orientation = paopao_run.build_slide_orientation(plan_item)

        self.assertEqual(orientation["shared_components"], ["C02", "C04", "C06"])
        contract = orientation["shared_component_contract"]
        self.assertIsInstance(contract, list)
        self.assertEqual([item["id"] for item in contract], ["C02", "C04", "C06"])
        self.assertIn("judgment rail", contract[0]["build_rule"].lower())
        self.assertIn("bottom", contract[-1]["build_rule"].lower())

    def test_build_direct_build_prompt_text_embeds_shared_component_contract(self) -> None:
        with tempfile.TemporaryDirectory(prefix="paopao-direct-packet-shared-") as tmp:
            task_dir = Path(tmp)
            analysis_dir = task_dir / "analysis"
            analysis_dir.mkdir(parents=True, exist_ok=True)

            (task_dir / "paopao_task.json").write_text(
                json.dumps({"page_count": 1, "language": "zh"}, ensure_ascii=False),
                encoding="utf-8",
            )
            (analysis_dir / "analysis_report.md").write_text(
                "### 第 1 页：采购决策\n\n应包含的证据：\n- 认证门槛\n- 交付稳定性\n- 切换阻力\n",
                encoding="utf-8",
            )
            (analysis_dir / "prompt_selection_plan.json").write_text(
                json.dumps(
                    {
                        "schema": "paopao.prompt_selection_plan.v1",
                        "expected_pages": 1,
                        "slides": [
                            {
                                "slide": 1,
                                "role": "采购决策",
                                "title": "从采购决策角度看，真正该优先核验的是认证门槛、交付稳定性与切换阻力",
                                "brief": "需要站在采购方角度整理筛选标准、风险点和下一步验证动作。",
                                "core_claim": "应先围绕筛选标准和风险对应关系做决策梳理，再决定是否进入商务推进。",
                                "evidence": ["认证门槛", "交付稳定性", "切换阻力"],
                                "layout_bucket": "decision_sheet",
                                "visual_grammar": "split-panel",
                                "visual_archetype": "reference_exhibit",
                                "selected_template": "20A_procurement_decision_sheet.md",
                                "native_component": "render_decision_memo_page",
                                "selected_component_variant": {"variant": "base"},
                                "shared_components": ["C03", "C06"],
                            }
                        ],
                    },
                    ensure_ascii=False,
                ),
                encoding="utf-8",
            )

            prompt_text = paopao_run.build_direct_build_prompt_text(task_dir, 1)

            self.assertIn('"shared_components": [', prompt_text)
            self.assertIn('"C03"', prompt_text)
            self.assertIn('"Decision Box"', prompt_text)
            self.assertIn('"Takeaway Footer"', prompt_text)

    def test_center_framework_plan_item_does_not_require_numeric_evidence(self) -> None:
        plan_item = {
            "slide": 7,
            "role": "机制框架",
            "title": "影像/放疗设备液冷最值得优先深挖，因为技术适配与采购链条都更容易被验证",
            "brief": "需要一个中心框架串联技术匹配、公开证据、采购链、关键角色和验证路径。",
            "core_claim": "A 线优势不仅在技术上更匹配，还在于可以更快找到真正做泵选型的人。",
            "evidence": ["技术适配", "公开证据", "采购链角色", "验证路径"],
            "layout_bucket": "ref_sapiens_growth_indicator_network",
            "visual_grammar": "complex-exhibit",
            "visual_archetype": "dashboard",
            "native_component": "render_ref_sapiens_growth_indicator_network_page",
            "selected_component_variant": {"variant": "base"},
            "shared_components": ["C02", "C04", "C06"],
        }

        assignment = paopao_run.content_assignment_for_plan_item(plan_item)
        issues = paopao_run.content_assignment_issues(assignment, plan_item)

        self.assertFalse(
            any("quantitative layout" in issue for issue in issues),
            msg=issues,
        )

    def test_select_prompt_plan_routes_mixed_consulting_deck_to_distinct_high_value_templates(self) -> None:
        with tempfile.TemporaryDirectory(prefix="paopao-mixed-plan-") as tmp:
            task_dir = Path(tmp)
            analysis_dir = task_dir / "analysis"
            analysis_dir.mkdir(parents=True, exist_ok=True)

            (analysis_dir / "slide_story.json").write_text(
                json.dumps(
                    {
                        "slides": [
                            {
                                "slide": 1,
                                "role": "方案对比",
                                "title": "医疗领域实际包含设备液冷与制药输送两条完全不同的采购逻辑",
                                "brief": "需要左右镜像比较两条线的典型场景、采购方、认证门槛与切换阻力，不要做宽表堆字段。",
                                "core_claim": "后续访谈、测算和竞争分析都应按两条线分开推进，而不是把“医疗”当成单一市场。",
                                "evidence": ["典型场景不同", "采购方不同", "认证路径不同", "切换阻力不同"],
                            },
                            {
                                "slide": 2,
                                "role": "机制框架",
                                "title": "影像设备液冷方向更值得优先深挖，因为中心采购链框架更容易被验证",
                                "brief": "需要一个中心框架串联技术匹配、公开证据、采购链、关键角色和验证路径，不适合流程页或三列支柱页。",
                                "core_claim": "真正决定优先级的不是单点技术可行，而是中心采购链框架能否把技术、角色和验证动作串起来。",
                                "evidence": ["技术适配", "公开线索", "采购链角色", "验证路径"],
                            },
                            {
                                "slide": 3,
                                "role": "拆解测算",
                                "title": "目标市场规模可拆解为装机基础、替换频率与单点价值三层驱动，其中更新周期决定弹性",
                                "brief": "需要把市场规模由装机量、单机点位、更新周期和 ASP 逐层拆开，并写清核心假设，不适合只做价格宽表。",
                                "core_claim": "先把总量拆解路径与假设写清，比直接报一个市场规模数字更有说服力。",
                                "evidence": ["装机基础", "替换频率", "单点价值", "关键假设"],
                            },
                            {
                                "slide": 4,
                                "role": "采购决策",
                                "title": "从采购决策角度看，真正该优先核验的是认证门槛、交付稳定性与切换阻力",
                                "brief": "需要站在采购方角度整理筛选标准、风险点和下一步验证动作，让读者知道该怎么判断供应商。",
                                "core_claim": "应先围绕筛选标准和风险对应关系做决策梳理，再决定是否进入商务推进。",
                                "evidence": ["认证门槛", "交付稳定性", "切换阻力", "验证动作"],
                            },
                            {
                                "slide": 5,
                                "role": "行动路线",
                                "title": "第一阶段应先验证 A 线采购链与选型逻辑，再决定是否扩到 B 线",
                                "brief": "建议按阶段推进验证动作、专家访谈和输出物，形成清晰路线图。",
                                "core_claim": "先把 A 线采购链、选型逻辑和卖点可验证性跑通，再决定是否扩大资源投入。",
                                "evidence": ["阶段一动作", "阶段二动作", "访谈路径", "输出物"],
                            },
                        ]
                    },
                    ensure_ascii=False,
                ),
                encoding="utf-8",
            )

            plan = paopao_run.select_prompt_plan(task_dir, expected=5, topic="医疗三螺杆泵研究路径")
            chosen = [slide["selected_template"] for slide in plan["slides"]]

            self.assertEqual(
                chosen,
                [
                    "01F_dual_column_comparison.md",
                    "19A_center_framework_satellite.md",
                    "11F_decomposition_sizing_bridge.md",
                    "20A_procurement_decision_sheet.md",
                    "09A_recommendation_roadmap.md",
                ],
            )

    def test_select_prompt_plan_routes_real_research_deck_to_cover_agenda_and_execution_pages(self) -> None:
        with tempfile.TemporaryDirectory(prefix="paopao-real-research-plan-") as tmp:
            task_dir = Path(tmp)
            analysis_dir = task_dir / "analysis"
            analysis_dir.mkdir(parents=True, exist_ok=True)

            (analysis_dir / "slide_story.json").write_text(
                json.dumps(
                    {
                        "slides": [
                            {
                                "slide": 1,
                                "role": "封面",
                                "title": "屏蔽式三螺杆泵医疗领域扫盲与访谈准备简报",
                                "brief": "项目开场，界定用途，强调这是内部扫盲与访谈准备简报，而不是终局研究报告。",
                                "core_claim": "这页应像咨询项目封面一样先界定主题、用途与阅读预期。",
                            },
                            {
                                "slide": 2,
                                "role": "目录",
                                "title": "本简报按范围界定、技术拆解、场景判断、竞争替代与访谈落地的路径展开",
                                "brief": "建立阅读路径，让读者先知道这不是传统 market sizing deck，而是带研究顺序的扫盲简报。",
                                "core_claim": "应把阅读路径和章节逻辑交代清楚，而不是直接跳到分析页。",
                            },
                            {
                                "slide": 3,
                                "role": "执行摘要",
                                "title": "医疗应用机会真实存在，但必须先按影像液冷、制药输送、患者液路分场景验证",
                                "brief": "用一句总判断和三个优先级结论帮助读者迅速抓住专题重心。",
                                "core_claim": "真正研究价值在于按场景做优先级排序和验证路径重构。",
                            },
                            {
                                "slide": 4,
                                "role": "定义分类",
                                "title": "先拆清两个词：三螺杆解决稳定输送，屏蔽式解决无动密封",
                                "brief": "统一核心概念，避免访谈时术语混乱。",
                                "core_claim": "屏蔽式三螺杆泵是泵原理与密封结构的叠加，不是天然独立赛道。",
                            },
                            {
                                "slide": 5,
                                "role": "方案对比",
                                "title": "医疗领域实际包含设备液冷与制药输送两条完全不同的采购逻辑",
                                "brief": "需要左右镜像比较两条线的典型场景、采购方、认证门槛与切换阻力。",
                                "core_claim": "后续访谈、测算和竞争分析都应按两条线分开推进。",
                            },
                            {
                                "slide": 6,
                                "role": "应用场景扫描",
                                "title": "当前可追踪的医疗落点主要分为三条应用线，其中影像/放疗液冷证据最强",
                                "brief": "把可能落点拆成三条应用线并给出优先级，不要把它做成 2x2 象限。",
                                "core_claim": "A 线最值得先做，B 线可跟，C 线短期不宜投入主资源。",
                            },
                            {
                                "slide": 7,
                                "role": "机制框架",
                                "title": "影像/放疗设备液冷最值得优先深挖，因为技术适配与采购链条都更容易被验证",
                                "brief": "需要一个中心框架串联技术匹配、公开证据、采购链、关键角色和验证路径。",
                                "core_claim": "A 线优势不仅在技术上更匹配，还在于可以更快找到真正做泵选型的人。",
                            },
                            {
                                "slide": 8,
                                "role": "竞争格局",
                                "title": "在设备液冷场景中，离心泵仍是通用主流，三螺杆只在特定稳定性需求下体现相对优势",
                                "brief": "说明液冷场景下三螺杆与现有主流方案的真实关系，需要有格局图和边界判断。",
                                "core_claim": "不应把三螺杆包装成液冷通用解，而应明确其高稳定、低脉动和特定工况价值。",
                            },
                            {
                                "slide": 9,
                                "role": "替代方案对照",
                                "title": "制药/生物制药输送是可关注的新兴方向，但当前仍需与多类成熟卫生级泵竞争",
                                "brief": "列出现有主流泵型、各自占位以及卫生级三螺杆的真实验证重点。",
                                "core_claim": "卫生级三螺杆更像新进入者，不是现成主流答案。",
                            },
                            {
                                "slide": 10,
                                "role": "公司地图",
                                "title": "在联系专家前，应先从冷却系统商、热管理方案商与泵供应商三类入口公司建立地图",
                                "brief": "给团队一个可直接展开案头检索和触达的入口公司地图，不要只做采购决策备忘录。",
                                "core_claim": "公司清单的价值不在于全，而在于帮助判断谁接近真实选型逻辑。",
                            },
                            {
                                "slide": 11,
                                "role": "专家画像",
                                "title": "真正值得访谈的不是医疗三螺杆泵专家，而是热管理、泵应用与制药工艺交叉点上的角色",
                                "brief": "重构专家画像与检索方式，直接服务后续访谈执行，应明确角色类型、为何要问、以及怎么找。",
                                "core_claim": "以场景加岗位职能搜人，比产品名加行业名搜人更有效。",
                            },
                            {
                                "slide": 12,
                                "role": "行动路线",
                                "title": "第一阶段应先验证 A 线真实采购链与选型逻辑，再决定是否向 B 线扩展",
                                "brief": "按阶段推进验证动作、专家访谈和输出物，形成清晰路线图。",
                                "core_claim": "先证实采购链和选型原因，比先估一个总市场更重要。",
                            },
                            {
                                "slide": 13,
                                "role": "总结建议",
                                "title": "本专题当前最重要的不是先算总市场，而是先确认哪些场景真的会选这种泵",
                                "brief": "以高层结论收束整个扫盲 deck，回到优先级、访谈规则和后续动作。",
                                "core_claim": "先完成场景验证和专家访谈，再进入量化市场与竞争格局深挖，才是正确研究顺序。",
                            },
                        ]
                    },
                    ensure_ascii=False,
                ),
                encoding="utf-8",
            )

            plan = paopao_run.select_prompt_plan(task_dir, expected=13, topic="屏蔽式三螺杆泵医疗领域扫盲与访谈准备简报")
            chosen = [slide["selected_template"] for slide in plan["slides"]]

            self.assertEqual(
                chosen,
                [
                    "17A_cover_title_statement.md",
                    "17B_agenda_pathway_overview.md",
                    "07A_executive_summary_scr.md",
                    "12A_definition_classification_pyramid.md",
                    "01F_dual_column_comparison.md",
                    "05D_application_priority_cards.md",
                    "19A_center_framework_satellite.md",
                    "05B_landscape_zone_grid.md",
                    "04C_comparison_table_with_summary.md",
                    "16B_company_entry_map.md",
                    "16C_expert_role_map.md",
                    "09A_recommendation_roadmap.md",
                    "05A_pain_point_cards.md",
                ],
            )
            self.assertEqual(plan["slides"][11]["shared_components"], ["C03", "C06"])


if __name__ == "__main__":
    unittest.main()
