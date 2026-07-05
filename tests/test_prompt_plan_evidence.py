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


if __name__ == "__main__":
    unittest.main()
