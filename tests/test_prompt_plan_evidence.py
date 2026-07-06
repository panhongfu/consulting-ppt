import contextlib
import importlib.util
import io
import json
import subprocess
import shutil
import sys
import tempfile
import textwrap
import unittest
from pathlib import Path

from pptx import Presentation


ROOT = Path(__file__).resolve().parents[1]
RUNNER = ROOT / "scripts" / "paopao_run.py"
sys.path.insert(0, str(ROOT / "scripts"))

spec = importlib.util.spec_from_file_location("paopao_run_for_tests", RUNNER)
assert spec and spec.loader
paopao_run = importlib.util.module_from_spec(spec)
spec.loader.exec_module(paopao_run)


class PromptPlanEvidenceTests(unittest.TestCase):
    def _materialize_krohne_ten_page_fixture(self, task_dir: Path) -> None:
        fixture_root = ROOT / "test_cases" / "krohne_expert_interview" / "longdeck_10p"
        analysis_dir = task_dir / "analysis"
        analysis_dir.mkdir(parents=True, exist_ok=True)
        shutil.copy2(fixture_root / "analysis" / "slide_story.json", analysis_dir / "slide_story.json")
        shutil.copy2(fixture_root / "analysis" / "analysis_report.md", analysis_dir / "analysis_report.md")
        shutil.copy2(fixture_root / "analysis" / "prompt_selection_audit.md", analysis_dir / "prompt_selection_audit.md")
        (task_dir / "paopao_task.json").write_text(
            json.dumps(
                {
                    "task_name": "krohne-10p-temp",
                    "page_count": 10,
                    "language": "zh",
                    "pipeline_mode": "direct_pptx",
                    "status": "initialized",
                    "source_files": ["source/科隆(KROHNE)电磁流量计专家访谈纪要.docx"],
                },
                ensure_ascii=False,
                indent=2,
            ),
            encoding="utf-8",
        )

    def _materialize_medical_longdeck_fixture(self, task_dir: Path) -> None:
        fixture = ROOT / "test_cases" / "medical_pump_longdeck" / "analysis" / "slide_story.json"
        analysis_dir = task_dir / "analysis"
        analysis_dir.mkdir(parents=True, exist_ok=True)
        shutil.copy2(fixture, analysis_dir / "slide_story.json")

        (task_dir / "paopao_task.json").write_text(
            json.dumps(
                {
                    "task_name": "medical-pump-longdeck-temp",
                    "page_count": 13,
                    "language": "zh",
                    "pipeline_mode": "direct_pptx",
                    "status": "initialized",
                },
                ensure_ascii=False,
                indent=2,
            ),
            encoding="utf-8",
        )
        (analysis_dir / "analysis_report.md").write_text(
            textwrap.dedent(
                """
                ## 一、完整阅读
                - 已完整阅读并重构这份 13 页长 deck benchmark 的逐页故事，用于验证研究型咨询 deck 的页型选择与施工单锁定能力。
                - 本轮重点不是复写全部外部市场研究，而是验证本地产线对封面、目录、执行摘要、定义拆解、应用优先级、竞争格局、入口公司地图、专家画像与行动路线的处理能力。

                ## 二、证据地图
                - 封面和目录页要界定“扫盲 + 访谈准备”语境，避免误读成终局市场测算。
                - 中段要覆盖定义拆解、双线对比、三条应用线优先级、A 线框架、液冷格局与替代泵对照。
                - 后段要覆盖入口公司地图、专家画像、行动路线与总结建议。
                - 共享组件尤其关键：框架页需要判断栏与底部收束，公司/专家页需要可执行分组，路线页需要决策框。

                ## 三、核心判断
                - 这套 benchmark 的价值在于验证整套研究 deck 的节奏是否完整，而不是只验证单页分析是否能选中。
                - 如果没有封面、目录、应用优先级、公司地图和专家画像，长 deck 会像分析碎片，不像可交付咨询稿。
                - 因此 build packet 必须把页面骨架和共享组件一起锁定，不能只给一个模板名就结束。

                ## 四、逐页证据规划
                ### 第 1 页：封面
                应包含的证据：
                - 扫盲简报
                - 访谈准备
                - 内部使用
                ### 第 2 页：目录
                应包含的证据：
                - 范围界定
                - 技术拆解
                - 场景判断
                - 竞争替代
                - 访谈落地
                ### 第 3 页：执行摘要
                应包含的证据：
                - 影像液冷优先
                - 制药输送可跟踪
                - 患者液路暂缓
                ### 第 4 页：定义分类
                应包含的证据：
                - 三螺杆解决稳定输送
                - 屏蔽式解决无动密封
                - 二者叠加形成研究对象
                ### 第 5 页：方案对比
                应包含的证据：
                - 设备液冷
                - 制药输送
                - 采购方差异
                - 认证门槛差异
                ### 第 6 页：应用场景扫描
                应包含的证据：
                - A 线优先
                - B 线跟踪
                - C 线暂缓
                ### 第 7 页：机制框架
                应包含的证据：
                - 技术适配
                - 公开证据
                - 采购链角色
                - 验证路径
                ### 第 8 页：竞争格局
                应包含的证据：
                - 离心泵主流
                - 三螺杆边界
                - 进口品牌主导
                ### 第 9 页：替代方案对照
                应包含的证据：
                - 主流泵型地图
                - 卫生级泵竞争
                - 切换价值验证
                ### 第 10 页：公司地图
                应包含的证据：
                - 冷却系统商
                - 热管理方案商
                - 泵供应商
                ### 第 11 页：专家画像
                应包含的证据：
                - 热管理角色
                - 泵应用角色
                - 制药工艺角色
                - 怎么找人
                ### 第 12 页：行动路线
                应包含的证据：
                - 第一阶段验证 A 线
                - 第二阶段评估 B 线
                - 输出物和访谈路径
                ### 第 13 页：总结建议
                应包含的证据：
                - 先验证场景
                - 再做量化深挖
                - 统一研究口径

                ## 五、限制与边界
                - 这是 benchmark task，用来验证页型路由与 build packet 质量，不等于已经完成最终研究稿。
                - 当前不引入外部新增数据，因此不对市场规模和客户切换比例做定量承诺。
                - 本轮重点是长 deck 的结构完整性、共享组件穿透和施工单可执行性，而不是最终视觉润色。
                """
            ).strip()
            + "\n",
            encoding="utf-8",
        )
        (analysis_dir / "prompt_selection_audit.md").write_text(
            textwrap.dedent(
                """
                # 提示模板选择审计

                本轮针对 13 页研究型咨询稿做页型路由与施工单锁定验证。判断标准不是“哪一页最好看”，而是整套 deck 是否具备完整的咨询研究节奏，且每页是否把最关键的结构约束和共享组件一并锁定到后续施工单中。

                这套材料的第一页和第二页承担开场与导航职责，因此必须有清晰的封面和目录骨架；如果直接用分析页替代，整套 deck 的阅读门槛会显著升高。第三页执行摘要需要先给出优先级结论，第四页定义页用于统一术语，第五至第九页负责主体分析，包括两条主线对比、三条应用线优先级、A 线框架、液冷竞争格局和替代泵对照。第十至第十二页进一步转入执行落地，包括入口公司地图、专家画像和行动路线。最后一页再用总结建议收束统一口径。

                这意味着本轮的页型选择不能只看单页关键词匹配，还要看整套 deck 是否像一套完整研究稿。封面和目录解决进入问题，执行摘要解决结论先行，定义和对比页解决范围与结构问题，中段框架页和格局页解决论证密度，后段公司地图、专家画像和行动路线解决可执行性。如果这些角色错位，长 deck 虽然可能单页还能看，但整体上会失去咨询交付感。

                共享组件是本轮的第二个检查重点。框架页需要判断栏、逻辑带和底部收束；公司地图和专家画像页需要结构化分组而不是简单罗列；行动路线页需要决策框和底部结论带。如果这些组件只停留在 prompt catalog 元数据里，而没有进入 direct build packet，那么 build 阶段仍然可能把页面做成稀疏的普通信息卡，而不是紧凑的咨询页。

                因此，本轮审计结论是：页型选择必须同时服务于长 deck 节奏完整性和 build 约束可执行性。页面不是随机挑选，而是围绕阅读路径、论证骨架、共享组件和后续施工单的可复现性进行选择。只有这样，这个 benchmark 才能真正用来比较后续迭代是否让产线更像一个可交付的自动咨询 PPT 系统。
                """
            ).strip()
            + "\n",
            encoding="utf-8",
        )

    def test_prepare_direct_build_packets_for_krohne_ten_page_fixture(self) -> None:
        with tempfile.TemporaryDirectory(prefix="paopao-krohne-10p-packets-") as tmp:
            task_dir = Path(tmp)
            self._materialize_krohne_ten_page_fixture(task_dir)

            with contextlib.redirect_stdout(io.StringIO()):
                plan_result = paopao_run.cmd_plan_prompts(
                    type("Args", (), {"task_dir": str(task_dir), "pages": 10, "topic": "科隆电磁流量计专家访谈纪要"})()
                )
            self.assertEqual(plan_result, 0)

            plan = json.loads((task_dir / "analysis" / "prompt_selection_plan.json").read_text(encoding="utf-8"))
            self.assertEqual(len(plan["slides"]), 10)
            self.assertEqual(plan["slides"][7]["selected_template"], "14G_single_chart_insight_rail.md")
            self.assertEqual(plan["slides"][8]["selected_template"], "05B_landscape_zone_grid.md")

            with contextlib.redirect_stdout(io.StringIO()):
                packet_result = paopao_run.cmd_prepare_direct_build_packets(
                    type("Args", (), {"task_dir": str(task_dir)})()
                )
            self.assertEqual(packet_result, 0)

            manifest = json.loads((task_dir / "qa" / "direct_build_prompt_manifest.json").read_text(encoding="utf-8"))
            self.assertEqual(manifest["expected_pages"], 10)
            self.assertEqual(len(manifest["slides"]), 10)
            self.assertEqual(manifest["slides"][7]["selected_template"], "14G_single_chart_insight_rail.md")
            self.assertEqual(manifest["slides"][8]["selected_template"], "05B_landscape_zone_grid.md")

    def test_scaffold_direct_build_script_for_krohne_ten_page_fixture(self) -> None:
        with tempfile.TemporaryDirectory(prefix="paopao-krohne-10p-scaffold-") as tmp:
            task_dir = Path(tmp)
            self._materialize_krohne_ten_page_fixture(task_dir)

            with contextlib.redirect_stdout(io.StringIO()):
                paopao_run.cmd_plan_prompts(
                    type("Args", (), {"task_dir": str(task_dir), "pages": 10, "topic": "科隆电磁流量计专家访谈纪要"})()
                )
                paopao_run.cmd_prepare_direct_build_packets(
                    type("Args", (), {"task_dir": str(task_dir)})()
                )

            scaffold = subprocess.run(
                [
                    "python3",
                    str(RUNNER),
                    "scaffold-direct-build-script",
                    "--task-dir",
                    str(task_dir),
                    "--force",
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(scaffold.returncode, 0, msg=f"{scaffold.stdout}\n{scaffold.stderr}")

            script = (task_dir / "build_deck.py").read_text(encoding="utf-8")
            self.assertIn("def slide_10(", script)
            self.assertIn("direct_build_packet_10.md", script)
            self.assertIn("render_user_reference_04_landscape_zones_page(", script)

    def test_scaffolded_build_script_can_render_krohne_ten_page_fixture(self) -> None:
        with tempfile.TemporaryDirectory(prefix="paopao-krohne-10p-build-") as tmp:
            task_dir = Path(tmp)
            self._materialize_krohne_ten_page_fixture(task_dir)

            with contextlib.redirect_stdout(io.StringIO()):
                plan_result = paopao_run.cmd_plan_prompts(
                    type("Args", (), {"task_dir": str(task_dir), "pages": 10, "topic": "科隆电磁流量计专家访谈纪要"})()
                )
                self.assertEqual(plan_result, 0)
                packet_result = paopao_run.cmd_prepare_direct_build_packets(
                    type("Args", (), {"task_dir": str(task_dir)})()
                )
                self.assertEqual(packet_result, 0)

            scaffold = subprocess.run(
                [
                    "python3",
                    str(RUNNER),
                    "scaffold-direct-build-script",
                    "--task-dir",
                    str(task_dir),
                    "--force",
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(scaffold.returncode, 0, msg=f"{scaffold.stdout}\n{scaffold.stderr}")

            built = subprocess.run(
                ["python3", str(task_dir / "build_deck.py")],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(built.returncode, 0, msg=f"{built.stdout}\n{built.stderr}")
            self.assertTrue((task_dir / "pptx" / "deck.pptx").exists())

    def test_krohne_ten_page_channel_application_and_opportunity_pages_use_source_driven_text(self) -> None:
        with tempfile.TemporaryDirectory(prefix="paopao-krohne-10p-semantic-") as tmp:
            task_dir = Path(tmp)
            self._materialize_krohne_ten_page_fixture(task_dir)

            with contextlib.redirect_stdout(io.StringIO()):
                plan_result = paopao_run.cmd_plan_prompts(
                    type("Args", (), {"task_dir": str(task_dir), "pages": 10, "topic": "科隆电磁流量计专家访谈纪要"})()
                )
                self.assertEqual(plan_result, 0)
                packet_result = paopao_run.cmd_prepare_direct_build_packets(
                    type("Args", (), {"task_dir": str(task_dir)})()
                )
                self.assertEqual(packet_result, 0)

            scaffold = subprocess.run(
                [
                    "python3",
                    str(RUNNER),
                    "scaffold-direct-build-script",
                    "--task-dir",
                    str(task_dir),
                    "--force",
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(scaffold.returncode, 0, msg=f"{scaffold.stdout}\n{scaffold.stderr}")

            built = subprocess.run(
                ["python3", str(task_dir / "build_deck.py")],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(built.returncode, 0, msg=f"{built.stdout}\n{built.stderr}")

            prs = Presentation(str(task_dir / "pptx" / "deck.pptx"))
            slide6_text = "\n".join(
                " ".join(shape.text.split())
                for shape in prs.slides[5].shapes
                if getattr(shape, "has_text_frame", False) and shape.text.strip()
            )
            slide7_text = "\n".join(
                " ".join(shape.text.split())
                for shape in prs.slides[6].shapes
                if getattr(shape, "has_text_frame", False) and shape.text.strip()
            )
            slide8_text = "\n".join(
                " ".join(shape.text.split())
                for shape in prs.slides[7].shapes
                if getattr(shape, "has_text_frame", False) and shape.text.strip()
            )

            self.assertIn("内外销售五五开", slide6_text)
            self.assertIn("项目授权", slide6_text)
            self.assertIn("片区销售维护", slide6_text)
            self.assertNotIn("real estate", slide6_text.lower())

            self.assertIn("船舶", slide7_text)
            self.assertIn("数据中心", slide7_text)
            self.assertIn("石化", slide7_text)
            self.assertNotIn("人类简史", slide7_text)

            self.assertIn("DN150-DN700", slide8_text)
            self.assertIn("2000 系列", slide8_text)
            self.assertIn("两三千万级收入", slide8_text)
            self.assertIn("两亿元级市场讨论", slide8_text)
            self.assertIn("为什么克制", slide8_text)
            self.assertIn("真实项目案例", slide8_text)
            self.assertNotIn("判断1", slide8_text)
            self.assertNotIn("关键判断", slide8_text)
            self.assertNotIn("来源：锁定构建包与源材料分析。", slide8_text)
            self.assertNotIn("real estate", slide8_text.lower())

    def test_krohne_ten_page_overview_page_does_not_leak_coffee_reference_text(self) -> None:
        with tempfile.TemporaryDirectory(prefix="paopao-krohne-10p-overview-") as tmp:
            task_dir = Path(tmp)
            self._materialize_krohne_ten_page_fixture(task_dir)

            with contextlib.redirect_stdout(io.StringIO()):
                plan_result = paopao_run.cmd_plan_prompts(
                    type("Args", (), {"task_dir": str(task_dir), "pages": 10, "topic": "科隆电磁流量计专家访谈纪要"})()
                )
                self.assertEqual(plan_result, 0)
                packet_result = paopao_run.cmd_prepare_direct_build_packets(
                    type("Args", (), {"task_dir": str(task_dir)})()
                )
                self.assertEqual(packet_result, 0)

            scaffold = subprocess.run(
                [
                    "python3",
                    str(RUNNER),
                    "scaffold-direct-build-script",
                    "--task-dir",
                    str(task_dir),
                    "--force",
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(scaffold.returncode, 0, msg=f"{scaffold.stdout}\n{scaffold.stderr}")

            built = subprocess.run(
                ["python3", str(task_dir / "build_deck.py")],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(built.returncode, 0, msg=f"{built.stdout}\n{built.stderr}")

            prs = Presentation(str(task_dir / "pptx" / "deck.pptx"))
            slide1_text = "\n".join(
                " ".join(shape.text.split())
                for shape in prs.slides[0].shapes
                if getattr(shape, "has_text_frame", False) and shape.text.strip()
            )

            self.assertIn("14 亿元营收", slide1_text)
            self.assertIn("7-8 亿电磁业务", slide1_text)
            self.assertIn("船舶 / 数据中心", slide1_text)
            self.assertNotIn("中国咖啡", slide1_text)
            self.assertNotIn("现磨占比", slide1_text)
            self.assertNotIn("客单价降至26元", slide1_text)

    def test_krohne_ten_page_required_shared_components_are_detectable(self) -> None:
        with tempfile.TemporaryDirectory(prefix="paopao-krohne-10p-shared-") as tmp:
            task_dir = Path(tmp)
            self._materialize_krohne_ten_page_fixture(task_dir)

            with contextlib.redirect_stdout(io.StringIO()):
                plan_result = paopao_run.cmd_plan_prompts(
                    type("Args", (), {"task_dir": str(task_dir), "pages": 10, "topic": "科隆电磁流量计专家访谈纪要"})()
                )
                self.assertEqual(plan_result, 0)
                packet_result = paopao_run.cmd_prepare_direct_build_packets(
                    type("Args", (), {"task_dir": str(task_dir)})()
                )
                self.assertEqual(packet_result, 0)

            scaffold = subprocess.run(
                [
                    "python3",
                    str(RUNNER),
                    "scaffold-direct-build-script",
                    "--task-dir",
                    str(task_dir),
                    "--force",
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(scaffold.returncode, 0, msg=f"{scaffold.stdout}\n{scaffold.stderr}")

            built = subprocess.run(
                ["python3", str(task_dir / "build_deck.py")],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(built.returncode, 0, msg=f"{built.stdout}\n{built.stderr}")

            issues: list[str] = []
            report = paopao_run.check_pptx_required_shared_components(
                task_dir,
                task_dir / "pptx" / "deck.pptx",
                issues,
            )

            self.assertTrue(report["ok"], msg=f"{issues}\n{json.dumps(report, ensure_ascii=False, indent=2)}")
            by_slide = {item["slide"]: item for item in report["slides"]}
            self.assertEqual(by_slide[2]["missing"], [])
            self.assertEqual(by_slide[7]["missing"], [])
            self.assertIn("C03", by_slide[2]["present"])
            self.assertIn("C04", by_slide[7]["present"])

    def test_scaffolded_build_script_can_render_medical_longdeck_fixture(self) -> None:
        with tempfile.TemporaryDirectory(prefix="paopao-medical-longdeck-build-") as tmp:
            task_dir = Path(tmp)
            self._materialize_medical_longdeck_fixture(task_dir)

            plan = paopao_run.select_prompt_plan(
                task_dir,
                expected=13,
                topic="屏蔽式三螺杆泵医疗领域扫盲与访谈准备简报",
            )
            ((task_dir / "analysis") / "prompt_selection_plan.json").write_text(
                json.dumps(plan, ensure_ascii=False, indent=2),
                encoding="utf-8",
            )

            with contextlib.redirect_stdout(io.StringIO()):
                packet_result = paopao_run.cmd_prepare_direct_build_packets(
                    type("Args", (), {"task_dir": str(task_dir)})()
                )
                self.assertEqual(packet_result, 0)

            scaffold = subprocess.run(
                [
                    "python3",
                    str(RUNNER),
                    "scaffold-direct-build-script",
                    "--task-dir",
                    str(task_dir),
                    "--force",
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(scaffold.returncode, 0, msg=f"{scaffold.stdout}\n{scaffold.stderr}")

            built = subprocess.run(
                ["python3", str(task_dir / "build_deck.py")],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(built.returncode, 0, msg=f"{built.stdout}\n{built.stderr}")
            self.assertTrue((task_dir / "pptx" / "deck.pptx").exists())

    def test_center_framework_renderer_uses_payload_instead_of_krohne_fixed_terms(self) -> None:
        with tempfile.TemporaryDirectory(prefix="paopao-center-framework-generic-") as tmp:
            task_dir = Path(tmp)
            analysis_dir = task_dir / "analysis"
            analysis_dir.mkdir(parents=True, exist_ok=True)

            (task_dir / "paopao_task.json").write_text(
                json.dumps(
                    {
                        "task_name": "center-framework-generic",
                        "page_count": 1,
                        "language": "zh",
                        "pipeline_mode": "direct_pptx",
                        "status": "initialized",
                    },
                    ensure_ascii=False,
                    indent=2,
                ),
                encoding="utf-8",
            )
            (analysis_dir / "analysis_report.md").write_text(
                textwrap.dedent(
                    """
                    ## 一、完整阅读
                    - 本页用于验证中心框架页是否真正吃 payload，而不是继续泄露 benchmark 专用语义。

                    ## 二、证据地图
                    - 技术适配
                    - 公开线索
                    - 采购链角色
                    - 验证路径

                    ## 三、核心判断
                    - 真正的优先级判断应由中心框架串联技术、证据、角色与动作，而不是套固定行业残留。

                    ## 四、逐页证据规划
                    ### 第 1 页：机制框架
                    应包含的证据：
                    - 技术适配
                    - 公开线索
                    - 采购链角色
                    - 验证路径

                    ## 五、限制与边界
                    - 本页用于验证页型泛化能力，不用于证明任何行业结论。
                    """
                ).strip()
                + "\n",
                encoding="utf-8",
            )
            (analysis_dir / "slide_story.json").write_text(
                json.dumps(
                    {
                        "slides": [
                            {
                                "slide": 1,
                                "role": "机制框架",
                                "title": "影像设备液冷方向更值得优先深挖，因为技术适配与采购链条都更容易被验证",
                                "brief": "需要一个中心框架串联技术适配、公开线索、采购链角色与验证路径，不适合退化成固定行业模板。",
                                "core_claim": "真正决定优先级的不是单点技术可行，而是中心验证框架能否把技术、角色和动作串起来。",
                                "evidence": ["技术适配", "公开线索", "采购链角色", "验证路径"],
                            }
                        ]
                    },
                    ensure_ascii=False,
                    indent=2,
                ),
                encoding="utf-8",
            )
            (analysis_dir / "prompt_selection_audit.md").write_text(
                textwrap.dedent(
                    """
                    本页的审计重点不是判断一页是否“好看”，而是验证中心框架页是否真正成为通用 native 页型。

                    之所以选择 `19A_center_framework_satellite.md`，是因为这页的核心任务并不是讲时间顺序，也不是左右对比，而是要用一个中心框架把技术适配、公开线索、采购链角色与验证路径串成同一套判断结构。若仍沿用 benchmark 专用正文，这页就会退化成“借壳模板 + 固定行业话术”，无法服务其他研究任务。

                    因此本页必须验证三件事：第一，中心框架区是否承载当前页的真实判断，而不是残留旧 benchmark 命题；第二，外围卫星模块是否跟随当前 evidence 变化；第三，判断栏、逻辑带和底部收束是否仍然保留咨询页应有的结构密度。

                    如果选成三列支柱页，页面会变成并列列点，读者抓不到“一个中心机制如何带动多个判断维度”；如果选成流程页，又会错误强调时间顺序，而弱化“框架 + 卫星解释”的关系。因此，中心框架页是最贴近这类研究判断的结构：中间负责承载总判断，外围负责补机制、证据、角色和执行动作，右侧判断栏负责把经营语言收束出来，底部带负责把页面压成一句真正可交付的结论。

                    本页还承担一个方法论验证任务：过去这个 renderer 虽然已经摆脱了原始参考页的公开示例行业，但它仍然绑定过单一 benchmark 的固定业务语言。现在需要确认它已经能被新的 payload 驱动，也就是当 story 换成“技术适配 / 公开线索 / 采购链角色 / 验证路径”时，页面正文必须跟着变化，不能再自动冒出“船舶 / 石化 / 数据中心 / 当前资源排序”之类只属于旧任务的表达。只有通过这一步，后续我们把它复用到别的咨询研究页时，才不会再出现“骨架能复用、正文却借壳”的问题。
                    """
                ).strip()
                + "\n",
                encoding="utf-8",
            )
            with contextlib.redirect_stdout(io.StringIO()):
                plan_result = paopao_run.cmd_plan_prompts(
                    type("Args", (), {"task_dir": str(task_dir), "pages": 1, "topic": "中心框架页泛化验证"})()
                )
                self.assertEqual(plan_result, 0)
                packet_result = paopao_run.cmd_prepare_direct_build_packets(
                    type("Args", (), {"task_dir": str(task_dir)})()
                )
                self.assertEqual(packet_result, 0)

            scaffold = subprocess.run(
                [
                    "python3",
                    str(RUNNER),
                    "scaffold-direct-build-script",
                    "--task-dir",
                    str(task_dir),
                    "--force",
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(scaffold.returncode, 0, msg=f"{scaffold.stdout}\n{scaffold.stderr}")

            built = subprocess.run(
                ["python3", str(task_dir / "build_deck.py")],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(built.returncode, 0, msg=f"{built.stdout}\n{built.stderr}")

            prs = Presentation(str(task_dir / "pptx" / "deck.pptx"))
            slide_text = "\n".join(
                " ".join(shape.text.split())
                for shape in prs.slides[0].shapes
                if getattr(shape, "has_text_frame", False) and shape.text.strip()
            )

            self.assertIn("技术适配", slide_text)
            self.assertIn("公开线索", slide_text)
            self.assertIn("采购链角色", slide_text)
            self.assertIn("验证路径", slide_text)
            self.assertNotIn("船舶", slide_text)
            self.assertNotIn("石化", slide_text)
            self.assertNotIn("数据中心", slide_text)
            self.assertNotIn("当前资源排序", slide_text)

    def test_medical_longdeck_cover_and_agenda_keep_native_exhibit_objects(self) -> None:
        with tempfile.TemporaryDirectory(prefix="paopao-medical-longdeck-coverqa-") as tmp:
            task_dir = Path(tmp)
            self._materialize_medical_longdeck_fixture(task_dir)

            plan = paopao_run.select_prompt_plan(
                task_dir,
                expected=13,
                topic="屏蔽式三螺杆泵医疗领域扫盲与访谈准备简报",
            )
            ((task_dir / "analysis") / "prompt_selection_plan.json").write_text(
                json.dumps(plan, ensure_ascii=False, indent=2),
                encoding="utf-8",
            )

            with contextlib.redirect_stdout(io.StringIO()):
                packet_result = paopao_run.cmd_prepare_direct_build_packets(
                    type("Args", (), {"task_dir": str(task_dir)})()
                )
                self.assertEqual(packet_result, 0)

            scaffold = subprocess.run(
                [
                    "python3",
                    str(RUNNER),
                    "scaffold-direct-build-script",
                    "--task-dir",
                    str(task_dir),
                    "--force",
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(scaffold.returncode, 0, msg=f"{scaffold.stdout}\n{scaffold.stderr}")

            built = subprocess.run(
                ["python3", str(task_dir / "build_deck.py")],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(built.returncode, 0, msg=f"{built.stdout}\n{built.stderr}")

            prs = Presentation(str(task_dir / "pptx" / "deck.pptx"))
            cover_objects = sum(
                1 for shape in prs.slides[0].shapes
                if getattr(shape, "has_chart", False) or getattr(shape, "has_table", False)
            )
            agenda_objects = sum(
                1 for shape in prs.slides[1].shapes
                if getattr(shape, "has_chart", False) or getattr(shape, "has_table", False)
            )

            self.assertGreaterEqual(cover_objects, 1, msg=f"cover native objects={cover_objects}")
            self.assertGreaterEqual(agenda_objects, 1, msg=f"agenda native objects={agenda_objects}")

    def test_medical_longdeck_application_priority_slide_keeps_native_exhibit_objects(self) -> None:
        with tempfile.TemporaryDirectory(prefix="paopao-medical-longdeck-priorityqa-") as tmp:
            task_dir = Path(tmp)
            self._materialize_medical_longdeck_fixture(task_dir)

            plan = paopao_run.select_prompt_plan(
                task_dir,
                expected=13,
                topic="屏蔽式三螺杆泵医疗领域扫盲与访谈准备简报",
            )
            ((task_dir / "analysis") / "prompt_selection_plan.json").write_text(
                json.dumps(plan, ensure_ascii=False, indent=2),
                encoding="utf-8",
            )

            with contextlib.redirect_stdout(io.StringIO()):
                packet_result = paopao_run.cmd_prepare_direct_build_packets(
                    type("Args", (), {"task_dir": str(task_dir)})()
                )
                self.assertEqual(packet_result, 0)

            scaffold = subprocess.run(
                [
                    "python3",
                    str(RUNNER),
                    "scaffold-direct-build-script",
                    "--task-dir",
                    str(task_dir),
                    "--force",
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(scaffold.returncode, 0, msg=f"{scaffold.stdout}\n{scaffold.stderr}")

            built = subprocess.run(
                ["python3", str(task_dir / "build_deck.py")],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(built.returncode, 0, msg=f"{built.stdout}\n{built.stderr}")

            prs = Presentation(str(task_dir / "pptx" / "deck.pptx"))
            priority_objects = sum(
                1 for shape in prs.slides[5].shapes
                if getattr(shape, "has_chart", False) or getattr(shape, "has_table", False)
            )

            self.assertGreaterEqual(priority_objects, 1, msg=f"slide6 native objects={priority_objects}")

    def test_medical_longdeck_center_framework_slide_preserves_native_decision_rail(self) -> None:
        with tempfile.TemporaryDirectory(prefix="paopao-medical-longdeck-centerrail-") as tmp:
            task_dir = Path(tmp)
            self._materialize_medical_longdeck_fixture(task_dir)

            plan = paopao_run.select_prompt_plan(
                task_dir,
                expected=13,
                topic="屏蔽式三螺杆泵医疗领域扫盲与访谈准备简报",
            )
            ((task_dir / "analysis") / "prompt_selection_plan.json").write_text(
                json.dumps(plan, ensure_ascii=False, indent=2),
                encoding="utf-8",
            )

            with contextlib.redirect_stdout(io.StringIO()):
                packet_result = paopao_run.cmd_prepare_direct_build_packets(
                    type("Args", (), {"task_dir": str(task_dir)})()
                )
                self.assertEqual(packet_result, 0)

            scaffold = subprocess.run(
                [
                    "python3",
                    str(RUNNER),
                    "scaffold-direct-build-script",
                    "--task-dir",
                    str(task_dir),
                    "--force",
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(scaffold.returncode, 0, msg=f"{scaffold.stdout}\n{scaffold.stderr}")

            built = subprocess.run(
                ["python3", str(task_dir / "build_deck.py")],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(built.returncode, 0, msg=f"{built.stdout}\n{built.stderr}")

            prs = Presentation(str(task_dir / "pptx" / "deck.pptx"))
            slide = prs.slides[6]
            slide_text_parts = []
            for shape in slide.shapes:
                if getattr(shape, "has_text_frame", False) and shape.text.strip():
                    slide_text_parts.append(" ".join(shape.text.split()))
                if getattr(shape, "has_table", False):
                    for row in shape.table.rows:
                        for cell in row.cells:
                            text = " ".join(cell.text.split())
                            if text:
                                slide_text_parts.append(text)
            slide_text = "\n".join(slide_text_parts)
            detected = paopao_run.detect_shared_components_on_slide(slide, prs.slide_width, prs.slide_height)

            self.assertIn("中心判断", slide_text)
            self.assertIn("最该先做", slide_text)
            self.assertIn("执行提醒", slide_text)
            self.assertNotIn("要点1", slide_text)
            self.assertNotIn("证据1", slide_text)
            self.assertTrue(detected["C02"], msg=f"shared_components={detected}\n{slide_text}")

    def test_medical_longdeck_cover_agenda_and_priority_pages_use_source_driven_text(self) -> None:
        with tempfile.TemporaryDirectory(prefix="paopao-medical-longdeck-semantic-") as tmp:
            task_dir = Path(tmp)
            self._materialize_medical_longdeck_fixture(task_dir)

            plan = paopao_run.select_prompt_plan(
                task_dir,
                expected=13,
                topic="屏蔽式三螺杆泵医疗领域扫盲与访谈准备简报",
            )
            ((task_dir / "analysis") / "prompt_selection_plan.json").write_text(
                json.dumps(plan, ensure_ascii=False, indent=2),
                encoding="utf-8",
            )

            with contextlib.redirect_stdout(io.StringIO()):
                packet_result = paopao_run.cmd_prepare_direct_build_packets(
                    type("Args", (), {"task_dir": str(task_dir)})()
                )
                self.assertEqual(packet_result, 0)

            scaffold = subprocess.run(
                [
                    "python3",
                    str(RUNNER),
                    "scaffold-direct-build-script",
                    "--task-dir",
                    str(task_dir),
                    "--force",
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(scaffold.returncode, 0, msg=f"{scaffold.stdout}\n{scaffold.stderr}")

            built = subprocess.run(
                ["python3", str(task_dir / "build_deck.py")],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(built.returncode, 0, msg=f"{built.stdout}\n{built.stderr}")

            prs = Presentation(str(task_dir / "pptx" / "deck.pptx"))
            slide1_text = "\n".join(
                " ".join(shape.text.split())
                for shape in prs.slides[0].shapes
                if getattr(shape, "has_text_frame", False) and shape.text.strip()
            )
            slide2_text = "\n".join(
                " ".join(shape.text.split())
                for shape in prs.slides[1].shapes
                if getattr(shape, "has_text_frame", False) and shape.text.strip()
            )
            slide3_text = "\n".join(
                " ".join(shape.text.split())
                for shape in prs.slides[2].shapes
                if getattr(shape, "has_text_frame", False) and shape.text.strip()
            )
            slide6_text = "\n".join(
                " ".join(shape.text.split())
                for shape in prs.slides[5].shapes
                if getattr(shape, "has_text_frame", False) and shape.text.strip()
            )

            self.assertIn("扫盲简报", slide1_text)
            self.assertIn("访谈准备", slide1_text)
            self.assertNotIn("Princeton dissertation", slide1_text)
            self.assertNotIn("microeconomic", slide1_text.lower())
            self.assertNotIn("模块1", slide1_text)
            self.assertNotIn("来源：锁定构建包与源材料分析。", slide1_text)

            self.assertIn("范围界定", slide2_text)
            self.assertIn("技术拆解", slide2_text)
            self.assertIn("场景判断", slide2_text)
            self.assertNotIn("中国血脂管理指南", slide2_text)
            self.assertNotIn("模块1", slide2_text)
            self.assertNotIn("来源：锁定构建包与源材料分析。", slide2_text)

            self.assertIn("影像液冷优先", slide3_text)
            self.assertIn("制药输送可跟踪", slide3_text)
            self.assertIn("患者液路暂缓", slide3_text)
            self.assertNotIn("模块1", slide3_text)
            self.assertNotIn("来源：锁定构建包与源材料分析。", slide3_text)

            self.assertIn("A 线优先", slide6_text)
            self.assertIn("B 线跟踪", slide6_text)
            self.assertIn("C 线暂缓", slide6_text)
            self.assertIn("液冷/热管理场景", slide6_text)
            self.assertIn("先做可验证场景，不先做大市场叙事", slide6_text)
            self.assertNotIn("模块1", slide6_text)
            self.assertNotIn("来源材料", slide6_text)
            self.assertNotIn("238家马来西亚科技公司", slide6_text)

    def test_medical_longdeck_definition_and_alternative_pages_use_source_driven_text(self) -> None:
        with tempfile.TemporaryDirectory(prefix="paopao-medical-longdeck-mid-semantic-") as tmp:
            task_dir = Path(tmp)
            self._materialize_medical_longdeck_fixture(task_dir)

            plan = paopao_run.select_prompt_plan(
                task_dir,
                expected=13,
                topic="屏蔽式三螺杆泵医疗领域扫盲与访谈准备简报",
            )
            ((task_dir / "analysis") / "prompt_selection_plan.json").write_text(
                json.dumps(plan, ensure_ascii=False, indent=2),
                encoding="utf-8",
            )

            with contextlib.redirect_stdout(io.StringIO()):
                packet_result = paopao_run.cmd_prepare_direct_build_packets(
                    type("Args", (), {"task_dir": str(task_dir)})()
                )
                self.assertEqual(packet_result, 0)

            scaffold = subprocess.run(
                [
                    "python3",
                    str(RUNNER),
                    "scaffold-direct-build-script",
                    "--task-dir",
                    str(task_dir),
                    "--force",
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(scaffold.returncode, 0, msg=f"{scaffold.stdout}\n{scaffold.stderr}")

            built = subprocess.run(
                ["python3", str(task_dir / "build_deck.py")],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(built.returncode, 0, msg=f"{built.stdout}\n{built.stderr}")

            prs = Presentation(str(task_dir / "pptx" / "deck.pptx"))
            slide4_text = "\n".join(
                " ".join(paopao_run._pptx_shape_text(shape).split())
                for shape in prs.slides[3].shapes
                if paopao_run._pptx_shape_text(shape).strip()
            )
            slide9_text = "\n".join(
                " ".join(paopao_run._pptx_shape_text(shape).split())
                for shape in prs.slides[8].shapes
                if paopao_run._pptx_shape_text(shape).strip()
            )

            self.assertIn("三螺杆解决稳定输送", slide4_text)
            self.assertIn("屏蔽式解决无动密封", slide4_text)
            self.assertIn("不是天然独立赛道", slide4_text)
            self.assertNotIn("模块1", slide4_text)
            self.assertNotIn("说明1", slide4_text)
            self.assertNotIn("支撑本页核心判断", slide4_text)

            self.assertIn("主流泵型地图", slide9_text)
            self.assertIn("卫生级泵竞争", slide9_text)
            self.assertIn("切换价值验证", slide9_text)
            self.assertIn("采购链", slide9_text)
            self.assertIn("制药/生物制药输送是可关注的新兴方向", slide9_text)
            self.assertIn("先看谁在主导，再判断是否存在真实替代窗口", slide9_text)
            self.assertIn("先看谁在主导", slide9_text)
            self.assertIn("不是现成主流答案", slide9_text)
            self.assertGreater(len(slide9_text), 200)
            self.assertNotIn("区块1", slide9_text)
            self.assertNotIn("补充矩阵区块说明", slide9_text)
            self.assertNotIn("补充决策含义", slide9_text)

    def test_medical_longdeck_dual_comparison_page_uses_native_compare_language_without_overlay_leak(self) -> None:
        with tempfile.TemporaryDirectory(prefix="paopao-medical-longdeck-compare-semantic-") as tmp:
            task_dir = Path(tmp)
            self._materialize_medical_longdeck_fixture(task_dir)

            plan = paopao_run.select_prompt_plan(
                task_dir,
                expected=13,
                topic="屏蔽式三螺杆泵医疗领域扫盲与访谈准备简报",
            )
            ((task_dir / "analysis") / "prompt_selection_plan.json").write_text(
                json.dumps(plan, ensure_ascii=False, indent=2),
                encoding="utf-8",
            )

            with contextlib.redirect_stdout(io.StringIO()):
                packet_result = paopao_run.cmd_prepare_direct_build_packets(
                    type("Args", (), {"task_dir": str(task_dir)})()
                )
                self.assertEqual(packet_result, 0)

            scaffold = subprocess.run(
                [
                    "python3",
                    str(RUNNER),
                    "scaffold-direct-build-script",
                    "--task-dir",
                    str(task_dir),
                    "--force",
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(scaffold.returncode, 0, msg=f"{scaffold.stdout}\n{scaffold.stderr}")

            built = subprocess.run(
                ["python3", str(task_dir / "build_deck.py")],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(built.returncode, 0, msg=f"{built.stdout}\n{built.stderr}")

            prs = Presentation(str(task_dir / "pptx" / "deck.pptx"))
            slide5_text = "\n".join(
                " ".join(paopao_run._pptx_shape_text(shape).split())
                for shape in prs.slides[4].shapes
                if paopao_run._pptx_shape_text(shape).strip()
            )

            self.assertIn("设备液冷", slide5_text)
            self.assertIn("制药输送", slide5_text)
            self.assertIn("采购方差异", slide5_text)
            self.assertIn("认证门槛差异", slide5_text)
            self.assertNotIn("区块1", slide5_text)
            self.assertNotIn("决策1", slide5_text)
            self.assertNotIn("市场规模与增长", slide5_text)
            self.assertNotIn("增长驱动解析", slide5_text)
            self.assertNotIn("市场预测", slide5_text)
            self.assertNotIn("品类结构", slide5_text)

            crossing_shapes = []
            for shape in prs.slides[4].shapes:
                top = float(getattr(shape, "top", 0) or 0) / 914400
                bottom = (float(getattr(shape, "top", 0) or 0) + float(getattr(shape, "height", 0) or 0)) / 914400
                if top < 6.60 and bottom > 6.60:
                    crossing_shapes.append((round(top, 2), round(bottom, 2), paopao_run._pptx_shape_text(shape)))
            self.assertEqual(
                crossing_shapes,
                [],
                msg=f"slide 5 content intrudes into bottom chrome band: {crossing_shapes}",
            )

    def test_medical_longdeck_company_expert_and_roadmap_pages_use_source_driven_text(self) -> None:
        with tempfile.TemporaryDirectory(prefix="paopao-medical-longdeck-late-semantic-") as tmp:
            task_dir = Path(tmp)
            self._materialize_medical_longdeck_fixture(task_dir)

            plan = paopao_run.select_prompt_plan(
                task_dir,
                expected=13,
                topic="屏蔽式三螺杆泵医疗领域扫盲与访谈准备简报",
            )
            ((task_dir / "analysis") / "prompt_selection_plan.json").write_text(
                json.dumps(plan, ensure_ascii=False, indent=2),
                encoding="utf-8",
            )

            with contextlib.redirect_stdout(io.StringIO()):
                packet_result = paopao_run.cmd_prepare_direct_build_packets(
                    type("Args", (), {"task_dir": str(task_dir)})()
                )
                self.assertEqual(packet_result, 0)

            scaffold = subprocess.run(
                [
                    "python3",
                    str(RUNNER),
                    "scaffold-direct-build-script",
                    "--task-dir",
                    str(task_dir),
                    "--force",
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(scaffold.returncode, 0, msg=f"{scaffold.stdout}\n{scaffold.stderr}")

            built = subprocess.run(
                ["python3", str(task_dir / "build_deck.py")],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(built.returncode, 0, msg=f"{built.stdout}\n{built.stderr}")

            prs = Presentation(str(task_dir / "pptx" / "deck.pptx"))
            slide10_text = "\n".join(
                " ".join(paopao_run._pptx_shape_text(shape).split())
                for shape in prs.slides[9].shapes
                if paopao_run._pptx_shape_text(shape).strip()
            )
            slide11_text = "\n".join(
                " ".join(paopao_run._pptx_shape_text(shape).split())
                for shape in prs.slides[10].shapes
                if paopao_run._pptx_shape_text(shape).strip()
            )
            slide12_text = "\n".join(
                " ".join(paopao_run._pptx_shape_text(shape).split())
                for shape in prs.slides[11].shapes
                if paopao_run._pptx_shape_text(shape).strip()
            )

            self.assertIn("冷却系统商", slide10_text)
            self.assertIn("热管理方案商", slide10_text)
            self.assertIn("泵供应商", slide10_text)
            self.assertIn("设备集成商 / 客户侧入口", slide10_text)
            self.assertIn("最接近系统集成与真实装机场景", slide10_text)
            self.assertIn("扩名单动作", slide10_text)
            self.assertIn("优先补谁", slide10_text)
            self.assertIn("沿项目 / 客户 / 岗位继续扩", slide10_text)
            self.assertNotIn("补充矩阵", slide10_text)
            self.assertNotIn("区块1", slide10_text)
            self.assertNotIn("补充矩阵区块说明", slide10_text)
            self.assertNotIn("green-finance", slide10_text.lower())
            self.assertNotIn("CNKI", slide10_text)

            self.assertIn("热管理角色", slide11_text)
            self.assertIn("泵应用角色", slide11_text)
            self.assertIn("制药工艺角色", slide11_text)
            self.assertIn("怎么找人", slide11_text)
            self.assertIn("比直接搜‘三螺杆泵专家’更容易命中真实人", slide11_text)
            self.assertIn("先约热管理/系统集成交叉角色", slide11_text)
            self.assertNotIn("模块1", slide11_text)
            self.assertNotIn("说明1", slide11_text)
            self.assertNotIn("支撑本页核心判断", slide11_text)
            self.assertNotIn("电饭煲", slide11_text)
            self.assertNotIn("共研网", slide11_text)

            self.assertIn("第一阶段验证 A 线", slide12_text)
            self.assertIn("第二阶段评估 B 线", slide12_text)
            self.assertIn("输出物和访谈路径", slide12_text)
            self.assertNotIn("模块1", slide12_text)
            self.assertNotIn("行动\n证据1", slide12_text)
            self.assertNotIn("工业4.0", slide12_text)
            self.assertNotIn("Open Innovation", slide12_text)

    def test_medical_longdeck_competition_and_summary_pages_do_not_leak_reference_benchmark_text(self) -> None:
        with tempfile.TemporaryDirectory(prefix="paopao-medical-longdeck-benchmark-leak-") as tmp:
            task_dir = Path(tmp)
            self._materialize_medical_longdeck_fixture(task_dir)

            plan = paopao_run.select_prompt_plan(
                task_dir,
                expected=13,
                topic="屏蔽式三螺杆泵医疗领域扫盲与访谈准备简报",
            )
            ((task_dir / "analysis") / "prompt_selection_plan.json").write_text(
                json.dumps(plan, ensure_ascii=False, indent=2),
                encoding="utf-8",
            )

            with contextlib.redirect_stdout(io.StringIO()):
                packet_result = paopao_run.cmd_prepare_direct_build_packets(
                    type("Args", (), {"task_dir": str(task_dir)})()
                )
                self.assertEqual(packet_result, 0)

            scaffold = subprocess.run(
                [
                    "python3",
                    str(RUNNER),
                    "scaffold-direct-build-script",
                    "--task-dir",
                    str(task_dir),
                    "--force",
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(scaffold.returncode, 0, msg=f"{scaffold.stdout}\n{scaffold.stderr}")

            built = subprocess.run(
                ["python3", str(task_dir / "build_deck.py")],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(built.returncode, 0, msg=f"{built.stdout}\n{built.stderr}")

            prs = Presentation(str(task_dir / "pptx" / "deck.pptx"))
            slide8_text = "\n".join(
                " ".join(paopao_run._pptx_shape_text(shape).split())
                for shape in prs.slides[7].shapes
                if paopao_run._pptx_shape_text(shape).strip()
            )
            slide13_text = "\n".join(
                " ".join(paopao_run._pptx_shape_text(shape).split())
                for shape in prs.slides[12].shapes
                if paopao_run._pptx_shape_text(shape).strip()
            )

            self.assertIn("离心泵主流", slide8_text)
            self.assertIn("三螺杆边界", slide8_text)
            self.assertIn("进口品牌主导", slide8_text)
            self.assertNotIn("潮玩", slide8_text)
            self.assertNotIn("泡泡玛特", slide8_text)
            self.assertNotIn("TOP TOY", slide8_text)
            self.assertNotIn("毕马威", slide8_text)

            self.assertIn("先验证场景", slide13_text)
            self.assertIn("再做量化深挖", slide13_text)
            self.assertIn("统一研究口径", slide13_text)
            self.assertNotIn("AI toys", slide13_text)
            self.assertNotIn("globalization", slide13_text)
            self.assertNotIn("trendy-toy", slide13_text)
            self.assertNotIn("KPMG China", slide13_text)

    def test_medical_longdeck_pptx_check_reports_required_shared_components(self) -> None:
        with tempfile.TemporaryDirectory(prefix="paopao-medical-longdeck-shared-") as tmp:
            task_dir = Path(tmp)
            self._materialize_medical_longdeck_fixture(task_dir)

            plan = paopao_run.select_prompt_plan(
                task_dir,
                expected=13,
                topic="屏蔽式三螺杆泵医疗领域扫盲与访谈准备简报",
            )
            ((task_dir / "analysis") / "prompt_selection_plan.json").write_text(
                json.dumps(plan, ensure_ascii=False, indent=2),
                encoding="utf-8",
            )

            with contextlib.redirect_stdout(io.StringIO()):
                packet_result = paopao_run.cmd_prepare_direct_build_packets(
                    type("Args", (), {"task_dir": str(task_dir)})()
                )
                self.assertEqual(packet_result, 0)

            scaffold = subprocess.run(
                [
                    "python3",
                    str(RUNNER),
                    "scaffold-direct-build-script",
                    "--task-dir",
                    str(task_dir),
                    "--force",
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(scaffold.returncode, 0, msg=f"{scaffold.stdout}\n{scaffold.stderr}")

            built = subprocess.run(
                ["python3", str(task_dir / "build_deck.py")],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(built.returncode, 0, msg=f"{built.stdout}\n{built.stderr}")

            issues: list[str] = []
            report = paopao_run.check_pptx_required_shared_components(
                task_dir,
                task_dir / "pptx" / "deck.pptx",
                issues,
            )

            self.assertTrue(report["ok"], msg=str(issues))
            by_slide = {item["slide"]: item for item in report["slides"]}
            self.assertIn(2, by_slide)
            self.assertIn(6, by_slide)
            self.assertIn(11, by_slide)
            self.assertIn(12, by_slide)
            self.assertIn("C04", by_slide[2]["present"])
            self.assertIn("C06", by_slide[2]["present"])
            self.assertIn("C01", by_slide[6]["present"])
            self.assertIn("C06", by_slide[6]["present"])
            self.assertIn("C04", by_slide[7]["present"])
            self.assertIn("C06", by_slide[7]["present"])
            self.assertIn("C04", by_slide[10]["present"])
            self.assertIn("C06", by_slide[10]["present"])
            self.assertIn("C03", by_slide[11]["present"])
            self.assertIn("C06", by_slide[11]["present"])
            self.assertIn("C03", by_slide[12]["present"])
            self.assertIn("C06", by_slide[12]["present"])

    def test_krohne_ten_page_build_keeps_native_exhibits_on_value_chain_and_framework_pages(self) -> None:
        with tempfile.TemporaryDirectory(prefix="paopao-krohne-10p-exhibits-") as tmp:
            task_dir = Path(tmp)
            self._materialize_krohne_ten_page_fixture(task_dir)

            with contextlib.redirect_stdout(io.StringIO()):
                plan_result = paopao_run.cmd_plan_prompts(
                    type("Args", (), {"task_dir": str(task_dir), "pages": 10, "topic": "科隆电磁流量计专家访谈纪要"})()
                )
                self.assertEqual(plan_result, 0)
                packet_result = paopao_run.cmd_prepare_direct_build_packets(
                    type("Args", (), {"task_dir": str(task_dir)})()
                )
                self.assertEqual(packet_result, 0)

            scaffold = subprocess.run(
                [
                    "python3",
                    str(RUNNER),
                    "scaffold-direct-build-script",
                    "--task-dir",
                    str(task_dir),
                    "--force",
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(scaffold.returncode, 0, msg=f"{scaffold.stdout}\n{scaffold.stderr}")

            built = subprocess.run(
                ["python3", str(task_dir / "build_deck.py")],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(built.returncode, 0, msg=f"{built.stdout}\n{built.stderr}")

            prs = Presentation(str(task_dir / "pptx" / "deck.pptx"))
            native_exhibit_counts = []
            for slide in prs.slides:
                count = 0
                for shape in slide.shapes:
                    if getattr(shape, "has_chart", False) or getattr(shape, "has_table", False):
                        count += 1
                native_exhibit_counts.append(count)

            self.assertGreaterEqual(native_exhibit_counts[3], 1, msg=f"slide4 exhibits={native_exhibit_counts}")
            self.assertGreaterEqual(native_exhibit_counts[6], 1, msg=f"slide7 exhibits={native_exhibit_counts}")
            self.assertGreaterEqual(native_exhibit_counts[8], 1, msg=f"slide9 exhibits={native_exhibit_counts}")

    def test_krohne_ten_page_build_adds_native_tables_to_dashboard_and_summary_pages(self) -> None:
        with tempfile.TemporaryDirectory(prefix="paopao-krohne-10p-tables-") as tmp:
            task_dir = Path(tmp)
            self._materialize_krohne_ten_page_fixture(task_dir)

            with contextlib.redirect_stdout(io.StringIO()):
                plan_result = paopao_run.cmd_plan_prompts(
                    type("Args", (), {"task_dir": str(task_dir), "pages": 10, "topic": "科隆电磁流量计专家访谈纪要"})()
                )
                self.assertEqual(plan_result, 0)
                packet_result = paopao_run.cmd_prepare_direct_build_packets(
                    type("Args", (), {"task_dir": str(task_dir)})()
                )
                self.assertEqual(packet_result, 0)

            scaffold = subprocess.run(
                [
                    "python3",
                    str(RUNNER),
                    "scaffold-direct-build-script",
                    "--task-dir",
                    str(task_dir),
                    "--force",
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(scaffold.returncode, 0, msg=f"{scaffold.stdout}\n{scaffold.stderr}")

            built = subprocess.run(
                ["python3", str(task_dir / "build_deck.py")],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(built.returncode, 0, msg=f"{built.stdout}\n{built.stderr}")

            prs = Presentation(str(task_dir / "pptx" / "deck.pptx"))
            table_counts = []
            for slide in prs.slides:
                table_counts.append(sum(1 for shape in slide.shapes if getattr(shape, "has_table", False)))

            self.assertGreaterEqual(table_counts[7], 1, msg=f"slide8 tables={table_counts}")
            self.assertGreaterEqual(table_counts[9], 1, msg=f"slide10 tables={table_counts}")

    def test_krohne_ten_page_build_increases_text_density_on_operating_mechanism_and_application_pages(self) -> None:
        with tempfile.TemporaryDirectory(prefix="paopao-krohne-10p-density-") as tmp:
            task_dir = Path(tmp)
            self._materialize_krohne_ten_page_fixture(task_dir)

            with contextlib.redirect_stdout(io.StringIO()):
                plan_result = paopao_run.cmd_plan_prompts(
                    type("Args", (), {"task_dir": str(task_dir), "pages": 10, "topic": "科隆电磁流量计专家访谈纪要"})()
                )
                self.assertEqual(plan_result, 0)
                packet_result = paopao_run.cmd_prepare_direct_build_packets(
                    type("Args", (), {"task_dir": str(task_dir)})()
                )
                self.assertEqual(packet_result, 0)

            scaffold = subprocess.run(
                [
                    "python3",
                    str(RUNNER),
                    "scaffold-direct-build-script",
                    "--task-dir",
                    str(task_dir),
                    "--force",
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(scaffold.returncode, 0, msg=f"{scaffold.stdout}\n{scaffold.stderr}")

            built = subprocess.run(
                ["python3", str(task_dir / "build_deck.py")],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(built.returncode, 0, msg=f"{built.stdout}\n{built.stderr}")

            prs = Presentation(str(task_dir / "pptx" / "deck.pptx"))
            per_slide_chars = []
            per_slide_table_chars = []
            per_slide_tables = []
            for slide in prs.slides:
                slide_chars = 0
                slide_table_chars = 0
                slide_text = []
                slide_tables = 0
                for shape in slide.shapes:
                    if getattr(shape, "has_text_frame", False) and shape.text.strip():
                        normalized = " ".join(shape.text.split())
                        slide_chars += len(normalized)
                        slide_text.append(normalized)
                    if getattr(shape, "has_table", False):
                        slide_tables += 1
                        for row in shape.table.rows:
                            for cell in row.cells:
                                slide_table_chars += len(" ".join(cell.text.split()))
                per_slide_chars.append(slide_chars)
                per_slide_table_chars.append(slide_table_chars)
                per_slide_tables.append(slide_tables)
                if len(per_slide_chars) == 2:
                    second_slide_text = "\n".join(slide_text)

            self.assertGreaterEqual(per_slide_chars[0], 380, msg=f"slide1 chars={per_slide_chars}")
            self.assertGreaterEqual(per_slide_tables[0], 1, msg=f"slide1 tables={per_slide_tables}")
            self.assertNotIn("中国咖啡", "\n".join(" ".join(shape.text.split()) for shape in prs.slides[0].shapes if getattr(shape, "has_text_frame", False) and shape.text.strip()))
            self.assertGreaterEqual(per_slide_chars[1], 620, msg=f"slide2 chars={per_slide_chars}")
            self.assertNotIn("补充矩阵区域说明", second_slide_text, msg=second_slide_text)
            self.assertGreaterEqual(per_slide_chars[2], 980, msg=f"slide3 chars={per_slide_chars}")
            self.assertGreaterEqual(per_slide_tables[2], 2, msg=f"slide3 tables={per_slide_tables}")
            self.assertGreaterEqual(per_slide_chars[3], 520, msg=f"slide4 chars={per_slide_chars}")
            self.assertGreaterEqual(per_slide_tables[3], 2, msg=f"slide4 tables={per_slide_tables}")
            self.assertGreaterEqual(per_slide_tables[5], 3, msg=f"slide6 tables={per_slide_tables}")
            self.assertGreaterEqual(
                per_slide_chars[6] + per_slide_table_chars[6],
                430,
                msg=f"slide7 chars={per_slide_chars}, slide7 table_chars={per_slide_table_chars}",
            )
            self.assertGreaterEqual(per_slide_tables[6], 2, msg=f"slide7 tables={per_slide_tables}")

    def test_krohne_ten_page_application_structure_page_uses_source_driven_framework_language(self) -> None:
        with tempfile.TemporaryDirectory(prefix="paopao-krohne-10p-application-") as tmp:
            task_dir = Path(tmp)
            self._materialize_krohne_ten_page_fixture(task_dir)

            with contextlib.redirect_stdout(io.StringIO()):
                plan_result = paopao_run.cmd_plan_prompts(
                    type("Args", (), {"task_dir": str(task_dir), "pages": 10, "topic": "科隆电磁流量计专家访谈纪要"})()
                )
                self.assertEqual(plan_result, 0)
                packet_result = paopao_run.cmd_prepare_direct_build_packets(
                    type("Args", (), {"task_dir": str(task_dir)})()
                )
                self.assertEqual(packet_result, 0)

            scaffold = subprocess.run(
                [
                    "python3",
                    str(RUNNER),
                    "scaffold-direct-build-script",
                    "--task-dir",
                    str(task_dir),
                    "--force",
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(scaffold.returncode, 0, msg=f"{scaffold.stdout}\n{scaffold.stderr}")

            built = subprocess.run(
                ["python3", str(task_dir / "build_deck.py")],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(built.returncode, 0, msg=f"{built.stdout}\n{built.stderr}")

            prs = Presentation(str(task_dir / "pptx" / "deck.pptx"))
            slide7_text = "\n".join(
                " ".join(paopao_run._pptx_shape_text(shape).split())
                for shape in prs.slides[6].shapes
                if paopao_run._pptx_shape_text(shape).strip()
            )

            self.assertIn("船舶是长期重点", slide7_text)
            self.assertIn("数据中心为探索方向", slide7_text)
            self.assertIn("石化体量大但访谈覆盖不足", slide7_text)
            self.assertIn("别把机会写满", slide7_text)
            self.assertNotIn("维度1", slide7_text)
            self.assertNotIn("维度2", slide7_text)
            self.assertNotIn("关键维度", slide7_text)
            self.assertNotIn("补充与中心框架对应的来源解释", slide7_text)

    def test_krohne_ten_page_build_turns_competition_page_into_brand_stage_landscape(self) -> None:
        with tempfile.TemporaryDirectory(prefix="paopao-krohne-10p-competition-") as tmp:
            task_dir = Path(tmp)
            self._materialize_krohne_ten_page_fixture(task_dir)

            with contextlib.redirect_stdout(io.StringIO()):
                plan_result = paopao_run.cmd_plan_prompts(
                    type("Args", (), {"task_dir": str(task_dir), "pages": 10, "topic": "科隆电磁流量计专家访谈纪要"})()
                )
                self.assertEqual(plan_result, 0)
                packet_result = paopao_run.cmd_prepare_direct_build_packets(
                    type("Args", (), {"task_dir": str(task_dir)})()
                )
                self.assertEqual(packet_result, 0)

            scaffold = subprocess.run(
                [
                    "python3",
                    str(RUNNER),
                    "scaffold-direct-build-script",
                    "--task-dir",
                    str(task_dir),
                    "--force",
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(scaffold.returncode, 0, msg=f"{scaffold.stdout}\n{scaffold.stderr}")

            built = subprocess.run(
                ["python3", str(task_dir / "build_deck.py")],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(built.returncode, 0, msg=f"{built.stdout}\n{built.stderr}")

            prs = Presentation(str(task_dir / "pptx" / "deck.pptx"))
            slide = prs.slides[8]
            text_chunks = []
            table_count = 0
            for shape in slide.shapes:
                if getattr(shape, "has_text_frame", False) and shape.text.strip():
                    text_chunks.append(" ".join(shape.text.split()))
                if getattr(shape, "has_table", False):
                    table_count += 1
            all_text = "\n".join(text_chunks)

            self.assertIn("进入阶段", all_text)
            self.assertIn("替代判断", all_text)
            self.assertGreaterEqual(table_count, 2, msg=all_text)
            self.assertGreaterEqual(len(all_text), 850, msg=all_text)

    def test_scaffold_can_bind_all_slides_for_medical_longdeck_fixture(self) -> None:
        fixture = ROOT / "test_cases" / "medical_pump_longdeck" / "analysis" / "slide_story.json"

        with tempfile.TemporaryDirectory(prefix="paopao-medical-longdeck-scaffold-") as tmp:
            task_dir = Path(tmp)
            analysis_dir = task_dir / "analysis"
            analysis_dir.mkdir(parents=True, exist_ok=True)
            shutil.copy2(fixture, analysis_dir / "slide_story.json")

            (task_dir / "paopao_task.json").write_text(
                json.dumps(
                    {
                        "task_name": "medical-pump-longdeck-temp",
                        "page_count": 13,
                        "language": "zh",
                        "pipeline_mode": "direct_pptx",
                        "status": "initialized",
                    },
                    ensure_ascii=False,
                    indent=2,
                ),
                encoding="utf-8",
            )
            (analysis_dir / "analysis_report.md").write_text(
                textwrap.dedent(
                    """
                    ## 一、完整阅读
                    - 已完整阅读并重构这份 13 页长 deck benchmark 的逐页故事，用于验证研究型咨询 deck 的页型选择与施工单锁定能力。
                    - 本轮重点不是复写全部外部市场研究，而是验证本地产线对封面、目录、执行摘要、定义拆解、应用优先级、竞争/替代页、入口公司地图、专家画像与行动路线的处理能力。

                    ## 二、证据地图
                    - 封面和目录页要界定“扫盲 + 访谈准备”语境，避免误读成终局市场测算。
                    - 中段要覆盖定义拆解、双线对比、三条应用线优先级、A 线框架、液冷格局与替代泵对照。
                    - 后段要覆盖入口公司地图、专家画像、行动路线与总结建议。
                    - 共享组件尤其关键：框架页需要判断栏与底部收束，公司/专家页需要可执行分组，路线页需要决策框。

                    ## 三、核心判断
                    - 这套 benchmark 的价值在于验证整套研究 deck 的节奏是否完整，而不是只验证单页分析是否能选中。
                    - 如果没有封面、目录、应用优先级、公司地图和专家画像，长 deck 会像分析碎片，不像可交付咨询稿。
                    - 因此 build packet 必须把页面骨架和共享组件一起锁定，不能只给一个模板名就结束。

                    ## 四、逐页证据规划
                    ### 第 1 页：封面
                    应包含的证据：
                    - 扫盲简报
                    - 访谈准备
                    - 内部使用
                    ### 第 2 页：目录
                    应包含的证据：
                    - 范围界定
                    - 技术拆解
                    - 场景判断
                    - 竞争替代
                    - 访谈落地
                    ### 第 3 页：执行摘要
                    应包含的证据：
                    - 影像液冷优先
                    - 制药输送可跟踪
                    - 患者液路暂缓
                    ### 第 4 页：定义分类
                    应包含的证据：
                    - 三螺杆解决稳定输送
                    - 屏蔽式解决无动密封
                    - 二者叠加形成研究对象
                    ### 第 5 页：方案对比
                    应包含的证据：
                    - 设备液冷
                    - 制药输送
                    - 采购方差异
                    - 认证门槛差异
                    ### 第 6 页：应用场景扫描
                    应包含的证据：
                    - A 线优先
                    - B 线跟踪
                    - C 线暂缓
                    ### 第 7 页：机制框架
                    应包含的证据：
                    - 技术适配
                    - 公开证据
                    - 采购链角色
                    - 验证路径
                    ### 第 8 页：竞争格局
                    应包含的证据：
                    - 离心泵主流
                    - 三螺杆边界
                    - 进口品牌主导
                    ### 第 9 页：替代方案对照
                    应包含的证据：
                    - 主流泵型地图
                    - 卫生级泵竞争
                    - 切换价值验证
                    ### 第 10 页：公司地图
                    应包含的证据：
                    - 冷却系统商
                    - 热管理方案商
                    - 泵供应商
                    ### 第 11 页：专家画像
                    应包含的证据：
                    - 热管理角色
                    - 泵应用角色
                    - 制药工艺角色
                    - 怎么找人
                    ### 第 12 页：行动路线
                    应包含的证据：
                    - 第一阶段验证 A 线
                    - 第二阶段评估 B 线
                    - 输出物和访谈路径
                    ### 第 13 页：总结建议
                    应包含的证据：
                    - 先验证场景
                    - 再做量化深挖
                    - 统一研究口径

                    ## 五、限制与边界
                    - 这是 benchmark task，用来验证页型路由与 build packet 质量，不等于已经完成最终研究稿。
                    - 当前不引入外部新增数据，因此不对市场规模和客户切换比例做定量承诺。
                    - 本轮重点是长 deck 的结构完整性、共享组件穿透和施工单可执行性，而不是最终视觉润色。
                    """
                ).strip()
                + "\n",
                encoding="utf-8",
            )
            (analysis_dir / "prompt_selection_audit.md").write_text(
                textwrap.dedent(
                    """
                    # 提示模板选择审计

                    本轮针对 13 页研究型咨询稿做页型路由与施工单锁定验证。判断标准不是“哪一页最好看”，而是整套 deck 是否具备完整的咨询研究节奏，且每页是否把最关键的结构约束和共享组件一并锁定到后续施工单中。

                    这套材料的第一页和第二页承担开场与导航职责，因此必须有清晰的封面和目录骨架；如果直接用分析页替代，整套 deck 的阅读门槛会显著升高。第三页执行摘要需要先给出优先级结论，第四页定义页用于统一术语，第五至第九页负责主体分析，包括两条主线对比、三条应用线优先级、A 线框架、液冷竞争格局和替代泵对照。第十至第十二页进一步转入执行落地，包括入口公司地图、专家画像和行动路线。最后一页再用总结建议收束统一口径。

                    这意味着本轮的页型选择不能只看单页关键词匹配，还要看整套 deck 是否像一套完整研究稿。封面和目录解决进入问题，执行摘要解决结论先行，定义和对比页解决范围与结构问题，中段框架页和格局页解决论证密度，后段公司地图、专家画像和行动路线解决可执行性。如果这些角色错位，长 deck 虽然可能单页还能看，但整体上会失去咨询交付感。

                    共享组件是本轮的第二个检查重点。框架页需要判断栏、逻辑带和底部收束；公司地图和专家画像页需要结构化分组而不是简单罗列；行动路线页需要决策框和底部结论带。如果这些组件只停留在 prompt catalog 元数据里，而没有进入 direct build packet，那么 build 阶段仍然可能把页面做成稀疏的普通信息卡，而不是紧凑的咨询页。

                    因此，本轮审计结论是：页型选择必须同时服务于长 deck 节奏完整性和 build 约束可执行性。页面不是随机挑选，而是围绕阅读路径、论证骨架、共享组件和后续施工单的可复现性进行选择。只有这样，这个 benchmark 才能真正用来比较后续迭代是否让产线更像一个可交付的自动咨询 PPT 系统。
                    """
                ).strip()
                + "\n",
                encoding="utf-8",
            )

            plan = paopao_run.select_prompt_plan(
                task_dir,
                expected=13,
                topic="屏蔽式三螺杆泵医疗领域扫盲与访谈准备简报",
            )
            (analysis_dir / "prompt_selection_plan.json").write_text(
                json.dumps(plan, ensure_ascii=False, indent=2),
                encoding="utf-8",
            )

            with contextlib.redirect_stdout(io.StringIO()):
                result = paopao_run.cmd_prepare_direct_build_packets(
                    type("Args", (), {"task_dir": str(task_dir)})()
                )

            self.assertEqual(result, 0)
            scaffold = subprocess.run(
                [
                    "python3",
                    str(RUNNER),
                    "scaffold-direct-build-script",
                    "--task-dir",
                    str(task_dir),
                    "--force",
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(scaffold.returncode, 0, msg=f"{scaffold.stdout}\n{scaffold.stderr}")
            script = (task_dir / "build_deck.py").read_text(encoding="utf-8")
            self.assertIn("def slide_13(", script)
            self.assertIn("direct_build_packet_13.md", script)
            self.assertNotIn("analysis_report.md", script)

    def test_prepare_direct_build_packets_for_medical_longdeck_fixture(self) -> None:
        fixture = ROOT / "test_cases" / "medical_pump_longdeck" / "analysis" / "slide_story.json"

        with tempfile.TemporaryDirectory(prefix="paopao-medical-longdeck-packets-") as tmp:
            task_dir = Path(tmp)
            analysis_dir = task_dir / "analysis"
            analysis_dir.mkdir(parents=True, exist_ok=True)
            shutil.copy2(fixture, analysis_dir / "slide_story.json")

            (task_dir / "paopao_task.json").write_text(
                json.dumps(
                    {
                        "task_name": "medical-pump-longdeck-temp",
                        "page_count": 13,
                        "language": "zh",
                        "pipeline_mode": "direct_pptx",
                        "status": "initialized",
                    },
                    ensure_ascii=False,
                    indent=2,
                ),
                encoding="utf-8",
            )
            (analysis_dir / "analysis_report.md").write_text(
                textwrap.dedent(
                    """
                    ## 一、完整阅读
                    - 已完整阅读并重构这份 13 页长 deck benchmark 的逐页故事，用于验证研究型咨询 deck 的页型选择与施工单锁定能力。
                    - 本轮重点不是复写全部外部市场研究，而是验证本地产线对封面、目录、执行摘要、定义拆解、应用优先级、竞争格局、入口公司地图、专家画像与行动路线的处理能力。

                    ## 二、证据地图
                    - 封面和目录页要界定“扫盲 + 访谈准备”语境，避免误读成终局市场测算。
                    - 中段要覆盖定义拆解、双线对比、三条应用线优先级、A 线框架、液冷格局与替代泵对照。
                    - 后段要覆盖入口公司地图、专家画像、行动路线与总结建议。
                    - 共享组件尤其关键：框架页需要判断栏与底部收束，公司/专家页需要可执行分组，路线页需要决策框。

                    ## 三、核心判断
                    - 这套 benchmark 的价值在于验证整套研究 deck 的节奏是否完整，而不是只验证单页分析是否能选中。
                    - 如果没有封面、目录、应用优先级、公司地图和专家画像，长 deck 会像分析碎片，不像可交付咨询稿。
                    - 因此 build packet 必须把页面骨架和共享组件一起锁定，不能只给一个模板名就结束。

                    ## 四、逐页证据规划
                    ### 第 1 页：封面
                    应包含的证据：
                    - 扫盲简报
                    - 访谈准备
                    - 内部使用
                    ### 第 2 页：目录
                    应包含的证据：
                    - 范围界定
                    - 技术拆解
                    - 场景判断
                    - 竞争替代
                    - 访谈落地
                    ### 第 3 页：执行摘要
                    应包含的证据：
                    - 影像液冷优先
                    - 制药输送可跟踪
                    - 患者液路暂缓
                    ### 第 4 页：定义分类
                    应包含的证据：
                    - 三螺杆解决稳定输送
                    - 屏蔽式解决无动密封
                    - 二者叠加形成研究对象
                    ### 第 5 页：方案对比
                    应包含的证据：
                    - 设备液冷
                    - 制药输送
                    - 采购方差异
                    - 认证门槛差异
                    ### 第 6 页：应用场景扫描
                    应包含的证据：
                    - A 线优先
                    - B 线跟踪
                    - C 线暂缓
                    ### 第 7 页：机制框架
                    应包含的证据：
                    - 技术适配
                    - 公开证据
                    - 采购链角色
                    - 验证路径
                    ### 第 8 页：竞争格局
                    应包含的证据：
                    - 离心泵主流
                    - 三螺杆边界
                    - 进口品牌主导
                    ### 第 9 页：替代方案对照
                    应包含的证据：
                    - 主流泵型地图
                    - 卫生级泵竞争
                    - 切换价值验证
                    ### 第 10 页：公司地图
                    应包含的证据：
                    - 冷却系统商
                    - 热管理方案商
                    - 泵供应商
                    ### 第 11 页：专家画像
                    应包含的证据：
                    - 热管理角色
                    - 泵应用角色
                    - 制药工艺角色
                    - 怎么找人
                    ### 第 12 页：行动路线
                    应包含的证据：
                    - 第一阶段验证 A 线
                    - 第二阶段评估 B 线
                    - 输出物和访谈路径
                    ### 第 13 页：总结建议
                    应包含的证据：
                    - 先验证场景
                    - 再做量化深挖
                    - 统一研究口径

                    ## 五、限制与边界
                    - 这是 benchmark task，用来验证页型路由与 build packet 质量，不等于已经完成最终研究稿。
                    - 当前不引入外部新增数据，因此不对市场规模和客户切换比例做定量承诺。
                    - 本轮重点是长 deck 的结构完整性、共享组件穿透和施工单可执行性，而不是最终视觉润色。
                    """
                ).strip()
                + "\n",
                encoding="utf-8",
            )
            (analysis_dir / "prompt_selection_audit.md").write_text(
                textwrap.dedent(
                    """
                    # 提示模板选择审计

                    本轮针对 13 页研究型咨询稿做页型路由与施工单锁定验证。判断标准不是“哪一页最好看”，而是整套 deck 是否具备完整的咨询研究节奏，且每页是否把最关键的结构约束和共享组件一并锁定到后续施工单中。

                    这套材料的第一页和第二页承担开场与导航职责，因此必须有清晰的封面和目录骨架；如果直接用分析页替代，整套 deck 的阅读门槛会显著升高。第三页执行摘要需要先给出优先级结论，第四页定义页用于统一术语，第五至第九页负责主体分析，包括两条主线对比、三条应用线优先级、A 线框架、液冷竞争格局和替代泵对照。第十至第十二页进一步转入执行落地，包括入口公司地图、专家画像和行动路线。最后一页再用总结建议收束统一口径。

                    这意味着本轮的页型选择不能只看单页关键词匹配，还要看整套 deck 是否像一套完整研究稿。封面和目录解决进入问题，执行摘要解决结论先行，定义和对比页解决范围与结构问题，中段框架页和格局页解决论证密度，后段公司地图、专家画像和行动路线解决可执行性。如果这些角色错位，长 deck 虽然可能单页还能看，但整体上会失去咨询交付感。

                    共享组件是本轮的第二个检查重点。框架页需要判断栏、逻辑带和底部收束；公司地图和专家画像页需要结构化分组而不是简单罗列；行动路线页需要决策框和底部结论带。如果这些组件只停留在 prompt catalog 元数据里，而没有进入 direct build packet，那么 build 阶段仍然可能把页面做成稀疏的普通信息卡，而不是紧凑的咨询页。

                    因此，本轮审计结论是：页型选择必须同时服务于长 deck 节奏完整性和 build 约束可执行性。页面不是随机挑选，而是围绕阅读路径、论证骨架、共享组件和后续施工单的可复现性进行选择。只有这样，这个 benchmark 才能真正用来比较后续迭代是否让产线更像一个可交付的自动咨询 PPT 系统。
                    """
                ).strip()
                + "\n",
                encoding="utf-8",
            )

            plan = paopao_run.select_prompt_plan(
                task_dir,
                expected=13,
                topic="屏蔽式三螺杆泵医疗领域扫盲与访谈准备简报",
            )
            (analysis_dir / "prompt_selection_plan.json").write_text(
                json.dumps(plan, ensure_ascii=False, indent=2),
                encoding="utf-8",
            )

            with contextlib.redirect_stdout(io.StringIO()):
                result = paopao_run.cmd_prepare_direct_build_packets(
                    type("Args", (), {"task_dir": str(task_dir)})()
                )

            self.assertEqual(result, 0)
            manifest = json.loads(
                (task_dir / "qa" / "direct_build_prompt_manifest.json").read_text(encoding="utf-8")
            )
            self.assertEqual(manifest["slides"][6]["selected_component_variant"], "base")
            self.assertEqual(manifest["slides"][6]["shared_components"], ["C02", "C04", "C06"])
            self.assertEqual(manifest["slides"][10]["shared_components"], ["C03", "C06"])
            self.assertEqual(manifest["slides"][11]["shared_components"], ["C03", "C06"])

            packet7 = (task_dir / "qa" / "direct_build_prompt_packets" / "direct_build_packet_07.md").read_text(encoding="utf-8")
            packet11 = (task_dir / "qa" / "direct_build_prompt_packets" / "direct_build_packet_11.md").read_text(encoding="utf-8")
            packet12 = (task_dir / "qa" / "direct_build_prompt_packets" / "direct_build_packet_12.md").read_text(encoding="utf-8")

            self.assertIn('"shared_components": [', packet7)
            self.assertIn("Right Thesis Rail", packet7)
            self.assertIn("Takeaway Footer", packet7)
            self.assertIn("Takeaway Footer", packet11)
            self.assertIn("Decision Box", packet12)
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
