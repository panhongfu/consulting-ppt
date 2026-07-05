import json
import shutil
import subprocess
import tempfile
import unittest
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
RUNNER = ROOT / "scripts" / "paopao_run.py"


class LocalPipelineTests(unittest.TestCase):
    def test_scaffold_direct_build_script_uses_locked_manifest_only(self) -> None:
        source_task = ROOT / "output" / "krohne-interview-5p"

        with tempfile.TemporaryDirectory(prefix="paopao-scaffold-krohne-") as tmp:
            task_dir = Path(tmp) / "krohne-interview-5p"
            shutil.copytree(source_task, task_dir)

            result = subprocess.run(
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

            self.assertEqual(result.returncode, 0, msg=f"{result.stdout}\n{result.stderr}")
            script = (task_dir / "build_deck.py").read_text(encoding="utf-8")
            self.assertIn("direct_build_prompt_manifest.json", script)
            self.assertIn("direct_build_packet_01.md", script)
            self.assertIn("def slide_1(", script)
            self.assertIn("render_market_status_page(", script)
            self.assertNotIn("analysis_report.md", script)
            self.assertNotIn("slide_story.json", script)
            self.assertNotIn("/source/", script)

    def test_scaffolded_build_script_is_python_parseable(self) -> None:
        source_task = ROOT / "output" / "krohne-interview-5p"

        with tempfile.TemporaryDirectory(prefix="paopao-scaffold-compile-") as tmp:
            task_dir = Path(tmp) / "krohne-interview-5p"
            shutil.copytree(source_task, task_dir)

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

            compiled = subprocess.run(
                [
                    "python3",
                    "-m",
                    "py_compile",
                    str(task_dir / "build_deck.py"),
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(compiled.returncode, 0, msg=f"{compiled.stdout}\n{compiled.stderr}")

    def test_scaffolded_build_script_can_run_in_copied_task_dir(self) -> None:
        source_task = ROOT / "output" / "krohne-interview-5p"

        with tempfile.TemporaryDirectory(prefix="paopao-scaffold-run-") as tmp:
            task_dir = Path(tmp) / "krohne-interview-5p"
            shutil.copytree(source_task, task_dir)
            deck_path = task_dir / "pptx" / "deck.pptx"
            if deck_path.exists():
                deck_path.unlink()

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

            run_script = subprocess.run(
                [
                    "python3",
                    str(task_dir / "build_deck.py"),
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(run_script.returncode, 0, msg=f"{run_script.stdout}\n{run_script.stderr}")
            self.assertTrue(deck_path.exists())

    def test_make_deck_continuation_updates_page_contract_state(self) -> None:
        with tempfile.TemporaryDirectory(prefix="paopao-continuation-state-") as tmp:
            task_dir = Path(tmp) / "demo-task"
            task_dir.mkdir(parents=True, exist_ok=True)
            (task_dir / "qa").mkdir(parents=True, exist_ok=True)
            (task_dir / "paopao_task.json").write_text(
                json.dumps(
                    {
                        "task_name": "demo-task",
                        "page_count": 5,
                        "language": "zh",
                        "pipeline_mode": "direct_pptx",
                        "status": "initialized",
                    },
                    ensure_ascii=False,
                    indent=2,
                ),
                encoding="utf-8",
            )

            result = subprocess.run(
                [
                    "python3",
                    str(RUNNER),
                    "make-deck",
                    "--task-dir",
                    str(task_dir),
                    "--pages",
                    "10",
                ],
                capture_output=True,
                text=True,
                check=False,
            )

            self.assertEqual(result.returncode, 0, msg=f"{result.stdout}\n{result.stderr}")

            manifest = json.loads((task_dir / "paopao_task.json").read_text(encoding="utf-8"))
            self.assertEqual(manifest["page_count"], 10)
            self.assertEqual(manifest["requested_page_count"], 10)
            self.assertEqual(manifest["continuation_state"]["previous_page_count"], 5)
            self.assertEqual(manifest["continuation_state"]["continue_from_slide"], 6)
            self.assertEqual(manifest["continuation_state"]["continue_to_slide"], 10)

            state = json.loads((task_dir / "qa" / "public_runtime_state.json").read_text(encoding="utf-8"))
            self.assertEqual(state["expected_pages"], 10)
            self.assertEqual(state["page_contract"]["requested_pages"], 10)
            self.assertEqual(state["page_contract"]["effective_pages"], 10)
            self.assertEqual(state["page_contract"]["continuation"]["previous_page_count"], 5)
            self.assertEqual(state["page_contract"]["continuation"]["continue_to_slide"], 10)
            self.assertEqual(state["page_contract"]["access_notice"], {})

    def test_write_powerpoint_review_command_completes_pptx_gate_for_copied_task(self) -> None:
        source_task = ROOT / "output" / "krohne-interview-5p"

        with tempfile.TemporaryDirectory(prefix="paopao-ppt-review-") as tmp:
            task_dir = Path(tmp) / "krohne-interview-5p"
            shutil.copytree(source_task, task_dir)

            refresh_plan = subprocess.run(
                [
                    "python3",
                    str(RUNNER),
                    "plan-prompts",
                    "--task-dir",
                    str(task_dir),
                    "--pages",
                    "5",
                    "--topic",
                    "科隆电磁流量计专家访谈纪要",
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(refresh_plan.returncode, 0, msg=f"{refresh_plan.stdout}\n{refresh_plan.stderr}")

            refresh_packets = subprocess.run(
                [
                    "python3",
                    str(RUNNER),
                    "prepare-direct-build-packets",
                    "--task-dir",
                    str(task_dir),
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(refresh_packets.returncode, 0, msg=f"{refresh_packets.stdout}\n{refresh_packets.stderr}")

            refresh_scaffold = subprocess.run(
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
            self.assertEqual(refresh_scaffold.returncode, 0, msg=f"{refresh_scaffold.stdout}\n{refresh_scaffold.stderr}")

            rebuild = subprocess.run(
                ["python3", str(task_dir / "build_deck.py")],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(rebuild.returncode, 0, msg=f"{rebuild.stdout}\n{rebuild.stderr}")

            render = subprocess.run(
                [
                    "python3",
                    str(RUNNER),
                    "render-pptx-previews",
                    "--task-dir",
                    str(task_dir),
                    "--pptx",
                    str(task_dir / "pptx" / "deck.pptx"),
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(render.returncode, 0, msg=f"{render.stdout}\n{render.stderr}")

            review = subprocess.run(
                [
                    "python3",
                    str(RUNNER),
                    "write-powerpoint-review",
                    "--task-dir",
                    str(task_dir),
                    "--pptx",
                    str(task_dir / "pptx" / "deck.pptx"),
                    "--revision-rounds",
                    "1",
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(review.returncode, 0, msg=f"{review.stdout}\n{review.stderr}")
            self.assertTrue((task_dir / "qa" / "powerpoint_review.json").exists())

            check = subprocess.run(
                [
                    "python3",
                    str(RUNNER),
                    "check",
                    "--task-dir",
                    str(task_dir),
                    "--stage",
                    "pptx",
                    "--pptx",
                    str(task_dir / "pptx" / "deck.pptx"),
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(check.returncode, 0, msg=f"{check.stdout}\n{check.stderr}")
            payload = json.loads(check.stdout)
            self.assertIn("shared_component_presence", payload)
            self.assertTrue(payload["shared_component_presence"]["ok"])
            slide_reports = payload["shared_component_presence"]["slides"]
            self.assertTrue(any(report["checked"] for report in slide_reports))
            self.assertTrue(
                any("C02" in report["present"] for report in slide_reports),
                msg=check.stdout,
            )
            self.assertTrue(
                any("C06" in report["present"] for report in slide_reports),
                msg=check.stdout,
            )

    def test_docs_focus_on_skill_itself_not_repo_history(self) -> None:
        docs = {
            "README": ROOT / "README.md",
            "TOP_SKILL": ROOT / "SKILL.md",
            "INNER_SKILL": ROOT / "skills" / "paopao-ppt" / "SKILL.md",
            "PLUGIN_JSON": ROOT / ".codex-plugin" / "plugin.json",
        }
        forbidden = [
            "原版",
            "副本",
            "远端",
            "本地中文化",
            "壳子",
            "改造原则",
            "当前副本",
            "原版副本",
            "去掉远端",
            "商业外壳",
        ]
        for label, path in docs.items():
            text = path.read_text(encoding="utf-8")
            for needle in forbidden:
                self.assertNotIn(needle, text, msg=f"{label}: {needle}")

        self.assertFalse((ROOT / "架构拆解-Codex.md").exists())
        self.assertFalse((ROOT / "研究备注-Codex.md").exists())

    def test_prompt_and_reference_docs_are_more_localized(self) -> None:
        docs = {
            "PROMPT_INDEX": ROOT / "prompts" / "INDEX.md",
            "SYSTEM_PROMPT": ROOT / "prompts" / "SYSTEM_PROMPT.md",
            "DIRECT_GUIDE": ROOT / "reference" / "direct_pptx_guide.md",
        }
        forbidden = [
            "landscape widescreen",
            "target 1920x1080",
            "PowerPoint",
            "takeaway",
            "active tab",
            "YoY",
            "public shell",
            "workflow bundle",
            "editable PPTX",
            "skill 壳子",
        ]
        for label, path in docs.items():
            text = path.read_text(encoding="utf-8")
            for needle in forbidden:
                self.assertNotIn(needle, text, msg=f"{label}: {needle}")

    def test_research_notes_reduce_explanatory_english_terms(self) -> None:
        docs: dict[str, Path] = {}
        forbidden = [
            "access code",
            "license/usage",
            "template catalog",
            "workflow 文件",
            "prompt 元数据",
            "pipeline 分阶段推进",
            "prompt/template 可见性",
            "paopao-ppt-reference",
            "page-structure / renderer / layout",
            "free / 当前 plan",
            "prompt 内容",
            "AI PPT pipeline",
        ]
        for label, path in docs.items():
            text = path.read_text(encoding="utf-8")
            for needle in forbidden:
                self.assertNotIn(needle, text, msg=f"{label}: {needle}")

    def test_prompt_body_terms_are_more_localized(self) -> None:
        docs = {
            "PAIN_POINTS": ROOT / "prompts" / "05A_pain_point_cards.md",
            "EXEC_SUMMARY": ROOT / "prompts" / "07A_executive_summary_scr.md",
            "KPI_DASH": ROOT / "prompts" / "14D_headline_metrics_with_charts.md",
        }
        forbidden = [
            "bullet 卡片布局",
            "bar 行",
            "bullet。",
            "footer。",
            "Situation-Complication-Resolution",
            "resolution",
            "tension",
            "owner / timeframe / expected result",
            "situation 的背景",
            "complication 的紧迫性",
            "bar / area / stacked column",
            "headline 指标",
        ]
        for label, path in docs.items():
            text = path.read_text(encoding="utf-8")
            for needle in forbidden:
                self.assertNotIn(needle, text, msg=f"{label}: {needle}")

    def test_core_docs_reduce_remaining_prose_english(self) -> None:
        docs = {
            "README": ROOT / "README.md",
            "PROMPT_INDEX": ROOT / "prompts" / "INDEX.md",
            "SYSTEM_PROMPT": ROOT / "prompts" / "SYSTEM_PROMPT.md",
        }
        forbidden = [
            "本地 QA",
            "Situation / Complication / Resolution",
            "build 的不是",
            "deck 的执行摘要",
            "synthesis / footer 区",
            "Arial fallback",
            "Bullet 要写事实",
            "font size / x,y 坐标 / px",
        ]
        for label, path in docs.items():
            text = path.read_text(encoding="utf-8")
            for needle in forbidden:
                self.assertNotIn(needle, text, msg=f"{label}: {needle}")

    def test_notes_and_system_prompt_reduce_last_prose_english(self) -> None:
        docs = {
            "SYSTEM_PROMPT": ROOT / "prompts" / "SYSTEM_PROMPT.md",
            "FLOW_DETAIL": ROOT / "prompts" / "02D_flow_diagram_with_detail_panels.md",
        }
        forbidden = [
            "manifest / contract / QA",
            "task 目录状态",
            "next step",
            "本地 agent 按图施工",
            "layout 标识、renderer",
            "plan 字段",
            "- license",
            "PPT 生成、QA、交付清理",
            "add bullets here",
            "use relevant data",
            "塞进 bullet",
            "license/页数额度",
            "本地 agent 执行生成",
            "markdown 就自己临场发挥",
            "证据 bullet",
        ]
        for label, path in docs.items():
            text = path.read_text(encoding="utf-8")
            for needle in forbidden:
                self.assertNotIn(needle, text, msg=f"{label}: {needle}")

    def test_key_docs_are_further_localized(self) -> None:
        docs = {
            "README": ROOT / "README.md",
            "TOP_SKILL": ROOT / "SKILL.md",
            "LOCAL_SKILL": ROOT / "skills" / "paopao-ppt" / "SKILL.md",
            "GUIDE": ROOT / "reference" / "direct_pptx_guide.md",
        }
        for label, path in docs.items():
            text = path.read_text(encoding="utf-8")
            self.assertNotIn("runtime 拉取", text, msg=label)
            self.assertNotIn("workflow 拉取", text, msg=label)
            self.assertNotIn("prompt 下发", text, msg=label)

        visibility_text = (ROOT / "scripts" / "paopao_visibility.py").read_text(encoding="utf-8")
        self.assertNotIn("only when explicitly requested", visibility_text)
        self.assertNotIn("short user-facing completion summary", visibility_text)

        pipeline_state_text = (ROOT / "scripts" / "paopao_pipeline_state.py").read_text(encoding="utf-8")
        self.assertNotIn("Continuation mode:", pipeline_state_text)
        self.assertNotIn("the requested output language", pipeline_state_text)
        self.assertNotIn("slides must be a list", pipeline_state_text)
        self.assertNotIn("STOP: show the update_notice", pipeline_state_text)

        runner_text = (ROOT / "scripts" / "paopao_run.py").read_text(encoding="utf-8")
        self.assertNotIn("delivery directory must contain exactly one user-facing PPTX", runner_text)
        self.assertNotIn("delivery_files must be present", runner_text)
        self.assertNotIn("source_pptx is missing or invalid", runner_text)
        self.assertNotIn("delivery contains internal prompt/Markdown artifacts", runner_text)
        self.assertNotIn("PowerPoint review: multiple slides share identical evidence text", runner_text)
        self.assertNotIn("qa/powerpoint_review.json missing; open the actual PPTX", runner_text)
        self.assertNotIn("render-pptx-previews requires exactly one PPTX", runner_text)
        self.assertNotIn("Open/read every qa/pptx_actual/slide-*.jpg", runner_text)
        self.assertNotIn("preview image is older than the checked PPTX", runner_text)

    def test_doctor_and_make_deck_errors_are_localized(self) -> None:
        doctor = subprocess.run(
            ["python3", str(RUNNER), "doctor"],
            capture_output=True,
            text=True,
            check=False,
        )
        self.assertEqual(doctor.returncode, 0, msg=doctor.stderr)
        payload = json.loads(doctor.stdout)
        self.assertIn("技能根目录", payload)
        self.assertIn("提示模板目录存在", payload)
        self.assertNotIn("plugin_root", payload)

        missing_name = subprocess.run(
            [
                "python3",
                str(RUNNER),
                "make-deck",
                "--pages",
                "3",
            ],
            capture_output=True,
            text=True,
            check=False,
        )
        self.assertNotEqual(missing_name.returncode, 0)
        combined = f"{missing_name.stdout}\n{missing_name.stderr}"
        self.assertIn("make-deck 新建任务时必须提供 --name", combined)
        self.assertNotIn("make-deck requires --name", combined)

        with tempfile.TemporaryDirectory(prefix="paopao-localize-finalize-") as tmp:
            finalize = subprocess.run(
                [
                    "python3",
                    str(RUNNER),
                    "finalize-delivery",
                    "--task-dir",
                    tmp,
                ],
                capture_output=True,
                text=True,
                check=False,
            )
        self.assertNotEqual(finalize.returncode, 0)
        finalize_combined = f"{finalize.stdout}\n{finalize.stderr}"
        self.assertIn("缺少预期页数", finalize_combined)
        self.assertNotIn("Missing expected page count", finalize_combined)

        with tempfile.TemporaryDirectory(prefix="paopao-localize-check-") as tmp:
            check_cmd = subprocess.run(
                [
                    "python3",
                    str(RUNNER),
                    "check",
                    "--task-dir",
                    tmp,
                ],
                capture_output=True,
                text=True,
                check=False,
            )
        self.assertNotEqual(check_cmd.returncode, 0)
        check_combined = f"{check_cmd.stdout}\n{check_cmd.stderr}"
        self.assertIn("缺少预期页数", check_combined)
        self.assertNotIn("Missing expected page count", check_combined)

        with tempfile.TemporaryDirectory(prefix="paopao-localize-next-") as tmp:
            next_cmd = subprocess.run(
                [
                    "python3",
                    str(RUNNER),
                    "next",
                    "--task-dir",
                    tmp,
                ],
                capture_output=True,
                text=True,
                check=False,
            )
        self.assertNotEqual(next_cmd.returncode, 0)
        next_combined = f"{next_cmd.stdout}\n{next_cmd.stderr}"
        self.assertIn("缺少预期页数", next_combined)
        self.assertNotIn("Missing expected page count", next_combined)

        with tempfile.TemporaryDirectory(prefix="paopao-localize-render-") as tmp:
            render_cmd = subprocess.run(
                [
                    "python3",
                    str(RUNNER),
                    "render-pptx-previews",
                    "--task-dir",
                    tmp,
                ],
                capture_output=True,
                text=True,
                check=False,
            )
        self.assertNotEqual(render_cmd.returncode, 0)
        render_combined = f"{render_cmd.stdout}\n{render_cmd.stderr}"
        self.assertIn("缺少预期页数", render_combined)
        self.assertNotIn("Missing expected page count", render_combined)

    def test_public_release_guard_no_longer_crashes_on_removed_manifest(self) -> None:
        guard = subprocess.run(
            ["python3", str(ROOT / "scripts" / "check_public_release.py")],
            capture_output=True,
            text=True,
            check=False,
        )
        combined = f"{guard.stdout}\n{guard.stderr}"
        self.assertNotIn("ModuleNotFoundError", combined)
        self.assertNotIn("No module named 'paopao_file_manifest'", combined)

    def test_cli_help_is_localized_for_primary_commands(self) -> None:
        top = subprocess.run(
            ["python3", str(RUNNER), "--help"],
            capture_output=True,
            text=True,
            check=False,
        )
        self.assertEqual(top.returncode, 0, msg=top.stderr)
        self.assertIn("本地咨询风 PPT", top.stdout)
        self.assertIn("创建任务目录", top.stdout)
        self.assertIn("显示帮助并退出", top.stdout)
        self.assertNotIn("Create a Paopao task folder", top.stdout)
        self.assertNotIn("show this help message and exit", top.stdout)

        check_help = subprocess.run(
            ["python3", str(RUNNER), "check", "--help"],
            capture_output=True,
            text=True,
            check=False,
        )
        self.assertEqual(check_help.returncode, 0, msg=check_help.stderr)
        self.assertIn("校验", check_help.stdout)
        self.assertIn("阶段", check_help.stdout)
        self.assertIn("可选参数", check_help.stdout)
        self.assertNotIn("Pipeline stage to validate", check_help.stdout)
        self.assertNotIn("optional arguments", check_help.stdout)
        self.assertNotIn("show this help message and exit", check_help.stdout)

    def test_make_deck_and_next_work_without_remote_shell(self) -> None:
        with tempfile.TemporaryDirectory(prefix="paopao-local-pipeline-") as tmp:
            tmp_path = Path(tmp)
            source = tmp_path / "source.txt"
            source.write_text(
                "\n".join(
                    [
                        "中国智能家居市场在 2025 年保持增长，头部品牌份额提升。",
                        "线上占比提升，但高端产品在线下体验店成交转化更高。",
                        "用户最关注一体化场景、节能能力和售后服务响应速度。",
                    ]
                )
                + "\n",
                encoding="utf-8",
            )
            output_root = tmp_path / "out"

            make = subprocess.run(
                [
                    "python3",
                    str(RUNNER),
                    "make-deck",
                    "--name",
                    "demo-smart-home",
                    "--source",
                    str(source),
                    "--pages",
                    "3",
                    "--language",
                    "zh",
                    "--focus",
                    "市场机会、竞争格局、建议动作",
                    "--output-root",
                    str(output_root),
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(
                make.returncode,
                0,
                msg=f"make-deck failed:\nSTDOUT:\n{make.stdout}\nSTDERR:\n{make.stderr}",
            )

            task_dir = output_root / "demo-smart-home"
            nxt = subprocess.run(
                [
                    "python3",
                    str(RUNNER),
                    "next",
                    "--task-dir",
                    str(task_dir),
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(
                nxt.returncode,
                0,
                msg=f"next failed:\nSTDOUT:\n{nxt.stdout}\nSTDERR:\n{nxt.stderr}",
            )
            payload = json.loads(nxt.stdout)
            self.assertEqual(payload.get("step"), "analysis")
            instruction = str(payload.get("instruction", ""))
            self.assertIn("我正在读材料", instruction)
            self.assertNotIn("I am reading the materials.", instruction)
            self.assertIn("研究与页型规划边界", instruction)
            self.assertNotIn("Research + page-structure planning boundary", instruction)
            self.assertNotIn("full-strength", instruction)
            self.assertNotIn("deck ", instruction)
            self.assertNotIn("caveat", instruction)
            issues = payload.get("issues", [])
            self.assertTrue(any("analysis_report.md 缺失" in str(item) for item in issues))
            self.assertFalse(any("missing" in str(item) for item in issues))


if __name__ == "__main__":
    unittest.main()
