# Direct Build Scaffold And Long Deck Validation Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Add a reproducible scaffold generator for `build_deck.py` that binds each slide to the locked direct-build manifest, then use it to validate a longer Krohne task.

**Architecture:** Keep the current packet-first pipeline intact. Add one small helper layer in `scripts/paopao_run.py` that reads `qa/direct_build_prompt_manifest.json`, writes a compliant `build_deck.py` scaffold, and leaves slide-specific content overlays in one generated file. Lock the behavior with tests first, then use the generated scaffold to create a longer Krohne benchmark task.

**Tech Stack:** Python 3, `unittest`, existing `python-pptx` deck runtime, local Paopao direct-build pipeline

---

### Task 1: Lock Scaffold Contract With Failing Tests

**Files:**
- Modify: `tests/test_local_pipeline.py`
- Modify: `tests/test_prompt_plan_evidence.py`
- Test: `tests/test_local_pipeline.py`

- [ ] **Step 1: Write the failing scaffold test**

```python
    def test_scaffold_direct_build_script_uses_locked_manifest_only(self) -> None:
        ...
        result = paopao_run.cmd_scaffold_direct_build_script(
            argparse.Namespace(task_dir=str(task_dir), force=False)
        )
        self.assertEqual(result, 0)
        script = (task_dir / "build_deck.py").read_text(encoding="utf-8")
        self.assertIn("direct_build_prompt_manifest.json", script)
        self.assertIn("direct_build_packet_01.md", script)
        self.assertIn("def slide_1(", script)
        self.assertIn("render_market_status_page(", script)
        self.assertNotIn("analysis_report.md", script)
        self.assertNotIn("slide_story.json", script)
        self.assertNotIn("/source/", script)
```

- [ ] **Step 2: Run the targeted test to verify it fails**

Run:

```bash
python3 -m unittest tests.test_local_pipeline.LocalPipelineTests.test_scaffold_direct_build_script_uses_locked_manifest_only
```

Expected: FAIL because `cmd_scaffold_direct_build_script` does not exist yet.

- [ ] **Step 3: Add one long-deck continuation test**

```python
    def test_scaffold_can_bind_all_slides_for_medical_longdeck_fixture(self) -> None:
        ...
        self.assertIn("def slide_13(", script)
        self.assertIn("render_ref_mck_research_agenda_page(", script)
```

- [ ] **Step 4: Run the long-deck test to verify it fails**

Run:

```bash
python3 -m unittest tests.test_prompt_plan_evidence.PromptPlanEvidenceTests.test_scaffold_can_bind_all_slides_for_medical_longdeck_fixture
```

Expected: FAIL for the same missing-command reason.

### Task 2: Implement Minimal Scaffold Generator

**Files:**
- Modify: `scripts/paopao_run.py`
- Test: `tests/test_local_pipeline.py`

- [ ] **Step 1: Add the smallest command surface**

```python
def cmd_scaffold_direct_build_script(args: argparse.Namespace) -> int:
    task_dir = Path(args.task_dir).resolve()
    expected = expected_pages_from_task(task_dir)
    if not expected:
        raise SystemExit("缺少预期页数。请先初始化任务。")
    ...
```

- [ ] **Step 2: Generate the scaffold from the locked manifest**

```python
manifest = json.loads(direct_build_prompt_manifest_path(task_dir).read_text(encoding="utf-8"))
slides = manifest.get("slides", [])
script = render_direct_build_scaffold(task_dir, slides)
(task_dir / "build_deck.py").write_text(script, encoding="utf-8")
return 0
```

- [ ] **Step 3: Register the CLI command**

```python
scaffold = sub.add_parser(
    "scaffold-direct-build-script",
    help="基于锁定的 direct build manifest 生成可复现的 build_deck.py 脚手架",
)
scaffold.add_argument("--task-dir", required=True)
scaffold.add_argument("--force", action="store_true")
scaffold.set_defaults(func=cmd_scaffold_direct_build_script)
```

- [ ] **Step 4: Run the two targeted tests to verify they pass**

Run:

```bash
python3 -m unittest \
  tests.test_local_pipeline.LocalPipelineTests.test_scaffold_direct_build_script_uses_locked_manifest_only \
  tests.test_prompt_plan_evidence.PromptPlanEvidenceTests.test_scaffold_can_bind_all_slides_for_medical_longdeck_fixture
```

Expected: PASS

### Task 3: Use The Scaffold On A Longer Krohne Task

**Files:**
- Create: `output/krohne-interview-10p/`
- Modify: `tests/test_prompt_story_selection.py`
- Test: `tests/test_prompt_story_selection.py`

- [ ] **Step 1: Create a 10-page Krohne task fixture or continuation task**

Run:

```bash
python3 scripts/paopao_run.py make-deck \
  --name krohne-interview-10p \
  --source output/krohne-interview-5p/source/科隆\(KROHNE\)电磁流量计专家访谈纪要.docx \
  --pages 10 \
  --language zh \
  --focus "公司概况、型号结构、配置定价、渠道折扣、行业机会、竞争启示"
```

- [ ] **Step 2: Reuse or extend analysis artifacts, then generate prompt plan and packets**

Run:

```bash
python3 scripts/paopao_run.py plan-prompts --task-dir output/krohne-interview-10p --pages 10 --topic "科隆电磁流量计专家访谈纪要"
python3 scripts/paopao_run.py prepare-direct-build-packets --task-dir output/krohne-interview-10p
python3 scripts/paopao_run.py scaffold-direct-build-script --task-dir output/krohne-interview-10p --force
```

- [ ] **Step 3: Add a regression test that the 10-page plan is not collapsed back to 5 pages**

```python
    def test_select_prompt_plan_can_expand_krohne_to_ten_pages(self) -> None:
        ...
        self.assertEqual(len(plan["slides"]), 10)
```

- [ ] **Step 4: Run the targeted regression test**

Run:

```bash
python3 -m unittest tests.test_prompt_story_selection.PromptStorySelectionTests.test_select_prompt_plan_can_expand_krohne_to_ten_pages
```

Expected: PASS

### Task 4: Full Verification And Commit

**Files:**
- Modify: `scripts/paopao_run.py`
- Modify: `tests/test_local_pipeline.py`
- Modify: `tests/test_prompt_plan_evidence.py`
- Modify: `tests/test_prompt_story_selection.py`

- [ ] **Step 1: Run the focused suite**

```bash
python3 -m unittest \
  tests/test_prompt_story_selection.py \
  tests/test_prompt_plan_evidence.py \
  tests/test_local_pipeline.py
```

- [ ] **Step 2: Run one end-to-end command check on the longer Krohne task**

```bash
python3 scripts/paopao_run.py check --task-dir output/krohne-interview-10p --stage analysis
python3 scripts/paopao_run.py check --task-dir output/krohne-interview-10p --stage pipeline
```

- [ ] **Step 3: Commit only the relevant files**

```bash
git add scripts/paopao_run.py tests/test_local_pipeline.py tests/test_prompt_plan_evidence.py tests/test_prompt_story_selection.py docs/superpowers/plans/2026-07-06-build-scaffold-and-longdeck.md output/krohne-interview-10p
git commit -m "feat: scaffold direct build scripts for longer decks"
```
