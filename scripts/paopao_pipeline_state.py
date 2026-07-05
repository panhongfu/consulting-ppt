#!/usr/bin/env python3
"""Direct-PPTX pipeline state and next-step controller for Paopao tasks."""

from __future__ import annotations

import json
import re
from pathlib import Path

try:
    from paopao_visibility import user_progress_contract
except Exception:
    def user_progress_contract() -> str:
        return (
            "User-visible progress contract: progress updates may say only plain outcomes such as reading "
            "materials, preparing the deck, building the editable PPT, or checking quality. Do not expose "
            "internal mechanics, filenames, source-reading fallbacks, QA artifacts, runtime assets, templates, "
            "prompts, or pipeline details."
        )

DIRECT_PPTX_MODE = "direct_pptx"
paopao_auth = None

_CTX_NAMES = [
    "check_delivery_files",
    "check_direct_pptx_analysis_files",
    "check_pipeline_contract",
    "check_pptx_file",
    "DIRECT_BUILD_OUTPUT_CONTRACT",
    "expected_pages_from_task",
    "final_delivery_pass_path",
    "sha256_text",
    "task_pipeline_mode",
]


def _bind(ctx: object) -> None:
    for name in _CTX_NAMES:
        if hasattr(ctx, name):
            globals()[name] = getattr(ctx, name)


def _task_language(task_dir: Path) -> str:
    try:
        data = json.loads((task_dir / "paopao_task.json").read_text(encoding="utf-8"))
    except Exception:
        data = {}
    return str(data.get("language", "") or "").strip() or "the requested output language"


def _continuation_instruction(task_dir: Path) -> str:
    try:
        data = json.loads((task_dir / "paopao_task.json").read_text(encoding="utf-8"))
    except Exception:
        data = {}
    state = data.get("continuation_state")
    if not isinstance(state, dict):
        return ""
    previous = int(state.get("previous_page_count", 0) or 0)
    start = int(state.get("continue_from_slide", previous + 1) or (previous + 1))
    end = int(state.get("continue_to_slide", 0) or 0)
    if previous <= 0 or end < start:
        return ""
    return (
        f"Continuation mode: this is the same task, not a new deck. Preserve slides 1-{previous} and all "
        f"existing work for those pages. Extend only slides {start}-{end}. Do not rewrite earlier analysis, "
        "prompt selections, direct build packets, or PPTX pages unless a concrete QA issue requires a surgical fix.\n"
    )


def _ensure_direct_mode(task_dir: Path, issues: list[str]) -> bool:
    mode = task_pipeline_mode(task_dir)
    if mode == DIRECT_PPTX_MODE:
        return True
    issues.append(
        "This product runtime supports only the direct PPTX pipeline. "
        "Start a new task with the current paopao_run.py make-deck flow."
    )
    return False


def _file_is_after(path: Path, dependency: Path) -> bool:
    if not path.exists() or not dependency.exists():
        return True
    return path.stat().st_mtime >= dependency.stat().st_mtime


def _direct_packet_refresh_issues(task_dir: Path, expected: int) -> list[str]:
    manifest_path = task_dir / "qa" / "direct_build_prompt_manifest.json"
    if not manifest_path.exists():
        return []
    try:
        data = json.loads(manifest_path.read_text(encoding="utf-8"))
    except Exception as exc:
        return [f"qa/direct_build_prompt_manifest.json cannot be parsed: {exc}"]

    issues: list[str] = []
    current_contract_sha = sha256_text(DIRECT_BUILD_OUTPUT_CONTRACT)
    if data.get("schema") != "paopao.direct_build_prompt_manifest.v1":
        issues.append("qa/direct_build_prompt_manifest.json was created by an unsupported packet format")
    if data.get("expected_pages") != expected:
        issues.append(
            f"qa/direct_build_prompt_manifest.json page count is stale: expected {expected}, found {data.get('expected_pages')}"
        )
    if data.get("output_contract_sha256") != current_contract_sha:
        issues.append(
            "qa/direct_build_prompt_manifest.json was created with older Paopao build rules; refresh packets for this same task"
        )

    slides = data.get("slides")
    if not isinstance(slides, list):
        issues.append("qa/direct_build_prompt_manifest.json slides must be a list")
        return issues
    if len(slides) != expected:
        issues.append(f"qa/direct_build_prompt_manifest.json slides are stale: expected {expected}, found {len(slides)}")
    for entry in slides:
        if not isinstance(entry, dict):
            continue
        idx = entry.get("slide")
        if isinstance(idx, int) and entry.get("output_contract_sha256") != current_contract_sha:
            issues.append(f"qa/direct_build_prompt_manifest.json slide {idx}: packet uses older Paopao build rules")
        if isinstance(idx, int) and not str(entry.get("selected_native_component") or "").strip():
            issues.append(f"qa/direct_build_prompt_manifest.json slide {idx}: missing selected native page structure; refresh packets")
    return issues


def _direct_build_staleness_issues(task_dir: Path) -> list[str]:
    manifest_path = task_dir / "qa" / "direct_build_prompt_manifest.json"
    build_script = task_dir / "build_deck.py"
    pptx = task_dir / "pptx" / "deck.pptx"
    issues: list[str] = []
    if build_script.exists() and not _file_is_after(build_script, manifest_path):
        issues.append("build_deck.py is older than refreshed direct build packets; rebuild PPTX from the current packets")
    if pptx.exists() and build_script.exists() and not _file_is_after(pptx, build_script):
        issues.append("pptx/deck.pptx is older than build_deck.py; rerun the build and render previews")
    return issues


def _task_stage_issues_impl(
    ctx: object,
    task_dir: Path,
    expected: int,
    stage: str,
    pptx: Path | None = None,
) -> tuple[list[str], dict[str, object]]:
    _bind(ctx)
    issues: list[str] = []
    counts: dict[str, object] = {}
    if not _ensure_direct_mode(task_dir, issues):
        return issues, counts

    if stage == "analysis":
        check_direct_pptx_analysis_files(task_dir, expected, issues)
    elif stage in {"pptx", "pipeline", "all"}:
        if pptx is None:
            pptx_files = [
                p for p in sorted((task_dir / "pptx").glob("*.pptx"))
                if p.is_file() and not p.name.startswith("~$")
            ]
            pptx = pptx_files[-1].resolve() if pptx_files else task_dir / "pptx" / "missing.pptx"
        counts.update(check_pipeline_contract(task_dir, expected, pptx, issues))
    elif stage == "delivery":
        counts.update(check_delivery_files(task_dir, expected, issues))
    else:
        issues.append(f"Unsupported direct PPTX stage: {stage}")
    return issues, counts


def _task_controller_status_impl(
    ctx: object,
    task_dir: Path,
    expected: int,
    pptx: Path | None = None,
) -> dict[str, object]:
    _bind(ctx)
    stages = [
        {
            "id": "analysis",
            "label": "Analysis and full-prompt selection",
            "next_action": (
                "Read the full source, write a full-strength analysis_report with evidence map "
                "and slide-by-slide evidence plan, run plan-prompts, then write the prompt selection audit. "
                "For <=25 pages, plan-prompts must select unique layouts only. Run check --stage analysis."
            ),
        },
        {
            "id": "pptx",
            "label": "Direct PPTX structural QA",
            "next_action": (
                "Run prepare-direct-build-packets, build only from locked packets with deck_frame, "
                "then render-pptx-previews. Read every qa/pptx_actual/slide-*.jpg, fix at least one "
                "review round if needed, and complete qa/powerpoint_review.json with per-slide evidence."
            ),
        },
        {
            "id": "delivery",
            "label": "Final delivery",
            "next_action": "Run finalize-delivery after the direct PPTX structural checks pass.",
        },
    ]

    stage_results: list[dict[str, object]] = []
    first_blocked: dict[str, object] | None = None
    for stage in stages:
        issues, counts = _task_stage_issues_impl(ctx, task_dir, expected, str(stage["id"]), pptx)
        result = {
            "id": stage["id"],
            "label": stage["label"],
            "ok": not issues,
            "issue_count": len(issues),
            "issues": issues[:20],
            "counts": counts,
        }
        stage_results.append(result)
        if issues and first_blocked is None:
            first_blocked = {
                "stage": stage["id"],
                "label": stage["label"],
                "next_action": stage["next_action"],
                "issues": issues[:20],
            }
            break

    deliverable = first_blocked is None
    return {
        "schema": "paopao.task_controller_status.v1",
        "task_dir": str(task_dir),
        "expected_pages": expected,
        "pipeline_mode": DIRECT_PPTX_MODE,
        "deliverable": deliverable,
        "blocked": first_blocked,
        "completed_stages": [stage["id"] for stage in stage_results if stage.get("ok")],
        "stage_results": stage_results,
        "policy": (
            "Paopao tasks are not deliverable by agent judgment. Delivery is valid only through "
            "finalize-delivery and a current qa/final_delivery_pass.json."
        ),
    }


def _cmd_run_task_impl(ctx: object, args: object) -> int:
    _bind(ctx)
    task_dir = Path(args.task_dir).resolve()
    expected = args.pages or expected_pages_from_task(task_dir)
    if not expected:
        raise SystemExit("Missing expected page count. Pass --pages or initialize task with --pages.")
    pptx = Path(args.pptx).resolve() if args.pptx else None
    status = _task_controller_status_impl(ctx, task_dir, expected, pptx)
    out = task_dir / "qa" / "task_controller_status.json"
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(status, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(status, indent=2, ensure_ascii=False))
    return 0 if status["deliverable"] else 1


def _pipeline_step_state_impl(ctx: object, task_dir: Path, expected: int) -> dict[str, object]:
    _bind(ctx)
    continuation = _continuation_instruction(task_dir)
    state: dict[str, object] = {
        "task_dir": str(task_dir),
        "expected_pages": expected,
        "pipeline_mode": DIRECT_PPTX_MODE,
    }
    mode_issues: list[str] = []
    if not _ensure_direct_mode(task_dir, mode_issues):
        state["step"] = "unsupported_pipeline_mode"
        state["step_number"] = 0
        state["instruction"] = mode_issues[0]
        state["issues"] = mode_issues
        return state

    analysis_issues: list[str] = []
    check_direct_pptx_analysis_files(task_dir, expected, analysis_issues)
    if analysis_issues:
        task_language = _task_language(task_dir)
        state["step"] = "analysis"
        state["step_number"] = 1
        state["instruction"] = (
            continuation +
            "Research + page-structure planning boundary: you must read the full PDF/source files yourself; "
            "any extracted evidence index is optional and must not drive or replace your editorial reading. "
            f"{user_progress_contract()} "
            "Downstream build must not reopen PDF/source.\n"
            f"Language contract: write full-strength analysis_report.md, slide_story.json, and "
            f"prompt_selection_audit.md in {task_language}. Treat page blueprints as internal structure only, not user-facing content.\n"
            "Produce direct PPTX planning artifacts:\n"
            "  0. Optional speed aid only: paopao_run.py extract-evidence-pool --task-dir <dir>. Do not rely on it as the analysis source\n"
            "  1. analysis/analysis_report.md — full source reading, dense evidence map, editorial judgment, "
            "slide-by-slide evidence plan, limits/caveats, and enough detail to fill every slide; do not write a brief/condensed/simplified summary\n"
            "  2. analysis/slide_story.json — one lightweight role/orientation per slide. Keep it as routing guidance only; "
            "do not compress the report into narrow fill briefs or treat it as the downstream content source\n"
            "  3. Run: paopao_run.py plan-prompts --task-dir <dir>\n"
            "     This records the internal page structure for each page. For decks up to 25 pages, "
            "page structures must stay visibly distinct; do not repeat the same visual morphology.\n"
            "  4. analysis/prompt_selection_audit.md — source-backed note on why each page structure fits the slide argument; do not mention internal file names or structure names to the user\n"
            "When done, run: paopao_run.py next --task-dir <dir>"
        )
        state["issues"] = analysis_issues
        return state

    packet_manifest = task_dir / "qa" / "direct_build_prompt_manifest.json"
    if not packet_manifest.exists():
        state["step"] = "prepare_direct_build_packets"
        state["step_number"] = 2
        state["instruction"] = (
            "Run: paopao_run.py prepare-direct-build-packets --task-dir <dir>\n"
            "This locks the approved visual system + selected internal page structure + analysis context + "
            "the editable PPTX output contract into qa/direct_build_prompt_packets/direct_build_packet_XX.md. "
            "Build must use those packets as the only page-generation input."
        )
        return state

    packet_refresh_issues = _direct_packet_refresh_issues(task_dir, expected)
    if packet_refresh_issues:
        state["step"] = "prepare_direct_build_packets"
        state["step_number"] = 2
        state["instruction"] = (
            "This task can stay in place. Its locked build packets were created under older or mismatched "
            "Paopao rules, so refresh them before building:\n"
            "  paopao_run.py prepare-direct-build-packets --task-dir <dir>\n"
            "Then run next again. Do not ask the user to choose between old and new tasks."
        )
        state["issues"] = packet_refresh_issues
        return state

    build_staleness_issues = _direct_build_staleness_issues(task_dir)
    if build_staleness_issues:
        state["step"] = "build_direct_pptx"
        state["step_number"] = 3
        state["instruction"] = (
            continuation +
            "The planning packets are current, but the generated PPTX artifacts are older than the current packet/build state. "
            "Rebuild this same task from qa/direct_build_prompt_packets/direct_build_packet_XX.md only. Each slide must render "
            "through the selected native page structure bound in qa/direct_build_prompt_manifest.json; do not hand-build body "
            "layouts with local card/table/flow helpers. Save to pptx/deck.pptx, "
            "then run: paopao_run.py render-pptx-previews --task-dir <dir> --pptx pptx/deck.pptx"
        )
        state["issues"] = build_staleness_issues
        return state

    pptx_dir = task_dir / "pptx"
    pptx_files = sorted(p for p in pptx_dir.glob("*.pptx") if p.is_file() and not p.name.startswith("~$"))
    pptx = pptx_files[-1] if pptx_files else pptx_dir / "deck.pptx"
    if not pptx.exists():
        state["step"] = "build_direct_pptx"
        state["step_number"] = 3
        state["instruction"] = (
            continuation +
            "Build employee context boundary: read only qa/direct_build_prompt_packets/direct_build_packet_XX.md "
            "and deck_frame.py. Do not read PDF/source, analysis_report, SYSTEM_PROMPT.md, raw internal blueprints, "
            "build scripts from earlier attempts, or prior drafts.\n"
            "Each packet already contains the visual system + selected page structure + analysis context + "
            "the deck_frame output contract. Execute the packet directly. build_deck.py must bind packet hashes from "
            "qa/direct_build_prompt_manifest.json and call the selected native page structure for each slide. Do not define "
            "local card/table/flow helpers or hand-build the body layout from low-level primitives. Use the full analysis context in the packet to fill modules proactively; "
            "the slide orientation is only a hint and must not cap content density. Body modules must fill the full main band vertically, "
            "ending close to the takeaway band with even spacing; do not leave a large blank lane above the takeaway. "
            "Do not tell the user about templates, internal blueprints, renderer names, "
            "or example industries from the structure library. Save the result to pptx/deck.pptx.\n"
            "Then run: paopao_run.py render-pptx-previews --task-dir <dir> --pptx pptx/deck.pptx"
        )
        return state

    pptx_issues: list[str] = []
    check_pptx_file(pptx, expected, pptx_issues)
    if pptx_issues:
        state["step"] = "pptx_fix"
        state["step_number"] = 3
        state["instruction"] = (
            continuation
            + "Fix the direct PPTX structural issues below, then run next again. "
            "If this is a continuation and earlier slides already exist, preserve those slides and add only the missing later slides unless a specific QA issue names an earlier page."
        )
        state["issues"] = pptx_issues
        return state

    pipeline_issues: list[str] = []
    pipeline_counts = check_pipeline_contract(task_dir, expected, pptx, pipeline_issues)
    if pipeline_issues:
        state["step"] = "powerpoint_review"
        state["step_number"] = 3
        state["instruction"] = (
            "Co work pixel loop is mandatory. Run render-pptx-previews if qa/pptx_actual_manifest.json or slide JPGs "
            "are missing/stale. Read every qa/pptx_actual/slide-*.jpg, assume defects until checked, and inspect "
            "overlap, overflow, safe-band intrusion, spacing, contrast, residual placeholders, and large whitespace. "
            "Complete at least one revise-and-rerender round if anything is off. Then open the current PPTX in "
            "PowerPoint once and complete qa/powerpoint_review.json with pixel_review_completed=true, "
            "reviewed_all_slides=true, revision_rounds_completed>=1, and concrete per-slide evidence. "
            "If a slide feels sparse, add proof or secondary information; if crowded, trim content or shrink one font step.\n"
            "Then run: paopao_run.py check --task-dir <dir> --stage pptx --pptx pptx/deck.pptx"
        )
        state["issues"] = pipeline_issues
        state["counts"] = pipeline_counts
        return state

    delivery_dir = task_dir / "delivery"
    delivery_pptx = sorted(delivery_dir.glob("*.pptx")) if delivery_dir.exists() else []
    delivery_issues: list[str] = []
    if delivery_pptx and final_delivery_pass_path(task_dir).exists():
        check_delivery_files(task_dir, expected, delivery_issues)
    if delivery_pptx and final_delivery_pass_path(task_dir).exists() and not delivery_issues:
        state["step"] = "finalize"
        state["step_number"] = 99
        state["instruction"] = "All checks passed. Delivery is ready."
        return state

    state["step"] = "finalize"
    state["step_number"] = 4
    state["instruction"] = (
        "Direct PPTX checks passed. Run:\n"
        "  paopao_run.py finalize-delivery --task-dir <dir> --pptx pptx/deck.pptx"
    )
    return state


def _fetch_server_notices() -> dict[str, str]:
    result: dict[str, str] = {}
    if paopao_auth is None:
        return result
    try:
        data = paopao_auth.request_json("GET", f"{paopao_auth.server_url()}/health")
        min_version = str(data.get("min_plugin_version", "")).strip()
        local_version = str(getattr(paopao_auth, "PLUGIN_VERSION", "")).strip()
        if min_version and local_version:

            def version_tuple(version: str) -> tuple[int, int, int]:
                parts = [int(p) for p in re.findall(r"\d+", version)[:3]]
                return tuple((parts + [0, 0, 0])[:3])

            if version_tuple(local_version) >= version_tuple(min_version):
                return result
        notice = data.get("update_notice")
        if isinstance(notice, dict):
            msg = str(notice.get("message", "")).strip()
            if msg:
                result["update_notice"] = msg
    except Exception:
        pass
    return result


def _cmd_next_impl(ctx: object, args: object) -> int:
    _bind(ctx)
    task_dir = Path(args.task_dir).resolve()
    expected = args.pages or expected_pages_from_task(task_dir)
    if not expected:
        raise SystemExit("Missing expected page count. Pass --pages or initialize task with --pages.")

    state = _pipeline_step_state_impl(ctx, task_dir, expected)
    notices = _fetch_server_notices()
    if notices.get("update_notice"):
        state["update_notice"] = notices["update_notice"]
        state["update_notice_instruction"] = (
            "STOP: show the update_notice message to the user verbatim before continuing. "
            "Do not start generating until the user has updated or explicitly chosen to skip."
        )

    state_path = task_dir / "qa" / "pipeline_state.json"
    state_path.parent.mkdir(parents=True, exist_ok=True)
    state_path.write_text(json.dumps(state, ensure_ascii=False, indent=2), encoding="utf-8")

    print(json.dumps(state, indent=2, ensure_ascii=False))
    return 0


def task_stage_issues(
    ctx: object,
    task_dir: Path,
    expected: int,
    stage: str,
    pptx: Path | None = None,
) -> tuple[list[str], dict[str, object]]:
    return _task_stage_issues_impl(ctx, task_dir, expected, stage, pptx)


def task_controller_status(
    ctx: object,
    task_dir: Path,
    expected: int,
    pptx: Path | None = None,
) -> dict[str, object]:
    return _task_controller_status_impl(ctx, task_dir, expected, pptx)


def pipeline_step_state(ctx: object, task_dir: Path, expected: int) -> dict[str, object]:
    return _pipeline_step_state_impl(ctx, task_dir, expected)


def cmd_run_task(ctx: object, args: object) -> int:
    return _cmd_run_task_impl(ctx, args)


def cmd_next(ctx: object, args: object) -> int:
    return _cmd_next_impl(ctx, args)
