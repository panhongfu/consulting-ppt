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
        "当前这个产品运行时只支持 direct PPTX 产线。"
        "请使用当前的 paopao_run.py make-deck 流程重新创建任务。"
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
        return [f"qa/direct_build_prompt_manifest.json 无法解析：{exc}"]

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
            issues.append(f"qa/direct_build_prompt_manifest.json 第 {idx} 页缺少选中的原生页型；请刷新 packets")
    return issues


def _direct_build_staleness_issues(task_dir: Path) -> list[str]:
    manifest_path = task_dir / "qa" / "direct_build_prompt_manifest.json"
    build_script = task_dir / "build_deck.py"
    pptx = task_dir / "pptx" / "deck.pptx"
    issues: list[str] = []
    if build_script.exists() and not _file_is_after(build_script, manifest_path):
        issues.append("build_deck.py 早于最新的 direct build packets；请基于当前 packets 重建 PPTX")
    if pptx.exists() and build_script.exists() and not _file_is_after(pptx, build_script):
        issues.append("pptx/deck.pptx 早于 build_deck.py；请重新 build 并重新渲染预览图")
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
            "label": "分析与页型选择",
            "next_action": (
                "读完整份源材料，写足量的 analysis_report，补证据地图和逐页证据规划，"
                "然后运行 plan-prompts，再写 prompt_selection_audit。"
                "25 页及以下要尽量选择不重复的页型。最后运行 check --stage analysis。"
            ),
        },
        {
            "id": "pptx",
            "label": "直接 PPTX 结构与像素 QA",
            "next_action": (
                "运行 prepare-direct-build-packets，只基于锁定 packet 和 deck_frame 构建，"
                "然后运行 render-pptx-previews。逐页查看 qa/pptx_actual/slide-*.jpg，"
                "必要时至少修一轮，再补全 qa/powerpoint_review.json 的逐页证据。"
            ),
        },
        {
            "id": "delivery",
            "label": "最终交付",
            "next_action": "直接 PPTX 结构检查通过后，再运行 finalize-delivery。",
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
            "研究与页型规划边界：你必须亲自读完整份 PDF / 源材料；任何抽取出来的证据索引都只是可选加速工具，"
            "不能替代或主导你的编辑判断。"
            f"{user_progress_contract()} "
            "后续 build 阶段不得重新打开 PDF / 源材料。\n"
            f"语言合同：请用 {task_language} 写足量、可直接支撑建页的 analysis_report.md、slide_story.json 和 prompt_selection_audit.md。"
            "页面蓝图只当内部结构使用，不是给用户看的内容。\n"
            "请产出直接构建 PPTX 所需的规划产物：\n"
            "  0. 仅作可选加速：paopao_run.py extract-evidence-pool --task-dir <dir>。不要把它当成真正的分析来源\n"
            "  1. analysis/analysis_report.md：完整读源、整理高密度证据地图、编辑判断、逐页证据规划、限制与注意事项，"
            "信息量要足够填满每一页；不要写成简版、缩写版或教学摘要\n"
            "  2. analysis/slide_story.json：每页只写轻量的角色/方向提示。它只是路由提示，不是下游内容的唯一来源\n"
            "  3. 运行：paopao_run.py plan-prompts --task-dir <dir>\n"
            "     这一步会给每页记录内部页面骨架。25 页及以下的整份演示稿要尽量保持页型明显不同，不要重复同一视觉形态。\n"
            "  4. analysis/prompt_selection_audit.md：基于源材料说明为什么这页骨架适合这页论证；不要把内部文件名或结构名直接告诉用户\n"
            "完成后运行：paopao_run.py next --task-dir <dir>"
        )
        state["issues"] = analysis_issues
        return state

    packet_manifest = task_dir / "qa" / "direct_build_prompt_manifest.json"
    if not packet_manifest.exists():
        state["step"] = "prepare_direct_build_packets"
        state["step_number"] = 2
        state["instruction"] = (
            "运行：paopao_run.py prepare-direct-build-packets --task-dir <dir>\n"
            "这一步会把已确认的视觉系统、选中的内部页型、分析上下文和可编辑 PPTX 输出约束锁进 "
            "qa/direct_build_prompt_packets/direct_build_packet_XX.md。"
            "build 阶段必须只使用这些 packet 作为页面生成输入。"
        )
        return state

    packet_refresh_issues = _direct_packet_refresh_issues(task_dir, expected)
    if packet_refresh_issues:
        state["step"] = "prepare_direct_build_packets"
        state["step_number"] = 2
        state["instruction"] = (
            "这个任务目录可以继续复用。只是当前锁定 packet 使用了旧版或不匹配的规则，所以 build 前要先刷新：\n"
            "  paopao_run.py prepare-direct-build-packets --task-dir <dir>\n"
            "然后再运行 next。不要让用户在新旧任务之间做选择。"
        )
        state["issues"] = packet_refresh_issues
        return state

    build_staleness_issues = _direct_build_staleness_issues(task_dir)
    if build_staleness_issues:
        state["step"] = "build_direct_pptx"
        state["step_number"] = 3
        state["instruction"] = (
            continuation +
            "当前规划 packet 是新的，但已经生成出来的 PPTX 产物落后于当前 packet / build 状态。"
            "请只基于 qa/direct_build_prompt_packets/direct_build_packet_XX.md 重新构建这个任务。"
            "每页都必须通过 qa/direct_build_prompt_manifest.json 里绑定的原生页型来渲染；"
            "不要再用本地 card/table/flow helper 手工拼正文布局。保存为 pptx/deck.pptx，"
            "然后运行：paopao_run.py render-pptx-previews --task-dir <dir> --pptx pptx/deck.pptx"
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
            "Build 阶段的上下文边界：只读 qa/direct_build_prompt_packets/direct_build_packet_XX.md 和 deck_frame.py。"
            "不要再读 PDF / source、analysis_report、SYSTEM_PROMPT.md、原始内部蓝图、旧 build 脚本或旧草稿。\n"
            "每个 packet 已经包含视觉系统、选中的页型、分析上下文和 deck_frame 输出约束。请直接执行 packet。"
            "build_deck.py 必须绑定 qa/direct_build_prompt_manifest.json 里的 packet hash，并为每页调用选中的原生页型。"
            "不要自定义本地 card/table/flow helper，也不要用低层 primitive 手工重搭正文布局。"
            "要主动使用 packet 里的完整分析上下文来填模块；slide orientation 只是提示，不应限制信息密度。"
            "正文模块必须纵向尽量填满 main band，均匀落到 takeaway 上方附近，不要在 takeaway 上方留下长白带。"
            "不要把模板名、内部蓝图名、renderer 名称或结构库里的示例行业告诉用户。"
            "结果保存到 pptx/deck.pptx。\n"
            "然后运行：paopao_run.py render-pptx-previews --task-dir <dir> --pptx pptx/deck.pptx"
        )
        return state

    pptx_issues: list[str] = []
    check_pptx_file(pptx, expected, pptx_issues)
    if pptx_issues:
        state["step"] = "pptx_fix"
        state["step_number"] = 3
        state["instruction"] = (
            continuation
            + "先修复下面这些直接 PPTX 结构问题，再重新运行 next。"
            "如果这是续写任务，而且前面的页面已经存在，就保留已有页面，只补后面的缺失页；"
            "除非某条具体 QA 问题明确点名要改前面的某一页。"
        )
        state["issues"] = pptx_issues
        return state

    pipeline_issues: list[str] = []
    pipeline_counts = check_pipeline_contract(task_dir, expected, pptx, pipeline_issues)
    if pipeline_issues:
        state["step"] = "powerpoint_review"
        state["step_number"] = 3
        state["instruction"] = (
            "Co work 像素复核循环是强制步骤。若 qa/pptx_actual_manifest.json 或 slide JPG 缺失 / 过期，"
            "先运行 render-pptx-previews。逐页查看 qa/pptx_actual/slide-*.jpg，默认先假设有问题，再检查"
            "重叠、溢出、安全区入侵、间距、对比度、残留占位词和过大留白。"
            "只要发现问题，就至少完成一轮“修改后重渲染”。然后在 PowerPoint 里真正打开当前 PPTX 一次，"
            "补全 qa/powerpoint_review.json，确保 pixel_review_completed=true、reviewed_all_slides=true、"
            "revision_rounds_completed>=1，并写出逐页证据。"
            "如果页面太稀，就补证据或第二层信息；如果太挤，就删内容或缩一档字号。\n"
            "然后运行：paopao_run.py check --task-dir <dir> --stage pptx --pptx pptx/deck.pptx"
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
        state["instruction"] = "所有检查都已通过，可以交付。"
        return state

    state["step"] = "finalize"
    state["step_number"] = 4
    state["instruction"] = (
        "直接 PPTX 检查已经通过。运行：\n"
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
