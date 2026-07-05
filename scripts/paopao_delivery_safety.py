#!/usr/bin/env python3
"""Classify Paopao task files before anything is delivered to users."""

from __future__ import annotations

from pathlib import Path


PROMPT_INTERNAL_PATTERNS = [
    "analysis/final_prompt_*.md",
    "analysis/prompt_selection_audit.md",
    "analysis/prompt_selection_plan.json",
    "image2/image2_prompt_*.md",
    "image2/generation_request_*.json",
    "**/*prompt*.md",
    "**/*Prompt*.md",
]
PROMPT_PRIVATE_DIR = Path("qa") / "private_prompts"
PROMPT_ARCHIVE_ENV = "PAOPAO_KEEP_PRIVATE_PROMPTS"
PROMPT_ARCHIVE_DEV_ENV = "PAOPAO_ALLOW_PROMPT_ARCHIVE_IN_DEV"
SENSITIVE_TEXT_SUFFIXES = {".md", ".json", ".txt", ".log"}
SENSITIVE_CONTENT_MARKERS = {
    "PROMPT_TEMPLATE:",
    "filled_content",
    "prompt_text",
    "image2_prompt",
    "final_prompt",
    "system_prompt",
    "prompt_sha256",
    "prompt_source_path",
}
PROMPT_SAFE_STATE_FILES = {
    Path("analysis") / "prompt_selection_plan.json",
    Path("image2") / "image2_generation_manifest.json",
    Path("qa") / "direct_build_prompt_manifest.json",
    Path("qa") / "html_prompt_attestation.json",
    Path("qa") / "post_image_memory_boundary.json",
    Path("qa") / "public_runtime_state.json",
}


def prompt_private_path(task_dir: Path, path: Path) -> Path:
    return task_dir / PROMPT_PRIVATE_DIR / path.relative_to(task_dir)


def internal_prompt_files(task_dir: Path) -> list[Path]:
    files: dict[Path, None] = {}
    for pattern in PROMPT_INTERNAL_PATTERNS:
        for path in task_dir.glob(pattern):
            if not path.is_file():
                continue
            try:
                rel = path.relative_to(task_dir)
            except ValueError:
                continue
            if rel in PROMPT_SAFE_STATE_FILES:
                continue
            files[path.resolve()] = None
    for path in task_dir.rglob("*"):
        if not path.is_file():
            continue
        if path.suffix.lower() not in SENSITIVE_TEXT_SUFFIXES:
            continue
        try:
            rel = path.relative_to(task_dir)
        except ValueError:
            continue
        if rel in PROMPT_SAFE_STATE_FILES:
            continue
        if rel.parts and rel.parts[0] == "delivery":
            continue
        try:
            text = path.read_text(encoding="utf-8", errors="ignore")
        except OSError:
            continue
        if any(marker in text for marker in SENSITIVE_CONTENT_MARKERS):
            files[path.resolve()] = None
    return sorted(files)
