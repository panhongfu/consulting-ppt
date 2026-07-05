#!/usr/bin/env python3
"""验证本地中文化精简版仓库的关键状态。"""

from __future__ import annotations

import re
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
README = ROOT / "README.md"
SKILL = ROOT / "SKILL.md"
RUNNER = ROOT / "scripts" / "paopao_run.py"

UNWANTED_FILES = [
    ROOT / "scripts" / "paopao_auth.py",
    ROOT / "scripts" / "paopao_update.py",
    ROOT / "scripts" / "paopao_file_manifest.py",
]

README_REQUIRED = [
    "# 本地咨询风 PPT 工具",
    "## 能力范围",
    "## 快速开始",
]

SKILL_REQUIRED = [
    "# 本地咨询风 PPT",
    "只使用本地文件与本地脚本",
    "不要调用远端授权、更新或配额流程",
]

RUNNER_REQUIRED = [
    "make-deck",
    "plan-prompts",
    "prepare-direct-build-packets",
    "render-pptx-previews",
    "finalize-delivery",
]

RUNNER_FORBIDDEN_PATTERNS = [
    r'sub\.add_parser\(\s*"fetch-workflow"',
    r'sub\.add_parser\(\s*"update"',
    r"PAOPAO_AUTH_URL",
]


def main() -> int:
    issues: list[str] = []

    if not README.exists():
        issues.append("README.md 缺失")
    else:
        text = README.read_text(encoding="utf-8")
        for snippet in README_REQUIRED:
            if snippet not in text:
                issues.append(f"README.md 缺少：{snippet}")

    if not SKILL.exists():
        issues.append("SKILL.md 缺失")
    else:
        text = SKILL.read_text(encoding="utf-8")
        for snippet in SKILL_REQUIRED:
            if snippet not in text:
                issues.append(f"SKILL.md 缺少：{snippet}")

    if not RUNNER.exists():
        issues.append("scripts/paopao_run.py 缺失")
    else:
        text = RUNNER.read_text(encoding="utf-8")
        for snippet in RUNNER_REQUIRED:
            if snippet not in text:
                issues.append(f"paopao_run.py 缺少命令/阶段：{snippet}")
        for pattern in RUNNER_FORBIDDEN_PATTERNS:
            if re.search(pattern, text):
                issues.append(f"paopao_run.py 仍包含不应保留的内容：{pattern}")

    for path in UNWANTED_FILES:
        if path.exists():
            issues.append(f"仍存在应删除文件：{path.relative_to(ROOT)}")

    if issues:
        print("验证失败：")
        for issue in issues:
            print(f"- {issue}")
        return 1

    print("ok: 本地中文化精简版仓库通过关键验证")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
