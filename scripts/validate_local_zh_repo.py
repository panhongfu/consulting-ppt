#!/usr/bin/env python3
"""验证本地中文化精简版仓库的关键状态。"""

from __future__ import annotations

import re
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
README = ROOT / "README.md"
SKILL = ROOT / "SKILL.md"
INNER_SKILL = ROOT / "skills" / "paopao-ppt" / "SKILL.md"
DIRECT_GUIDE = ROOT / "reference" / "direct_pptx_guide.md"
PROMPT_INDEX = ROOT / "prompts" / "INDEX.md"
SYSTEM_PROMPT = ROOT / "prompts" / "SYSTEM_PROMPT.md"
PLUGIN_JSON = ROOT / ".codex-plugin" / "plugin.json"
RUNNER = ROOT / "scripts" / "paopao_run.py"
INSTALLED_SKILL_DIR = Path.home() / ".agents" / "skills" / "paopao-ppt-local-zh"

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

INNER_SKILL_REQUIRED = [
    "# 本地咨询风 PPT 产线",
    "默认路径：源材料 -> 分析 -> 选页型",
    "不要调用远端更新、授权或配额流程",
]

DIRECT_GUIDE_REQUIRED = [
    "# 直接构建 PPTX 指南",
    "## 目标函数",
    "## 工作流",
    "## 区域计算器",
]

PROMPT_INDEX_REQUIRED = [
    "# 本地 Prompt 库索引",
    "## 当前可用模板",
    "02D_flow_diagram_with_detail_panels.md",
]

SYSTEM_PROMPT_REQUIRED = [
    "# 本地系统提示词",
    "## 每页最终提示词的包装结构",
    "## 视觉语言",
]

PLUGIN_JSON_REQUIRED = [
    "本地中文化咨询风 PPT 产线",
    "把源材料转成可编辑的咨询风 PPTX",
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

    if not INNER_SKILL.exists():
        issues.append("skills/paopao-ppt/SKILL.md 缺失")
    else:
        text = INNER_SKILL.read_text(encoding="utf-8")
        for snippet in INNER_SKILL_REQUIRED:
            if snippet not in text:
                issues.append(f"skills/paopao-ppt/SKILL.md 缺少：{snippet}")

    if not DIRECT_GUIDE.exists():
        issues.append("reference/direct_pptx_guide.md 缺失")
    else:
        text = DIRECT_GUIDE.read_text(encoding="utf-8")
        for snippet in DIRECT_GUIDE_REQUIRED:
            if snippet not in text:
                issues.append(f"reference/direct_pptx_guide.md 缺少：{snippet}")

    if not PROMPT_INDEX.exists():
        issues.append("prompts/INDEX.md 缺失")
    else:
        text = PROMPT_INDEX.read_text(encoding="utf-8")
        for snippet in PROMPT_INDEX_REQUIRED:
            if snippet not in text:
                issues.append(f"prompts/INDEX.md 缺少：{snippet}")

    if not SYSTEM_PROMPT.exists():
        issues.append("prompts/SYSTEM_PROMPT.md 缺失")
    else:
        text = SYSTEM_PROMPT.read_text(encoding="utf-8")
        for snippet in SYSTEM_PROMPT_REQUIRED:
            if snippet not in text:
                issues.append(f"prompts/SYSTEM_PROMPT.md 缺少：{snippet}")

    if not PLUGIN_JSON.exists():
        issues.append(".codex-plugin/plugin.json 缺失")
    else:
        text = PLUGIN_JSON.read_text(encoding="utf-8")
        for snippet in PLUGIN_JSON_REQUIRED:
            if snippet not in text:
                issues.append(f".codex-plugin/plugin.json 缺少：{snippet}")

    if not INSTALLED_SKILL_DIR.exists():
        issues.append(f"未安装到 ~/.agents/skills：{INSTALLED_SKILL_DIR}")
    else:
        installed_skill = INSTALLED_SKILL_DIR / "SKILL.md"
        if not installed_skill.exists():
            issues.append(f"技能安装目录缺少 SKILL.md：{INSTALLED_SKILL_DIR}")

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
