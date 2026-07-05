---
name: "paopao-ppt-local-zh"
description: "当需要基于源材料生成可编辑的咨询风 PPTX，并希望使用中文产线完成分析、页型选择、构建与质检时使用。"
---

# 咨询风 PPT

## 使用边界

- 只使用当前目录脚本与用户提供的材料。
- 用户可见面只给最终 PPTX 与简短进度。
- 分析文件、质检文件、构建中间件默认都视为内部产物。

## 能力

- 读源材料
- 做分析
- 自动决定每页结构
- 构建可编辑 PPTX
- 执行交付前 QA

## 入口

统一使用 `scripts/paopao_run.py`。

开始前先用验证器确认仓库状态：

```bash
python3 scripts/validate_local_zh_repo.py
```

当前技能已优先安装到：

```bash
~/.agents/skills/paopao-ppt-local-zh
```

## 使用原则

- 先分析，再选页型，再构建，再质检。
- 只交付最终 PPTX，不暴露内部文件。
- 页面要追求高密度、强结论、强证据。
