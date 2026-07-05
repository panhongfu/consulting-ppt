# 咨询风 PPT 工具

这个 skill 用来把源材料整理成可编辑的咨询风 PPTX。

核心能力：

- 读取源材料
- 形成分析结果
- 自动决定页面结构
- 用页面框架生成可编辑 PPTX
- 在交付前执行质检

## 能力范围

主要入口与说明：

- `scripts/deck_frame.py`：页面框架与页面组件
- `scripts/paopao_run.py`：产线主入口
- `scripts/paopao_pipeline_state.py`：阶段机与下一步控制
- `scripts/paopao_delivery_*`：交付清理与交付检查
- `reference/direct_pptx_guide.md`：直接构建 PPTX 的规则说明

## 快速开始

技能安装位：

```bash
~/.agents/skills/paopao-ppt-local-zh
```

先运行仓库验证器：

```bash
python3 scripts/validate_local_zh_repo.py
```

再运行环境检查：

```bash
python3 scripts/paopao_run.py doctor
```

## 目录说明

- `SKILL.md`：顶层使用说明
- `skills/paopao-ppt/SKILL.md`：实际产线说明
- `scripts/`：本地产线脚本
- `prompts/`：提示模板与索引
- `reference/`：构建与排版参考

## 使用原则

- 先读材料，再决定页型
- 先锁定构建包，再生成 PPTX
- 只交付最终 PPTX，不暴露内部分析与质检产物
