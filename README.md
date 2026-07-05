# 本地咨询风 PPT 工具

这是一个基于原版 `paopao-ppt` 做减法的本地化副本。

目标不是复刻它的商业外壳，而是保留最有价值的本地产线能力：

- 读取源材料
- 形成分析结果
- 自动决定页面结构
- 用本地页面框架生成可编辑 PPTX
- 在交付前执行本地 QA

## 能力范围

当前副本重点保留这些部分：

- `scripts/deck_frame.py`：本地页面框架与页面组件
- `scripts/paopao_run.py`：产线主入口
- `scripts/paopao_pipeline_state.py`：阶段机与下一步控制
- `scripts/paopao_delivery_*`：交付清理与交付检查
- `reference/direct_pptx_guide.md`：直接构建 PPTX 的规则说明

当前副本准备删除或替换这些部分：

- 远端授权
- 配额控制
- 更新与远端 runtime 拉取
- 私有 prompt 分发依赖

## 快速开始

当前还处于“本地精简改造”阶段。

当前技能安装位：

```bash
~/.agents/skills/paopao-ppt-local-zh
```

先运行仓库验证器，确认入口文档与目录状态是否符合目标：

```bash
python3 scripts/validate_local_zh_repo.py
```

后续本地版跑通后，会统一以中文命令说明为准。

## 目录说明

- `SKILL.md`：顶层使用说明
- `skills/paopao-ppt/SKILL.md`：本地中文化后的实际工作流说明
- `scripts/`：本地产线脚本
- `prompts/`：当前公开提示模板与索引
- `reference/`：构建与排版参考

## 当前原则

- 不直接修改原版目录
- 所有改造只发生在这个副本里
- 除代码外，能中文化的地方尽量中文化
- 优先保留原版已有的本地能力，再删去外围壳子
