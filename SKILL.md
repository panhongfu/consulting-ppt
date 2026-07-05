---
name: "paopao-ppt-local-zh"
description: "当需要基于本地源材料生成可编辑的咨询风 PPTX，并且希望使用去掉远端授权与更新壳子的中文本地产线时使用。"
---

# 本地咨询风 PPT

## 使用边界

- 只使用本地文件与本地脚本。
- 不要调用远端授权、更新或配额流程。
- 不要依赖私有 prompt 下发或远端 runtime 拉取。

## 当前目标

这个副本要保留原版最有价值的本地产线能力：

- 读源材料
- 做分析
- 自动决定每页结构
- 构建可编辑 PPTX
- 执行交付前 QA

同时删掉这些外围壳子：

- 授权
- 配额
- 更新
- 远端 workflow 拉取
- 商业保护性外壳

## 当前入口

后续以本地版 `scripts/paopao_run.py` 为统一入口。

在精简完成前，先用验证器确认仓库状态：

```bash
python3 scripts/validate_local_zh_repo.py
```

当前技能已优先安装到：

```bash
~/.agents/skills/paopao-ppt-local-zh
```

## 改造原则

- 能直接保留的原版本地能力，优先直接保留。
- 缺失但必要的部分，在本地补齐。
- 除代码外，能改中文的地方尽量改成中文。
