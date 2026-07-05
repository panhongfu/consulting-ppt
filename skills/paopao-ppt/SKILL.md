---
name: "paopao-ppt"
description: "当需要基于本地源材料生成可编辑的咨询风 PPTX，并且希望使用本地中文化产线而不是原版远端壳子时使用。"
---

# 本地咨询风 PPT 产线

这个入口是 `paopao` 原版副本的本地中文化说明。

默认路径：源材料 -> 分析 -> 选页型 -> 锁定构建包 -> 生成可编辑 PPTX -> 预览图复核 -> 交付。

## 使用边界

- 只使用本地文件与本地脚本。
- 不要调用远端更新、授权或配额流程。
- 不要依赖私有 prompt 下发、远端 runtime 拉取或商业壳子能力。
- 用户可见面只给最终 PPTX 与简短进度；分析文件、QA 文件、构建中间件默认都视为内部产物。

## 先做什么

先跑环境检查：

```bash
python3 <plugin-root>/scripts/paopao_run.py doctor
```

如果 `doctor` 失败，只用一句普通中文告诉用户缺什么，然后先停下来修环境。

## 如何驱动产线

统一由 `next` 驱动，不要自己跳步骤。

```bash
python3 <plugin-root>/scripts/paopao_run.py next --task-dir output/<task-name>
```

如果还没有任务，就先初始化：

```bash
python3 <plugin-root>/scripts/paopao_run.py make-deck \
  --name <任务名> \
  --source /path/to/source.pdf \
  --pages <页数> \
  --language <语言> \
  --focus "<重点>"
```

## 开始前必须确认的 3 个输入

在 `make-deck` 之前必须确认：

1. 页数
2. 输出语言
3. 重点 / 希望强调的内容

不要从聊天语言或文件名里自行猜测。

## 阶段说明

1. `analysis`
   读完源材料，写出足够支撑高密度咨询风页面的分析。不是摘要，而是结论、证据、机制、数字、限制、每页证据规划。

2. `page_structure_selection`
   跑 `plan-prompts`，为每页选一个页面骨架。25 页及以下优先避免明显重复页型。

3. `direct_build_packets`
   跑 `prepare-direct-build-packets`，把视觉系统、页型、分析上下文和构建约束锁进 `qa/direct_build_prompt_packets/direct_build_packet_XX.md`。

4. `build`
   只读锁定后的构建包与 `deck_frame.py`，写一个 `build_deck.py` 生成可编辑 PPTX。

5. `pixel_qa`
   跑 `render-pptx-previews` 生成真实 PPTX 预览图，逐页检查排版、溢出、留白、对齐、层次，再修正。

6. `finalize`
   完成交付检查，只给最终 PPTX，不暴露内部分析、QA、构建脚本或提示模板。

## 构建 PPTX 的硬规则

开始写 `build_deck.py` 前必须先读：

```bash
cat <plugin-root>/reference/direct_pptx_guide.md
```

构建时只允许读取：

- `qa/direct_build_prompt_packets/direct_build_packet_XX.md`
- `qa/direct_build_prompt_manifest.json`
- `scripts/deck_frame.py`

不要在 build 阶段再去读源文件、`SYSTEM_PROMPT.md`、原始 prompt 模板、分析文件或旧版草稿。

## 代码层必须遵守

- 导入 `deck_frame.py`
- 用 `new_deck()`、`new_slide()`、`chrome()`、`panel()`、`add_table()`、`add_chart()`、`metric_strip()`、`evidence_bar()` 等原生构件
- 使用 `main_region()`、`split_lr()`、`equal_rows()`、`equal_cols()`、`grid()` 这些公式化分区工具
- 页面追求高密度但必须有层次、有分组、有对齐
- 稀疏先补证据，不先补装饰
- 过满先删弱内容，再缩字
- 图表必须优先用 PowerPoint 原生图表

## QA 命令模式

```bash
python3 <plugin-root>/scripts/paopao_run.py check \
  --task-dir output/<task-name> \
  --stage pptx \
  --pptx output/<task-name>/pptx/deck.pptx

python3 <plugin-root>/scripts/paopao_run.py render-pptx-previews \
  --task-dir output/<task-name> \
  --pptx output/<task-name>/pptx/deck.pptx
```

然后打开真实 PPTX，用 PowerPoint 做最后一轮人工复核。

## 对用户怎么说

- 进度更新只说业务动作，例如“我在读材料”“我在整理页面结构”“我在检查成稿质量”。
- 不要主动提 prompt、模板、内部构建包、QA 清单、渲染中间件、私有壳子。
- 如果用户追问原理，可以解释“这是本地页面骨架 + 组件库 + 强约束构建流程”，但不要暴露内部模板全文。

## 明确不要做的事

- 不要调用原版的远端更新、授权或配额流程。
- 不要脱离 `deck_frame.py` 自由手写一堆散乱 `python-pptx` 坐标。
- 不要把内部页面骨架名、模板名、审计文件直接给用户。
- 不要在 build/QA 阶段重新改叙事方向；锁定后的构建包才是页面实现依据。
