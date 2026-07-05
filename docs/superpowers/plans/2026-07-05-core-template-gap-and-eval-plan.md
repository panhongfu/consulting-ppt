# 咨询风 PPT 核心模板补齐与现状评估计划

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 先用当前 skill 跑真实材料验证效果，再按结果决定第一批核心模板与页型补齐范围。

**Architecture:** 分成两段走。第一段不扩库，只做真实材料评估，判断当前产线在分析、页型选择、页面密度、重复率上的真实表现。第二段只补一套小而硬的核心模板库，不追求大而全，而是补最常用、最稳定、最咨询风的页面骨架，并把模板、页型选择和组件绑定一起补齐。

**Tech Stack:** `scripts/paopao_run.py`, `scripts/deck_frame.py`, `prompts/*.md`, `reference/direct_pptx_guide.md`, `tests/test_local_pipeline.py`

---

## 文件范围

- 新建：`docs/superpowers/plans/2026-07-05-core-template-gap-and-eval-plan.md`
- 后续评估产物建议新建：`docs/evals/<task-name>-review.md`
- 后续第一批补库可能修改：
  - `prompts/INDEX.md`
  - `prompts/*.md`
  - `scripts/paopao_run.py`
  - `reference/direct_pptx_guide.md`
  - `tests/test_local_pipeline.py`

### Task 1: 先做当前版本真实评估

**目的：**
先判断“当前 skill 不补库时能做到什么程度”，避免盲目补模板。

- [ ] **Step 1: 选 2 到 3 份真实材料**

建议组合：

- 一份行业/市场研究
- 一份竞争格局/公司分析
- 一份建议方案/结论汇报

要求：

- 每份先做 `3-5` 页
- 不要一开始做大 deck
- 页面诉求尽量覆盖“总结、对比、图表、结构拆解”四类

- [ ] **Step 2: 对每份材料初始化任务**

运行：

```bash
python3 scripts/paopao_run.py make-deck \
  --name <task-name> \
  --source /path/to/source.pdf \
  --pages 3 \
  --language zh \
  --focus "<重点>"
```

预期：

- 任务目录创建成功
- `next` 能返回 `analysis`

- [ ] **Step 3: 跑完整最小链路**

顺序：

1. `analysis`
2. `plan-prompts`
3. `prepare-direct-build-packets`
4. `build`
5. `render-pptx-previews`
6. `check`

评估时重点看四件事：

- 分析深度够不够支撑高密度页面
- 选中的页型对不对
- 页面密度和排版像不像咨询风
- 3-5 页之间是否明显重复

- [ ] **Step 4: 每份材料写一页评估记录**

建议统一按这四栏记录：

- `分析问题`
- `页型问题`
- `视觉问题`
- `是否缺模板`

并且给每个问题打一个标签：

- `缺模板`
- `缺规则`
- `缺绑定`
- `缺分析`

- [ ] **Step 5: 提交评估结果**

```bash
git add docs/evals
git commit -m "docs: add real-material evaluation notes"
```

### Task 2: 基于评估结果确定第一批核心模板库

**目的：**
只补一套高频核心模板，不追求“模板越多越好”。

- [ ] **Step 1: 只保留 10-15 个核心模板目标位**

推荐第一批候选：

1. 执行摘要页
2. KPI dashboard
3. 左右对比页
4. 宽表对标页
5. 2x2 决策矩阵
6. Driver Tree
7. Value Chain
8. Waterfall / Bridge
9. 路线图 / 实施计划
10. 研究摘要 / 证据墙
11. 市场总览图
12. 机会优先级图

原则：

- 优先通用页型
- 优先咨询风高频页
- 优先能稳定复用的，不优先行业特化页

- [ ] **Step 2: 给每个候选模板写“补不补”的判断标准**

只有满足下面任两条，才进入第一批：

- 在真实评估里重复出现
- 当前 5 个模板无法覆盖
- 当前页型能做，但选不出来
- 当前页型能选出，但结果不稳定

- [ ] **Step 3: 对每个入选模板补一张定义卡**

每张定义卡至少写清：

- 适用问题
- 页面骨架
- 必要输入
- 禁止误用场景
- 对应 `native_component`
- 是否需要 `selected_component_variant`

### Task 3: 第一批补库时的实施顺序

**目的：**
后续真正开工补库时，不要散着补。

- [ ] **Step 1: 先补模板定义，不先改评分逻辑**

先把：

- `prompts/*.md`
- `prompts/INDEX.md`

补全，再去碰选择规则。

- [ ] **Step 2: 再补模板到组件的绑定**

每个新模板都要能稳定落到：

- `native_component`
- `layout_signature`
- 必要时的 `selected_component_variant`

否则模板只是“写了一个文案”，不算真正补库。

- [ ] **Step 3: 最后再调选择规则**

只有在模板与绑定都落稳以后，才去调整：

- `plan-prompts`
- 模板轮换
- 短 deck 去重复
- 页型优先级

### Task 4: 判断是否需要继续扩模板库

**目的：**
避免模板库无限膨胀。

- [ ] **Step 1: 设一个停手标准**

如果满足下面三条，就先不要再扩：

- 3-5 页短 deck 基本不重复
- 常见商业问题能被现有模板覆盖
- 新问题更多是分析问题而不是模板缺口

- [ ] **Step 2: 只有在出现明确证据时才补第二批**

第二批模板必须来自真实失败案例，而不是先凭感觉扩库。

## 结论

当前方向不是做“大模板库”，而是做“核心模板库 + 稳定绑定 + 真实验证闭环”。

先测现状，再补第一批 10-15 个高频模板，是当前最稳、最值的路线。
