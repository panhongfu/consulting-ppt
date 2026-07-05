# 直接构建 PPTX 指南

目标很简单：导入 `deck_frame.py`，只读锁定后的构建包，一次生成可编辑 PPTX。

在写 `build_deck.py` 之前，先运行：

```bash
python3 <plugin-root>/scripts/paopao_run.py prepare-direct-build-packets --task-dir <task-dir>
```

然后只读取：

- `qa/direct_build_prompt_packets/direct_build_packet_XX.md`
- `qa/direct_build_prompt_manifest.json`

不要在 build 阶段读取：

- `SYSTEM_PROMPT.md`
- 原始提示模板
- 源材料
- 分析文件
- 旧版 build 草稿

因为这些信息已经被锁进构建包里了。

## 目标函数

**正文内容必须把固定画布填满，但不能溢出。**

- 留白过大 = 没做完
- 溢出/重叠 = 没做完
- 丰富度来自论证结构和证据密度，不来自装饰
- 默认咨询风：直角、细线、深蓝标题栏、边框清晰、少阴影、不用糖果卡片
- 白底只是承载层，白框里必须有结构和信息，不能是空盒子

## 产线步骤

1. 读源材料，形成编辑判断，而不是机械摘要
2. 跑 `plan-prompts`，给每页选页面骨架
3. 跑 `prepare-direct-build-packets`，锁定每页构建包
4. 只基于构建包写 `build_deck.py`，导入 `deck_frame.py`
5. 生成 PPTX 后跑 `render-pptx-previews`
6. 逐页看真实预览图，修版，再交付

## 原生页型多样性

原版 `paopao` 的强项之一，不是“一个模板重复用”，而是“有规则地选不同页型”。

先查看本地可用页型：

```bash
python3 <plugin-root>/scripts/paopao_run.py layout-variants --brief
```

选页型时要关注这些字段：

- `layout_variant_id`：页面级变体
- `layout_signature`：版式签名
- `native_component`：首选原生组件
- `native_component_variants`：组件自己的可执行子变体
- `selected_component_variant`：这页最终选中的变体

25 页及以下，尽量避免明显重复的页面形态。

## build 脚本模式

```python
import sys
sys.path.insert(0, "<path-to-scripts>")

from deck_frame import *
from pathlib import Path
import json

TASK = Path("<task-dir>")
PACKET_MANIFEST = json.loads((TASK / "qa" / "direct_build_prompt_manifest.json").read_text(encoding="utf-8"))

prs = new_deck()
set_ui_language("zh")

sl = new_slide(prs)
chrome(sl, ["概览", "章节A", "章节B", "总结"], 0,
       "标题要写结论，不要只写主题",
       "结论栏要写综合判断，不要重复标题",
       "来源：项目资料整理")

x, y, w, h = main_region()
# 在正文主区里继续排布组件

prs.save("output/deck.pptx")
```

`build_deck.py` 必须绑定 `qa/direct_build_prompt_manifest.json` 里的 packet hash。  
如果 manifest 缺失、过期，或脚本偷读了不该读的输入，检查就应该失败。

## 区域计算器

优先用公式化分区，不要用大量手写散坐标。

```python
# 主正文区
x, y, w, h = main_region()

# 左右分栏
(left, right) = split_lr(ratio=0.52, gap=0.2)

# 等高分行
rows = equal_rows(4, gap=0.12)

# 等宽分列
cols = equal_cols(3, gap=0.14)

# 网格
cells = grid(2, 2, gap=0.2)
```

规则是：

- 正文尽量占满 `main_region()`
- 最下一个正文模块应靠近 takeaway 区域
- 不要只把内容堆在上半页，下面留很长白带
- 重复模块一律优先用 `equal_rows()`、`equal_cols()`、`grid()`、`split_lr()`

## 可用组件

基础组件：

- `box()`
- `txt()`
- `oval()`
- `chrome()`
- `panel()`
- `add_table()`
- `add_chart()`
- `add_flow()`
- `metric_strip()`
- `evidence_bar()`
- `note_band()`

高频页面组件：

- `complex_argument_exhibit()`
- `dense_exhibit_mosaic()`
- `kpi_chart_dashboard()`
- `dashboard_insight_rail()`
- `implementation_agenda_grid()`
- `evaluation_matrix_summary()`
- `market_bubble_opportunity_map()`
- `maturity_stage_landscape()`
- `driver_decomposition_tree()`
- `value_chain_layer_map()`
- `waterfall_opportunity_bridge()`
- `archetype_matrix_decision_rail()`
- `scr_dashboard_thesis_rail()`

## 字号基线

- 标题：22 pt
- 小节头：15 pt
- 正文：11 pt
- 小字/标签：9.5 到 10 pt
- 导航：12.5 pt
- takeaway：13 pt
- source：9.5 pt

如果内容偏稀，可小幅上调；如果内容过满，先删弱信息，再缩一档字号。

## 稀疏时怎么补

顺序固定：

1. 先补证据，例如 `metric_strip()`、`evidence_bar()`、图表、表格、简短说明带
2. 再把卡片内部填实，补例子、机制、影响、风险
3. 再调大一档字号
4. 再调行距、内边距、卡片高度
5. 最后再考虑减少列数

不要把“有边框的空白区域”当成完成状态。

## 过满时怎么收

顺序也固定：

1. 删弱内容，保留最强证据和含义
2. 正文 11 -> 10，小节头 15 -> 13
3. 缩减条目数量
4. 标题不低于 18 pt，正文不低于 9 pt，小节头不低于 12 pt

## 排版模式提醒

这些模式是“论证骨架”，不是装饰模板。

- 图表 + 解读
- SCR + 预测表
- 对比矩阵
- driver tree
- waterfall / bridge
- value chain
- ranked table
- 诊断到行动映射

避免：

- 漂浮的圆角糖果卡片
- 巨大的数字气泡
- 艺术化大箭头
- 大片浅蓝色空面板

## QA 命令

```bash
python3 <plugin-root>/scripts/paopao_run.py check \
  --task-dir output/<task-name> \
  --stage pptx \
  --pptx output/<task-name>/pptx/deck.pptx

python3 <plugin-root>/scripts/paopao_run.py render-pptx-previews \
  --task-dir output/<task-name> \
  --pptx output/<task-name>/pptx/deck.pptx

# macOS 可直接用 open 打开，或手动在演示软件中打开最终 PPTX
open output/<task-name>/pptx/deck.pptx
```

在 `render-pptx-previews` 之后，必须逐页看 `qa/pptx_actual/slide-*.jpg`。

发现这些问题就必须回修：

- 重叠
- 溢出
- 安全区入侵
- 对比度不足
- 间距不一致
- 留白过大
- 占位文本未清理

修版优先方式：

- 删弱内容
- 补强证据
- 调整字号和分区

不要靠 endless 微调坐标硬磨。
