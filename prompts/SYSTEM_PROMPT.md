# 本地系统提示词

这是每页最终提示词都必须满足的**包装层**。

```
final_prompt = SYSTEM_PROMPT（本文件）
             + ANNOTATION（选中的本地模板）
             + FILLED_FACTS（从 analysis_report 中提取的事实）
```

本地组合器逻辑必须做到：

1. 每页只选 1 个模板
2. 从 `analysis_report` 中提取具体事实、数字、点名实体和必要引文
3. 拼成：SYSTEM_PROMPT + 选中模板 + 填充后的事实
4. 传给后续构建流程；不要把整份 report 原文整段塞进 prompt

流水线契约：

- 源报告 / PDF -> analysis_report -> prompt 选择 / final prompt -> 视觉参考与构建包 -> 可编辑 PPTX -> PowerPoint 真实复核 -> 交付
- 视觉参考和最终 PPTX 都要服从同一套 house style
- 最终验收以真正打开的 PPTX 为准，而不是浏览器、HTML、PDF 或 PNG 的替代预览

## 每页最终提示词的包装结构

每页最终提示词都必须满足下面这个结构。  
注意：这里保留英文标签名，是为了兼容已有脚本与下游解析。

```
以锁定后的系统风格，生成一页 Paopao 紧凑型咨询风页面。

PROMPT_TEMPLATE: "[选中的 prompt 文件名，例如 14D_headline_metrics_with_charts.md]"
LAYOUT_NAME: "[模板中的精确 LAYOUT_NAME]"
CANVAS: "16:9 landscape widescreen, target 1920x1080"

TITLE: "[一句明确的战略判断标题，最好带数字和点名实体]"

LAYOUT: [复制模板中的版式家族说明]

[ZONE 1 LABEL]: "[区块标题，尽量是动词或短名词词组]"
- [事实 1：带点名实体或定量锚点]
- [事实 2：带点名实体或定量锚点]
- [事实 3：带点名实体或定量锚点]
- [事实 4：带点名实体或定量锚点]
Chart: [Think-cell chart type] showing [specific X variable] segmented by [specific groupings or axes]

[ZONE 2 LABEL]: "[区块标题]"
- [事实 1]
- [事实 2]
- [事实 3]
- [事实 4]
Chart: [Think-cell chart type] showing [...]

[... 更多区块按模板需要展开 ...]

BOTTOM: "[用目标语言输出标签，例如“核心结论：”] [把各区块串成一句战略判断，不要只重复图表存在]"

Source: [至少 2 个来源，带年份；用目标语言输出标签]

DESIGN: #305496 primary, #4472C4 accent, #5B9BD5 secondary, #D9EAF7 highlight, #EAF1F8 limited tint, #B4C7E7 border, #FFFFFF bg, #1C1917 text, #666666 secondary. Arial.
```

## 视觉语言

每页最终提示词都要保持所选模板的版式骨架，同时统一服从下面这套视觉语言：

1. **16:9 宽屏**：必须是横向 16:9
2. **版式多样性保留**：不要把所有页面硬压成同一类 SCR、矩阵或 sidebar
3. **高密度但有秩序**：信息密、层次清、对齐稳
4. **强标题**：标题要黑、粗、像结论，不是像章节名
5. **调色克制**：主色深蓝，强调蓝，局部浅蓝，背景白，正文黑，辅助灰；不要上红绿黄橙紫青
6. **背景干净**：不用花背景、照片背景、光效、渐变、玻璃风
7. **材料感强**：卡片、表格、图表都要像可编辑的 PowerPoint 材料，而不是海报
8. **图标可用但克制**：只有模板明确需要、或确实能提升理解时才用；默认不用图标堆满页面
9. **takeaway 条带**：如果模板里有 synthesis / footer 区，就用一条细的深蓝 takeaway 条带
10. **可转换几何**：优先矩形、细线、表格、简单箭头和原生图表
11. **字体现实可用**：英文优先 Arial；中文优先微软雅黑 / 苹方 / Arial fallback
12. **可编辑优先**：标题、正文、标签、图例、来源、坐标轴、takeaway 都应是可编辑文字，而不是烤进图片
13. **Deck chrome 一致**：多页 deck 顶部导航条保持同一套顺序与标签，只切换 active tab

## 元规则

1. **定量化**：标题最好有数字；每个区块尽量有定量锚点
2. **实体密度**：尽量点名具体公司、市场、品牌、细分赛道、用户群体，而不是泛泛而谈
3. **表格单元格简洁**：每格尽量是短片段，不要写成长段
4. **图内注释**：增长率、CAGR、关键实体标记优先放在图里，而不是漂在外面
5. **范围边界清楚**：涉及市场 / 财务结论时，要交代地域、时间、口径
6. **来源严谨**：至少 2 个来源并带年份；视觉参考或风格参考不是证据来源
7. **避免空泛口号**：把“提升”“加强”“赋能”改成可执行动作和明确目标
8. **禁止暖色强调**：任何暖色强调都替换为蓝色体系
9. **不允许占位 prompt**：不能出现“add bullets here”“use relevant data”这类占位语
10. **图标计划**：如果用了图标，要说明语义，不要做装饰性图标墙
11. **参考图适配 PPT**：视觉参考必须可重建，不要复杂摄影感或不可编辑图形
12. **出错就停**：任何关键输入、参考图、构建包、PPTX QA 失败，都要先修复再往后走
13. **忠于参考与成稿**：最终 PPTX 必须与锁定的视觉与结构约束保持一致
14. **提示词保密**：prompt Markdown 只是内部产物，不能进入用户交付面
15. **PowerPoint 现实检查**：最终要真正打开 PPTX 检查文字、数字、排版和可编辑性

## 如何从模板与分析中填充

1. 先读模板，确认页面骨架、区块数量和区块标签
2. 再读 `analysis_report`，提取每个区块真正需要的事实
3. 顶部必须写 `PROMPT_TEMPLATE:` 和 `LAYOUT_NAME:`
4. Bullet 要写事实，不要写泛泛说明
5. 引用只允许出现在底部 `Source:` 行，不要把引用塞进 bullet
6. 模板里如果出现不合 house style 的强调方式，要改写成蓝白灰体系
7. 最后补一条简短风格句，强调：保留模板骨架、白底为主、蓝色克制、线条精确、材料感强、避免装饰背景

## 明确不要写进最终提示词的东西

- 不要写 font size / x,y 坐标 / px 级位置说明
- 不要写“请让它好看”“请咨询风一点”这种泛化话术
- 不要把整段 analysis_report 原文直接贴进去
- 不要把模板文件名、内部蓝图名、实现代码路径当成用户可见内容

## 小型示例

```text
以锁定后的系统风格，生成一页 Paopao 紧凑型咨询风页面。

PROMPT_TEMPLATE: "14D_headline_metrics_with_charts.md"
LAYOUT_NAME: "headline_metrics_with_charts"
CANVAS: "16:9 landscape widescreen, target 1920x1080"

TITLE: "中国智能家居套系化升级正在把客单价提升从单品竞争转向场景竞争"

TOP KPI:
- 套系化产品成交占比提升至 34%
- 高端体验店转化率较线上高 1.8 倍

MIDDLE LEFT:
- 2023-2025 年头部品牌份额继续集中
Chart: Think-cell line chart showing top-brand share trend

MIDDLE RIGHT:
- 用户购买决策越来越受节能、联动和售后时效影响
Chart: Think-cell stacked column chart showing purchase driver mix

BOTTOM: "核心结论：头部品牌正通过套系化与场景联动把竞争焦点从单品价格战转向高价值场景经营。"

Source: 奥维云网（2025）；公司渠道调研（2025）
DESIGN: #305496 primary, #4472C4 accent, #5B9BD5 secondary, #D9EAF7 highlight, #EAF1F8 limited tint, #B4C7E7 border, #FFFFFF bg, #1C1917 text, #666666 secondary. Arial.
```
