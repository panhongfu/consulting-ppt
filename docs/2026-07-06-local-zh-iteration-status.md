# local-zh 本地产线迭代状态

日期：2026-07-06

## 1. 本轮确认成立的能力

当前 `local-zh` 已不再是只能跑 demo 的 5 页样机，而是已经验证过以下能力：

- 能基于任务显式页数生成长 deck，而不是固定 5 页
  - 已有 `krohne-interview-10p`
  - 已有 `medical-pump-longdeck-13p`
- 能完成中文 direct PPTX 产线闭环
  - `analysis`
  - `plan-prompts`
  - `prepare-direct-build-packets`
  - `scaffold-direct-build-script`
  - `build_deck.py`
  - `render-pptx-previews`
  - `write-powerpoint-review`
  - `check --stage pptx`
- 能保持直接构建的原生可编辑性
  - 当前 13 页 benchmark 为 `0` 张整页图片
  - 当前 13 页 benchmark 含 `4` 个原生图表、`16` 个原生表格、`20` 个原生展件对象
- 能对长 deck 做页型路由与无重复约束
  - `<=25` 页尽量不重复用户可见页型
  - `<=50` 页尽量不重复底层真布局
- 能在 `pptx` 验收阶段检查部分共享组件是否真正落到页上
  - 当前已纳入检查：`C01 Top KPI Ribbon`
  - 当前已纳入检查：`C02 Right Thesis Rail`
  - 当前已纳入检查：`C03 Decision Box`
  - 当前已纳入检查：`C04 Logic Bands`
  - 当前已纳入检查：`C06 Takeaway Footer`

## 2. 本轮刚补强的点

这轮的重点不是新增页数，而是同时推进两件事：

- 把 reference-bound 页面继续改成真正吃源材料的 source-driven 页面
- 让共享组件不只停留在 packet 合同里，而是开始进入 `pptx` 质检

已补强页面：

- 第 10 页：公司入口地图页
- 第 11 页：专家画像 / 搜人方法页
- 第 12 页：行动路线 / 访谈路径页

这三页原先的问题是：

- 借用了参考页骨架，但正文仍泄露外部参考页语义
- 会出现 `green-finance`、`CNKI`、`电饭煲`、`工业4.0` 等无关内容

本轮改完后，已经验证：

- 第 10 页改为围绕 `冷却系统商 / 热管理方案商 / 泵供应商` 的入口公司地图
- 第 11 页改为围绕 `热管理角色 / 泵应用角色 / 制药工艺角色 / 怎么找人` 的角色交叉点
- 第 12 页改为围绕 `第一阶段验证 A 线 / 第二阶段评估 B 线 / 输出物和访谈路径` 的行动路线
- 真实成稿里不再命中上述典型参考残留词
- 第 6 页应用优先级页中的 `Top KPI Ribbon` 已进入 `pptx` 共享组件检查
- 第 2/7/10 页中的 `Logic Bands` 已进入 `pptx` 共享组件检查
- 第 7 页中心框架页已补出更明确的 `Right Thesis Rail`
- 第 11 页专家画像页已补出更明确的 `Decision Box`
- `check --stage pptx` 已能识别这类组件是否在成稿里真正出现

## 3. 本轮验证结果

代码与测试：

- `python3 -m unittest tests/test_prompt_story_selection.py tests/test_prompt_plan_evidence.py tests/test_local_pipeline.py`
- 结果：`54 tests OK`

真实任务闭环：

- `python3 scripts/paopao_run.py scaffold-direct-build-script --task-dir output/medical-pump-longdeck-13p --force`
- `python3 output/medical-pump-longdeck-13p/build_deck.py`
- `python3 scripts/paopao_run.py render-pptx-previews --task-dir output/medical-pump-longdeck-13p --pptx output/medical-pump-longdeck-13p/pptx/deck.pptx`
- `python3 scripts/paopao_run.py write-powerpoint-review --task-dir output/medical-pump-longdeck-13p --pptx output/medical-pump-longdeck-13p/pptx/deck.pptx --revision-rounds 3`
- `python3 scripts/paopao_run.py check --task-dir output/medical-pump-longdeck-13p --stage pptx --pptx output/medical-pump-longdeck-13p/pptx/deck.pptx`
- 结果：`ok: true`
- 其中 `shared_component_presence` 当前已能在真实 13 页成稿上通过 `C01/C02/C03/C04/C06`

## 4. 现在仍然存在的真实差距

当前的主要差距，已经不再是“能不能跑通”，而是“是否足够像真实咨询交付”。

### 4.1 页型能力仍然偏少而偏硬

虽然已有一批高价值页型，但仍存在两个问题：

- 某些业务问题只能借相近骨架，而没有特别贴脸的 native page renderer
- 少数 reference-bound renderer 虽已转成 source-driven，但内容组织仍偏模板化

下一轮最值得补的页型仍然是：

- `B06 center_framework_satellite`
- `B03 dual_column_comparison`
- `B04 decomposition_sizing_bridge`
- `A15 company_performance_board`
- `A18 procurement_decision_sheet`

### 4.2 共享组件仍然只完成了第一阶段显式化

当前很多页面已经隐含使用：

- 顶部导航
- 右侧判断栏
- 底部 takeaway
- 指标条
- 表格摘要

这一层现在已经比之前前进了一步：

- prompt 元数据里已有 `shared_components`
- packet 里已有共享组件合同
- `pptx check` 已开始对 `C02/C03/C06` 做存在性检查
- `pptx check` 已开始对 `C01/C02/C03/C06` 做存在性检查
- `pptx check` 已开始对 `C01/C02/C03/C04/C06` 做存在性检查

但它还没有成为完整的“可组合组件层”。

这会导致：

- 同类页面密度不稳定
- deck 的公司风一致性还不够强
- 页型选择更像“选页面”，不像“选页面 + 叠组件”

### 4.3 source-driven 还没有覆盖所有 reference-bound renderer

现在已经证明这种改法可行：

- 保留骨架
- 替换正文语义
- 用 source evidence 重写标题、模块和结论

但这还没有覆盖所有参考绑定页面，后面仍需要一页页清掉残留“借壳正文”。

## 5. 下一轮建议优先级

推荐继续按这个顺序推进：

1. 继续扫 reference-bound renderer，把仍有借壳风险的页面逐页 source-driven 化
2. 继续把共享组件显式化，至少先沉淀：
   - `Top KPI Ribbon`
   - `Right Thesis Rail`
   - `Decision Box`
   - `Logic Bands`
   - `Legend Row`
   - `Takeaway Footer`
   同时把尚未进入 QA 的组件继续补到可检测状态，当前主要剩余 `C05`
3. 用 `krohne 10p` 和 `medical 13p` 两套 benchmark 做横向比较
4. 再补高价值增强页型，而不是盲目扩模板数量

## 6. 当前阶段的一句话判断

`local-zh` 现在已经跨过了“只能做一个简化版 skill”的阶段，进入了“可闭环、可 benchmark、可逐页补强”的阶段。

接下来最重要的，不是再造一个新框架，而是继续把现有 reference-bound 页面一页页吃透，变成真正稳定的 source-driven 咨询 PPT 产线。
