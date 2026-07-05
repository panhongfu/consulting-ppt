# Paopao 架构拆解

## 一眼看懂

```mermaid
flowchart TD
    A["用户触发 paopao skill"] --> B["SKILL.md 要求先执行 paopao_run.py update"]
    B --> C["paopao_update.py"]
    C --> D["GitHub public shell"]
    C --> E["paopao_auth.py"]
    E --> F["paopao-license-api.onrender.com"]
    F --> G["license / preview access"]
    F --> H["prompts catalog"]
    F --> I["workflow bundle"]
    I --> J["写回本地 prompts/ scripts/ reference/ skills/"]
    J --> K["paopao_run.py"]
    K --> L["doctor / make-deck / plan-prompts / next / build / finalize"]
    K --> M["deck_frame.py 直接生成 editable PPTX"]
    K --> N["QA / delivery safety / pipeline state"]
    M --> O["本地输出 delivery/*.pptx"]
```

## 关键结论

- 服务端不是只提供“素材站”
- 服务端也不是唯一生成引擎
- 它更像“授权中心 + 模板/运行时下发中心 + 页数额度控制中心”
- 真正把 deck 做出来的最后一公里，仍然强依赖本地脚本和本地 agent 执行

## 关键脚本职责

### `SKILL.md`

最上层入口约束。

职责：

- 告诉 agent 开始前先跑 `python3 .../paopao_run.py update`
- 把真正要执行的 workflow 指向更新后的 `skills/paopao-ppt/SKILL.md`
- 对 prompt 和内部文件暴露做强限制

### `scripts/paopao_update.py`

增量更新器。

职责：

- 拉公开壳文件
- 再通过授权接口拉受控 runtime
- 把运行时文件写回本地正确目录
- 可根据 catalog 决定 prompt library 的可见范围

它是“公开壳”进入“可运行态”的关键桥梁。

### `scripts/paopao_auth.py`

认证、额度、服务端通信中心。

职责：

- 生成本机 `device_id`
- 管理本地 `license.json`
- 自动 preview 激活
- 激活 access code
- 查询 license 状态
- 预留/提交页数额度
- 拉 prompts catalog
- 拉 workflow file / workflow bundle

如果把 `paopao` 看成一个产品，这个文件就是“客户端 SDK”。

### `scripts/paopao_file_manifest.py`

分发清单中心。

职责：

- 定义哪些文件属于公开壳
- 定义哪些文件属于授权运行时
- 定义每个授权文件最终写回本地什么位置

它等于把“哪些东西公开、哪些东西私有”显式制度化了。

### `scripts/paopao_run.py`

主控制器，也是最大脑袋。

职责：

- 初始化任务目录
- 跑 `doctor`
- 组织 `make-deck`
- 检查 prompt library
- 驱动 `plan-prompts`
- 串联 pipeline 各阶段
- 做多种 manifest / contract / QA 校验
- 约束最终交付内容

你可以把它理解成“本地总导演 + 质检总控”。

### `scripts/paopao_pipeline_state.py`

阶段机 / 下一步决策器。

职责：

- 根据当前 task 目录状态判断下一步该做什么
- 给出单一 next step

它让整个流程不是“自由发挥”，而是“按状态机推进”。

### `scripts/deck_frame.py`

本地 PPT 框架生成器。

职责：

- 固定 16:9 画布和安全区
- 锁定颜色、字号、线条、组件风格
- 提供 box / txt / line / chart 等原语
- 直接帮助生成咨询风格 editable PPTX

这说明它不是只靠远端返回图片或 HTML。

### `scripts/paopao_delivery_safety.py`

交付前清理与防泄露。

职责：

- 检查 prompt、分析文件、内部制品不要误交给用户
- 约束最终目录只能留下合规交付件

### `scripts/check_public_release.py`

公开发布守卫。

职责：

- 防止私有资产被误提交到公共壳仓库
- 扫描敏感文件、敏感目录、敏感关键字

这份脚本几乎是“这项目不是完整公开版”的明确信号灯。

## 为什么会出现“服务端下发的 prompts 还不满足 plan-prompts 的解析条件”

简化讲，就是三套东西没有完全同步：

1. 本地 `paopao_run.py` 的解析器和校验器
2. 服务端返回的模板 catalog / prompt 文件
3. 受控 page-structure / renderer / layout 绑定信息

`plan-prompts` 不是只看“有几个 md 文件”这么简单，它还要检查：

- 模板字段是否齐
- layout variant / signature 是否齐
- 是否能绑定到内部 page structure
- 是否满足后续 direct build 的严格 contract

所以只要出现下面任一情况，就会卡：

- prompt 文件只是简化版
- catalog 只开放了部分模板
- prompt 能看，但少 metadata
- metadata 有，但和当前本地校验版本不一致

这就是我之前遇到的“明明下发了 prompts，但还是不够 plan-prompts 用”的根本原因。

## “服务端给 5 个模板，为什么本地最后可能只剩 4 个真可用布局”

你可以把它想成两层筛选：

第一层：服务端 catalog 暴露“模板名”

- 这一步只是告诉你“理论上有哪些模板”

第二层：本地 pipeline 再判断这些模板能不能真正进入当前构建链路

- 是否 free / 当前 plan 可用
- 是否有完整 prompt 内容
- 是否能解析出布局标识
- 是否能通过 page structure / renderer 绑定
- 是否满足当前 build 路径要求

所以“看到 5 个模板”不等于“5 个都能落地成最终布局”。

## 对你做自己 skill 最值得学的结构

```mermaid
flowchart LR
    A["你的 AI PPT skill"] --> B["本地稳定核心"]
    A --> C["可更新模板层"]
    A --> D["商业权限层"]

    B --> B1["入口 SKILL.md"]
    B --> B2["pipeline controller"]
    B --> B3["deck frame / layout engine"]
    B --> B4["QA / delivery"]

    C --> C1["prompt templates"]
    C --> C2["layout catalog"]
    C --> C3["style guides"]

    D --> D1["license"]
    D --> D2["usage quota"]
    D --> D3["premium assets"]
```

我的建议是：

- 把“能生成一个基础可编辑 deck”的最小闭环尽量放在本地
- 把模板扩展和商业权益放到可替换层
- 不要让最核心的解析条件完全被远端黑箱控制

