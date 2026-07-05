# Paopao Skill 研究备注

这份目录是从本机已安装的 `~/.agents/skills/paopao-ppt` 完整复制过来的参考副本，目的是给你做 AI PPT skill 时当样本拆解，不是我确认过的“官方完整源代码归档”。

## 先说结论

`paopao` 不是一个“所有能力都写死在本地”的纯本地 skill，也不是一个“把 PPT 全部在服务端生成完再下载回来”的纯 SaaS。

更接近下面这个模型：

- 本地负责：任务目录初始化、流程编排、阶段校验、PPTX 结构生成、交付清理、部分直接生成逻辑
- 服务端负责：访问控制、license/页数额度、模板目录、受控 workflow 文件下发、prompt/template 填充
- 大模型负责：在本地按照 skill/workflow 约束去推理和执行制作流程

所以它本质上是：

`本地壳子 + 服务端受控 prompt/runtime + 本地 agent 执行生成`

不是单纯靠 Codex 看几份 markdown 就自己临场发挥，也不是传统意义上“网页后端渲染完 PPT 再返回二进制文件”。

## 我实际研究时确认到的关键点

### 1. 它确实有“公开壳子”和“授权运行时”两层

最直接的证据在 `scripts/paopao_file_manifest.py`：

- `PUBLIC_SHELL_FILES` 只包含少量公开壳文件
- `AUTHORIZED_RUNTIME_FILES` 才是受控下发的运行时文件
- `WORKFLOW_DESTINATION_RELS` 定义了这些文件会被写回本地哪些位置

这说明公开仓库/公开安装包不等于完整运行时。

### 2. `paopao_update.py` 的职责就是“补全/更新受控运行时”

它做两件事：

- 从 GitHub 拉公开壳文件
- 再通过 `paopao_auth` 去服务端拉授权 runtime 和 prompts

其中最关键的是：

- 先调用 `fetch_prompt_catalog()`
- 再调用 `fetch_workflow_bundle()` 或 `fetch_workflow_file()`
- 返回内容最后会落到本地 `scripts/`、`prompts/`、`reference/`、`skills/paopao-ppt/`

所以你之前猜的“是不是 `paopao_update.py` 去某个地方把完整 prompts 和 scripts 拉下来”这个判断，方向是对的。

### 3. 服务端地址是明确写在代码里的

默认地址在 `scripts/paopao_auth.py`：

- `DEFAULT_SERVER_URL = "https://paopao-license-api.onrender.com"`

另外也支持通过环境变量 `PAOPAO_AUTH_URL` 覆盖。

### 4. 不一定需要你手动申请 access code 才能开始

`paopao_auth.py` 里有一条“starter access / preview access”逻辑：

- 默认 `PAOPAO_OPEN_PREVIEW=1`
- 首次使用时会自动 `preview/activate`
- 也支持手动 `activate --code ...`

这意味着：

- 轻量试用不一定要求你先拿邀请码
- 但更高权限、更多模板、更多额度，大概率仍然要依赖服务端 plan 或 code

### 5. “8 页额度”更像 license/usage 限额，不是 prompt 写死

从 `paopao_auth.py` 的接口设计看，页数属于 license/usage 体系：

- `status()` 读 license 状态
- `reserve(job_id, pages)` 按页数预留额度
- `finish_reservation()` 在成功或失败后提交/取消

所以“8 页”更像：

- 当前账号或 preview plan 允许你这次最多申请多少页生成能力

而不是：

- 某个 prompt 文本硬编码规定“最多只能写 8 页”

### 6. 它的 PPT 生成并不只是服务端返回一个成品

`README.md` 和 `paopao_run.py` 都在强调一件事：

- 本地 AI workspace 执行 reasoning workflow
- 本地有 `deck_frame.py`
- 本地有大量 pipeline / QA / manifest / safety 校验
- `direct_pptx` 是默认生产路径

这更像“服务端下发受控施工图，本地 agent 按图施工”，而不是“服务端生成完 PPTX 再给你”。

## 我遇到的核心问题，通俗解释

### 问题 1：你拿到的不是完全自洽的一整套公开资产

公开包能跑到一定程度，但很多关键能力依赖：

- 服务端返回的模板 catalog
- 服务端下发的 workflow 文件
- 与当前 `plan-prompts` 校验逻辑匹配的 prompt 元数据

所以会出现一种很典型的情况：

- 看起来本地已经有若干 prompt 文件
- 但 `plan-prompts` 真正要求的字段、绑定关系、layout 标识、renderer 对应关系并没有被完整满足

结果就是“有 prompt，不等于能过解析”。

### 问题 2：不是简单的“没权限”，而是“权限 + 版本 + 资产完整度”三件事缠在一起

可能同时受这几类因素影响：

- 当前 token/preview 只能拿到部分模板
- 本地脚本版本和服务端下发内容版本不完全同步
- 本地校验逻辑已经期待更严格的 plan 字段
- 服务端下发的 prompt/template 还不满足这些 stricter checks

所以它不是一句“你没权限”就能解释完，但权限确实是其中一环。

### 问题 3：公开版明显带有“防暴露”设计

`SKILL.md`、`paopao_visibility.py`、`check_public_release.py` 都在做同一件事：

- 尽量不让 prompt、内部模板、debug 文件、运行时细节泄露给终端用户
- 把公开分发包限制成一个“可用外壳”

这说明作者很明确地把真正核心资产放在受控面。

## 对你自己做 AI PPT skill 的启发

如果你要做自己的版本，我建议把它拆成三层来设计：

### 1. 永久本地层

- `SKILL.md`
- 主入口脚本
- 任务目录结构
- 产物规范
- QA 规范

这层应该尽量不依赖外部，保证最小可用。

### 2. 可更新知识层

- 模板库
- 布局库
- 风格指南
- prompt 片段

这层可以本地缓存，也可以远端更新，但要保证“离线时仍能退化可用”。

### 3. 账号/商业层

- license
- 模板权益
- 页数额度
- 高级素材

这层可以服务端控制，但最好不要让“基础可用性”完全依赖它，不然用户体验会很脆。

## 我对这份参考件的判断

适合你重点借鉴的地方：

- 本地 pipeline 分阶段推进的设计
- `doctor / make-deck / next / finalize` 这种单步控制思路
- 把 PPT 生成、QA、交付清理串成一条工业化流程
- 用 `deck_frame.py` 这种本地框架去锁定视觉体系

不建议直接照搬的地方：

- 过强的服务端绑定
- 公开壳与私有运行时耦合太深
- prompt/template 可见性太低，导致研究和二次开发成本高
- 解析条件和服务端下发资产之间容易出现版本错位

## 你现在可以把它当什么

我建议把这份 `paopao-ppt-reference` 当成：

- 一个“商用 skill 壳子”的逆向样本
- 一个“AI PPT pipeline 如何工程化”的参考
- 一个“本地 agent + 受控模板服务”混合架构样本

但不要把它当成：

- 一份完整透明、可直接二开复刻的开源模板工程

