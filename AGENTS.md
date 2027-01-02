<!-- DASHBEAR:AGENTS:BEGIN version=1 -->

## DashBear 课题协作入口

本目录是已登记的 DashBear 课题工作区。DashBear 的 Run + Patch 机制天然面向**多 Agent 并行实现不同功能**——请默认始终有其他 Agent 在同一课题内并行工作；改动代码或共享文件时，默认采用 **Run + Patch** 模式（简单局部改动直接在工作区改完后生成 `official-dirty` patch，复杂或易冲突改动先准备独享 `worktree` 再出 patch）；遇到 Patch 合不上时，先自行核对差异并尝试在最新基线上消解冲突，实在无法独立处理或涉及跨任务取舍时交由管理者或用户统筹；普通文件读写与原生 Git 提交由你当前环境直接完成。Run 根 tmp/ 会按闲置时间自动清理，只放可重建临时内容。证据放 evidence/，成果与跨会话检查点放 artifacts/。创建或接续时核对 cleanupPolicy，需长期保留的唯一成果另存到课题正式位置。

### 第一步：取得启动指导
- **如果你在 DashBear 桌面端内部会话中**：宿主已为你分配席位与工具，请按会话指令中的入口取得指导（无需重复本节外部步骤）。
- **如果你从外部 AI 客户端直接进入本课题**：首次实质工作前，请先调用一次：
  ```text
  research_get_guidance(category="bootstrap", topicId="top_942f0036-092e-44b7-b092-1bce115438f4")
  ```
  只用终端也能完成这一步。使用 `dashbear tool research_get_guidance -`，把上面的参数作为一个 JSON 对象传入标准输入。已通过 MCP 调用时无需重复执行。
  该调用会返回：DashBear 行动总纲、15 个主干 MCP 工具与 `dashbear` CLI 速查地图、当前已挂载插件清单（`plugins`，含各插件独立启动入口）、全部按需经验目录（`entryIndex`）以及必须遵守的行为红线（`instructions`）。

### 能力发现与边界
- **统一命令入口**。用 `dashbear list --json` 查当前授权的工具和命令，`dashbear schema <工具名> --json` 查参数，`dashbear tool <工具名> -` 从标准输入接收 JSON。业务命令沿用 `dashbear <命令组> <动作>`。外部终端使用本机内核的 `DASHBEAR_KERNEL_TOKEN` 和可选的 `DASHBEAR_KERNEL_URL`，用 `dashbear doctor --json` 核对连接。
- **专业插件**。先查看 `dashbear list` 或当前连接的 MCP 工具清单，首次专业操作前调用对应插件的 `<plugin>_get_guidance(category="bootstrap")`。有业务命令时用 `dashbear plugin <id> --help` 查用法。
- **复用原则**：上下文中已有同版本有效指导时直接复用；仅当切换课题、版本变化或上下文压缩丢失关键规则时补读。

<!-- DASHBEAR:AGENTS:END -->
## 插件研发规范（强制遵循与持续维护）

本插件的后续研发、目录演进、桥接动作、双轴产物工作区、跨插件活态血缘协议、AI 引导与 UI 改造，**必须遵循**主仓维护的权威规范：[`../../dashbear-research/docs-internal/插件研发规范.md`](../../dashbear-research/docs-internal/插件研发规范.md)。如在开发过程中确立了新的通用插件约束、接口约定或目录规范，**必须同步补充回写到《插件研发规范》**。

## 用户数据目录

嵌入版与独立版统一通过 `@dashbear/user-data` 解析用户目录，默认 `~/.dashbear`，遵循 `DASHBEAR_HOME` 和开发环境隔离。不得另拼主目录、AppData 或系统临时目录。保留已有文件名和显式覆盖，不改动用户登录资料。测试须隔离默认、自定义和开发目录。

个人指导保存在用户数据根目录下的 `writing-guidance-overrides.json`。可用 `DASHBEAR_WRITING_GUIDANCE_OVERRIDES_PATH` 单独指定文件。旧版 Word 转换的临时文件使用根目录下的 `tmp/`。课题的文稿和备份仍放在课题的 `writing/` 下。

## 版本约定

DashBear 主程序与所有插件统一使用 `0.1.x`。本插件从 `0.1.1` 起步，后续按需递增修订号。标签使用 `v0.1.x`，测试版在 GitHub Release 标记为预发行。

## 会话中的当前位置

新增或调整视图时，按[插件研发规范](../../dashbear-research/docs-internal/插件研发规范.md)同步维护 `page-context` 与切换测试。覆盖文稿列表、Word 可见页、批注目标段号和图文来源。列表和空态给出视图名，切换时清除旧位置，等可见对象确认后再上报。只用现有界面状态，不为定位读取正文或调用模型。

嵌入时上报稳定的 `key`、安全短标题 `title`，按需补充真实课题相对路径 `path`、未保存标记 `dirty` 和至多 80 字符的 `location`。自动位置不得含正文、选文、表单内容、外部地址或凭据。主动引用与批注单独处理。独立运行不依赖宿主。
