# DashBear 中文写作（`dashbear-plugin-writing`）

面向中文科研写作与基金申请书（国自然 / 重点研发 / 省基金，兼容学位论文、期刊论文与技术报告）的 DashBear 独立插件。

## 个人设置

用户数据根目录默认为 `~/.dashbear`。启动前可通过 `DASHBEAR_HOME` 切换，已有文件不会自动搬移。个人指导保存在用户数据根目录下的 `writing-guidance-overrides.json`。可用 `DASHBEAR_WRITING_GUIDANCE_OVERRIDES_PATH` 单独指定文件。旧版 Word 转换的临时文件使用根目录下的 `tmp/`。课题的文稿和备份仍放在课题的 `writing/` 下。

## 核心能力

- **原生内嵌 Word（`.docx`）编辑**：内置离线客户端 OOXML 所见即所得编辑器（`@docx-editor.dev/react` + 本机中文字体检测），并支持一键调起本机 Microsoft Word / WPS 打开与 Word COM 无头导出 PDF。
- **跨插件产物活链接与热回流**：
  - 从「绘图」插入高清科研插图（携带 `dashbear://plugin/diagram/diagram/<key>` 隐式溯源标记），点击跳转「绘图」修改后返回，自动原地热替换 `.docx` 内的图片媒体并保留原有排版与图题，同时在 `variants/` 自动留存回退备份。
  - 从「文献」检索并插入真实核验文献（自动生成 GB/T 7714 文末著录与正文中括号引注），点击可溯源直达「文献」精读与 PDF。
- **以产物为中心的文档工作区**：每篇文稿拥有独立目录 `writing/docs/<key>/`（`README.md`、`record.json`、`document.docx`、`sources/`、`reviews/`、`variants/`、`exports/`、`tmp/`），天然兼容通用 Run 与产物工作区双轴协作。
- **AI 无损协同审校**：支持基于 `--base-sha256` 乐观锁的 OOXML 原生批注（`w:comment`）与保留样式的修订模式（`w:ins` / `w:del`），配套可委派的写作专家、指导工具（`writing_get_guidance`）及 `dashbear plugin writing` 命令。

## 文稿链接

在嵌入模式下，`writing/document` 链接按文稿键打开主稿。会话预览展示已保存的 Word 大纲和前 12 个非空段落，进入中文写作台可查看全文。页码和批注段号用于说明当前阅读位置。分享历史版本、档案或导出件时使用对应文件的链接。

## 后台检查

嵌入 DashBear 时，打开文稿列表或运行文稿检查会核对记录与 Word 主稿。配置后台 Agent 后，若 `writing/README.md` 缺失、记录与原件一致且有可写稿件，可按现有记录补建文稿总索引。已有索引、主稿与单篇档案均不改写。外部编辑、原件缺失和记录异常只作诊断。独立版不开放后台写入。

## 常用命令

启用中文写作插件后，外部 AI 只需能通过 `dashbear` 连接本机内核，无需配置 MCP 客户端。工作台专家使用相同的命令，可用工具以各自的 `dashbear list --json` 为准。若列表包含 `writing_get_guidance`，可在 PowerShell 中读取启动指导。

```powershell
dashbear list --json
dashbear schema writing_get_guidance --json
'{"category":"bootstrap"}' | dashbear tool writing_get_guidance -
```

末尾的 `-` 表示从标准输入读取一个 JSON 对象。已连接 MCP 的客户端也可直接调用同名工具。

在工作台或已接入的终端用 `dashbear plugin writing --help --json` 查看目录，用 `dashbear plugin writing schema suggest replace --json` 核对修订参数。独立使用或运行旧脚本时沿用 `dashbear-writing`，也可在插件目录用 `node dist/cli/main.js`。

```bash
npm run build        # 构建服务端、命令目录与前端 UI
npm run typecheck:ui # 前端类型检查
npm test             # 运行自动化测试
npm run dev          # 独立模式启动（http://127.0.0.1:4190）
```

## 研发约束

本插件遵循仓库统一规范：[《DashBear 插件研发规范》](../../dashbear-research/docs-internal/插件研发规范.md) 与 [AGENTS.md](./AGENTS.md)。
