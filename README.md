# DashBear 写作台（`dashbear-plugin-writing`）

面向中文科研写作与基金申请书（国自然 / 重点研发 / 省基金，兼容学位论文、期刊论文与技术报告）的 DashBear 独立插件。

## 核心能力

- **原生内嵌 Word（`.docx`）编辑**：内置离线客户端 OOXML 所见即所得编辑器（`@docx-editor.dev/react` + 本机中文字体检测），并支持一键调起本机 Microsoft Word / WPS 打开与 Word COM 无头导出 PDF。
- **跨插件产物活链接与热回流**：
  - 从「绘图台」插入高清科研插图（携带 `dashbear://plugin/diagram/diagram/<key>` 隐式溯源标记），点击跳转绘图台修改后返回，自动原地热替换 `.docx` 内的图片媒体并保留原有排版与图题，同时在 `variants/` 自动留存回退备份。
  - 从「文献台」检索并插入真实核验文献（自动生成 GB/T 7714 文末著录与正文中括号引注），点击可溯源直达文献台精读与 PDF。
- **以产物为中心的文档工作区**：每篇文稿拥有独立目录 `writing/docs/<key>/`（`README.md`、`record.json`、`document.docx`、`sources/`、`reviews/`、`variants/`、`exports/`、`tmp/`），天然兼容通用 Run 与产物工作区双轴协作。
- **AI 无损协同审校**：支持基于 `--base-sha256` 乐观锁的 OOXML 原生批注（`w:comment`）与保留样式的修订模式（`w:ins` / `w:del`），配套常驻「写作专家 Bot」、1 个 MCP 指导工具（`writing_get_guidance`）及 `dashbear-writing` CLI。

## 常用命令

```bash
npm run build        # 构建服务端、命令目录与前端 UI
npm run typecheck:ui # 前端类型检查
npm test             # 运行自动化测试
npm run dev          # 独立模式启动（http://127.0.0.1:4190）
```

## 研发约束

本插件遵循仓库统一规范：[《DashBear 插件研发规范》](../../dashbear-research/docs-internal/插件研发规范.md) 与 [AGENTS.md](./AGENTS.md)。
