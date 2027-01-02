# 跨插件活态血缘协同剧本（「绘图」 + 「文献」）

DashBear 中文写作通过通用 `dashbear://plugin/...` URI 与 `record.json` 中的 `assetLinks[]` 管理本子的全部跨插件资产：

1. **活态图示血缘（对接「绘图」）**：
   - 凡技术路线图、科学问题框架图、机制示意图均在「绘图」（`diagrams/items/<key>/`）维护可编辑 `.drawio` 源图；
   - 插入本子后，图片在 OOXML `<wp:docPr descr="dashbear://plugin/diagram/diagram/<key>"/>` 与 `record.json` 中记录血缘及 `embeddedSha256`；
   - 「绘图」修改并保存后，中文写作自动检测哈希变化，支持原地无损热替换 `.docx` 内部图片字节（保留原尺寸与图注排版）；审稿前运行 `dashbear-writing outline --key <key> --json`，逐项核对 `assetLinks` 中的图片摘要与源图导出件；
   - 撰稿/审校图示对应段落时，先读 `diagrams/items/<key>/README.md` 确保文字术语与图内标签 100% 一致。
2. **真实引文血缘（对接「文献」）**：
   - 每一篇被引论文必须能在课题「文献」（`literature/papers/...`）核对到真实 `record.json`、PDF 与 `report-ai.md`；
   - 禁止凭记忆编造页码、年份、作者或实验数字；使用 `dashbear-writing show --key <key> --json` 读取已保存的正文与 `record.assetLinks`，逐条比对正文标号和文末著录。
