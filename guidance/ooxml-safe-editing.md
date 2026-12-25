# OOXML 安全协同与模板格式保护规范

申请书 `.docx` 模板包含复杂的页眉页脚、样式表、编号列表、表格与公式。AI 操作 `.docx` 必须严守以下铁律：

1. **先读再改，必带乐观锁**：修改前运行 `dashbear-writing show --key <key> --json` 核对 `actualSha256`；用 `outline` 与 `read --section` / `--para` 精准定位目标段落 ID（如 `p_0012`），绝不盲猜整篇重写。
2. **三档安全修改梯度**：
   - **L1 批注（最安全，默认首选）**：`dashbear-writing comment add --key <key> --para <pId> --text "..."`，不改动正文任何文字与格式；
   - **L2 原生修订（Track Changes）**：`dashbear-writing suggest replace --key <key> --para <pId> --old "..." --new "..." --base-sha256 <sha> --rationale "..."`，以 Word 原生 `w:del` + `w:ins` 写入，100% 克隆原段落 `w:pPr` 与 `w:rPr` 样式，作者可在内置编辑器或本地 Word 逐条接受/拒绝；
   - **L3 候选分支稿**：大篇幅重写走 `variant add --key <key> --name <名称> --base-sha256 <sha> --rationale "..."`，绝不静默覆盖主稿。
3. **自动备份与干净导出**：任何主稿写操作都会自动备份到 `variants/backup-<ts>.docx`；投稿前用 `dashbear-writing export clean` 或 `export pdf` 导出并目视核对页眉、孤行寡字与图表跨页。
