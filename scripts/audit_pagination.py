#!/usr/bin/env python3
"""
DashBear 中文写作 PDF 分页排版体检脚本（基于 PyMuPDF / fitz）。
检测：
1. orphan-caption: 孤图注（图题独自落在页顶且上方无图，或孤立在页底）
2. orphan-table-title: 孤表题（表题落在页底 12% 区域且下方无表内容）
3. sparse-tail-page: 单行/极少行孤尾页（正文极少且无图）
4. excessive-pre-figure-whitespace: 下页顶部为大图而本页底部留白超过 42%
"""
import argparse
import json
import re
import sys
from pathlib import Path


def fail(msg: str, code: int = 1):
    print(json.dumps({"ok": False, "error": msg}, ensure_ascii=False))
    sys.exit(code)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--pdf", required=True)
    args = parser.parse_args()

    try:
        import fitz
    except Exception:
        fail("未检测到 PyMuPDF (fitz)，无法执行 PDF 分页审计。请安装：pip install pymupdf")

    pdf_path = Path(args.pdf)
    if not pdf_path.is_file():
        fail(f"PDF 文件不存在：{pdf_path}")

    doc = fitz.open(str(pdf_path))
    issues = []
    fig_cap_re = re.compile(r"^\s*图\s*\d+[-.\d]*\s+\S")
    tbl_cap_re = re.compile(r"^\s*表\s*\d+[-.\d]*\s+\S")

    page_meta = []
    try:
        total_pages = len(doc)
        for i in range(total_pages):
            page = doc[i]
            h = float(page.rect.height) or 842.0
            blocks = page.get_text("blocks")
            text_blocks = [b for b in blocks if b[6] == 0 and str(b[4]).strip()]
            text_blocks.sort(key=lambda b: (b[1], b[0]))
            images = page.get_images(full=True)
            img_rects = []
            for img in images:
                try:
                    img_rects.extend(page.get_image_rects(img[0]))
                except Exception:
                    pass
            max_y = max([b[3] for b in text_blocks] + [r.y1 for r in img_rects] + [0.0])
            bottom_ws_ratio = max(0.0, (h - max_y) / h)
            page_meta.append({
                "page": i + 1,
                "height": h,
                "text_blocks": text_blocks,
                "img_rects": img_rects,
                "bottom_ws_ratio": bottom_ws_ratio,
            })

            # 1. 检测孤图注（图题位于页顶 16% 且上方无图像）
            if text_blocks:
                first_b = text_blocks[0]
                first_txt = str(first_b[4]).strip().splitlines()[0].strip()
                if fig_cap_re.match(first_txt) and first_b[1] < h * 0.18:
                    has_img_above = any(r.y1 <= first_b[1] + 20 for r in img_rects)
                    if not has_img_above:
                        issues.append({
                            "page": i + 1,
                            "level": "warn",
                            "code": "orphan-caption",
                            "message": f"第 {i + 1} 页顶部检测到疑似孤图注「{first_txt[:40]}」（图与图题被分页拆开）。",
                            "suggestion": "在图片段落添加 keepNext，使图片与图题强制同页。",
                        })

                # 2. 检测孤表题（表题位于页底 14% 且下方无文本块）
                last_b = text_blocks[-1]
                last_txt = str(last_b[4]).strip().splitlines()[-1].strip()
                if tbl_cap_re.match(last_txt) and last_b[1] > h * 0.84:
                    issues.append({
                        "page": i + 1,
                        "level": "warn",
                        "code": "orphan-table-title",
                        "message": f"第 {i + 1} 页底部检测到疑似孤表题「{last_txt[:40]}」（表题与表格主体分离）。",
                        "suggestion": "为表题段落添加 keepNext，确保表题随表格首行同步换页。",
                    })

            # 3. 检测极稀疏尾页/单行溢出页（非封面页）
            total_lines = sum(len([ln for ln in str(b[4]).splitlines() if ln.strip()]) for b in text_blocks)
            if i > 0 and len(img_rects) == 0 and 0 < total_lines <= 3:
                sample = str(text_blocks[0][4]).strip().replace("\n", " ")[:40] if text_blocks else ""
                issues.append({
                    "page": i + 1,
                    "level": "info",
                    "code": "sparse-tail-page",
                    "message": f"第 {i + 1} 页仅有 {total_lines} 行文字且无图（「{sample}」），疑似单行/孤尾页溢出。",
                    "suggestion": "适度微调前页段距或图片尺寸，消除孤尾页。",
                })

        # 4. 检测大图前过度留白
        for i in range(total_pages - 1):
            cur = page_meta[i]
            nxt = page_meta[i + 1]
            nxt_top_img = any(r.y0 < nxt["height"] * 0.25 and (r.y1 - r.y0) > nxt["height"] * 0.25 for r in nxt["img_rects"])
            if nxt_top_img and cur["bottom_ws_ratio"] > 0.42 and i > 0:
                issues.append({
                    "page": i + 1,
                    "level": "info",
                    "code": "excessive-pre-figure-whitespace",
                    "message": f"第 {i + 1} 页底部留白达 {round(cur['bottom_ws_ratio'] * 100)}%（第 {i + 2} 页顶部为大图被整块推走）。",
                    "suggestion": "可微调插图宽度/高度或将一段紧邻文字移至图前填充版面。",
                })

        print(json.dumps({
            "ok": True,
            "pdf": str(pdf_path),
            "pageCount": total_pages,
            "issueCount": len(issues),
            "gate": "warn" if any(x["level"] in ("error", "warn") for x in issues) else "pass",
            "issues": issues,
        }, ensure_ascii=False))
    finally:
        doc.close()


if __name__ == "__main__":
    main()
