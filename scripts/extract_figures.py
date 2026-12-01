#!/usr/bin/env python3
"""extract_figures.py — PDF研报图表提取器

用法：
    python3 extract_figures.py REPORT.pdf --list-sections        # 列出章节，选择要提取的部分
    python3 extract_figures.py REPORT.pdf --list-captions        # 预览选定范围内的图表
    python3 extract_figures.py REPORT.pdf --outdir figures/ --out figures.json
    python3 extract_figures.py REPORT.pdf --outdir figures/ --out figures.json --pages 10-80
    python3 extract_figures.py REPORT.pdf --outdir figures/ --out figures.json --all-images
"""
import argparse, json, os, re, sys

try:
    import fitz  # pymupdf
except ImportError:
    print("错误：需要 pymupdf\n  pip install pymupdf", file=sys.stderr)
    sys.exit(1)

# 匹配"图1："/"图表2："/"图：<title>"/"Figure 3:" 等中英文图注开头
CAPTION_RE = re.compile(
    r'^(图表?|Figure|Fig\.?)\s*[\d一二三四五六七八九十百]*\s*[：:\.、\s]',
    re.IGNORECASE
)
SOURCE_RE = re.compile(r'^(资料来源|数据来源|来源|資料來源|數據來源)[：:\s]')
TOC_RE = re.compile(r'(目\s*[录錄]|CONTENTS?|Table\s+of\s+Contents)', re.IGNORECASE)
DISCLAIMER_RE = re.compile(r'(免责声明|分析师声明|重要声明|DISCLAIMER|免責聲明|分析師聲明)', re.IGNORECASE)
# 港交所招股书特有："下圖說明/概述/提供/載列…"
FIGINTRO_RE = re.compile(r'下[圖图](概述|說明|说明|顯示|显示|載列|载列|提供|闡述|阐述|展示|呈列|列示)?')


def detect_sections(doc):
    """扫描全文，按页眉文字识别章节及其页码范围。
    返回 list of {name, start_page, end_page, fig_count}（1-based）。
    """
    total = len(doc)
    # 1. 收集每页页眉
    page_sections = []
    for i in range(total):
        page = doc[i]
        hdr = ""
        for b in page.get_text("blocks"):
            if b[1] < 100 and b[6] == 0:
                t = b[4].strip().replace('\n', '').replace(' ', '')
                if t and len(t) < 20 and '本文件為草擬本' not in t and \
                   '本文件为草稿' not in t and not re.match(r'^[–\-—\d]+$', t):
                    hdr = t
                    break
        page_sections.append(hdr)

    # 2. 合并连续相同页眉为一个章节
    sections = []
    i = 0
    while i < total:
        hdr = page_sections[i]
        if not hdr:
            i += 1
            continue
        j = i
        while j < total and page_sections[j] == hdr:
            j += 1
        sections.append({"name": hdr, "start": i + 1, "end": j, "_pages": list(range(i, j))})
        i = j

    # 3. 统计每个章节有多少图（图注 + 下图引出 + 嵌入图）
    for sec in sections:
        fig_count = 0
        for pn in sec["_pages"]:
            page = doc[pn]
            has_img = bool(page.get_images())
            text = page.get_text()
            has_cap = any(CAPTION_RE.match(b[4].strip()) or SOURCE_RE.match(b[4].strip())
                          for b in page.get_text("blocks") if b[6] == 0)
            has_intro = bool(FIGINTRO_RE.search(text))
            if has_img or has_cap or has_intro:
                fig_count += 1
        sec["fig_pages"] = fig_count
        del sec["_pages"]

    return [s for s in sections if s["fig_pages"] > 0 or True]  # 保留所有章节供选择
    """自动探测正文页码范围：跳过封面/目录/免责，定位到第一张图~最后一张图。"""
    total = len(doc)
    skip_start = 0
    skip_end = total - 1
    has_fig = {}

    for i in range(total):
        text = doc[i].get_text()
        if i < 15 and (TOC_RE.search(text) or DISCLAIMER_RE.search(text)):
            skip_start = max(skip_start, i + 1)
        if i >= total - 10 and DISCLAIMER_RE.search(text):
            skip_end = min(skip_end, i - 1)
        for blk in doc[i].get_text("blocks"):
            if CAPTION_RE.match(blk[4].strip()):
                has_fig[i] = True; break

    if not has_fig:
        return skip_start, skip_end  # 0-based
    return max(skip_start, min(has_fig)), min(skip_end, max(has_fig))


def parse_pages(spec, total):
    """'10-30,45' → 0-based page index set"""
    if not spec:
        return set(range(total))
    pages = set()
    for part in spec.split(','):
        part = part.strip()
        if '-' in part:
            a, b = part.split('-', 1)
            pages.update(range(int(a) - 1, int(b)))
        else:
            pages.add(int(part) - 1)
    return pages


def find_figures_by_caption(doc, pages_set, outdir, ctx_dir, dpi=150):
    """主模式：通过图注文字定位图表区域并渲染截图。
    支持两种图注位置：
      A. 图注在图片下方（"图1：..."，常见研报格式）
      B. 图注在图片下方但无编号（"图：..."），或仅有"数据来源："
      C. 图注在图片上方（先见文字块，再见图片块）
    """
    figures = []
    os.makedirs(outdir, exist_ok=True)
    os.makedirs(ctx_dir, exist_ok=True)
    fig_counter = 0

    for page_num in sorted(pages_set):
        if page_num >= len(doc):
            continue
        page = doc[page_num]
        blocks = page.get_text("blocks")
        page_w = page.rect.width
        page_h = page.rect.height

        # 收集本页图片 bbox（通过 get_image_bbox）
        img_bboxes = []
        for img_info in page.get_images(full=True):
            try:
                bbox = page.get_image_bbox(img_info)
                if bbox.width > 80 and bbox.height > 50:
                    img_bboxes.append(bbox)
            except Exception:
                pass

        # 找图注块（CAPTION_RE 或 SOURCE_RE）
        caption_blocks = []
        for blk in blocks:
            x0, y0, x1, y1, text, bno, btype = blk
            if btype == 0 and (CAPTION_RE.match(text.strip()) or
                               SOURCE_RE.match(text.strip())):
                caption_blocks.append(blk)

        if not caption_blocks and not img_bboxes:
            continue

        matched = set()  # 已处理的图片索引

        # --- 策略A/B：图注在图片下方 ---
        for cap_blk in caption_blocks:
            cx0, cy0, cx1, cy1, cap_text, _, _ = cap_blk
            cap_text = cap_text.strip().split('\n')[0][:120]

            # 找正上方最近的图片
            best_img = None
            best_dist = 1e9
            for i, ibbox in enumerate(img_bboxes):
                if i in matched:
                    continue
                if ibbox.y1 <= cy0 + 10:  # 图片在图注上方（允许10px容差）
                    dist = cy0 - ibbox.y1
                    if dist < best_dist:
                        best_dist = dist
                        best_img = (i, ibbox)

            if best_img and best_dist < 120:
                i, ibbox = best_img
                matched.add(i)
                # 资料来源行：图注下方60px内
                src_bottom = cy1
                for blk in blocks:
                    bx0, by0, bx1, by1, btext, _, btype = blk
                    if btype == 0 and cy0 <= by0 <= cy1 + 60:
                        if SOURCE_RE.match(btext.strip()):
                            src_bottom = by1
                            break
                clip = fitz.Rect(0, max(0, ibbox.y0 - 8),
                                 page_w, src_bottom + 6)
            else:
                # 图注找不到正上方图片，退回原逻辑：从正文块底边向上取
                fig_top = 0
                for blk in blocks:
                    bx0, by0, bx1, by1, btext, _, btype = blk
                    if by1 <= cy0 + 2 and by1 > fig_top:
                        if btype == 0 and not SOURCE_RE.match(btext.strip()):
                            fig_top = by1
                src_bottom = cy1
                for blk in blocks:
                    bx0, by0, bx1, by1, btext, _, btype = blk
                    if btype == 0 and cy0 <= by0 <= cy1 + 60:
                        if SOURCE_RE.match(btext.strip()):
                            src_bottom = by1
                            break
                clip = fitz.Rect(0, max(0, fig_top - 4),
                                 page_w, src_bottom + 6)

            if clip.height < 30:
                continue

            fig_counter += 1
            fig_id = f"p{page_num + 1:03d}_f{fig_counter:02d}"
            out_path = os.path.join(outdir, f"{fig_id}.png")
            ctx_path = os.path.join(ctx_dir, f"{fig_id}_ctx.png")

            mat = fitz.Matrix(dpi / 72, dpi / 72)
            pix = page.get_pixmap(matrix=mat, clip=clip,
                                  colorspace=fitz.csRGB, alpha=False)
            pix.save(out_path)
            ctx_pix = page.get_pixmap(matrix=mat,
                                      colorspace=fitz.csRGB, alpha=False)
            ctx_pix.save(ctx_path)

            figures.append({
                "id": fig_id, "page": page_num + 1, "caption": cap_text,
                "img": os.path.abspath(out_path),
                "img_ctx": os.path.abspath(ctx_path),
                "clip": [round(v, 1) for v in [clip.x0, clip.y0,
                                                clip.x1, clip.y1]],
                "type": None, "chart_type": None, "data": None,
                "title": None, "note": ""  # title由AI读图后填写（5-15字内容短名）
            })

        # --- 策略C：有图片但当页无图注（如产品照片页） ---
        for i, ibbox in enumerate(img_bboxes):
            if i in matched:
                continue
            # 仍作为无标题图提取，caption留空
            clip = fitz.Rect(0, max(0, ibbox.y0 - 4),
                             page_w, min(page_h, ibbox.y1 + 4))
            if clip.height < 30:
                continue
            fig_counter += 1
            fig_id = f"p{page_num + 1:03d}_f{fig_counter:02d}"
            out_path = os.path.join(outdir, f"{fig_id}.png")
            ctx_path = os.path.join(ctx_dir, f"{fig_id}_ctx.png")
            mat = fitz.Matrix(dpi / 72, dpi / 72)
            pix = page.get_pixmap(matrix=mat, clip=clip,
                                  colorspace=fitz.csRGB, alpha=False)
            pix.save(out_path)
            ctx_pix = page.get_pixmap(matrix=mat,
                                      colorspace=fitz.csRGB, alpha=False)
            ctx_pix.save(ctx_path)
            figures.append({
                "id": fig_id, "page": page_num + 1, "caption": "",
                "img": os.path.abspath(out_path),
                "img_ctx": os.path.abspath(ctx_path),
                "clip": [round(v, 1) for v in [clip.x0, clip.y0,
                                                clip.x1, clip.y1]],
                "type": None, "chart_type": None, "data": None,
                "title": None, "note": ""  # title由AI读图后填写（5-15字内容短名）
            })

    return figures


def find_all_images(doc, pages_set, outdir, ctx_dir, dpi=150):
    """备用模式(--all-images)：直接提取PDF内嵌图片对象，整页渲染为溯源版。"""
    figures = []
    os.makedirs(outdir, exist_ok=True)
    os.makedirs(ctx_dir, exist_ok=True)
    fig_counter = 0

    for page_num in sorted(pages_set):
        if page_num >= len(doc):
            continue
        page = doc[page_num]
        images = page.get_images(full=True)
        mat = fitz.Matrix(dpi / 72, dpi / 72)
        ctx_pix = None  # 整页只渲染一次，本页有多图时复用
        for img_info in images:
            xref = img_info[0]
            img_data = doc.extract_image(xref)
            if img_data["width"] < 100 or img_data["height"] < 60:
                continue
            fig_counter += 1
            fig_id = f"p{page_num + 1:03d}_img{fig_counter:02d}"
            ext = img_data.get("ext", "png")
            out_path = os.path.join(outdir, f"{fig_id}.{ext}")
            ctx_path = os.path.join(ctx_dir, f"{fig_id}_ctx.png")
            with open(out_path, "wb") as f:
                f.write(img_data["image"])
            if ctx_pix is None:
                ctx_pix = page.get_pixmap(matrix=mat, colorspace=fitz.csRGB, alpha=False)
            ctx_pix.save(ctx_path)
            figures.append({
                "id": fig_id, "page": page_num + 1, "caption": "",
                "img": os.path.abspath(out_path),
                "img_ctx": os.path.abspath(ctx_path),
                "clip": None,
                "type": None, "chart_type": None, "data": None,
                "title": None, "note": ""  # title由AI读图后填写（5-15字内容短名）
            })
    return figures


def main():
    ap = argparse.ArgumentParser(description="PDF研报图表提取器")
    ap.add_argument("pdf", help="输入PDF路径")
    ap.add_argument("--outdir", default="figures", help="截图输出目录")
    ap.add_argument("--out", default="figures.json", help="manifest输出路径")
    ap.add_argument("--pages", help="页码范围，如 10-80 或 1,5,10-20")
    ap.add_argument("--dpi", type=int, default=150, help="渲染DPI（默认150）")
    ap.add_argument("--list-sections", action="store_true", help="列出章节及含图页数，输出JSON供选择")
    ap.add_argument("--sections", help="要提取的章节名，逗号分隔（从--list-sections结果选取）")
    ap.add_argument("--list-captions", action="store_true", help="仅列出图注，不渲染")
    ap.add_argument("--all-images", action="store_true", help="提取所有内嵌图片（备用）")
    args = ap.parse_args()

    if not os.path.exists(args.pdf):
        print(f"错误：找不到文件 {args.pdf}", file=sys.stderr); sys.exit(1)

    doc = fitz.open(args.pdf)

    if args.list_sections:
        sections = detect_sections(doc)
        print(json.dumps({"sections": sections}, ensure_ascii=False, indent=2))
        doc.close(); return

    if args.sections:
        # 按章节名过滤页码
        wanted = [s.strip() for s in args.sections.split(',') if s.strip()]
        all_secs = detect_sections(doc)
        pages_set = set()
        matched = []
        for sec in all_secs:
            if sec["name"] in wanted or any(w in sec["name"] for w in wanted):
                pages_set.update(range(sec["start"] - 1, sec["end"]))
                matched.append(sec["name"])
        if not matched:
            print(f"错误：章节名未匹配到。可选章节：",
                  file=sys.stderr)
            for sec in all_secs:
                print(f"  {sec['name']} (p{sec['start']}-{sec['end']})",
                      file=sys.stderr)
            doc.close(); sys.exit(1)
        range_note = f"章节：{'、'.join(matched)}"
    elif args.pages:
        pages_set = parse_pages(args.pages, len(doc))
        range_note = f"手动指定：{args.pages}"
    else:
        p0, p1 = auto_detect_pages(doc)
        pages_set = set(range(p0, p1 + 1))
        range_note = f"自动检测：第{p0+1}–{p1+1}页"
    print(f"扫描范围 — {range_note}（共{len(pages_set)}页）")

    if args.list_captions:
        print(f"共 {len(doc)} 页，扫描范围：{len(pages_set)} 页\n")
        count = 0
        for pn in sorted(pages_set):
            if pn >= len(doc): continue
            for blk in doc[pn].get_text("blocks"):
                x0, y0, x1, y1, text, bno, btype = blk
                if btype == 0 and CAPTION_RE.match(text.strip()):
                    count += 1
                    print(f"  第{pn+1:3d}页  {text.strip().split(chr(10))[0][:80]}")
        print(f"\n共找到 {count} 个图表（用 --pages 过滤范围，再运行提取）")
        doc.close(); return

    ctx_dir = args.outdir.rstrip('/') + "_ctx"

    if args.all_images:
        figures = find_all_images(doc, pages_set, args.outdir, ctx_dir, dpi=args.dpi)
    else:
        figures = find_figures_by_caption(doc, pages_set, args.outdir, ctx_dir, dpi=args.dpi)
    doc.close()

    manifest = {"figures": figures}
    with open(args.out, 'w', encoding='utf-8') as f:
        json.dump(manifest, f, ensure_ascii=False, indent=2)

    print(f"提取完成：{len(figures)} 个图表")
    print(f"  干净版（仅图表） → {args.outdir}/")
    print(f"  溯源版（整页含页眉页脚） → {ctx_dir}/")
    print(f"manifest → {args.out}")
    print("\n下一步：在Claude Code会话中逐图用 Read 工具查看，填入 type/chart_type/data 字段")


if __name__ == "__main__":
    main()
