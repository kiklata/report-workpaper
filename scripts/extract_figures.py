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


def _extract_description(page, blocks, clip_y0, intro_text, cap_text, src_text):
    """提取图片对应的描述文字：
    - before: 引出段（下图说明…）或图上方最近正文段
    - caption: 资料来源行（引出句已在before里，不重复）
    """
    # 1. before: 优先用「下图」引出句；否则取图上方最近正文段（最多2段）
    if intro_text:
        before = intro_text.strip()
    else:
        SKIP_RE = re.compile(
            r'(本文件為草擬本|本文件为草稿|免責聲明|免责声明|– \d+ –|\d+ / \d+|'
            r'^[–\-—\d\s]+$)')
        candidates = []
        for b in sorted(blocks, key=lambda x: -x[1]):
            if b[6] != 0: continue
            by0, by1, bt = b[1], b[3], b[4].strip()
            if by1 > clip_y0 + 2: continue
            if not bt or SKIP_RE.search(bt): continue
            candidates.append(bt)
            if len(candidates) >= 2: break
        before = '\n'.join(reversed(candidates))

    # 2. caption: 仅资料来源行（+图注若与before不同）
    parts = []
    if cap_text and not SOURCE_RE.match(cap_text.strip()) and \
       cap_text.strip()[:30] not in before:
        parts.append(cap_text.strip().split('\n')[0][:120])
    if src_text:
        parts.append(src_text.strip().split('\n')[0][:120])
    caption = '  '.join(parts)

    return {"before": before[:600], "caption": caption}


def find_figures_by_caption(doc, pages_set, outdir, ctx_dir, dpi=150):
    """主模式：通过图注文字定位图表区域并渲染截图。
    策略优先级：
      A. 嵌入图片（get_image_bbox）+ 下方图注/资料来源
      B. 矢量图：「下圖…」引出段末 → 「資料來源/数据来源」行末（招股书常见）
      C. 无嵌入图、无「下图」引出：回退到「资料来源」上方最近正文块底边
    """
    figures = []
    os.makedirs(outdir, exist_ok=True)
    os.makedirs(ctx_dir, exist_ok=True)
    fig_counter = 0
    page_ctx_cache = {}  # page_num → ctx pixmap，同页多图复用

    for page_num in sorted(pages_set):
        if page_num >= len(doc):
            continue
        page = doc[page_num]
        blocks = page.get_text("blocks")
        page_w = page.rect.width
        page_h = page.rect.height
        mat = fitz.Matrix(dpi / 72, dpi / 72)

        # 收集嵌入图片 bbox
        img_bboxes = []
        for img_info in page.get_images(full=True):
            try:
                bbox = page.get_image_bbox(img_info)
                if bbox.width > 80 and bbox.height > 50:
                    img_bboxes.append(bbox)
            except Exception:
                pass

        # 分类文字块
        src_blocks    = [(b[1], b[3], b[4]) for b in blocks if b[6]==0 and SOURCE_RE.match(b[4].strip())]
        intro_blocks  = [(b[1], b[3], b[4]) for b in blocks if b[6]==0 and FIGINTRO_RE.search(b[4])]
        cap_blocks    = [(b[1], b[3], b[4]) for b in blocks if b[6]==0 and
                         (CAPTION_RE.match(b[4].strip()) or SOURCE_RE.match(b[4].strip()))]
        normal_blocks = [(b[1], b[3], b[4]) for b in blocks if b[6]==0 and
                         not SOURCE_RE.match(b[4].strip())]

        def get_ctx(page_num):
            if page_num not in page_ctx_cache:
                page_ctx_cache[page_num] = doc[page_num].get_pixmap(
                    matrix=mat, colorspace=fitz.csRGB, alpha=False)
            return page_ctx_cache[page_num]

        def save_clip(clip, cap_text, intro_text="", src_text=""):
            nonlocal fig_counter
            if clip.height < 30 or clip.width < 30:
                return
            fig_counter += 1
            fig_id = f"p{page_num + 1:03d}_f{fig_counter:02d}"
            out_path = os.path.join(outdir, f"{fig_id}.png")
            ctx_path = os.path.join(ctx_dir, f"{fig_id}_ctx.png")
            page.get_pixmap(matrix=mat, clip=clip,
                            colorspace=fitz.csRGB, alpha=False).save(out_path)
            get_ctx(page_num).save(ctx_path)
            desc = _extract_description(page, blocks, clip.y0,
                                        intro_text, cap_text, src_text)
            figures.append({
                "id": fig_id, "page": page_num + 1, "caption": cap_text,
                "img": os.path.abspath(out_path),
                "img_ctx": os.path.abspath(ctx_path),
                "clip": [round(v, 1) for v in [clip.x0, clip.y0, clip.x1, clip.y1]],
                "description": desc,
                "type": None, "chart_type": None, "data": None,
                "title": None, "note": ""
            })

        matched_imgs = set()

        # ── 策略A：嵌入图片 + 图注/来源行 ──────────────────────────────
        for cap_y0, cap_y1, cap_text in cap_blocks:
            cap_text_clean = cap_text.strip().split('\n')[0][:120]
            best_img = None
            best_dist = 1e9
            for i, ibbox in enumerate(img_bboxes):
                if i in matched_imgs:
                    continue
                if ibbox.y1 <= cap_y0 + 10:
                    dist = cap_y0 - ibbox.y1
                    if dist < best_dist:
                        best_dist = dist
                        best_img = (i, ibbox)
            if best_img and best_dist < 120:
                i, ibbox = best_img
                matched_imgs.add(i)
                src_bottom = cap_y1
                src_text = ""
                for sy0, sy1, st in src_blocks:
                    if cap_y0 <= sy0 <= cap_y1 + 60:
                        src_bottom = sy1; src_text = st; break
                save_clip(fitz.Rect(0, max(0, ibbox.y0 - 8), page_w, src_bottom + 6),
                          cap_text_clean, intro_text="", src_text=src_text)

        # ── 策略B：矢量图 — 「下圖…」引出 → 「資料來源」────────────────
        # 对每个「下图」引出，找其后最近的「资料来源」行，整段截取
        used_src = set()
        for intro_y0, intro_y1, intro_text in sorted(intro_blocks, key=lambda x: x[0]):
            # 找intro_y1之后最近的资料来源行
            best_src = None
            best_src_y1 = None
            for sy0, sy1, st in sorted(src_blocks, key=lambda x: x[0]):
                if sy0 >= intro_y1 - 5 and sy0 not in used_src:
                    best_src = sy0
                    best_src_y1 = sy1
                    break
            if best_src is None:
                # 没有资料来源行，截到页面底部（留页码行）
                fig_bottom = page_h - 50
            else:
                used_src.add(best_src)
                fig_bottom = best_src_y1 + 6

            # 图的顶部：intro上方最近的正文段落底边（排除页眉/免责行）
            fig_top = intro_y0
            for ny0, ny1, nt in sorted(normal_blocks, key=lambda x: -x[1]):
                if ny1 <= intro_y0 + 2 and '本文件' not in nt and len(nt.strip()) > 10:
                    # 是正文段落，图从其下方开始
                    fig_top = ny1 + 2
                    break

            clip = fitz.Rect(0, max(0, fig_top - 4), page_w, fig_bottom)
            src_text_b = ""
            for sy0b, sy1b, stb in src_blocks:
                if sy0b == best_src:
                    src_text_b = stb; break
            save_clip(clip, intro_text.strip().split('\n')[0][:120],
                      intro_text=intro_text, src_text=src_text_b)

        # ── 策略B2：有资料来源行但无「下图」引出（无编号图注格式）──────
        for sy0, sy1, st in sorted(src_blocks, key=lambda x: x[0]):
            if sy0 in used_src:
                continue
            drawings = page.get_drawings()
            if not drawings:
                continue
            cand = [d['rect'] for d in drawings
                    if d['rect'].y1 <= sy0 + 10 and d['rect'].y0 > 60]
            if cand:
                fig_top = min(r.y0 for r in cand)
            else:
                fig_top = 0
                for ny0, ny1, nt in sorted(normal_blocks, key=lambda x: -x[1]):
                    if ny1 <= sy0 + 2 and '本文件' not in nt and len(nt.strip()) > 10:
                        fig_top = ny1 + 2; break
            if not fig_top:
                continue
            clip = fitz.Rect(0, max(0, fig_top - 4), page_w, sy1 + 6)
            save_clip(clip, st.strip().split('\n')[0][:120],
                      intro_text="", src_text=st)

        # ── 策略C：嵌入图片无任何图注 ───────────────────────────────────
        for i, ibbox in enumerate(img_bboxes):
            if i in matched_imgs:
                continue
            clip = fitz.Rect(0, max(0, ibbox.y0 - 4),
                             page_w, min(page_h, ibbox.y1 + 4))
            save_clip(clip, "")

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
