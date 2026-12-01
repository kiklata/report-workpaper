#!/usr/bin/env python3
"""build_ppt.py — 图表底稿 PPT 组装器（内部存档用）

用法：
    python3 build_ppt.py figures.json --title "某研报·图表底稿" --out 图表底稿.pptx

每图一页：图片居左，data_chart右侧附数据摘要，底部注类型与页码。
"""
import argparse, json, os, re, subprocess, sys

try:
    from pptx import Presentation
    from pptx.util import Inches, Pt
    from pptx.dml.color import RGBColor
    from pptx.oxml.ns import qn
    from lxml import etree
except ImportError:
    print("错误：需要 python-pptx\n  pip install python-pptx", file=sys.stderr)
    sys.exit(1)

try:
    from PIL import Image as PILImage
    HAS_PIL = True
except ImportError:
    HAS_PIL = False

DARK   = RGBColor(0x1A, 0x1A, 0x2E)
GRAY   = RGBColor(0x88, 0x88, 0x88)
ACCENT = RGBColor(0xC0, 0x39, 0x2B)

# 用户指定字体：中文=楷体，英文/数字=Times New Roman
# 本机楷体为 AR PL UKai CN（fc-list 实测），Windows 打开时回退"楷体"名
CJK_FONT = "楷体"
LATIN_FONT = "Times New Roman"

SOURCE_LIKE = re.compile(r'^(资料来源|数据来源|来源)[：:\s]')

TYPE_LABEL = {"data_chart": "数据图表", "diagram": "示意/流程图",
              "table": "表格", "skip": "跳过"}


def _slide_title(fig):
    """幻灯片标题：优先AI命名的title，其次图注，兜底用页码。"""
    t = (fig.get("title") or "").strip()
    cap = (fig.get("caption") or "").strip()
    if not t and cap and not SOURCE_LIKE.match(cap):
        t = cap
    return t or f"第{fig.get('page', '?')}页图"


def _set_run_fonts(run, cjk=CJK_FONT, latin=LATIN_FONT):
    """run 级双字体：a:latin=西文, a:ea=中文。LibreOffice/PowerPoint 均认。"""
    rPr = run._r.get_or_add_rPr()
    for tag, face in (("a:latin", latin), ("a:ea", cjk), ("a:cs", latin)):
        el = rPr.find(qn(tag))
        if el is None:
            el = etree.SubElement(rPr, qn(tag))
        el.set("typeface", face)


def _style_runs(text_frame):
    for p in text_frame.paragraphs:
        for r in (p.runs or []):
            _set_run_fonts(r)


def add_title_slide(prs, title, subtitle):
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    slide.shapes.title.text = title
    _style_runs(slide.shapes.title.text_frame)
    if len(slide.placeholders) > 1:
        slide.placeholders[1].text = subtitle
        _style_runs(slide.placeholders[1].text_frame)
    return slide


def add_text(slide, l, t, w, h, lines, size=10, color=None):
    """lines: [(text, bold, size_override), ...]"""
    box = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    for i, (text, bold, sz) in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        run = p.add_run()
        run.text = text
        run.font.size = Pt(sz or size)
        run.font.bold = bold
        run.font.color.rgb = color or DARK
        _set_run_fonts(run)
    return box


def add_figure_slide(prs, fig, idx, total):
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
    cap = _slide_title(fig)
    page = fig.get("page", "")
    ftype = fig.get("type") or "diagram"
    img = fig.get("img", "")

    # 标题
    add_text(slide, 0.35, 0.15, 11.5, 0.6,
             [(cap[:90], True, 16)])
    # 页码与序号
    add_text(slide, 11.9, 0.15, 1.1, 0.4,
             [(f"第{page}页", False, 9)], color=GRAY)
    add_text(slide, 11.9, 0.45, 1.1, 0.4,
             [(f"{idx}/{total}", False, 9)], color=GRAY)

    # 图片（data_chart/有描述 左侧 7.5"，diagram无描述 居中放大）
    has_desc = bool((fig.get("description") or {}).get("before") or
                    (fig.get("description") or {}).get("caption"))
    right_panel = (ftype == "data_chart") or has_desc

    if img and os.path.exists(img):
        img_w_in = 7.5 if right_panel else 11.5
        try:
            if HAS_PIL:
                with PILImage.open(img) as im:
                    iw, ih = im.size
                aspect = ih / iw if iw else 1
            else:
                aspect = 0.75
            img_w = Inches(img_w_in)
            img_h = int(img_w * aspect)
            max_h = Inches(6.3)
            if img_h > max_h:
                img_h = max_h
                img_w = int(img_h / aspect)
            left = Inches(0.35) if right_panel else \
                   int((13.33 - img_w / 914400) / 2 * 914400)
            slide.shapes.add_picture(img, left, Inches(0.85), img_w, img_h)
        except Exception:
            slide.shapes.add_picture(img, Inches(0.35), Inches(0.85),
                                     Inches(7.5))

    # 右侧文字栏（描述 + 可选数据摘要）
    if right_panel:
        desc = fig.get("description") or {}
        lines = []

        # 描述文字（before）
        before = (desc.get("before") or "").strip()
        if before:
            # 截断过长文字，按换行分段
            for para in before.split('\n')[:4]:
                para = para.strip()
                if para:
                    lines.append((para[:200], False, 10))
            lines.append(("", False, 6))

        # 图注 / 资料来源
        caption_line = (desc.get("caption") or "").strip()
        if caption_line:
            lines.append((caption_line[:160], False, 9))
            lines.append(("", False, 6))

        # OCR补充（扫描件）
        ocr_text = (desc.get("ocr") or "").strip()
        if ocr_text:
            lines.append(("【OCR识别】", True, 9))
            for t in ocr_text.split('\n')[:6]:
                if t.strip():
                    lines.append((t.strip()[:180], False, 9))
            lines.append(("", False, 6))

        # 数据摘要（data_chart时）
        if ftype == "data_chart":
            data = fig.get("data") or {}
            series = data.get("series") or []
            lines.append((f"图表类型：{fig.get('chart_type', '?')}  "
                          f"X：{data.get('x_label','')}  Y：{data.get('y_label','')}", True, 10))
            lines.append(("", False, 5))
            for s in series[:6]:
                name = s.get("name", "")
                vals = s.get("values") or []
                xs = s.get("x") or []
                if vals and vals[0] is not None:
                    pairs = "  ".join(f"{xs[i]}:{vals[i]}" for i in range(min(5, len(vals)))
                                      if vals[i] is not None)
                    more = " …" if len(vals) > 5 else ""
                    lines.append((f"● {name or '—'}", True, 10))
                    lines.append((pairs + more, False, 9))
            note = fig.get("note", "")
            if note and note != "ok":
                lines.append(("", False, 5))
                lines.append((f"备注：{note[:120]}", False, 9))

        if lines:
            add_text(slide, 8.1, 0.85, 4.9, 6.3, lines)

    # 底部类型角标
    add_text(slide, 11.4, 7.05, 1.6, 0.35,
             [(TYPE_LABEL.get(ftype, ftype), False, 8)], color=GRAY)


def export_pdf(src, dst):
    """用 cli-anything-libreoffice 把产物转PDF（内部存档用）。"""
    proj = dst + ".proj.json"
    r1 = subprocess.run(
        ["cli-anything-libreoffice", "document", "import", src, "-o", proj],
        capture_output=True, text=True)
    if r1.returncode != 0:
        print(f"  PDF导出跳过（导入失败）：{r1.stderr.strip()[:200]}")
        return False
    r2 = subprocess.run(
        ["cli-anything-libreoffice", "--project", proj,
         "export", "render", "-p", "pdf", "--overwrite", dst],
        capture_output=True, text=True)
    os.remove(proj)
    if r2.returncode != 0:
        print(f"  PDF导出跳过（渲染失败）：{r2.stderr.strip()[:200]}")
        return False
    print(f"  PDF存档 → {dst}")
    return True


def main():
    ap = argparse.ArgumentParser(description="图表底稿 PPT 组装器")
    ap.add_argument("manifest", help="figures.json（AI已填type/data）")
    ap.add_argument("--title", default="研报图表底稿", help="PPT标题")
    ap.add_argument("--out", default="图表底稿.pptx", help="输出pptx")
    ap.add_argument("--export-pdf", action="store_true",
                    help="额外导出PDF存档（需cli-anything-libreoffice）")
    args = ap.parse_args()

    with open(args.manifest, encoding='utf-8') as f:
        manifest = json.load(f)
    figures = [x for x in manifest.get("figures", [])
               if (x.get("type") or "") != "skip"]

    prs = Presentation()
    prs.slide_width = Inches(13.33)
    prs.slide_height = Inches(7.5)

    add_title_slide(prs, args.title,
                    f"共 {len(figures)} 个图表 · 内部存档 · {__doc__.splitlines()[0]}")
    for idx, fig in enumerate(figures, 1):
        add_figure_slide(prs, fig, idx, len(figures))
        print(f"  [{idx}/{len(figures)}] {fig.get('caption', '')[:50]}")

    prs.save(args.out)
    print(f"\n完成：{args.out}（1封面 + {len(figures)} 页）")
    if args.export_pdf:
        pdf_path = os.path.splitext(args.out)[0] + ".pdf"
        export_pdf(args.out, pdf_path)


if __name__ == "__main__":
    main()
