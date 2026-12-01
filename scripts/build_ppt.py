#!/usr/bin/env python3
"""build_ppt.py — 图表底稿 PPT 组装器（内部存档用）

用法：
    python3 build_ppt.py figures.json --title "某研报·图表底稿" --out 图表底稿.pptx

每图一页：图片居左，data_chart右侧附数据摘要，底部注类型与页码。
"""
import argparse, json, os, sys

try:
    from pptx import Presentation
    from pptx.util import Inches, Pt
    from pptx.dml.color import RGBColor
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

TYPE_LABEL = {"data_chart": "数据图表", "diagram": "示意/流程图",
              "table": "表格", "skip": "跳过"}


def add_title_slide(prs, title, subtitle):
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    slide.shapes.title.text = title
    if len(slide.placeholders) > 1:
        slide.placeholders[1].text = subtitle
    return slide


def add_text(slide, l, t, w, h, lines, size=10, color=None):
    """lines: [(text, bold, size_override), ...]"""
    box = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    for i, (text, bold, sz) in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = text
        p.font.size = Pt(sz or size)
        p.font.bold = bold
        p.font.color.rgb = color or DARK
    return box


def add_figure_slide(prs, fig, idx, total):
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
    cap = fig.get("caption", "") or f"图（第{fig.get('page')}页）"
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

    # 图片（data_chart 左侧 7.2"，diagram 居中放大 11.5"）
    if img and os.path.exists(img):
        img_w_in = 7.2 if ftype == "data_chart" else 11.5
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
            left = Inches(0.35) if ftype == "data_chart" else \
                   int((13.33 - img_w / 914400) / 2 * 914400)
            slide.shapes.add_picture(img, left, Inches(0.85), img_w, img_h)
        except Exception:
            slide.shapes.add_picture(img, Inches(0.35), Inches(0.85),
                                     Inches(7.2))

    # 数据摘要（右侧）
    if ftype == "data_chart":
        data = fig.get("data") or {}
        series = data.get("series") or []
        lines = [(f"类型：{fig.get('chart_type', '?')}", True, 12)]
        if data.get("x_label") or data.get("y_label"):
            lines.append((f"X：{data.get('x_label','')}  Y：{data.get('y_label','')}",
                          False, 10))
        lines.append(("", False, 8))
        for s in series[:8]:
            name = s.get("name", "")
            vals = s.get("values") or []
            xs = s.get("x") or []
            if xs:
                pairs = "  ".join(f"{xs[i]}:{vals[i]}"
                                  for i in range(min(6, len(vals))))
            else:
                pairs = "  ".join(str(v) for v in vals[:6])
            more = " …" if len(vals) > 6 else ""
            lines.append((f"● {name or '—'}", True, 10))
            lines.append((pairs + more, False, 9))
        note = fig.get("note", "")
        if note and note != "ok":
            lines.append((f"备注：{note}", False, 9))
        add_text(slide, 8.0, 0.95, 4.9, 6.0, lines)

    # 底部类型角标
    add_text(slide, 11.4, 7.05, 1.6, 0.35,
             [(TYPE_LABEL.get(ftype, ftype), False, 8)], color=GRAY)


def main():
    ap = argparse.ArgumentParser(description="图表底稿 PPT 组装器")
    ap.add_argument("manifest", help="figures.json（AI已填type/data）")
    ap.add_argument("--title", default="研报图表底稿", help="PPT标题")
    ap.add_argument("--out", default="图表底稿.pptx", help="输出pptx")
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


if __name__ == "__main__":
    main()
