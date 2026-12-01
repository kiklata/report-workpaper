#!/usr/bin/env python3
"""build_ppt.py — 图表底稿 PPT 组装器（内部存档用）

用法：
    python3 build_ppt.py figures.json --title "某研报·图表底稿" --out 图表底稿.pptx

每图一页：图片居左，data_chart右侧附数据摘要，底部注类型与页码。
"""
import argparse, json, os, re, sys, tempfile

try:
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib import font_manager
    from matplotlib.patches import Rectangle
    HAS_MPL = True
except ImportError:
    HAS_MPL = False

# CJK 字体（Linux: Noto Sans CJK）
def _cjk_font():
    for fp in ("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
               "/System/Library/Fonts/PingFang.ttc"):
        if os.path.exists(fp):
            return fp
    return None


def _mpl_setup():
    fp = _cjk_font()
    if fp:
        font_manager.fontManager.addfont(fp)
        prop = font_manager.FontProperties(fname=fp)
        plt.rcParams["font.family"] = prop.get_name()
    plt.rcParams["axes.unicode_minus"] = False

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


def add_figure_slide(prs, fig, idx, total, chart_png=None):
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
    cap = _slide_title(fig)
    page = fig.get("page", "")
    ftype = fig.get("type") or "diagram"
    # 有复现图表PNG时优先用，否则用原图
    img = chart_png or fig.get("img", "")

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

        # OCR补充已删除（PDF有文字层，直接提取即可）

        # 数据摘要（data_chart且无复现图时显示；有复现图时图已包含数据）
        if ftype == "data_chart" and not chart_png:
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


def render_chart_png(fig, outdir):
    """用 matplotlib 从 manifest data 渲染复现图表PNG。
    返回PNG路径；无数据或渲染失败返回 None。
    """
    if not HAS_MPL:
        return None
    ftype = fig.get("type")
    if ftype != "data_chart":
        return None
    data = fig.get("data") or {}
    series = data.get("series") or []
    # 所有series都无有效数值则跳过
    if not series or not any(
            any(v is not None for v in (s.get("values") or [])) for s in series):
        return None

    _mpl_setup()
    try:
        figm, ax = plt.subplots(figsize=(9, 5.2), dpi=150)
        ct = fig.get("chart_type") or "bar"
        x_vals = None
        for s in series:
            if s.get("x"):
                x_vals = s["x"]; break

        all_vals = []
        for s in series:
            for v in (s.get("values") or []):
                if v is not None:
                    all_vals.append(v)
        if not all_vals:
            plt.close(figm); return None
        n = max(len(s.get("values") or []) for s in series)
        idx = list(range(n))
        labels = [str(x_vals[i]) if x_vals and i < len(x_vals) else str(i + 1)
                  for i in range(n)]

        width = 0.8 / max(1, len(series))
        for si, s in enumerate(series):
            vals = s.get("values") or []
            vs = [v if v is not None else 0 for v in vals]
            offs = [(i + si * width) for i in range(n)]
            if ct == "line":
                ax.plot(labels, vs, marker="o", label=s.get("name", ""))
            elif ct == "pie":
                # 饼图只支持单系列
                if si == 0:
                    ax.pie(vs, labels=[x_vals[i] if x_vals and i < len(x_vals)
                                       else s.get("name", "") for i in range(n)],
                           autopct="%1.1f%%")
                    ax.axis("equal")
            else:  # bar / area
                offs = [i + si * width - 0.4 + width/2 for i in range(n)]
                if ct == "area":
                    ax.fill_between(range(n), vs, alpha=0.5, label=s.get("name", ""))
                else:
                    ax.bar(offs, vs, width=width * 0.9, label=s.get("name", ""))

        if ct != "pie":
            if len(series) > 1:
                ax.legend(fontsize=9)
            ax.set_xlabel(data.get("x_label", ""), fontsize=11)
            ax.set_ylabel(data.get("y_label", ""), fontsize=11)
            ax.set_title(fig.get("title", ""), fontsize=13)
            ax.grid(axis="y", alpha=0.3)
            if ct == "bar":
                ax.set_xticks([(i + width * (len(series)-1) / 2) for i in range(n)])
                ax.set_xticklabels(labels, rotation=45 if len(labels) > 8 else 0,
                                   fontsize=9)

        out = os.path.join(outdir, f"{fig['id']}_repro.png")
        figm.tight_layout()
        figm.savefig(out, bbox_inches="tight", facecolor="white")
        plt.close(figm)
        return out
    except Exception as e:
        try: plt.close("all")
        except Exception: pass
        return None


def render_table_png(fig, outdir):
    """用 matplotlib 把 table_data 渲染为表格PNG，供PPT嵌入。"""
    if not HAS_MPL:
        return None
    if fig.get("type") != "table":
        return None
    td = fig.get("table_data") or {}
    headers = td.get("headers") or []
    rows = td.get("rows") or []
    if not headers or not rows:
        return None
    _mpl_setup()
    try:
        fig_m, ax = plt.subplots(figsize=(11, max(2.5, len(rows) * 0.45 + 0.8)), dpi=150)
        ax.axis("off")
        t = ax.table(cellText=[[str(v or "") for v in row] for row in rows],
                     colLabels=headers, loc="center", cellLoc="center")
        t.auto_set_font_size(False)
        t.set_fontsize(10)
        t.scale(1, 1.5)
        # 表头背景色
        for c in range(len(headers)):
            t[(0, c)].set_facecolor("#2C3E7A")
            t[(0, c)].set_text_props(color="white", fontweight="bold")
        ax.set_title(fig.get("title", ""), fontsize=13, pad=8)
        fig_m.tight_layout()
        out = os.path.join(outdir, f"{fig['id']}_repro.png")
        fig_m.savefig(out, bbox_inches="tight", facecolor="white")
        plt.close(fig_m)
        return out
    except Exception:
        try: plt.close("all")
        except Exception: pass
        return None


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

    # 用 matplotlib 直接渲染复现图表/表格 PNG
    tmpdir = tempfile.mkdtemp(prefix="ppt_charts_")
    reproduced = {}
    for fig in figures:
        png = render_chart_png(fig, tmpdir) or render_table_png(fig, tmpdir)
        if png:
            reproduced[fig["id"]] = png

    prs = Presentation()
    prs.slide_width = Inches(13.33)
    prs.slide_height = Inches(7.5)

    add_title_slide(prs, args.title,
                    f"共 {len(figures)} 个图表 · 内部存档")
    n_repro = 0
    for idx, fig in enumerate(figures, 1):
        chart_png = reproduced.get(fig.get("id"))
        if chart_png:
            n_repro += 1
        add_figure_slide(prs, fig, idx, len(figures), chart_png)
        flag = "[复现图] " if chart_png else ""
        print(f"  [{idx}/{len(figures)}] {flag}{fig.get('title', '')[:50]}")

    prs.save(args.out)
    import shutil; shutil.rmtree(tmpdir, ignore_errors=True)
    print(f"\n完成：{args.out}（1封面 + {len(figures)} 页，{n_repro}页用复现图表）")


if __name__ == "__main__":
    main()
