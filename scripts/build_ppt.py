#!/usr/bin/env python3
"""build_ppt.py — 图表底稿 PPT 组装器（内部存档用）

用法：
    python3 build_ppt.py figures.json --title "某研报·图表底稿" --out 图表底稿.pptx

每图一页：图片居左，data_chart右侧附数据摘要，底部注类型与页码。
"""
import argparse, json, os, re, sys, tempfile

try:
    from pptx import Presentation
    from pptx.util import Inches, Pt, Emu
    from pptx.dml.color import RGBColor
    from pptx.oxml.ns import qn
    from pptx.chart.data import ChartData
    from pptx.enum.chart import XL_CHART_TYPE
    from lxml import etree
except ImportError:
    print("错误：需要 python-pptx\n  pip install python-pptx", file=sys.stderr)
    sys.exit(1)

# ── 三线表边框规范：顶线1.5pt / 栏目线0.75pt / 底线1.5pt；无竖线；无背景 ──
_TBL_THICK = 1.5    # pt — 顶线/底线
_TBL_MID   = 0.75   # pt — 栏目线（表头底部）
_TBL_COLOR = "1F3864"


def _make_ln(tag, w_pt, color=_TBL_COLOR):
    """构建 a:lnT/B/L/R 元素；w_pt=0 → noFill（隐藏）。"""
    ln = etree.Element(qn(tag))
    if w_pt == 0:
        etree.SubElement(ln, qn("a:noFill"))
    else:
        ln.set("w", str(int(w_pt * 12700)))
        sf = etree.SubElement(ln, qn("a:solidFill"))
        etree.SubElement(sf, qn("a:srgbClr"), val=color)
    return ln


def _reset_tbl_style(gf):
    """移除表格默认样式（firstRow/bandRow/tableStyleId），确保单元格边框生效。"""
    tbl_el = gf._element.graphic.graphicData.find(qn("a:tbl"))
    if tbl_el is None:
        return
    tblPr = tbl_el.find(qn("a:tblPr"))
    if tblPr is None:
        tblPr = etree.SubElement(tbl_el, qn("a:tblPr"))
    # 移除 firstRow / bandRow 属性
    for attr in ("firstRow", "lastRow", "firstCol", "lastCol", "bandRow", "bandCol"):
        if tblPr.get(attr):
            del tblPr.attrib[attr]
    # 替换为空白样式 ID（无任何预设颜色/线型）
    for sid in tblPr.findall(qn("a:tableStyleId")):
        tblPr.remove(sid)
    etree.SubElement(tblPr, qn("a:tableStyleId")).text = \
        "{00000000-0000-0000-0000-000000000000}"


def _cell_borders(cell, top=0.0, bottom=0.0, left=0.0, right=0.0):
    """设置单元格四边框（lnL→lnR→lnT→lnB 严格顺序 append）。"""
    tc = cell._tc
    tcPr = tc.find(qn("a:tcPr"))
    if tcPr is None:
        tcPr = etree.SubElement(tc, qn("a:tcPr"))
    for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
        for el in tcPr.findall(qn(tag)):
            tcPr.remove(el)
    for tag, w in (("a:lnL", left), ("a:lnR", right),
                   ("a:lnT", top),  ("a:lnB", bottom)):
        tcPr.append(_make_ln(tag, w))

try:
    from PIL import Image as PILImage
    HAS_PIL = True
except ImportError:
    HAS_PIL = False

# 繁体→简体（港交所招股书文字转简体）
try:
    from opencc import OpenCC
    _cc = OpenCC("t2s")
    def t2s(text):
        return _cc.convert(text) if text else text
except ImportError:
    def t2s(text):
        return text

DARK   = RGBColor(0x1A, 0x1A, 0x2E)
GRAY   = RGBColor(0x88, 0x88, 0x88)
ACCENT = RGBColor(0xC0, 0x39, 0x2B)

# 用户指定字体：中文=楷体（简体），英文/数字=Times New Roman
CJK_FONT = "楷体"
LATIN_FONT = "Times New Roman"

SOURCE_LIKE = re.compile(r'^(资料来源|数据来源|来源)[：:\s]')

TYPE_LABEL = {"data_chart": "数据图表", "diagram": "示意/流程图",
              "table": "表格", "skip": "跳过"}


def _slide_title(fig):
    """幻灯片标题：优先AI命名的title，其次图注，兜底用页码。转简体。"""
    t = (fig.get("title") or "").strip()
    cap = (fig.get("caption") or "").strip()
    if not t and cap and not SOURCE_LIKE.match(cap):
        t = cap
    return t2s(t) if t else f"第{fig.get('page', '?')}页图"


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
    """lines: [(text, bold, size_override), ...] — 文字统一转简体"""
    box = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    for i, (text, bold, sz) in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        run = p.add_run()
        run.text = t2s(text)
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

    # 标题
    add_text(slide, 0.35, 0.15, 11.5, 0.6, [(cap[:90], True, 16)])
    add_text(slide, 11.9, 0.15, 1.1, 0.4, [(f"第{page}页", False, 9)], color=GRAY)
    add_text(slide, 11.9, 0.45, 1.1, 0.4, [(f"{idx}/{total}", False, 9)], color=GRAY)

    # 布局：左侧原图 7.5"，右侧描述+复现
    has_desc = bool((fig.get("description") or {}).get("before") or
                    (fig.get("description") or {}).get("caption"))
    right_panel = (ftype in ("data_chart", "table")) or has_desc

    # ── 左侧：原图截图 ──────────────────────────────────────────
    orig_img = fig.get("img", "")
    if orig_img and os.path.exists(orig_img):
        img_w_in = 7.5 if right_panel else 11.5
        try:
            if HAS_PIL:
                with PILImage.open(orig_img) as im:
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
            slide.shapes.add_picture(orig_img, left, Inches(0.85), img_w, img_h)
        except Exception:
            slide.shapes.add_picture(orig_img, Inches(0.35), Inches(0.85), Inches(7.5))

    # ── 右侧面板 ────────────────────────────────────────────────
    if not right_panel:
        add_text(slide, 11.4, 7.05, 1.6, 0.35,
                 [(TYPE_LABEL.get(ftype, ftype), False, 8)], color=GRAY)
        return

    right_l, right_t = 8.0, 0.85
    right_w, right_h = 5.0, 6.3

    # 1. 描述文字（上部）
    desc = fig.get("description") or {}
    lines = []
    before = (desc.get("before") or "").strip()
    if before:
        for para in before.split('\n')[:4]:
            if para.strip():
                lines.append((para.strip()[:200], False, 10))
        lines.append(("", False, 5))
    caption_line = (desc.get("caption") or "").strip()
    if caption_line:
        lines.append((caption_line[:160], False, 9))
        lines.append(("", False, 5))

    # 2. 复现图表/表格 + 可选CAGR表
    repro_ok = False
    td = fig.get("table_data") or {}
    has_cagr = bool(td.get("headers") and td.get("rows") and ftype == "data_chart")
    # 分配高度：描述文字占上，图表占下（若有CAGR再拆）
    desc_h_in = max(0.1, len(lines) * 0.22) if lines else 0.1
    repro_top = Inches(right_t + desc_h_in)
    chart_total_h = Inches(right_h) - (repro_top - Inches(right_t))
    if chart_total_h < Inches(2.0):
        repro_top = Inches(right_t + 1.5)
        chart_total_h = Inches(right_h - 1.5)

    if ftype == "data_chart":
        # 有CAGR表：图表占上3/4，CAGR表占下1/4
        if has_cagr:
            chart_h = int(chart_total_h * 0.72)
            cagr_h = chart_total_h - chart_h - Inches(0.1)
            cagr_top = repro_top + chart_h + Inches(0.1)
        else:
            chart_h = chart_total_h
        repro_ok = add_native_chart(
            slide, fig,
            Inches(right_l), repro_top,
            Inches(right_w), chart_h)
        if has_cagr and repro_ok:
            cagr_rows = td["rows"]
            n_cols = len(td["headers"])
            gf = slide.shapes.add_table(
                len(cagr_rows) + 1, n_cols,
                Inches(right_l), cagr_top,
                Inches(right_w), cagr_h)
            _reset_tbl_style(gf)   # 清除默认样式，确保边框生效
            tbl = gf.table
            for c in range(n_cols):
                tbl.columns[c].width = int(Inches(right_w) / n_cols)
            # CAGR表同样三线表格式
            for c, h in enumerate(td["headers"]):
                cell = tbl.cell(0, c)
                cell.text = str(h)
                p = cell.text_frame.paragraphs[0]
                if p.runs:
                    r = p.runs[0]; r.font.bold = True
                    r.font.size = Pt(9)
                    r.font.color.rgb = RGBColor(0x1A, 0x1A, 0x2E)
                    _set_run_fonts(r)
                _cell_borders(cell, top=_TBL_THICK, bottom=_TBL_MID, left=0, right=0)
                cell.fill.background()
            n_cr = len(cagr_rows)
            for r_i, row in enumerate(cagr_rows):
                for c_i in range(n_cols):
                    v = row[c_i] if c_i < len(row) else ""
                    cell = tbl.cell(r_i + 1, c_i)
                    cell.text = str(v or "")
                    p = cell.text_frame.paragraphs[0]
                    if p.runs:
                        r0 = p.runs[0]; r0.font.size = Pt(9)
                        _set_run_fonts(r0)
                    _cell_borders(cell, top=0, left=0, right=0,
                                  bottom=_TBL_THICK if r_i == n_cr - 1 else 0)
                    cell.fill.background()
        if not repro_ok:
            data = fig.get("data") or {}
            series_list = data.get("series") or []
            lines.append((f"图表类型：{fig.get('chart_type','?')}  "
                           f"X：{data.get('x_label','')}  Y：{data.get('y_label','')}", True, 10))
            for s in series_list[:5]:
                vals = s.get("values") or []
                xs = s.get("x") or []
                if vals and any(v is not None for v in vals):
                    pairs = "  ".join(f"{xs[i]}:{vals[i]}" for i in range(min(5, len(vals)))
                                      if vals[i] is not None)
                    lines.append((f"● {s.get('name','')}", True, 10))
                    lines.append((pairs + (" …" if len(vals) > 5 else ""), False, 9))

    elif ftype == "table":
        repro_ok = add_native_table(
            slide, fig,
            Inches(right_l), repro_top,
            Inches(right_w), chart_total_h)

    if lines:
        # 文字栏高度 = 描述部分
        desc_h = min(repro_top - Inches(right_t), Inches(right_h))
        add_text(slide, right_l, right_t, right_w, desc_h / 914400, lines)
    elif not repro_ok and right_panel:
        # 没描述也没复现，补一行类型说明
        add_text(slide, right_l, right_t, right_w, 0.4,
                 [(TYPE_LABEL.get(ftype, ftype), False, 10)], color=GRAY)

    add_text(slide, 11.4, 7.05, 1.6, 0.35,
             [(TYPE_LABEL.get(ftype, ftype), False, 8)], color=GRAY)


def _set_chart_fonts(chart, size=10):
    """图表全局字体：西文Times New Roman + 中文楷体（a:ea注入XML）。"""
    chart.font.size = Pt(size)
    chart.font.name = LATIN_FONT
    txPr = chart._chartSpace.find(qn('c:txPr'))
    if txPr is not None:
        for defRPr in txPr.iter(qn('a:defRPr')):
            ea = defRPr.find(qn('a:ea'))
            if ea is None:
                ea = etree.SubElement(defRPr, qn('a:ea'))
            ea.set('typeface', CJK_FONT)


def add_native_chart(slide, fig, left, top, width, height):
    """python-pptx原生图表对象（可编辑，数据与Excel同源）。
    返回True成功；无有效数据返回False（调用方回退用原图）。"""
    data = fig.get("data") or {}
    series = data.get("series") or []
    if not series or not any(
            any(v is not None for v in (s.get("values") or [])) for s in series):
        return False

    x_vals = None
    for s in series:
        if s.get("x"):
            x_vals = s["x"]; break
    n = max(len(s.get("values") or []) for s in series)
    # 估计年份用「E」标注（如2026年后为估计，则「2026E」）
    est_from = fig.get("estimated_from")
    def _fmt_cat(v):
        sv = str(v)
        if est_from and isinstance(v, int) and v >= est_from:
            return f"{v}E"
        return sv
    cats = [_fmt_cat(x_vals[i]) if x_vals and i < len(x_vals) else str(i + 1)
            for i in range(n)]

    cd = ChartData()
    cd.categories = cats
    for s in series:
        vals = s.get("values") or []
        cd.add_series(t2s(s.get("name") or "系列"),
                      [v if v is not None else 0 for v in vals])

    ct = fig.get("chart_type") or "bar"
    ct_map = {"bar": XL_CHART_TYPE.COLUMN_CLUSTERED,
              "stacked_bar": XL_CHART_TYPE.COLUMN_STACKED,
              "line": XL_CHART_TYPE.LINE,
              "pie": XL_CHART_TYPE.PIE,
              "area": XL_CHART_TYPE.AREA}
    gf = slide.shapes.add_chart(ct_map.get(ct, XL_CHART_TYPE.COLUMN_CLUSTERED),
                                left, top, width, height, cd)
    chart = gf.chart
    _set_chart_fonts(chart)

    # ── 原图配色（从原图采样的调色板） ───────────────────────────
    # 以 XML 直接注入 spPr solidFill，覆盖默认主题色
    _PALETTE = {
        1: ("28305F", "28305F"),   # 单系列深蓝
        2: ("28305F", "296AB3"),   # 双系列：第1系列深蓝 + 第2系列蓝
        "stacked": ("296AB3", "6E9FC5"),  # 堆积：底段蓝 + 顶段浅蓝
        "line": ("28305F", "296AB3", "6E9FC5", "5D9692"),
        "multi": ("28305F", "296AB3", "5D9692", "416665",  # 4+系列
                  "586E92", "2F4A69"),
    }
    n_series = len(series)
    if ct == "stacked_bar":
        colors_hex = list(_PALETTE["stacked"])
    elif ct == "line":
        colors_hex = list(_PALETTE["line"])[:n_series]
    elif n_series >= 3:
        colors_hex = list(_PALETTE["multi"])[:n_series]
    elif n_series == 2:
        colors_hex = list(_PALETTE[2])
    else:
        colors_hex = [_PALETTE[1][0]]

    try:
        for idx, ser in enumerate(chart.series):
            if idx >= len(colors_hex):
                break
            hex_c = colors_hex[idx]
            sp = ser._element
            # 移除已有 spPr
            for old in sp.findall(qn('c:spPr')):
                sp.remove(old)
            # 重建 spPr（schema位置：在 c:tx 之后、c:cat/c:val 之前）
            spPr = etree.Element(qn('c:spPr'))
            solidFill = etree.SubElement(spPr, qn('a:solidFill'))
            etree.SubElement(solidFill, qn('a:srgbClr'), val=hex_c)
            ln = etree.SubElement(spPr, qn('a:ln'))
            etree.SubElement(ln, qn('a:noFill'))
            # 插入位置：c:tx 之后（或 c:order 之后若无 tx），c:cat 之前
            anchor = sp.find(qn('c:cat'))
            if anchor is None:
                anchor = sp.find(qn('c:val'))
            if anchor is not None:
                anchor.addprevious(spPr)
            else:
                sp.append(spPr)
    except Exception:
        pass

    # ── 网格线（水平浅灰虚线，仿原图）———————————————————
    # 用 python-pptx 的 format.line API，自动生成正确的 c:spPr 位置
    if ct not in ("pie",):
        try:
            from pptx.dml.color import RGBColor as _RGB
            va = chart.value_axis
            maj = va.major_gridlines
            if maj is not None:
                maj.format.line.color.rgb = _RGB(0xD0, 0xD0, 0xD0)
                maj.format.line.width = Pt(0.5)
        except Exception:
            pass

    # 数据标签：显示数值，8pt Times New Roman + 楷体（ea标签）
    try:
        from pptx.oxml.ns import qn as _qn
        from lxml import etree as _et
        plot = chart.plots[0]
        plot.has_data_labels = True
        dl = plot.data_labels
        dl.font.size = Pt(8)
        dl.font.name = LATIN_FONT
        dl.number_format = "General"
        # 注入楷体到标签 defRPr
        txPr = dl._element.find(_qn('c:txPr'))
        if txPr is not None:
            for defRPr in txPr.iter(_qn('a:defRPr')):
                ea = defRPr.find(_qn('a:ea'))
                if ea is None:
                    ea = _et.SubElement(defRPr, _qn('a:ea'))
                ea.set('typeface', CJK_FONT)
        if ct in ("line",):
            dl.position = XL_LABEL_POSITION.ABOVE
        elif ct in ("stacked_bar",):
            dl.position = XL_LABEL_POSITION.CENTER
        else:
            dl.position = XL_LABEL_POSITION.OUTSIDE_END
    except Exception:
        pass

    if ct != "pie":
        try:
            chart.category_axis.has_title = True
            chart.category_axis.axis_title.text_frame.text = \
                t2s(data.get("x_label", ""))
            chart.value_axis.has_title = True
            chart.value_axis.axis_title.text_frame.text = \
                t2s(data.get("y_label", ""))
        except Exception:
            pass
    chart.has_legend = len(series) > 1
    # 图例文字简体（通过 legend XML 注入）
    if chart.has_legend:
        try:
            for ser in chart.series:
                if hasattr(ser, 'name') and isinstance(ser.name, str):
                    pass  # series name已在ChartData写入，简体处理在cats构建
        except Exception:
            pass
    return True


def add_native_table(slide, fig, left, top, width, height):
    """python-pptx原生表格（管线/指南/路径等table类型）。
    返回True成功；无table_data返回False。"""
    td = fig.get("table_data") or {}
    headers = td.get("headers") or []
    rows = td.get("rows") or []
    if not headers or not rows:
        return False

    n_rows = len(rows) + 1
    gf = slide.shapes.add_table(n_rows, len(headers), left, top, width, height)
    _reset_tbl_style(gf)   # 清除默认样式（firstRow/bandRow/styleId）
    tbl = gf.table

    # 列宽均分
    for c in range(len(headers)):
        tbl.columns[c].width = int(width / len(headers))

    # 表头行：顶线1.5pt + 栏目线0.75pt；无竖线；透明背景（转简体）
    for c, h in enumerate(headers):
        cell = tbl.cell(0, c)
        cell.text = t2s(str(h))
        p = cell.text_frame.paragraphs[0]
        if p.runs:
            r = p.runs[0]
            r.font.bold = True
            r.font.size = Pt(10)
            r.font.color.rgb = RGBColor(0x1A, 0x1A, 0x2E)  # 深黑（白底表头）
            _set_run_fonts(r)
        _cell_borders(cell, top=_TBL_THICK, bottom=_TBL_MID,
                              left=0, right=0)
        cell.fill.background()  # 无背景

    # 数据行：无竖线；末行加底线1.5pt；透明背景
    n_r = len(rows)
    for r_i, row in enumerate(rows):
        for c_i in range(len(headers)):
            v = row[c_i] if c_i < len(row) else ""
            cell = tbl.cell(r_i + 1, c_i)
            cell.text = t2s(str(v if v is not None else ""))
            p = cell.text_frame.paragraphs[0]
            if p.runs:
                r0 = p.runs[0]
                r0.font.size = Pt(9)
                r0.font.color.rgb = RGBColor(0x33, 0x33, 0x33)
                _set_run_fonts(r0)
            _cell_borders(cell, top=0, left=0, right=0,
                                  bottom=_TBL_THICK if r_i == n_r - 1 else 0)
            cell.fill.background()  # 无背景，无隔行变色
    return True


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

    add_title_slide(prs, args.title, f"共 {len(figures)} 个图表 · 内部存档")
    n_repro = 0
    for idx, fig in enumerate(figures, 1):
        add_figure_slide(prs, fig, idx, len(figures))
        ftype = fig.get("type") or ""
        has_data = (ftype == "data_chart" and fig.get("data") and
                    any(any(v is not None for v in (s.get("values") or []))
                        for s in (fig["data"].get("series") or [])))
        has_table = (ftype == "table" and fig.get("table_data") and
                     fig["table_data"].get("headers"))
        if has_data or has_table:
            n_repro += 1
        flag = "[复现] " if (has_data or has_table) else ""
        print(f"  [{idx}/{len(figures)}] {flag}{fig.get('title', '')[:50]}")

    prs.save(args.out)
    print(f"\n完成：{args.out}（1封面 + {len(figures)} 页，{n_repro}页含复现图/表）")


if __name__ == "__main__":
    main()
