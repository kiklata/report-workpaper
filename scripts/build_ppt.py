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
    """移除表格默认样式属性（firstRow/bandRow等），确保单元格边框生效。
    注意：不删除 tableStyleId 本身（零GUID会导致文件无法打开），
    只删样式属性即可让单元格边框优先于主题样式显示。
    """
    tbl_el = gf._element.graphic.graphicData.find(qn("a:tbl"))
    if tbl_el is None:
        return
    tblPr = tbl_el.find(qn("a:tblPr"))
    if tblPr is None:
        tblPr = etree.SubElement(tbl_el, qn("a:tblPr"))
    # 只删样式属性（firstRow/bandRow等），保留 tableStyleId 不动
    for attr in ("firstRow", "lastRow", "firstCol", "lastCol", "bandRow", "bandCol"):
        if tblPr.get(attr):
            del tblPr.attrib[attr]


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
        # 单位标签：叠加在图表左上角（仿原图"十亿美元"样式）
        if repro_ok:
            y_unit = t2s((fig.get("data") or {}).get("y_label", ""))
            if y_unit:
                add_text(slide, right_l, right_t / 2 + repro_top / 914400 - 0.22,
                         1.8, 0.28, [(y_unit, False, 8)], color=GRAY)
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
                    # 关键：第一数据行顶线=栏目线0.75pt（相邻边框解析需要，
                    # noFill会吃掉表头的lnB）
                    row_top = _TBL_MID if r_i == 0 else 0
                    _cell_borders(cell, top=row_top, left=0, right=0,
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
    n_series_count = len(series)   # 供gapWidth分支与配色使用

    # ── 仿原图柱间距（矢量测量值）──
    # 单系列: gapWidth=60, overlap=0（柱间距8.6/柱宽15.2≈57%）
    # 分组多系列: gapWidth=186, overlap=-43（组内12.1pt，组间52.2pt/柱宽28.1pt）
    # 堆积: gapWidth=60, overlap=100
    if ct in ("bar", "stacked_bar"):
        try:
            from pptx.oxml.ns import qn as _qn2
            from lxml import etree as _et3
            plotArea = chart._chartSpace.find(_qn2('c:chart')).find(_qn2('c:plotArea'))
            for bar_tag in ('c:barChart', 'c:bar3DChart'):
                barChart = plotArea.find(_qn2(bar_tag))
                if barChart is None:
                    continue
                if ct == "stacked_bar":
                    _gw, _ov = '60', '100'
                elif n_series_count >= 2:
                    _gw, _ov = '186', '-43'
                else:
                    _gw, _ov = '60', '0'
                gap = barChart.find(_qn2('c:gapWidth'))
                if gap is None:
                    gap = _et3.SubElement(barChart, _qn2('c:gapWidth'))
                gap.set('val', _gw)
                ov = barChart.find(_qn2('c:overlap'))
                if ov is None:
                    ov = _et3.SubElement(barChart, _qn2('c:overlap'))
                ov.set('val', _ov)
                break
        except Exception:
            pass

    # ── 原图配色（原图矢量层直接测量）────────────
    # 单系列:     #1E295C（深蓝）
    # 分组双系列: #1E295C（美国/全球）+ #BF1F25（中国/对比，红色）
    # 堆积:       底段#1E295C（中国）+ 顶段#2067B2（全球/其他，蓝色）
    _PALETTE = {
        1: [RGBColor(0x1E,0x29,0x5C)],
        2: [RGBColor(0x1E,0x29,0x5C), RGBColor(0xBF,0x1F,0x25)],
        "stacked": [RGBColor(0x1E,0x29,0x5C), RGBColor(0x20,0x67,0xB2)],
        "line": [RGBColor(0x1E,0x29,0x5C), RGBColor(0x20,0x67,0xB2),
                 RGBColor(0x5D,0x96,0x92), RGBColor(0x41,0x66,0x65)],
        "multi": [RGBColor(0x1E,0x29,0x5C), RGBColor(0x20,0x67,0xB2),
                  RGBColor(0x5D,0x96,0x92), RGBColor(0x41,0x66,0x65),
                  RGBColor(0x58,0x6E,0x92), RGBColor(0x2F,0x4A,0x69)],
    }
    # n_series_count 已在上方定义，这里不重复赋值
    if ct == "stacked_bar":
        palette = _PALETTE["stacked"]
    elif ct == "line":
        palette = _PALETTE["line"][:n_series_count]
    elif n_series_count >= 3:
        palette = _PALETTE["multi"][:n_series_count]
    elif n_series_count == 2:
        palette = _PALETTE[2]
    else:
        palette = _PALETTE[1]

    try:
        for s_idx, ser in enumerate(chart.series):
            if s_idx >= len(palette):
                break
            rgb = palette[s_idx]
            ser.format.fill.solid()
            ser.format.fill.fore_color.rgb = rgb
            if ct != "line":
                ser.format.line.fill.background()  # 无边框线
    except Exception:
        pass

    # ── 仿原图：关闭网格线、隐藏纵轴；X轴去刻度线、标签水平不倾斜 ──
    if ct not in ("pie",):
        try:
            # 纵轴
            va = chart.value_axis
            va.has_major_gridlines = False
            va.visible = False
            # 横轴：去掉刻度线，标签对齐不旋转
            ca = chart.category_axis
            ca.has_major_gridlines = False
            ca.tick_mark_skip = 1       # 不跳过标签
            # 通过XML设置刻度线为none和标签不旋转(rot=0)
            from pptx.oxml.ns import qn as _qn
            from lxml import etree as _et
            cax_el = ca._element
            # 主刻度线=none
            for tick_tag in ('c:majorTickMark', 'c:minorTickMark'):
                el = cax_el.find(_qn(tick_tag))
                if el is None:
                    el = _et.SubElement(cax_el, _qn(tick_tag))
                el.set('val', 'none')
            # 轴标签不旋转：txPr → bodyPr rot=0
            txPr_ax = cax_el.find(_qn('c:txPr'))
            if txPr_ax is None:
                txPr_ax = _et.SubElement(cax_el, _qn('c:txPr'))
            bodyPr = txPr_ax.find(_qn('a:bodyPr'))
            if bodyPr is None:
                bodyPr = _et.SubElement(txPr_ax, _qn('a:bodyPr'))
            bodyPr.set('rot', '0')      # 水平，不倾斜
            bodyPr.set('wrap', 'none')  # 禁止换行，强制单行
            # noAutofit：防止PowerPoint自动缩排/换行
            for _af_tag in (_qn('a:noAutofit'), _qn('a:normAutofit'), _qn('a:spAutoFit')):
                for _el in bodyPr.findall(_af_tag):
                    bodyPr.remove(_el)
            _et.SubElement(bodyPr, _qn('a:noAutofit'))
            # PPT图表宽度固定只有5"，分类多时用7pt防截断
            _lbl_sz = '700' if len(cats) > 10 else '800'
            lstStyle = txPr_ax.find(_qn('a:lstStyle'))
            if lstStyle is None:
                lstStyle = _et.SubElement(txPr_ax, _qn('a:lstStyle'))
            p_el = txPr_ax.find(_qn('a:p'))
            if p_el is None:
                p_el = _et.SubElement(txPr_ax, _qn('a:p'))
            pPr = p_el.find(_qn('a:pPr'))
            if pPr is None:
                pPr = _et.SubElement(p_el, _qn('a:pPr'))
            defRPr = pPr.find(_qn('a:defRPr'))
            if defRPr is None:
                defRPr = _et.SubElement(pPr, _qn('a:defRPr'))
            defRPr.set('sz', _lbl_sz)  # 分类多时7pt，否则8pt
        except Exception:
            pass

    # 数据标签：显示数值，8pt Times New Roman
    try:
        plot = chart.plots[0]
        plot.has_data_labels = True
        dl = plot.data_labels
        dl.font.size = Pt(8)
        dl.font.name = LATIN_FONT
        dl.number_format = "General"
        if ct in ("line",):
            dl.position = XL_LABEL_POSITION.ABOVE
        elif ct in ("stacked_bar",):
            dl.position = XL_LABEL_POSITION.CENTER
        else:
            dl.position = XL_LABEL_POSITION.OUTSIDE_END
    except Exception:
        pass

    # 单位文字：在图表内部左上角添加 TextBox（仿原图"十亿美元"样式）
    y_unit = t2s(data.get("y_label", ""))
    if y_unit and ct not in ("pie",):
        try:
            # chart._chartSpace 里加 c:userShapes 是复杂的；改用在图表左上角 txPr
            # 最简方案：通过chart.chart_title显示单位（但这会替换标题）
            # 更好方案：单位写进 add_figure_slide 里右侧文字栏的第一行（已有），
            # 同时在图表左上角加一个 chartSpace level txPr 文字
            # → 在图表添加左上角单位label: 用 chart.plots[0] textbox 不支持
            # → 最终方案: 在slide上叠加一个小文本框覆盖在图表左上角
            # 这由调用方（add_figure_slide）负责，这里只返回y_unit
            chart._y_unit = y_unit  # 传给外部
        except Exception:
            pass

    # 多系列（≥2）显示图例，单系列不显示（仿原图：图例区分系列）
    if ct != "pie" and n_series_count >= 2:
        try:
            chart.has_legend = True
            from pptx.enum.chart import XL_LEGEND_POSITION
            chart.legend.position = XL_LEGEND_POSITION.TOP
            chart.legend.include_in_layout = False
            chart.legend.font.size = Pt(9)
            chart.legend.font.name = LATIN_FONT
            # 图例中文字体（楷体）
            _set_chart_fonts(chart, size=9)
        except Exception:
            pass
    elif chart.has_legend:
        chart.has_legend = False

    if ct != "pie":
        try:
            chart.category_axis.has_title = False
            chart.value_axis.has_title = False
        except Exception:
            pass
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

    # 数据行：第一行顶线=栏目线0.75pt（否则相邻边框noFill会吃掉表头底线）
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
            row_top = _TBL_MID if r_i == 0 else 0
            _cell_borders(cell, top=row_top, left=0, right=0,
                          bottom=_TBL_THICK if r_i == n_r - 1 else 0)
            cell.fill.background()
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
