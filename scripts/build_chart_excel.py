#!/usr/bin/env python3
"""build_chart_excel.py — 图表底稿 Excel 组装器

用法：
    python3 build_chart_excel.py figures.json --out 图表底稿.xlsx

每张图一个 sheet：
  data_chart → 左侧原始截图 | 右侧复现图表 | 底部数据表格
  diagram    → 左侧原始截图 + 类型标注
"""
import argparse, json, os, re, sys

try:
    from openpyxl import Workbook
    from openpyxl.drawing.image import Image as XLImage
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.chart import BarChart, LineChart, PieChart, AreaChart
    from openpyxl.chart import Reference, Series
except ImportError:
    print("错误：需要 openpyxl\n  pip install openpyxl", file=sys.stderr); sys.exit(1)

try:
    from PIL import Image as PILImage
    HAS_PIL = True
except ImportError:
    HAS_PIL = False

# ── 样式常量 ───────────────────────────────────────────────
RED_FILL  = PatternFill("solid", fgColor="C0392B")
BLUE_FILL = PatternFill("solid", fgColor="2C3E7A")
GRAY_FILL = PatternFill("solid", fgColor="7F8C8D")
HDR_FONT  = Font(bold=True, color="FFFFFF", size=11)
NOTE_FONT = Font(italic=True, color="888888", size=9)
THIN      = Side(style="thin", color="CCCCCC")
THIN_BDR  = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
# ── 三线表规范（GB/T 7713.1）：粗-细-粗，无竖线，无背景 ──
# 顶线1.5pt / 栏目线0.75pt / 底线1.5pt — openpyxl用 medium≈1pt, thick≈2pt
# 实测 medium(1pt)最接近1.5pt视觉，thin(0.5pt)最接近0.75pt视觉
_TBL_TOP = Side(style="medium", color="1F3864")   # 顶线/底线 ~1.5pt
_TBL_MID = Side(style="thin",   color="1F3864")   # 栏目线   ~0.75pt
_NO_SIDE = Side(style=None)                        # 无线（左右）
TBL_HDR_BDR  = Border(top=_TBL_TOP, bottom=_TBL_MID, left=_NO_SIDE, right=_NO_SIDE)
TBL_MID_BDR  = Border(top=_NO_SIDE, bottom=_NO_SIDE, left=_NO_SIDE, right=_NO_SIDE)
TBL_BOT_BDR  = Border(top=_NO_SIDE, bottom=_TBL_TOP, left=_NO_SIDE, right=_NO_SIDE)
TBL_HDR_FONT = Font(bold=True, size=10)   # 表头：黑色加粗（无背景色）
TBL_DAT_FONT = Font(size=9)               # 数据行

IMG_COLS      = 5    # 原始截图占 A-E 列
IMG_ROWS      = 22   # 原始截图占用行数
CHART_COL     = 7    # 复现图表从 G 列开始
CHART_COLS    = 10   # 复现图表宽度（列数）
CTX_COL       = 18   # 溯源整页缩略图列（R列，复现图表右侧）
DATA_ROW_OFF  = 3    # 数据表格在截图下方空几行开始

# 图注中"数据来源："这类不适合作为内容名
SOURCE_LIKE = re.compile(r'^(资料来源|数据来源|来源)[：:\s]')


def _img_size(path, max_w=480):
    if HAS_PIL and os.path.exists(path):
        with PILImage.open(path) as im:
            w, h = im.size
        scale = min(1.0, max_w / w)
        return int(w * scale), int(h * scale)
    return max_w, max_w


def insert_img(ws, path, anchor, max_w=480):
    if not (path and os.path.exists(path)):
        return
    w, h = _img_size(path, max_w)
    img = XLImage(path)
    img.width, img.height, img.anchor = w, h, anchor
    ws.add_image(img)


def safe_name(fig, idx):
    """sheet名：优先AI按内容命名的title，其次图注，最后编号兜底。"""
    title = (fig.get("title") or "").strip()
    caption = (fig.get("caption") or "").strip()
    # 图注里"数据来源：xxx"这类不是内容名，降权
    if not title and caption and not SOURCE_LIKE.match(caption):
        title = caption
    name = title or ""
    if not name:
        name = f"第{fig.get('page','?')}页图"
    for ch in r'\/:*?[]':
        name = name.replace(ch, '')
    name = name[:27].strip()
    return f"{idx:02d}_{name}" if name else f"图{idx:02d}"


def header_cell(ws, row, col, text, fill=RED_FILL, span_end_col=None):
    cell = ws.cell(row=row, column=col, value=text)
    cell.fill = fill; cell.font = HDR_FONT
    cell.alignment = Alignment(horizontal="center", vertical="center")
    if span_end_col and span_end_col > col:
        ws.merge_cells(
            start_row=row, start_column=col,
            end_row=row,   end_column=span_end_col)


def _render_three_line_table(ws, start_col, start_row, headers, rows, label="复现表格"):
    """三线表（GB/T 7713.1）：顶线/底线~1.5pt，栏目线~0.75pt，无竖线，无背景。"""
    n_h = len(headers)
    n_r = len(rows)
    # 表格上方标题带（蓝底，仅作标注用，不算表格本体）
    header_cell(ws, start_row - 1, start_col, label,
                fill=BLUE_FILL, span_end_col=start_col + n_h - 1)
    # 表头行：顶线+栏目线，无填充，黑色加粗
    for c, h in enumerate(headers):
        cell = ws.cell(row=start_row, column=start_col + c, value=str(h))
        cell.font = TBL_HDR_FONT
        cell.fill = PatternFill(fill_type=None)   # 无背景
        cell.border = TBL_HDR_BDR
        cell.alignment = Alignment(wrap_text=True, vertical="center",
                                   horizontal="center")
    # 数据行：无格线，末行加底线
    for r_i, row in enumerate(rows):
        for c_i in range(n_h):
            v = row[c_i] if c_i < len(row) else ""
            cell = ws.cell(row=start_row + 1 + r_i, column=start_col + c_i,
                           value=v if v is not None else "")
            cell.font = TBL_DAT_FONT
            cell.fill = PatternFill(fill_type=None)   # 无背景
            cell.border = TBL_BOT_BDR if r_i == n_r - 1 else TBL_MID_BDR
            cell.alignment = Alignment(wrap_text=True, vertical="center")
    for c in range(start_col, start_col + n_h):
        ws.column_dimensions[get_column_letter(c)].width = 18
        ws.column_dimensions[get_column_letter(c)].width = 18


def make_chart(ws, fig, dr, dc, n_rows, n_series):
    """dr/dc = 数据表头所在行列；返回openpyxl图表对象。"""
    chart_type = fig.get("chart_type") or "bar"
    # stacked_bar → BarChart with grouping="stacked"
    if chart_type == "stacked_bar":
        ch = BarChart()
        ch.type = "col"
        ch.grouping = "stacked"
        ch.overlap = 100
        ch.gapWidth = 60   # 原图柱间距约60%
    else:
        cls = {"bar": BarChart, "line": LineChart,
               "pie": PieChart, "area": AreaChart}.get(chart_type, BarChart)
        ch = cls()
        if isinstance(ch, BarChart):
            if n_series >= 2:
                # 分组柱状图：组内间距12.1pt/柱宽28.1pt≈43% → overlap=-43
                # 组间距52.2pt/柱宽28.1pt≈186% → gapWidth=186
                ch.gapWidth = 186
                ch.overlap = -43
            else:
                # 单系列：柱间距8.6pt/柱宽15.2pt≈60% → gapWidth=60
                ch.gapWidth = 60
                ch.overlap = 0
    ch.style = 10
    # 分类数多时加宽图表：每个柱至少1.4cm，保证标签不换行
    # 16cm是默认，分类>10时按1.6*n_rows计算（最宽不超过28cm）
    chart_w = max(16, min(28, 1.6 * n_rows)) if n_rows > 10 else 16
    ch.width, ch.height = chart_w, 9.5
    # 字号随分类数调整：≤10个用8pt，11-15个用7pt，>15个用6pt
    lbl_sz = '800' if n_rows <= 10 else ('700' if n_rows <= 15 else '600')

    data = fig.get("data") or {}
    if chart_type not in ("pie",):
        ch.y_axis.title = None
        ch.x_axis.title = data.get("x_label", "")
        ch.x_axis.delete = False
        ch.y_axis.delete = True
        ch.y_axis.majorGridlines = None
        try:
            ch.x_axis.tickMarkSkip = 1
            ch.x_axis.majorTickMark = "none"
            ch.x_axis.minorTickMark = "none"
            ch.x_axis.numFmt = "General"
        except Exception:
            pass
        # txPr通过 _patch_catax_wrap 在保存后注入（openpyxl不支持直接set wrap='none'）
        # 此处通过 RichText API 预设 rot=0 + sz，wrap 由 post-process 修补
        try:
            from openpyxl.drawing.text import (RichTextProperties, Paragraph,
                                               ParagraphProperties, CharacterProperties)
            from openpyxl.chart.text import RichText
            ch.x_axis.txPr = RichText(
                bodyPr=RichTextProperties(rot=0),
                p=[Paragraph(pPr=ParagraphProperties(
                    defRPr=CharacterProperties(sz=int(lbl_sz))))]
            )
        except Exception:
            pass
    # 单位写入图表标题（左上角仿原图效果，9pt小字）
    y_unit = data.get("y_label", "")
    if y_unit and chart_type not in ("pie",):
        try:
            from openpyxl.chart.title import Title
            from openpyxl.chart.text import Text, RichText
            from openpyxl.drawing.text import (Paragraph, ParagraphProperties,
                                               CharacterProperties, RegularTextRun)
            rtp = CharacterProperties(sz=900)  # 9pt
            run = RegularTextRun(rPr=rtp, t=y_unit)
            para = Paragraph(pPr=ParagraphProperties(defRPr=rtp), r=[run])
            ch.title = Title(tx=Text(rich=RichText(p=[para])))
        except Exception:
            ch.title = y_unit  # fallback：纯字符串

    for s in range(n_series):
        col = dc + 1 + s
        ref = Reference(ws, min_col=col, max_col=col,
                        min_row=dr + 1, max_row=dr + n_rows)
        title = ws.cell(row=dr, column=col).value or f"系列{s+1}"
        ch.series.append(Series(ref, title_from_data=False, title=title))

    if chart_type not in ("pie",) and n_rows:
        xref = Reference(ws, min_col=dc, max_col=dc,
                         min_row=dr + 1, max_row=dr + n_rows)
        ch.set_categories(xref)

    # 配色（原图矢量层直接测量）
    # 单系列:        #1E295C（深蓝）
    # 分组双系列:    #1E295C（美国/全球） + #BF1F25（中国/对比，红色）
    # 堆积:          底段#1E295C（中国）  + 顶段#2067B2（全球/其他，蓝色）
    # 多系列蓝色系:  #1E295C #2067B2 … 保持同色系
    _PALETTE = {
        1: ["1E295C"],
        2: ["1E295C", "BF1F25"],          # 分组对比：深蓝+红
        "stacked": ["1E295C", "2067B2"],  # 堆积：深蓝底+蓝顶
        "line": ["1E295C", "2067B2", "5D9692", "416665"],
        "multi": ["1E295C", "2067B2", "5D9692", "416665", "586E92", "2F4A69"],
    }
    if chart_type == "stacked_bar":
        hex_list = _PALETTE["stacked"]
    elif chart_type == "line":
        hex_list = _PALETTE["line"][:n_series]
    elif n_series >= 3:
        hex_list = _PALETTE["multi"][:n_series]
    elif n_series == 2:
        hex_list = _PALETTE[2]
    else:
        hex_list = _PALETTE[1]
    try:
        for i, ser in enumerate(ch.series):
            if i >= len(hex_list): break
            hex_c = hex_list[i]
            gp = ser.graphicalProperties
            # openpyxl solidFill 是字符串 "RRGGBB"（无#）
            gp.solidFill = hex_c
            # 折线图：线条颜色
            if chart_type == "line":
                gp.line.solidFill = hex_c
    except Exception:
        pass

    # 数据标签：只显示数值，明确关掉类目名/系列名/百分比
    try:
        from openpyxl.chart.label import DataLabelList
        ch.dLbls = DataLabelList()
        ch.dLbls.showVal = True
        ch.dLbls.showCatName = False   # 不显示类目名（如"2029E"）
        ch.dLbls.showSerName = False   # 不显示系列名（如"全球胃癌..."）
        ch.dLbls.showPercent = False
        ch.dLbls.showBubbleSize = False
        ch.dLbls.showLegendKey = False
        ch.dLbls.separator = None
    except Exception:
        pass
    return ch


def build_data_sheet(wb, fig, idx):
    ws = wb.create_sheet(title=safe_name(fig, idx)[:31])
    cap = fig.get("caption", "")
    page = fig.get("page", "")
    ftype = fig.get("type") or "diagram"
    img = fig.get("img", "")
    note = fig.get("note", "")

    # 列宽
    for c in range(1, IMG_COLS + 1):
        ws.column_dimensions[get_column_letter(c)].width = 13
    for c in range(CHART_COL, CHART_COL + CHART_COLS):
        ws.column_dimensions[get_column_letter(c)].width = 11
    ws.column_dimensions[get_column_letter(CTX_COL)].width = 3
    ws.column_dimensions[get_column_letter(CTX_COL + 1)].width = 13
    ws.row_dimensions[1].height = 24

    # 溯源整页缩略图（R2起，含页眉页脚，证明出处）
    ctx_img = fig.get("img_ctx", "")
    if ctx_img and os.path.exists(ctx_img):
        header_cell(ws, 1, CTX_COL + 1, "溯源整页",
                    fill=GRAY_FILL, span_end_col=CTX_COL + 4)
        insert_img(ws, ctx_img, f"{get_column_letter(CTX_COL + 1)}2", max_w=160)

    # 左侧标题带
    header_cell(ws, 1, 1, f"原始截图 | 第{page}页 | {cap[:60]}",
                span_end_col=IMG_COLS)
    for r in range(2, IMG_ROWS + 2):
        ws.row_dimensions[r].height = 15
    insert_img(ws, img, "A2", max_w=460)

    # 示意图：只有截图，写类型标注
    if ftype == "diagram":
        ws.cell(row=IMG_ROWS + 2, column=1,
                value="类型：示意图/流程图（无可复现内容）").font = NOTE_FONT
        if note and note != "ok":
            ws.cell(row=IMG_ROWS + 3, column=1,
                    value=f"备注：{note}").font = NOTE_FONT
        return

    # table 类型（管线表/临床指南/治疗路径等）：结构化表格复现（三线表）
    if ftype == "table":
        td = fig.get("table_data") or {}
        headers = td.get("headers") or []
        rows = td.get("rows") or []
        if not headers or not rows:
            ws.cell(row=IMG_ROWS + 2, column=1,
                    value="类型：表格（未提取结构化数据，见原图）").font = NOTE_FONT
            return
        _render_three_line_table(ws, CHART_COL, 2, headers, rows,
                                  label="复现表格")
        if note and note != "ok":
            n_r = len(rows)
            ws.cell(row=2 + n_r + 2, column=CHART_COL,
                    value=f"备注：{note}").font = NOTE_FONT
        return

    # data_chart：右侧复现图表标题带
    header_cell(ws, 1, CHART_COL, "复现图表",
                fill=BLUE_FILL, span_end_col=CHART_COL + CHART_COLS - 1)

    data = fig.get("data") or {}
    series = data.get("series") or []
    if not series:
        ws.cell(row=IMG_ROWS + 2, column=1,
                value="数据图表但未提取到数据（check note）").font = NOTE_FONT
        return

    x_label = data.get("x_label", "")
    n_series = len(series)
    n_rows = max(len(s.get("values") or []) for s in series)
    x_vals = None
    for s in series:
        if s.get("x"):
            x_vals = s["x"]; break

    # 数据表格（估计年份用E标注，如2026E；图表类目引用本列）
    dr = IMG_ROWS + DATA_ROW_OFF
    header_cell(ws, dr - 1, 1, "提取数据", fill=GRAY_FILL,
                span_end_col=1 + n_series)
    ws.cell(row=dr, column=1, value=x_label or "X").font = Font(bold=True)
    for s_i, s in enumerate(series):
        c = ws.cell(row=dr, column=2 + s_i,
                    value=s.get("name") or f"系列{s_i+1}")
        c.font = Font(bold=True); c.border = THIN_BDR
    est_from = fig.get("estimated_from")
    for r_i in range(n_rows):
        xv = x_vals[r_i] if (x_vals and r_i < len(x_vals)) else r_i + 1
        # 估计年份 → "2026E"（字符串形式，图表类目会显示E）
        if est_from and isinstance(xv, int) and xv >= est_from:
            xv = f"{xv}E"
        c = ws.cell(row=dr + 1 + r_i, column=1, value=xv)
        c.border = THIN_BDR
        for s_i, s in enumerate(series):
            vals = s.get("values") or []
            v = vals[r_i] if r_i < len(vals) else None
            c = ws.cell(row=dr + 1 + r_i, column=2 + s_i, value=v)
            c.border = THIN_BDR

    if note and note != "ok":
        ws.cell(row=dr + n_rows + 2, column=1,
                value=f"备注：{note}").font = NOTE_FONT

    # 复现图表
    ch = make_chart(ws, fig, dr, 1, n_rows, n_series)
    ws.add_chart(ch, f"{get_column_letter(CHART_COL)}2")

    # CAGR 表（如有 table_data 则在复现图表右侧同行渲染）
    td = fig.get("table_data") or {}
    if td.get("headers") and td.get("rows"):
        cagr_col = CHART_COL + CHART_COLS + 1
        _render_three_line_table(ws, cagr_col, 2,
                                  td["headers"], td["rows"], label="复合年增长率")


def _patch_catax_wrap(path):
    """Post-process xlsx ZIP: add wrap='none' to every catAx bodyPr.
    openpyxl's NoneSet treats 'none' as unset, so we must patch after save."""
    import zipfile, re as _re
    NS_C = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
    NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
    try:
        from lxml import etree as _et
    except ImportError:
        return
    with zipfile.ZipFile(path) as zin:
        items = {n: zin.read(n) for n in zin.namelist()}
    changed = False
    for name in list(items):
        if not _re.match(r'xl/charts/chart\d+\.xml', name):
            continue
        root = _et.fromstring(items[name])
        for catAx in root.findall(f'.//{{{NS_C}}}catAx'):
            txPr = catAx.find(f'{{{NS_C}}}txPr')
            if txPr is None:
                # Insert txPr before crossAx (required schema order)
                crossAx = catAx.find(f'{{{NS_C}}}crossAx')
                txPr = _et.Element(f'{{{NS_C}}}txPr')
                if crossAx is not None:
                    crossAx.addprevious(txPr)
                else:
                    catAx.append(txPr)
                changed = True
            bp = txPr.find(f'{{{NS_A}}}bodyPr')
            if bp is None:
                bp = _et.SubElement(txPr, f'{{{NS_A}}}bodyPr')
                changed = True
            if bp.get('rot') != '0' or bp.get('wrap') != 'none':
                bp.set('rot', '0')
                bp.set('wrap', 'none')
                changed = True
            # noAutofit：禁止Excel自动缩字号/换行（normAutofit默认会re-wrap）
            for tag in ('noAutofit', 'normAutofit', 'spAutoFit'):
                for el in bp.findall(f'{{{NS_A}}}{tag}'):
                    bp.remove(el)
                    changed = True
            if bp.find(f'{{{NS_A}}}noAutofit') is None:
                bp.insert(0, _et.Element(f'{{{NS_A}}}noAutofit'))
                changed = True
            # Ensure 8pt font size in defRPr
            lstStyle = txPr.find(f'{{{NS_A}}}lstStyle')
            if lstStyle is None:
                lstStyle = _et.SubElement(txPr, f'{{{NS_A}}}lstStyle')
                changed = True
            p_el = txPr.find(f'{{{NS_A}}}p')
            if p_el is None:
                p_el = _et.SubElement(txPr, f'{{{NS_A}}}p')
                changed = True
            pPr = p_el.find(f'{{{NS_A}}}pPr')
            if pPr is None:
                pPr = _et.SubElement(p_el, f'{{{NS_A}}}pPr')
                changed = True
            defRPr = pPr.find(f'{{{NS_A}}}defRPr')
            if defRPr is None:
                defRPr = _et.SubElement(pPr, f'{{{NS_A}}}defRPr')
                changed = True
            # 保留 make_chart 里已设好的字号，不强制覆盖为800
            if not defRPr.get('sz'):
                defRPr.set('sz', '800')
                changed = True
        if changed:
            items[name] = _et.tostring(root, xml_declaration=True,
                                       encoding='UTF-8', standalone=True)
    if changed:
        import tempfile, os, shutil
        tmp = path + '.tmp'
        with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
            for n, data in items.items():
                zout.writestr(n, data)
        shutil.move(tmp, path)


def main():
    ap = argparse.ArgumentParser(description="图表底稿 Excel 组装器")
    ap.add_argument("manifest", help="figures.json（AI已填type/data）")
    ap.add_argument("--out", default="图表底稿.xlsx", help="输出xlsx")
    args = ap.parse_args()

    with open(args.manifest, encoding='utf-8') as f:
        manifest = json.load(f)
    figures = [f for f in manifest.get("figures", [])
               if (f.get("type") or "") != "skip"]

    wb = Workbook()
    wb.remove(wb.active)
    for idx, fig in enumerate(figures, 1):
        build_data_sheet(wb, fig, idx)
        print(f"  [{idx}/{len(figures)}] {fig.get('caption', '')[:50]}")

    wb.save(args.out)
    _patch_catax_wrap(args.out)
    print(f"\n完成：{args.out}（{len(figures)} 个图表sheet）")


if __name__ == "__main__":
    main()
