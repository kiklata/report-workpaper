---
name: pdf-chart-workpaper
description: >
  从带文字层的PDF研报中提取示意图和数据图表，截图后在Excel中复现数据图表，
  并整理到PPT存档。半自动：自动提取和分类，数据图表经AI视觉解析后在Excel/PPT复现；
  示意图/流程图直接截图嵌入。触发：图表底稿、PDF图表提取、图表复现、研报图表整理、
  chart workpaper、pdf图表、截图到excel、图表到ppt、行业底稿。
metadata:
  author: kiklata
  version: "1.1.0"
---

# pdf-chart-workpaper · 研报图表底稿

从一份带文字层的 PDF 研报中，提取所有图表并按以下规则处理：

```
数据图表（柱状/折线/饼图等）→ 截图 + AI提取数值 → Excel/PPT原生图表复现
结构化表格（管线/指南/路径）→ 截图 + AI提取行列 → Excel/PPT三线表复现
示意图 / 流程图 / 机制图     → 截图直接嵌入，不复现
────────────────────────────────────────────────────────────────
最终产物：Excel底稿（每图一sheet）+ PPT存档（每图一页）
```

## 核心规范（用户确认，务必遵守）

**总原则 — 复现保真**：复现图表（Excel/PPT）必须在各方面尽量保持原图的样子：
配色、柱间距、组内/组间间距、图例语义、系列结构、X轴方向、标签排布。
凡原图可测量的属性（矢量层柱宽/间距/填充色），一律以**测量值**为准写入复现代码，
不用目测估计，不用库默认值。Excel 和 PPT 两端设置必须同步——只改一端等于没改。

1. **严格按页复现**：每个sheet/slide只放当页原图对应的复现内容。
   全球和中国在同页有两种图时分别复现；跨页的图不合并。
2. **表格三线表格式**（GB/T 7713.1）：
   - 顶线 1.5pt / 栏目线 0.75pt / 底线 1.5pt，粗-细-粗结构
   - 无竖线、无背景色（透明）
   - **第一数据行顶线必须=0.75pt**（与表头底线同值；相邻单元格边框
     解析时下格lnT会覆盖上格lnB，noFill会吃掉栏目线）
3. **图表配色**（原图矢量层直接测量，非目测）：
   - 单系列 `#1E295C` 深蓝
   - 分组双系列（如中美对比）：`#1E295C`（美国/全球）+ `#BF1F25`（中国/对比，红）
   - 堆积图：底段(中国)`#1E295C` + 顶段(其他)`#2067B2`
   - 多系列蓝绿系：`#1E295C #2067B2 #5D9692 #416665 #586E92 #2F4A69`
   - **测量方法**：用 PyMuPDF `page.get_drawings()` 遍历填充矩形（柱子），
     按 `d['fill']` 分组统计，转 `#RRGGBB`。勿用截图像素采样（受抗锯齿干扰）
4. **柱间距与原图一致**（OOXML gapWidth/overlap，矢量测量换算）：
   - 单系列：`gapWidth=60`（柱间距8.6pt/柱宽15.2pt≈57%），`overlap=0`
   - 分组双系列：`gapWidth=186`（组间距52.2pt/柱宽28.1pt），`overlap=-43`
     （组内间距12.1pt/柱宽28.1pt≈43%，负值=组内分开）
   - 堆积图：`gapWidth=60`，`overlap=100`
   - Excel/PPT 两端必须同时设置
4. **估计年份→E标注**：`estimated_from` 字段记录估计起始年，
   横轴类目显示 `2026E`（原图"2026年（估计）"的简写）
5. **数据标签只显示数值**（`showVal=True`，其余全部显式False——
   None被Excel解释为继承默认，会显示"2029E规模XX"前缀）
6. **无Y轴/无网格线**（仿弗若斯特沙利文原图）：
   柱顶数值标签替代Y轴读数；**单位显示在图表标题处**（9pt，如"十亿美元"）
7. **X轴**：无刻度线，标签水平不旋转不换行
   - `rot=0`，`wrap='none'`，`<a:noAutofit/>`（三项必须同时设置）
   - openpyxl 的 `NoneSet` 不序列化 `wrap='none'`，需保存后 ZIP post-process 注入
   - 分类数 >10 时：Excel 图表宽度扩展至 `max(16, 1.6×n) cm`，字号降为 7pt；
     PPT 图表宽固定 5"，只能缩字号（>10 类目用 7pt，≤10 用 8pt）
8. **图表系列结构决定 X 轴/系列设计**：
   - 中美对比类图：X 轴=指标（发病率/生存率），系列=国家（美/中）——而非反过来
   - 多系列图必须开启图例（`chart.has_legend=True`），位置=顶部
   - 单系列图不显示图例
9. **字体**：中文=楷体（简体），西文/数字=Times New Roman。
   港交所繁体文档必须经 OpenCC t2s 转简体
10. **堆积柱状图**：`stacked_bar` 类型（Excel: grouping=stacked+overlap=100；
    PPT: COLUMN_STACKED），系列=底段(中国)+顶段(世界其他)
11. **市场图配CAGR表**：每张市场规模图旁的"期间复合年增长率"小表
    提取为 `table_data`，与复现图表同sheet/slide展示

## 工作流（半自动·逐步确认）

### Step 0 — 选择章节（先问用户）

```bash
SK="$HOME/.claude/skills/pdf-chart-workpaper/scripts"
python3 "$SK/extract_figures.py" REPORT.pdf --list-sections
```

输出JSON列出各章节名/页码范围/含图页数。**把章节清单给用户，
让用户选要提取哪些章节**（如"行业概览和业务"），不要全量提取。

### Step 1 — 预览图表清单

```bash
python3 "$SK/extract_figures.py" REPORT.pdf --sections "行業概覽,業務" --list-captions
```

确认识别到的图表。图注格式支持：
- 内地研报："图1：xxx"编号图注
- 港交所招股书："下图说明/概述…引出段 + 矢量图 + 資料來源行"
- 仅有"資料來源："行的图（B2策略用drawings包围盒定图顶）

### Step 2 — 提取图表截图

```bash
python3 "$SK/extract_figures.py" REPORT.pdf \
        --sections "行業概覽,業務" \
        --outdir figures/ --out figures.json --dpi 150
```

产出：
- `figures/` — 干净版截图（仅图表区域）
- `figures_ctx/` — 溯源版截图（整页含页眉/页脚/页码/logo，证明出处）
- `figures.json` — manifest（含 `description.before/caption` 描述文字）

同页多图去重：clip y0相差<30px时保留高度更大的一张。

### Step 3 — AI 视觉识别与数据提取（核心步骤）

**逐张用 `Read` 工具查看图片**，填写以下字段：

1. **分类**（`type`）：
   - `"data_chart"` — 有坐标轴和数值 → 提取数值，双端复现
   - `"table"` — 管线表/临床指南/竞争格局/治疗路径 → 提取行列，双端复现
   - `"diagram"` — 机制图/流程图/照片/对数坐标曲线（无数值标注）→ 只嵌截图
   - 注意：瀑布图、对数刻度肿瘤生长曲线等患者级数值不可提取的 → diagram

2. **命名**（`title`，全部必填，5–15字）：
   - sheet名和slide标题的唯一来源
   - 数据图"主体+指标"；示意图"对象+类型"

3. **数据提取 — data_chart**（`chart_type` / `data`）：
   - `chart_type`：`"bar"` / `"stacked_bar"` / `"line"` / `"pie"` / `"area"`
   - 堆积柱：系列=各色段（底段中国+顶段其他），每行相加=总量（验证）
   - 数值优先从PDF文字层提取（准确率高于视觉读数）
   - `data.x_label`/`y_label`：轴名+单位（如"十亿美元"）
   - `estimated_from`：估计起始年（从CAGR表期间行提取，如2026）
   - 数值不确定的留null，不猜测

4. **表格提取 — table**（`table_data`）：
   - `headers` + `rows`（每行与表头等长）
   - 竞争格局表：疗法/公司/靶点/阶段/疗效/安全性等列
   - 治疗指南：治疗线×体能状态×推荐级别×方案

5. **CAGR表**（市场图旁的复合年增长率小表 → `table_data`）：
   - headers=["期间","复合年增长率"]，rows照原图期间行

6. **质量标注**（`note`）：`"ok"` / `"partial — 原因"` / `"unreadable"`

### Step 4 — 用户确认

展示分类结果和关键数值，用户目视复核。

### Step 5 — 组装 Excel 底稿

```bash
python3 "$SK/build_chart_excel.py" figures.json --out 图表底稿.xlsx
```

每图一sheet：
- **data_chart**：左原图 + 右复现原生图表（含数据标签、单位标题、
  原图配色、无Y轴/网格线、E标注年份）+ 底部数据表格 + 右侧CAGR三线表
- **table**：左原图 + 右三线表
- **diagram**：仅原图

### Step 6 — 组装 PPT 存档

```bash
python3 "$SK/build_ppt.py" figures.json \
        --title "某研报·图表底稿" --out 图表底稿.pptx
```

每图一页：左原图7.5" + 右侧描述文字（转简体）+ 原生复现图表/表格
（python-pptx Chart/Table对象，楷体+Times New Roman）。
有复现图就放复现图，只有原图放原图。

---

## figures.json manifest schema

```json
{
  "figures": [
    {
      "id": "p005_f01",
      "page": 5,
      "caption": "下图列示有关全球胃癌药物市场历史及预测规模：",
      "img": "/abs/figures/p005_f01.png",
      "img_ctx": "/abs/figures_ctx/p005_f01_ctx.png",
      "clip": [0, 100.0, 595.0, 380.0],
      "description": {"before": "下图列示…", "caption": "資料來源：…"},
      "type": "data_chart",
      "chart_type": "bar",
      "estimated_from": 2026,
      "title": "全球胃癌药物市场规模2020-2035",
      "data": {
        "x_label": "年份", "y_label": "十亿美元",
        "series": [{"name": "市场规模",
                    "values": [14.4, 15.2, 16.3],
                    "x": [2020, 2021, 2022]}]
      },
      "table_data": {
        "headers": ["期间", "复合年增长率"],
        "rows": [["2020年至2025年", "11.6%"],
                 ["2025年至2030年（估计）", "5.7%"]]
      },
      "note": "ok"
    }
  ]
}
```

## 踩坑记录（OOXML schema，勿重蹈）

写PPT XML时必须遵守的规则，违反任何一条 = 文件损坏/表格空白：

1. **tcPr边框顺序**：`lnL→lnR→lnT→lnB` 严格顺序 append，不能 insert(0) 逆序
2. **表格样式**：只删 firstRow/bandRow 属性；**tableStyleId 保留原值不动**
   （替换为零GUID `{00000000-...}` → PowerPoint拒绝打开整个文件）
3. **chart系列spPr位置**：必须在 `c:tx` 之后、`c:cat/c:val` 之前
   （用 python-pptx 高级API `ser.format.fill` 自动正确，勿手写XML）
4. **网格线样式**：用 `va.major_gridlines.format.line` API
   （手写 a:spPr 到 c:valAx = 命名空间错误，文件损坏）
5. **相邻单元格边框**：下格lnT覆盖上格lnB → 第一数据行lnT=0.75pt
6. **DataLabelList**：showCatName/showSerName 必须显式False（None=继承默认=显示前缀）
7. **openpyxl wrap='none' 不序列化**：`NoneSet` 把 `'none'` 当 `None` 处理，
   必须 `wb.save()` 后对 ZIP 内 `xl/charts/chart*.xml` post-process，
   在 `catAx/txPr/a:bodyPr` 上直接 `set('wrap','none')` 并插入 `<a:noAutofit/>`
8. **PPT gapWidth/overlap**：`n_series_count` 必须在 gapWidth 注入代码**之前**定义，
   否则 NameError 被 `except: pass` 吞掉，间距静默失效
9. **图表系列 X 轴方向**：对比类图（如中美）必须以"指标"为 X 轴、"国家"为系列，
   反过来会导致每国内两指标并排，丢失图例语义

## 已知限制

- **扫描件PDF**（无文字层）：无法定位图注，用 `--all-images` 模式
- **跨页图表**：只提取单页内区域，跨页需手动重截
- **瀑布图/对数曲线**：患者级数值无文字层 → diagram，不复现
- **数值截取边界**：从PDF文字层取数时，同页多图的数值需按y坐标归属到正确的图
