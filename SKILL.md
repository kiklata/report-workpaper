---
name: pdf-chart-workpaper
description: >
  从带文字层的PDF研报中提取示意图和数据图表，截图后在Excel中复现数据图表，
  并整理到PPT存档。半自动：自动提取和分类，数据图表经AI视觉解析后在Excel复现；
  示意图/流程图直接截图嵌入。触发：图表底稿、PDF图表提取、图表复现、研报图表整理、
  chart workpaper、pdf图表、截图到excel、图表到ppt、行业底稿。
metadata:
  author: kiklata
  version: "0.1.0"
---

# pdf-chart-workpaper · 研报图表底稿

从一份带文字层的 PDF 研报中，提取所有图表并按以下规则处理：

```
数据图表（柱状/折线/饼图等）→ 截图 + AI提取数值 → Excel复现图表 + 原图对比
示意图 / 流程图 / 产业链图 → 截图直接嵌入
─────────────────────────────────────────────
最终产物：Excel底稿（每图一sheet）+ PPT存档（每图一页）
```

## 工作流（半自动·逐步确认）

### Step 1 — 预览图表清单

```bash
SK="$HOME/.claude/skills/pdf-chart-workpaper/scripts"
python3 "$SK/extract_figures.py" REPORT.pdf --list-captions
```

列出研报中所有识别到的图表标题及页码，确认提取范围。
可用 `--pages 10-80` 只处理指定页码范围（跳过封面/目录/免责页）。

### Step 2 — 提取图表截图

```bash
python3 "$SK/extract_figures.py" REPORT.pdf \
        --outdir figures/ --out figures.json --pages 10-80 --dpi 150
```

产出两个目录和一个 manifest：
- `figures/` — 干净版截图（仅图表区域，用于AI读取和Excel复现）
- `figures_ctx/` — 溯源版截图（整页含页眉/页脚/页码/logo，证明图出自哪份文件）
- `figures.json` — manifest（`img` 指向干净版，`img_ctx` 指向溯源版，
  `description` 含图上方引出段落 `before` 和图注 `caption`，OCR补充字段 `ocr`）

### Step 3 — AI 视觉识别与数据提取（核心步骤）

**对 `figures.json` 里的每张图，逐张用 `Read` 工具查看图片**，然后：

1. **分类**（填 `type` 字段）：
   - `"data_chart"` — 有坐标轴和数值的图表（柱状/折线/饼图/面积图/散点图）→ 提取数值，Excel+PPT均复现
   - `"table"` — 管线表、临床指南、治疗路径等可提取结构化行列的表格 → 提取表格，Excel+PPT均复现
   - `"diagram"` — 示意图、机制图、框架图、产业链图（无可提取结构）→ 只嵌截图，不复现

2. **命名**（填 `title` 字段，所有图都要填）：
   - 按图片实际内容起 5–15 字短名，如"英国Keadby电厂冷却塔"、"全球数据中心液冷市场规模"
   - 这是 Excel sheet 名和 PPT slide 标题的来源；caption 为空或仅为"数据来源：xxx"时尤其依赖它
   - 数据图用"主体+指标"格式（如"全球半导体市场销售额"），示意图/照片用"对象+类型"（如"数据中心液冷系统示意图"）

3. **数据提取 — data_chart**（填 `chart_type` / `data` 字段）：
   - `chart_type`：`"bar"` / `"line"` / `"pie"` / `"area"` / `"scatter"`
   - `data.x_label`：X轴名称（如"年份"、"月份"）
   - `data.y_label`：Y轴名称（如"亿元"、"万辆"、"%"）
   - `data.series[]`：每个系列 `{"name": "...", "values": [...], "x": [...]}`
     - `x` 可省略；values 与 x 等长；饼图 name=类别名、values=[百分比]

3b. **表格提取 — table**（填 `table_data` 字段）：
   - `table_data.headers`：表头列表，如 `["产品", "靶点", "适应症", "开发阶段"]`
   - `table_data.rows`：二维数组，每行与表头等长，如 `[["IMC002", "CLDN18.2", "胃癌", "III期"], ...]`
   - 管线表、临床指南治疗线、获批药物列表等，行列结构照原表提取
   - 文字来自PDF文字层（`description`/图内标签），不确定的格子留空字符串

4. **标注提取质量**（填 `note` 字段）：
   - 数值清晰可读：`"ok"`
   - 数值部分模糊/推断：`"partial — 2023年数值估读"`
   - 图片质量太差无法提取：`"unreadable"`

**数值提取规范**：
- 读取坐标轴刻度，从图形高度/长度推算值；饼图读百分比标注
- 保留原始单位（不换算），精度与图中标注一致
- 无法确认的数值宁可留空（`null`），不猜测
- 叠加柱图每个颜色段分别作为独立 series
- 双Y轴图：在 `note` 注明左/右轴对应的series

**逐句更新 figures.json**（逐图处理完后写回文件，防止中途中断丢失进度）。

### Step 4 — 用户确认

把分类结果和关键数值展示给用户，重点确认：
- 分类是否正确（尤其数据图 vs 示意图的边界）
- 核心数值是否与原图一致（用户目视复核一两张关键图）
- 是否需要跳过某些图（`"type": "skip"`）

### Step 5 — 组装 Excel 底稿

```bash
python3 "$SK/build_chart_excel.py" figures.json \
        --out 图表底稿.xlsx
```

每张图对应一个 sheet：
- **data_chart**：左侧原始截图 + 右侧复现 Excel 原生图表 + 底部数据表格
- **table**：左侧原始截图 + 右侧复现结构化表格（带表头样式）
- **diagram**：仅原始截图 + 类型标注（不复现）

### Step 6 — 组装 PPT 存档

```bash
python3 "$SK/build_ppt.py" figures.json \
        --title "某研报·图表底稿" --out 图表底稿.pptx
```

每张图一页，**有复现图（matplotlib渲染）就放复现图，只有原图就放原图**：
- data_chart：matplotlib 渲染的复现图表（bar/line/pie/area）
- table：matplotlib 渲染的复现表格（带表头样式）
- diagram：原PDF截图
图片居左（7.5"），右侧为描述文字（`description.before` 引出段 + `caption` 资料来源），无复现图的 data_chart 另附数据摘要。

---

## figures.json manifest schema

```json
{
  "figures": [
    {
      "id": "p005_f01",
      "page": 5,
      "caption": "图1：中国新能源汽车销量趋势（2018-2024年）",
      "img": "/abs/path/figures/p005_f01.png",
      "img_ctx": "/abs/path/figures_ctx/p005_f01_ctx.png",
      "clip": [0, 120.5, 595.0, 380.2],
      "type": "data_chart",
      "chart_type": "bar",
      "data": {
        "x_label": "年份",
        "y_label": "万辆",
        "series": [
          {"name": "销量", "values": [126, 136, 137, 352, 689, 940, 1286],
           "x": [2018, 2019, 2020, 2021, 2022, 2023, 2024]}
        ]
      },
      "note": "ok"
    },
    {
      "id": "p008_f02",
      "page": 8,
      "caption": "图2：新能源汽车产业链示意图",
      "img": "/abs/path/figures/p008_f02.png",
      "img_ctx": "/abs/path/figures_ctx/p008_f02_ctx.png",
      "clip": [0, 90.0, 595.0, 420.0],
      "type": "diagram",
      "chart_type": null,
      "data": null,
      "note": "ok"
    }
  ]
}
```

## 已知限制

- **扫描件PDF**（无文字层）：`extract_figures.py` 无法定位图表标题，需手动指定页码范围或用 `--all-images` 模式提取所有嵌入图片。
- **跨页图表**（图跨两页）：当前版本只提取单页内区域；跨页图需手动合并或指定页码分别提取。
- **PPT复现图**：当前版本PPT内嵌原始截图，不嵌入Excel图表对象；后续可扩展为把Excel图表导出为PNG再嵌入。
- **极密集图表**（每页3+图）：caption定位可能发生跨段误匹配，建议用 `--list-captions` 核查后再提取。
