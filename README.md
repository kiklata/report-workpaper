# pdf-chart-workpaper · 研报图表底稿生成器

当前版本：**v1.0.0**

从带文字层的PDF研报中提取所有图表，AI视觉解析数据，在Excel/PPT中复现原生图表。

```
PDF研报 → extract_figures.py → figures/ + figures_ctx/ + figures.json
                                    ↓
                     AI视觉读取（Claude Read工具）
                     分类 + 数据提取 → 更新figures.json
                                    ↓
  build_chart_excel.py → 图表底稿.xlsx（每图一sheet，原生图表+三线表）
  build_ppt.py         → 图表底稿.pptx（每图一页，楷体+TNR双字体）
```

## 安装

```bash
git clone <repo> ~/.claude/skills/pdf-chart-workpaper
cd ~/.claude/skills/pdf-chart-workpaper
pip install -r requirements.txt
```

## 依赖

- `pymupdf` — PDF解析与图表区域渲染
- `openpyxl` — Excel底稿（原生图表/三线表）
- `Pillow` — 图片处理
- `python-pptx` — PPT（原生Chart/Table对象）
- `matplotlib` — 辅助分析（不再用于PPT渲染）
- `opencc-python-reimplemented` — 繁体→简体（港交所招股书）

## 脚本一览

| 脚本 | 作用 |
|------|------|
| `extract_figures.py` | PDF → 双份截图（干净版+溯源整页）+ manifest JSON |
| `build_chart_excel.py` | manifest → Excel底稿（原生图表/三线表/数据表格） |
| `build_ppt.py` | manifest → PPT存档（原生图表/表格，楷体+TNR） |

## 快速开始

```bash
SK="$HOME/.claude/skills/pdf-chart-workpaper/scripts"

# 0. 查看章节，让用户选择（先于一切）
python3 "$SK/extract_figures.py" report.pdf --list-sections

# 1. 按选定章节提取（自动检测或手动指定）
python3 "$SK/extract_figures.py" report.pdf \
        --sections "行业概览,业务" \
        --outdir figures/ --out figures.json

# 或按页码范围（--pages 10-80 覆盖自动检测）

# 2. 在Claude Code中逐图 Read，填入 type/title/data 字段
#    （详见SKILL.md Step 3）

# 3. 组装 Excel
python3 "$SK/build_chart_excel.py" figures.json --out 图表底稿.xlsx

# 4. 组装 PPT
python3 "$SK/build_ppt.py" figures.json --title "报告名称" --out 图表底稿.pptx
```

## License

MIT © 2026 kiklata

