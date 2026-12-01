# pdf-chart-workpaper · 研报图表底稿生成器

当前版本：**v0.1.0**

从带文字层的PDF研报中提取所有图表，AI视觉解析数据，在Excel中复现图表，整理进PPT存档。

```
PDF研报 → extract_figures.py → figures/ + figures.json
                                    ↓
                              AI视觉读取（Claude Read工具）
                              分类 + 数据提取 → 更新figures.json
                                    ↓
         build_chart_excel.py → 图表底稿.xlsx（每图一sheet）
         build_ppt.py         → 图表底稿.pptx（每图一页）
```

## 安装

```bash
git clone <repo> ~/.claude/skills/pdf-chart-workpaper
cd ~/.claude/skills/pdf-chart-workpaper
pip install -r requirements.txt
```

## 依赖

- `pymupdf`（PyMuPDF）— PDF解析与图表区域渲染，已在多数环境预装
- `openpyxl` — Excel底稿组装
- `Pillow` — 图片尺寸读取与缩放
- `python-pptx` — PPT组装

## 脚本一览

| 脚本 | 作用 |
|------|------|
| `extract_figures.py` | PDF → 图表截图PNG + manifest JSON（按图注定位） |
| `build_chart_excel.py` | manifest（含AI提取数据）→ Excel底稿（每图一sheet） |
| `build_ppt.py` | manifest → PPT存档（每图一页，含数据摘要） |

## 快速开始

```bash
SK="$HOME/.claude/skills/pdf-chart-workpaper/scripts"

# 1. 预览图表清单
python3 "$SK/extract_figures.py" report.pdf --list-captions

# 2. 提取图表截图
python3 "$SK/extract_figures.py" report.pdf \
        --outdir figures/ --out figures.json --pages 10-80

# 3. 在Claude Code中用Read工具读取各图，填入type/data字段
#    （详见SKILL.md Step 3）

# 4. 组装Excel
python3 "$SK/build_chart_excel.py" figures.json --out 图表底稿.xlsx

# 5. 组装PPT
python3 "$SK/build_ppt.py" figures.json --title "报告名称" --out 图表底稿.pptx
```

## License

MIT © 2026 kiklata
