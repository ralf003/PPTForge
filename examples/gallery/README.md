# PPTForge 公开演示画廊（三风格，文本清单）

公开合成源稿 [`demo_brief.md`](demo_brief.md)（城市冷链复盘，无私有数据）可离线生成三风格交付包。
**不提交 PPTX/PNG 二进制**（不用 LFS）；仅保留源稿、[`manifest.json`](manifest.json) 与命令。
风格：editorial/swiss/technical（各 14 页，质量/视觉门 0 issues；评审 needs_human advisory，100.0/98.2/100.0）。

```bash
pptforge doctor
for style in editorial swiss technical; do
  pptforge redesign examples/gallery/demo_brief.md --style "$style" --out "out/gallery-$style" --preview
done
```

输出 `out/gallery-<style>/`（deck.pptx/deck.html/contact-sheet.png/preview/report；需 Python≥3.11、`pip install -e .`、
soffice、pdftoppm）。全离线；图片占位、图表原生重绘、模板仅注入色/字体/画布/Logo 元数据；Heuristic 非人工签收/Golden。
