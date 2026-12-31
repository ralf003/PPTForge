# PPTForge 公开演示画廊（三风格，文本清单）

公开合成源稿 [`demo_brief.md`](demo_brief.md)（城市冷链复盘，无私有数据）可离线生成三风格交付包。
**不提交 PPTX/PNG 二进制**；仅保留源稿、[`manifest.json`](manifest.json) 与生成命令。
风格：editorial/swiss/technical（各 14 页；质量门/评审数值为本地运行时测量，非保证值）。

```bash
for style in editorial swiss technical; do
  pptforge redesign examples/gallery/demo_brief.md --style "$style" --out "out/gallery-$style" --preview
done
```

需 Python≥3.11、`pip install -e .`、soffice/pdftoppm；生成 `out/gallery-<style>/` 交付包。全离线；
图片占位、图表原生重绘；模板/源品牌能力与限制见 CLI 帮助及 `docs/design/design-template-priority.md`；
Heuristic 非人工签收/Golden。
