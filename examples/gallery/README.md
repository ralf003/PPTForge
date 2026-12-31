# PPTForge 公开演示画廊（三风格，文本清单）

公开合成源稿 [`demo_brief.md`](demo_brief.md)（城市冷链运营复盘，无私有数据）可离线生成三风格交付包。
**仓库不提交 PPTX/PNG 二进制**（不用 LFS，避免二进制评审 diff）；仅保留源稿、文本清单
[`manifest.json`](manifest.json) 与本地生成命令。

风格：editorial（14 页，100.0）/ swiss（14 页，98.2）/ technical（14 页，100.0）；三风格质量/视觉门均通过
（0 issues），设计评审均为 `needs_human`（advisory）。

```bash
pptforge doctor
for style in editorial swiss technical; do
  pptforge redesign examples/gallery/demo_brief.md --style "$style" --out "out/gallery-$style" --preview
done
```

输出 `out/gallery-<style>/` 的 `deck.pptx`/`deck.html`/`contact-sheet.png`/`preview/*` 与报告（依赖 Python ≥3.11、
`pip install -e .`、`soffice`、`pdftoppm`）；单稿评审：
`pptforge review out/gallery-swiss/deck.pptx --profile swiss --report out/review-swiss.json`。
