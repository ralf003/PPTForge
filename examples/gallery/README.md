# PPTForge 公开演示画廊（三风格）

公开合成源稿 [`demo_brief.md`](demo_brief.md)（城市冷链运营复盘，无真实客户/私有数据）经 `pptforge redesign`
离线生成三风格交付包；仓库保留 `deck.pptx` 与渲染回看 `contact-sheet.png`，完整 `deck.html`/报告/preview
可由命令本地再生成（不写私有信息）。机器可读清单见 [`manifest.json`](manifest.json)。

| 风格 | 页数 | 质量/视觉门 | 设计评审（advisory） | 产物 |
| --- | --- | --- | --- | --- |
| editorial | 14 | 通过 / 0 issues | needs_human / 100.0 | [contact sheet](editorial/contact-sheet.png) · [deck.pptx](editorial/deck.pptx) |
| swiss | 14 | 通过 / 0 issues | needs_human / 98.2 | [contact sheet](swiss/contact-sheet.png) · [deck.pptx](swiss/deck.pptx) |
| technical | 14 | 通过 / 0 issues | needs_human / 100.0 | [contact sheet](technical/contact-sheet.png) · [deck.pptx](technical/deck.pptx) |

## 本地复现

前置：Python ≥ 3.11、`pip install -e .`；真实渲染需 LibreOffice（`soffice`）与 poppler（`pdftoppm`）。

```bash
pptforge doctor
for style in editorial swiss technical; do
  pptforge redesign examples/gallery/demo_brief.md \
    --style "$style" --out "out/gallery-$style" --preview
done
pptforge review examples/gallery/swiss/deck.pptx --profile swiss --report out/review-swiss.json
```

> 覆盖仓库内 `examples/gallery/<style>` 会替换已提交的受管文件；保留仓库画廊请输出到 `out/`。

## 边界

- 全离线生成；`--preview` 的 PNG 依赖本机 LibreOffice/poppler 字体度量，`contact-sheet.png` 为本仓库环境回看证据。
- Heuristic `design-review` 默认 `needs_human`（advisory），不代表人工审美签收或 Golden 通过。
- 图片占位框/不内嵌源二进制；图表按原生形状重绘；模板仅安全注入主题色/字体/画布与 Logo 元数据；未核验
  PowerPoint 桌面端。目录结构/哈希/禁用私有路径由 `tests/test_release_productization.py` 校验。
