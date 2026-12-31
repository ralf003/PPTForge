import hashlib
import json
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
GALLERY = ROOT / "examples" / "gallery"
FORBIDDEN = ("/home/", "10053917", "private/", "sk-", "ghp_")


def test_readme_and_text_only_gallery() -> None:
    text = (ROOT / "README.md").read_text(encoding="utf-8")
    for token in ("## 产品速览", "## 安装", "## 本地演示与画廊", "## 限制与安全边界",
                  "pptforge redesign", "pptforge review", "pptforge generate",
                  "pptforge --help", "examples/gallery/README.md", "AESTH-009",
                  "不提交 PPTX/PNG 二进制"):
        assert token in text[:8000], token
    assert "AESTH-009 模板/源品牌注入（pending/new）" not in text
    manifest = json.loads((GALLERY / "manifest.json").read_text(encoding="utf-8"))
    source = ROOT / manifest["source"]["path"]
    assert hashlib.sha256(source.read_bytes()).hexdigest() == manifest["source"]["sha256"]
    assert [x["style_id"] for x in manifest["styles"]] == ["editorial", "swiss", "technical"]
    for name in ("README.md", "manifest.json", "demo_brief.md"):
        raw = (GALLERY / name).read_text(encoding="utf-8")
        assert not any(bad in raw for bad in FORBIDDEN), name
        assert str(ROOT) not in raw
    for item in manifest["styles"]:
        assert item["quality_ok"] and item["visual_ok"] and item["slide_count"] == 14
        assert item["review_verdict"] == "needs_human"
        assert "--out out/gallery-" in item["generate_command"]
    assert not list(GALLERY.rglob("*.pptx")) and not list(GALLERY.rglob("*.png"))
