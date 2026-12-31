import hashlib
import json
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
GALLERY = ROOT / "examples" / "gallery"


def test_release_docs_text_only_gallery() -> None:
    text = (ROOT / "README.md").read_text(encoding="utf-8")
    for token in ("## 产品速览", "## 安装", "## 本地演示与画廊", "## 限制与安全边界",
                  "pptforge redesign", "pptforge review", "pptforge generate",
                  "pptforge --help", "examples/gallery/README.md", "AESTH-009", "不提交 PPTX/PNG"):
        assert token in text[:8000], token
    manifest = json.loads((GALLERY / "manifest.json").read_text(encoding="utf-8"))
    source = ROOT / manifest["source"]["path"]
    assert hashlib.sha256(source.read_bytes()).hexdigest() == manifest["source"]["sha256"]
    assert [x["style_id"] for x in manifest["styles"]] == ["editorial", "swiss", "technical"]
    for name in ("README.md", "manifest.json", "demo_brief.md"):
        raw = (GALLERY / name).read_text(encoding="utf-8")
        assert not any(bad in raw for bad in ("/home/", "10053917", "private/", "sk-", "ghp_"))
    for item in manifest["styles"]:
        assert item["slide_count"] == 14 and "--out out/gallery-" in item["generate_command"]
    assert not list(GALLERY.rglob("*.pptx")) and not list(GALLERY.rglob("*.png"))
