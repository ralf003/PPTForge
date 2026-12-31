"""产品化 lane：README 门面与公开 gallery 结构最小校验。"""

from __future__ import annotations

import hashlib
import json
from pathlib import Path

from PIL import Image
from pptx import Presentation

ROOT = Path(__file__).resolve().parents[1]
GALLERY = ROOT / "examples" / "gallery"
STYLES = ("editorial", "swiss", "technical")
FORBIDDEN = ("/home/", "10053917", "private/", "sk-", "ghp_")


def _sha(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def test_readme_first_screen_and_public_gallery_links() -> None:
    text = (ROOT / "README.md").read_text(encoding="utf-8")
    first = text[:9000]
    for token in (
        "## 产品速览", "## 安装", "## 本地演示与画廊", "## 限制与安全边界",
        "pptforge redesign", "pptforge review", "pptforge generate", "pptforge --help",
        "examples/gallery/README.md", "AESTH-009", "Golden",
    ):
        assert token in first, token
    assert "AESTH-009 模板/源品牌注入（pending/new）" not in text
    assert "--template` 当前仅" not in text
    for rel in ("examples/gallery/README.md", "examples/gallery/manifest.json",
                "examples/gallery/demo_brief.md", "examples/sample_spec.yaml"):
        assert (ROOT / rel).is_file(), rel


def test_public_gallery_structure_manifest_and_hashes() -> None:
    manifest = json.loads((GALLERY / "manifest.json").read_text(encoding="utf-8"))
    assert manifest["schema_version"] == 1
    source = ROOT / manifest["source"]["path"]
    assert source.is_file() and _sha(source) == manifest["source"]["sha256"]
    assert [item["style_id"] for item in manifest["styles"]] == list(STYLES)
    for name in ("README.md", "manifest.json", "demo_brief.md"):
        raw = (GALLERY / name).read_text(encoding="utf-8")
        assert not any(bad in raw for bad in FORBIDDEN), name
        assert str(ROOT) not in raw
    for item in manifest["styles"]:
        style = item["style_id"]
        assert item["quality_ok"] is True and item["visual_ok"] is True
        assert item["slide_count"] > 0 and item["review_verdict"] == "needs_human"
        assert item["regenerate"].startswith("pptforge redesign examples/gallery/demo_brief.md")
        deck = ROOT / item["deck"]
        sheet = ROOT / item["contact_sheet"]
        assert deck == GALLERY / style / "deck.pptx"
        assert sheet == GALLERY / style / "contact-sheet.png"
        assert _sha(deck) == item["sha256"]["deck"]
        assert _sha(sheet) == item["sha256"]["contact_sheet"]
        prs = Presentation(str(deck))
        assert len(prs.slides) == item["slide_count"]
        with Image.open(sheet) as image:
            assert image.width > 0 and image.height > 0 and image.format == "PNG"
