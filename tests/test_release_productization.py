import json
import re
import shlex
from pathlib import Path

from pptforge.cli import build_parser, main

ROOT = Path(__file__).resolve().parents[1]
GALLERY = ROOT / "examples" / "gallery"


def test_readme_cli_and_text_only_gallery(capsys) -> None:
    text = (ROOT / "README.md").read_text(encoding="utf-8")
    assert main(["--help"]) == 0
    help_text = capsys.readouterr().out
    assert all(c in help_text for c in ("redesign", "review", "generate", "build", "doctor"))
    for pat in (r"^##\s+.*安装", r"^##\s+.*(演示|画廊)", r"^##\s+.*(限制|安全)"):
        assert re.search(pat, text, re.M)
    assert not re.search(r"Logo\s*元数据|模板/源品牌注入未完成", text)
    for link in re.findall(r"\]\(([^)]+)\)", text):
        if not link.startswith(("http", "#", "mailto")):
            assert (ROOT / link.split("#")[0]).exists(), link
    manifest = json.loads((GALLERY / "manifest.json").read_text(encoding="utf-8"))
    assert [x["style_id"] for x in manifest["styles"]] == ["editorial", "swiss", "technical"]
    parser = build_parser()
    for item in manifest["styles"]:
        args = parser.parse_args(shlex.split(item["generate_command"])[1:])
        assert str(args.source) == manifest["source"]["path"] and args.style == item["style_id"]
        assert str(args.out).startswith("out/gallery-")
    files = [p for p in GALLERY.rglob("*") if p.is_file()]
    assert files and all(p.suffix.lower() in (".md", ".json") for p in files)
    assert not re.search(r"[0-9a-f]{64}", (GALLERY / "manifest.json").read_text())
    brief = (ROOT / manifest["source"]["path"]).read_text(encoding="utf-8")
    assert re.match(r"^#\s+\S", brief) and len(re.findall(r"^##\s+", brief, re.M)) >= 3
    for path in [ROOT / "README.md", *files]:
        raw = path.read_text(encoding="utf-8")
        assert not any(bad in raw for bad in ("/home/", "10053917", "private/", "sk-", "ghp_"))
