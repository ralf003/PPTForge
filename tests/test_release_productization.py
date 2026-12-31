import json
import re
import shlex
import subprocess
import sys
from pathlib import Path

from pptforge.cli import build_parser

ROOT = Path(__file__).resolve().parents[1]
GALLERY = ROOT / "examples" / "gallery"


def test_readme_cli_and_text_only_gallery() -> None:
    text = (ROOT / "README.md").read_text(encoding="utf-8")
    help_proc = subprocess.run(
        [sys.executable, "-c", "from pptforge.cli import main; raise SystemExit(main())", "--help"],
        capture_output=True, text=True, check=False,
    )
    assert help_proc.returncode == 0
    assert all(
        cmd in help_proc.stdout for cmd in ("redesign", "review", "generate", "build", "doctor")
    )
    assert "pip install -e ." in text and "pptforge --help" in text
    assert "examples/gallery/README.md" in text
    assert "pptforge redesign examples/gallery/demo_brief.md" in text
    assert len(re.findall(r"^##\s+", text, re.M)) >= 4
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
