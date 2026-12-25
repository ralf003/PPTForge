"""设计评审渲染：PPTX → 逐页 PNG + 带页码标签的 contact sheet。

复用 ``pptforge.engine.preview.preview_pptx`` 的 LibreOffice → PDF → pdftoppm
真实渲染链路；渲染在临时工作目录完成，成功后原子落入受控输出目录：

- 不修改源 PPTX（源文件只读）；
- 输出目录拒绝符号链接/文件，并拒绝包含源 PPTX 的目录树；
- 逐页 PNG 使用确定性命名 ``slide-<实际页码>.png``，contact sheet 为
  ``contact-sheet.png``（Pillow 合成，带页边距与 ``P<页码>`` 标签）；
- 支持单页或全稿选择、110/150 等 DPI 配置；
- soffice/pdftoppm 不可用或转换失败时显式抛 ``PreviewUnavailableError``，
  不静默跳过、不假成功；
- ``RenderResult.summary()`` 只含相对 basename，不输出绝对路径。
"""

from __future__ import annotations

import math
import os
import re
import shutil
import tempfile
from collections.abc import Sequence
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation

from pptforge.design.errors import DesignInputError
from pptforge.design.validation import redact_report_text
from pptforge.engine.preview import PreviewUnavailableError, preview_pptx

DEFAULT_DPI = 110
COMMON_DPI = (110, 150)
MIN_DPI = 72
MAX_DPI = 300

CONTACT_SHEET_NAME = "contact-sheet.png"
DEFAULT_MARGIN = 24
DEFAULT_GAP = 16
DEFAULT_LABEL_HEIGHT = 28
DEFAULT_CELL_WIDTH = 480
DEFAULT_CELL_HEIGHT = 270
DEFAULT_MAX_COLUMNS = 3

_SHEET_BACKGROUND = (244, 246, 250)
_CELL_BACKGROUND = (255, 255, 255)
_CELL_BORDER = (203, 213, 225)
_LABEL_COLOR = (15, 23, 42)


@dataclass(frozen=True)
class RenderResult:
    """一次渲染的确定性结果（路径仅供调用方内部使用，报告只取 summary）。"""

    source: Path
    out_dir: Path
    dpi: int
    slide_count: int
    pages: tuple[int, ...]
    pngs: tuple[Path, ...]
    contact_sheet: Path | None

    @property
    def files(self) -> tuple[str, ...]:
        return tuple(path.name for path in self.pngs)

    def summary(self) -> dict[str, Any]:
        """返回不含绝对路径的报告摘要（contact sheet 为 basename）。"""
        return {
            "dpi": self.dpi,
            "slide_count": self.slide_count,
            "pages": list(self.pages),
            "files": [path.name for path in self.pngs],
            "contact_sheet": (
                None if self.contact_sheet is None else self.contact_sheet.name
            ),
        }


def validate_dpi(dpi: int) -> int:
    if isinstance(dpi, bool) or not isinstance(dpi, int):
        raise DesignInputError("DPI 必须是整数", code="render_invalid_dpi")
    if dpi < MIN_DPI or dpi > MAX_DPI:
        raise DesignInputError(
            f"DPI 必须在 {MIN_DPI}..{MAX_DPI} 之间（常用 110/150）",
            code="render_invalid_dpi",
        )
    return dpi


_validate_dpi = validate_dpi


def _normalize_pages(pages: Sequence[int] | int | None, slide_count: int) -> tuple[int, ...]:
    if pages is None:
        return tuple(range(1, slide_count + 1))
    raw: list[Any]
    if isinstance(pages, bool):
        raise DesignInputError("页码必须是正整数或整数序列", code="render_invalid_pages")
    if isinstance(pages, int):
        raw = [pages]
    elif isinstance(pages, Sequence) and not isinstance(pages, (str, bytes, bytearray)):
        raw = list(pages)
    else:
        raise DesignInputError("页码必须是正整数或整数序列", code="render_invalid_pages")
    if not raw:
        raise DesignInputError("至少需要选择一页", code="render_invalid_pages")
    selected: list[int] = []
    for item in raw:
        if isinstance(item, bool) or not isinstance(item, int):
            raise DesignInputError("页码必须是整数", code="render_invalid_pages")
        if item < 1 or item > slide_count:
            raise DesignInputError(
                f"页码 {item} 超出幻灯片范围 1..{slide_count}",
                code="render_page_out_of_range",
            )
        if item in selected:
            raise DesignInputError(
                f"页码 {item} 重复", code="render_invalid_pages"
            )
        selected.append(item)
    return tuple(sorted(selected))


def _slide_count(source: Path) -> int:
    if not source.is_file():
        raise PreviewUnavailableError("PPTX 不存在")
    try:
        prs = Presentation(str(source))
    except Exception as exc:
        raise PreviewUnavailableError(
            "无法解析 PPTX 文件（损坏或非 PPTX）"
        ) from exc
    count = len(prs.slides)
    if count == 0:
        raise PreviewUnavailableError("PPTX 不包含任何幻灯片")
    return count


def _validate_out_dir(source: Path, out_dir: Path) -> None:
    if out_dir.is_symlink():
        raise DesignInputError(
            "渲染输出目录不能是符号链接", code="render_output_invalid"
        )
    if out_dir.exists() and not out_dir.is_dir():
        raise DesignInputError(
            "渲染输出路径不是目录", code="render_output_invalid"
        )
    source_resolved = source.resolve()
    out_resolved = out_dir.resolve()
    if source_resolved == out_resolved or source_resolved.is_relative_to(out_resolved):
        raise DesignInputError(
            "渲染输出目录不能包含源 PPTX（源文件只读）",
            code="render_output_invalid",
        )


def _safe_preview(source: Path, work_dir: Path, dpi: int) -> list[Path]:
    try:
        pngs = preview_pptx(source, work_dir, dpi=dpi)
    except PreviewUnavailableError as exc:
        raise PreviewUnavailableError(redact_report_text(str(exc))) from None
    except Exception as exc:  # 渲染工具异常统一转显式不可用，不假成功
        raise PreviewUnavailableError(
            redact_report_text(f"渲染预览失败：{exc}")
        ) from None
    return list(pngs)


def _map_rendered_pages(rendered: Sequence[str | Path], slide_count: int) -> dict[int, Path]:
    mapping: dict[int, Path] = {}
    for item in rendered:
        path = Path(item)
        match = re.search(r"(\d+)$", path.stem)
        if match is None:
            raise PreviewUnavailableError("无法从渲染文件名解析页码")
        page_no = int(match.group(1))
        if page_no < 1:
            raise PreviewUnavailableError("渲染输出包含非法页码")
        if page_no in mapping:
            raise PreviewUnavailableError(f"渲染输出包含重复页码：{page_no}")
        mapping[page_no] = path
    expected = set(range(1, slide_count + 1))
    missing = sorted(expected - set(mapping))
    if missing:
        raise PreviewUnavailableError(
            "渲染输出缺少页码：" + ", ".join(str(page) for page in missing)
        )
    extra = sorted(set(mapping) - expected)
    if extra:
        raise PreviewUnavailableError(
            "渲染输出包含越界页码：" + ", ".join(str(page) for page in extra)
        )
    return mapping


def _load_font() -> Any:
    try:
        return ImageFont.load_default(size=18)
    except TypeError:  # pragma: no cover - 兼容旧 Pillow
        return ImageFont.load_default()


def make_contact_sheet(
    images: Sequence[str | Path],
    out_path: str | Path,
    *,
    labels: Sequence[str] | None = None,
    columns: int | None = None,
    margin: int = DEFAULT_MARGIN,
    gap: int = DEFAULT_GAP,
    label_height: int = DEFAULT_LABEL_HEIGHT,
    cell_width: int = DEFAULT_CELL_WIDTH,
    cell_height: int = DEFAULT_CELL_HEIGHT,
    background: tuple[int, int, int] = _SHEET_BACKGROUND,
) -> Path:
    """用 Pillow 合成带页码/边距标签的确定性 contact sheet。"""
    items = [Path(item) for item in images]
    if not items:
        raise DesignInputError("contact sheet 至少需要一张渲染图", code="render_no_images")
    if labels is not None and len(labels) != len(items):
        raise DesignInputError(
            "contact sheet 标签数量与图片数量不一致", code="render_invalid_labels"
        )
    if margin < 0 or gap < 0 or label_height < 0:
        raise DesignInputError("contact sheet 边距/间距不得为负", code="render_invalid_layout")
    if cell_width <= 0 or cell_height <= 0:
        raise DesignInputError("contact sheet 单元格尺寸必须为正", code="render_invalid_layout")
    count = len(items)
    resolved_columns = min(DEFAULT_MAX_COLUMNS, count) if columns is None else columns
    if resolved_columns < 1:
        raise DesignInputError("contact sheet 列数必须 >= 1", code="render_invalid_layout")
    rows = math.ceil(count / resolved_columns)
    sheet_width = margin * 2 + resolved_columns * cell_width + (resolved_columns - 1) * gap
    sheet_height = margin * 2 + rows * (cell_height + label_height) + (rows - 1) * gap
    sheet = Image.new("RGB", (sheet_width, sheet_height), background)
    draw = ImageDraw.Draw(sheet)
    font = _load_font()

    for idx, image_path in enumerate(items):
        if not image_path.is_file():
            raise DesignInputError(
                f"第 {idx + 1} 张渲染图不存在", code="render_missing_image"
            )
        try:
            with Image.open(image_path) as raw:
                thumb = raw.convert("RGB")
                thumb.thumbnail((cell_width, cell_height), Image.Resampling.LANCZOS)
        except Exception as exc:
            raise DesignInputError(
                f"第 {idx + 1} 张渲染图无法解析", code="render_invalid_image"
            ) from exc
        row, col = divmod(idx, resolved_columns)
        cell_x = margin + col * (cell_width + gap)
        cell_y = margin + row * (cell_height + label_height + gap)
        label = f"P{idx + 1}" if labels is None else str(labels[idx])
        draw.text(
            (cell_x + 2, cell_y + max(0, (label_height - 18) // 2)),
            label,
            fill=_LABEL_COLOR,
            font=font,
        )
        image_top = cell_y + label_height
        draw.rectangle(
            [cell_x, image_top, cell_x + cell_width, image_top + cell_height],
            fill=_CELL_BACKGROUND,
            outline=_CELL_BORDER,
            width=1,
        )
        offset_x = cell_x + (cell_width - thumb.width) // 2
        offset_y = image_top + (cell_height - thumb.height) // 2
        sheet.paste(thumb, (offset_x, offset_y))

    target = Path(out_path)
    if target.exists() and target.is_dir():
        raise DesignInputError(
            "contact sheet 输出路径是目录", code="render_output_invalid"
        )
    try:
        target.parent.mkdir(parents=True, exist_ok=True)
        fd, tmp_name = tempfile.mkstemp(
            prefix=f".{target.name}.", suffix=".tmp", dir=str(target.parent)
        )
        os.close(fd)
        try:
            sheet.save(tmp_name, format="PNG")
            os.chmod(tmp_name, 0o644)
            os.replace(tmp_name, target)
        except BaseException:
            try:
                os.unlink(tmp_name)
            except OSError:
                pass
            raise
    except OSError as exc:
        raise DesignInputError(
            f"无法写入 contact sheet：{redact_report_text(str(exc))}",
            code="render_output_error",
        ) from exc
    return target


# 兼容常见命名
build_contact_sheet = make_contact_sheet
create_contact_sheet = make_contact_sheet


def _commit_render_files(
    out_dir: Path,
    staged: dict[str, Path],
    *,
    prune_patterns: Sequence[str],
) -> None:
    """原子提交渲染产物：备份旧受管文件，失败回滚并清理。"""
    created_dir = not out_dir.exists()
    placed: list[Path] = []
    backups: list[tuple[Path, Path]] = []
    backup_root: Path | None = None
    try:
        out_dir.mkdir(parents=True, exist_ok=True)
        backup_root = Path(
            tempfile.mkdtemp(prefix=".render-backup-", dir=str(out_dir.parent))
        )
        targets: dict[str, Path] = {
            name: out_dir / name for name in staged
        }
        # 收集旧受管文件（包括本次不在输出集合里的 stale 页/contact sheet）
        managed: dict[str, Path] = {}
        for pattern in prune_patterns:
            for path in sorted(out_dir.glob(pattern)):
                if path.name in targets:
                    continue
                if path.is_symlink() or path.is_file():
                    managed[path.name] = path
        for name, target in targets.items():
            if target.is_dir() and not target.is_symlink():
                raise DesignInputError(
                    f"渲染输出目标被目录占用：{name}", code="render_output_invalid"
                )
            if target.exists() or target.is_symlink():
                bak = backup_root / name
                os.replace(target, bak)
                backups.append((target, bak))
        for name, source in staged.items():
            target = targets[name]
            os.replace(source, target)
            placed.append(target)
        for name, target in managed.items():
            bak = backup_root / name
            os.replace(target, bak)
            backups.append((target, bak))
    except BaseException:
        for target in reversed(placed):
            try:
                if target.is_symlink() or target.is_file():
                    target.unlink()
            except OSError:
                pass
        for target, bak in reversed(backups):
            try:
                if bak.exists() or bak.is_symlink():
                    os.replace(bak, target)
            except OSError:
                pass
        if created_dir:
            try:
                out_dir.rmdir()
            except OSError:
                pass
        raise
    finally:
        if backup_root is not None:
            shutil.rmtree(backup_root, ignore_errors=True)


def render_deck(
    pptx: str | Path,
    out_dir: str | Path | None = None,
    *,
    dpi: int = DEFAULT_DPI,
    pages: Sequence[int] | int | None = None,
    page: int | None = None,
    contact_sheet: bool = True,
) -> RenderResult:
    """把 PPTX 渲染为逐页 PNG（可选择单页/全稿）并生成 contact sheet。

    缺少 soffice/pdftoppm 或转换失败时抛 ``PreviewUnavailableError``；参数字/
    输出目录非法时抛 ``DesignInputError``（``ValueError`` 子类）。源 PPTX 只读。
    """
    source = Path(pptx)
    slide_count = _slide_count(source)
    resolved_dpi = _validate_dpi(dpi)
    if page is not None:
        if pages is not None:
            raise DesignInputError("page 与 pages 不能同时指定", code="render_invalid_pages")
        pages = page
    selected_pages = _normalize_pages(pages, slide_count)

    default_out_dir = out_dir is None
    if out_dir is None:
        out_path = Path(tempfile.mkdtemp(prefix="pptforge-render-"))
    else:
        out_path = Path(out_dir)
    _validate_out_dir(source, out_path)

    work_dir = Path(tempfile.mkdtemp(prefix="pptforge-render-work-"))
    stage_parent = out_path.parent
    stage_dir: Path | None = None
    try:
        rendered = _safe_preview(source, work_dir, resolved_dpi)
        rendered_by_page = _map_rendered_pages(rendered, slide_count)
        stage_parent.mkdir(parents=True, exist_ok=True)
        stage_dir = Path(
            tempfile.mkdtemp(prefix=".render-stage-", dir=str(stage_parent))
        )
        staged: dict[str, Path] = {}
        selected_images: list[Path] = []
        for page_no in selected_pages:
            source_png = rendered_by_page[page_no]
            name = f"slide-{page_no}.png"
            destination = stage_dir / name
            shutil.copyfile(source_png, destination)
            staged[name] = destination
            selected_images.append(source_png)
        sheet_path: Path | None = None
        if contact_sheet:
            sheet_path = make_contact_sheet(
                selected_images,
                stage_dir / CONTACT_SHEET_NAME,
                labels=[f"P{page_no}" for page_no in selected_pages],
            )
            staged[CONTACT_SHEET_NAME] = sheet_path
        try:
            _commit_render_files(
                out_path,
                staged,
                prune_patterns=("slide-*.png", CONTACT_SHEET_NAME),
            )
        except DesignInputError:
            raise
        except OSError as exc:
            raise DesignInputError(
                f"无法写入渲染输出：{redact_report_text(str(exc))}",
                code="render_output_error",
            ) from exc
        final_pngs = tuple(out_path / f"slide-{page_no}.png" for page_no in selected_pages)
        final_sheet = out_path / CONTACT_SHEET_NAME if contact_sheet else None
        return RenderResult(
            source=source,
            out_dir=out_path,
            dpi=resolved_dpi,
            slide_count=slide_count,
            pages=selected_pages,
            pngs=final_pngs,
            contact_sheet=final_sheet,
        )
    except Exception:
        if default_out_dir and out_path.exists():
            shutil.rmtree(out_path, ignore_errors=True)
        raise
    finally:
        shutil.rmtree(work_dir, ignore_errors=True)
        if stage_dir is not None:
            shutil.rmtree(stage_dir, ignore_errors=True)


# 兼容别名
render_pptx = render_deck


__all__ = [
    "COMMON_DPI",
    "CONTACT_SHEET_NAME",
    "DEFAULT_DPI",
    "MAX_DPI",
    "MIN_DPI",
    "PreviewUnavailableError",
    "RenderResult",
    "build_contact_sheet",
    "create_contact_sheet",
    "make_contact_sheet",
    "render_deck",
    "render_pptx",
    "validate_dpi",
]
