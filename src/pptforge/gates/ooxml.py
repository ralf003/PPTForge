"""OOXML 包结构校验：zip 完整性、XML 良构、关系目标与幻灯片映射。

这是纯 Python 的结构层校验（不替代 Microsoft Open XML SDK schema 校验），
用于捕获文件无法被 PowerPoint 正常打开/修复的常见包级问题。输出 GateReport。
"""

from __future__ import annotations

import posixpath
import re
import zipfile
from pathlib import Path
from urllib.parse import unquote
from xml.etree import ElementTree as ET

from pptforge.gates.checks import GateReport

_REQUIRED_PARTS = ("[Content_Types].xml", "_rels/.rels", "ppt/presentation.xml")

# 包安全边界：防御解压炸弹、异常成员路径与超大 XML
MAX_ZIP_MEMBERS = 10_000
MAX_MEMBER_UNCOMPRESSED = 50 * 1024 * 1024
MAX_TOTAL_UNCOMPRESSED = 200 * 1024 * 1024
MAX_XML_BYTES = 10 * 1024 * 1024

_DRIVE_RE = re.compile(r"^[A-Za-z]:")


def _issue(code: str, target: str, message: str, fix: str) -> str:
    return f"[{code}] {target}: {message}（修复：{fix}）"


def _unsafe_member_reason(name: str) -> str | None:
    """返回不安全的 zip 成员名原因；安全返回 None。"""
    if not name:
        return "空成员名"
    if name.startswith("/") or name.startswith("\\"):
        return "绝对路径"
    if _DRIVE_RE.match(name):
        return "盘符路径"
    if "\\" in name:
        return "反斜杠路径"
    if ".." in name.split("/"):
        return "路径遍历 .."
    return None


def _read_bounded(zf: zipfile.ZipFile, info: zipfile.ZipInfo, limit: int) -> bytes | None:
    """有界读取成员内容；实际解压超过 limit 返回 None（防头信息谎报大小）。"""
    chunks: list[bytes] = []
    total = 0
    with zf.open(info, "r") as fh:
        while True:
            chunk = fh.read(65536)
            if not chunk:
                break
            total += len(chunk)
            if total > limit:
                return None
            chunks.append(chunk)
    return b"".join(chunks)


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _rels_source_dir(rels_name: str) -> str:
    """由 rels 部件路径推导源部件所在目录。"""
    if rels_name == "_rels/.rels":
        return ""
    # foo/_rels/bar.xml.rels -> foo
    directory = posixpath.dirname(posixpath.dirname(rels_name))
    return directory


def _resolve_target(source_dir: str, target: str) -> str:
    # OPC relationship targets are URI references: decode percent-encoding and
    # ignore fragments before resolving to a ZIP member name.
    clean = unquote(target.split("#", 1)[0])
    if clean.startswith("/"):
        return posixpath.normpath(clean.lstrip("/"))
    joined = posixpath.join(source_dir, clean) if source_dir else clean
    return posixpath.normpath(joined)


def validate_pptx_package(
    path: Path | str, *, require_slides: bool = True
) -> GateReport:
    """校验 PPTX 包结构并返回 GateReport（失败项为 OOXML* 规则码）。

    ``require_slides=False`` 仅放宽“presentation.xml 必须声明至少一页幻灯片”
    这一条，供只继承主题/母版/版式的模板包预检使用（零页模板也可合法）；
    其余包安全与关系完整性检查保持不变。
    """
    p = Path(path)
    issues: list[str] = []
    try:
        zf = zipfile.ZipFile(p)
    except (OSError, zipfile.BadZipFile) as exc:
        issues.append(
            _issue(
                "OOXML001",
                "package",
                f"无法打开 PPTX 包：{exc}",
                "重新生成 PPTX 并检查写入路径",
            )
        )
        return GateReport(issues)

    with zf:
        infos = zf.infolist()
        names = {info.filename for info in infos}
        if len(infos) > MAX_ZIP_MEMBERS:
            issues.append(
                _issue(
                    "OOXML008",
                    "package",
                    f"压缩包成员数 {len(infos)} 超过安全上限 {MAX_ZIP_MEMBERS}",
                    "重新生成 PPTX，拒绝异常膨胀的压缩包",
                )
            )
            return GateReport(issues)

        seen_members: set[str] = set()
        for info in infos:
            if info.filename in seen_members:
                issues.append(
                    _issue(
                        "OOXML008",
                        info.filename,
                        f"压缩包存在重复成员名：{info.filename!r}",
                        "移除重复 ZIP 成员，避免读取与校验解析到不同副本",
                    )
                )
            seen_members.add(info.filename)
            reason = _unsafe_member_reason(info.filename)
            if reason is not None:
                issues.append(
                    _issue(
                        "OOXML009",
                        info.filename,
                        f"压缩包成员路径非法（{reason}）：{info.filename!r}",
                        "移除非法/越界成员名，只允许包内相对路径",
                    )
                )

        total_uncompressed = sum(max(0, info.file_size) for info in infos)
        if total_uncompressed > MAX_TOTAL_UNCOMPRESSED:
            issues.append(
                _issue(
                    "OOXML008",
                    "package",
                    f"压缩包解压总大小 {total_uncompressed} 字节超过安全上限 "
                    f"{MAX_TOTAL_UNCOMPRESSED}",
                    "重新生成或拒绝可疑压缩包（解压炸弹防护）",
                )
            )
            return GateReport(issues)

        oversized: set[str] = set()
        for info in infos:
            if info.file_size > MAX_MEMBER_UNCOMPRESSED:
                oversized.add(info.filename)
                issues.append(
                    _issue(
                        "OOXML008",
                        info.filename,
                        f"压缩包成员过大：{info.filename} 声明 {info.file_size} 字节"
                        f"超过安全上限 {MAX_MEMBER_UNCOMPRESSED}",
                        "移除或压缩超大成员，拒绝解压炸弹",
                    )
                )

        for part in _REQUIRED_PARTS:
            if part not in names:
                issues.append(
                    _issue(
                        "OOXML002",
                        part,
                        f"PPTX 缺少必需部件：{part}",
                        "使用完整渲染/保存流程重新生成文件",
                    )
                )

        # 所有 XML/rels 部件必须良构，且受大小上限保护
        parsed: dict[str, ET.Element] = {}
        for info in sorted(infos, key=lambda i: i.filename):
            name = info.filename
            if not (name.endswith(".xml") or name.endswith(".rels")):
                continue
            if name in oversized:
                continue
            if info.file_size > MAX_XML_BYTES:
                issues.append(
                    _issue(
                        "OOXML008",
                        name,
                        f"XML 部件声明大小 {info.file_size} 字节超过上限 {MAX_XML_BYTES}：{name}",
                        "精简/拆分部件，避免超大 XML 资源消耗",
                    )
                )
                continue
            try:
                data = _read_bounded(zf, info, MAX_XML_BYTES)
                if data is None:
                    issues.append(
                        _issue(
                            "OOXML008",
                            name,
                            f"XML 部件实际解压大小超过上限 {MAX_XML_BYTES}：{name}",
                            "拒绝异常压缩头部或超大 XML 部件",
                        )
                    )
                    continue
                if re.search(rb"<!\s*(?:DOCTYPE|ENTITY)", data, flags=re.IGNORECASE):
                    issues.append(
                        _issue(
                            "OOXML008",
                            name,
                            f"XML 部件包含 DTD/ENTITY 声明，拒绝实体扩展风险：{name}",
                            "移除 DTD/ENTITY 声明，使用纯元素与属性表达内容",
                        )
                    )
                    continue
                parsed[name] = ET.fromstring(data)
            except (ET.ParseError, OSError, zipfile.BadZipFile, RuntimeError) as exc:
                issues.append(
                    _issue(
                        "OOXML003",
                        name,
                        f"XML 部件解析失败：{name}：{exc}",
                        "修复生成该部件的 XML 序列化逻辑",
                    )
                )

        # 关系目标存在性
        for name, root in parsed.items():
            if not name.endswith(".rels"):
                continue
            source_dir = _rels_source_dir(name)
            rel_ids: set[str] = set()
            for rel in root:
                if _local(rel.tag) != "Relationship":
                    continue
                rid = rel.get("Id")
                if rid:
                    if rid in rel_ids:
                        issues.append(
                            _issue(
                                "OOXML007",
                                name,
                                f"关系 Id 重复：{name} -> {rid}",
                                "确保关系 Id 在单个 rels 部件内唯一",
                            )
                        )
                    rel_ids.add(rid)
                if rel.get("TargetMode") == "External":
                    continue
                target = rel.get("Target")
                if not target:
                    continue
                resolved = _resolve_target(source_dir, target)
                if resolved not in names:
                    issues.append(
                        _issue(
                            "OOXML004",
                            name,
                            f"关系目标缺失：{name} -> {resolved}",
                            "移除悬空关系或补齐目标部件",
                        )
                    )

        # presentation.xml 的 slide 列表与 presentation rels 对应
        pres = parsed.get("ppt/presentation.xml")
        pres_rels = parsed.get("ppt/_rels/presentation.xml.rels")
        if pres is not None and pres_rels is not None:
            rel_map: dict[str, str] = {}
            for rel in pres_rels:
                if _local(rel.tag) == "Relationship" and rel.get("Id") and rel.get("Target"):
                    rel_map[rel.get("Id", "")] = _resolve_target(
                        "ppt", rel.get("Target", "")
                    )
            slide_ids: list[str] = []
            for el in pres.iter():
                if _local(el.tag) == "sldId":
                    rid = None
                    for key, value in el.attrib.items():
                        if _local(key) == "id" and key != "id":
                            rid = value
                    if rid:
                        slide_ids.append(rid)
            if not slide_ids and require_slides:
                issues.append(
                    _issue(
                        "OOXML006",
                        "ppt/presentation.xml",
                        "presentation.xml 未声明任何幻灯片",
                        "检查幻灯片写入流程",
                    )
                )
            for rid in slide_ids:
                if rid not in rel_map:
                    issues.append(
                        _issue(
                            "OOXML006",
                            "ppt/presentation.xml",
                            f"幻灯片关系缺失：{rid} 未在 presentation.xml.rels 中定义",
                            "补齐 presentation.xml.rels 的幻灯片关系",
                        )
                    )
            declared_slide_parts = {
                n for n in names if n.startswith("ppt/slides/slide") and n.endswith(".xml")
            }
            mapped_parts = {v for v in rel_map.values() if v in declared_slide_parts}
            if len(declared_slide_parts) != len(mapped_parts):
                issues.append(
                    _issue(
                        "OOXML006",
                        "ppt/slides",
                        f"幻灯片部件数与 presentation 映射不一致："
                        f"{len(declared_slide_parts)} 个部件，映射 {len(mapped_parts)} 个",
                        "确保每个 slide 部件都在 presentation rels 中引用且无孤立部件",
                    )
                )
    return GateReport(issues)
