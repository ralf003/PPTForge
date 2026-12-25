"""VLM 视觉评审 adapter：OpenAI-compatible multimodal Chat Completions。

职责边界：

- 实现 ``VisualCritic`` 协议，可单独或放进 ``CompositeCritic([HeuristicCritic(), ...])``；
- 输入逐页渲染 PNG（``ReviewRequest.render_paths`` 或构造时 ``images``），压缩为
  JPEG data URL 随 rubric/禁用清单/评分锚点一起发送；没有渲染图显式失败；
- 只接受严格校验的 JSON 对象响应：复用 ``ReplayVisualCritic`` 的评审契约校验
  （schema_version/status/critic/confidence/7 维分数/8 字段 findings/规则目录/
  input_sha256 绑定），禁止未校验自由文本直接通过；
- 环境变量配置：``PPTFORGE_VISION_BASE_URL`` / ``PPTFORGE_VISION_API_KEY`` /
  ``PPTFORGE_VISION_MODEL``；仅当显式 ``PPTFORGE_VISION_REUSE_LLM=1``（或
  ``reuse_llm_env=True``）才复用 ``PPTFORGE_LLM_*``，默认不默认发网络；
- 支持超时/重试/响应大小限制；API key 与端点不写进日志/报告/异常；
- HTTP 错误/超时/非法 JSON/缺字段/未知规则严格抛 ``CriticError``，不伪造 pass。
"""

from __future__ import annotations

import base64
import hashlib
import io
import json
import os
import re
import socket
import time
import urllib.error
import urllib.parse
import urllib.request
from collections.abc import Callable, Mapping, Sequence
from pathlib import Path
from typing import Any, NoReturn, Protocol

from PIL import Image

from pptforge.design.critics import ReplayVisualCritic, VisualCritic
from pptforge.design.errors import CriticError, ReplayError
from pptforge.design.models import (
    DIMENSIONS,
    REPLAY_SCHEMA_VERSION,
    BackendInfo,
    CriticResult,
    DesignProfile,
    ReviewFinding,
    ReviewRequest,
)
from pptforge.design.rules import RULE_CATALOG
from pptforge.design.validation import redact_report_text

VLM_CRITIC_VERSION = "1.0.0"
VLM_PROMPT_VERSION = "vlm-rubric-v1"
DEFAULT_TIMEOUT = 60.0
DEFAULT_MAX_RETRIES = 2
DEFAULT_RETRY_BACKOFF = 0.2
DEFAULT_MAX_RESPONSE_BYTES = 2_000_000
DEFAULT_MAX_REQUEST_BYTES = 20_000_000
DEFAULT_IMAGE_MAX_SIDE = 1280
DEFAULT_IMAGE_QUALITY = 80
DEFAULT_MAX_IMAGE_BYTES = 2_000_000
DEFAULT_MAX_TOKENS = 2048

_FENCE_RE = re.compile(r"^```(?:json)?\s*(.*?)\s*```$", re.DOTALL | re.IGNORECASE)
_SENSITIVE_KEY_RE = re.compile(
    r"(?i)(token|secret|password|passwd|api[_-]?key|authorization|credential|bearer)"
)
_TRUTHY = frozenset({"1", "true", "yes", "on"})
_VLM_RULE_IDS = tuple(
    rule_id
    for rule_id in sorted(RULE_CATALOG)
    if rule_id.startswith("VIS") or rule_id.startswith("SLOP")
)


class VLMTransport(Protocol):
    def __call__(
        self,
        url: str,
        headers: dict[str, str],
        body: bytes,
        *,
        timeout: float,
        max_response_bytes: int,
    ) -> tuple[int, bytes]:  # pragma: no cover - 协议声明
        ...


class _TransportFailure(Exception):
    def __init__(self, code: str, message: str, *, retryable: bool) -> None:
        self.code = code
        self.message = message
        self.retryable = retryable
        super().__init__(message)


def _is_number(value: object) -> bool:
    return isinstance(value, (int, float)) and not isinstance(value, bool)


def _validate_int(value: object, name: str, *, minimum: int, maximum: int | None = None) -> int:
    if isinstance(value, bool) or not isinstance(value, int):
        raise ValueError(f"{name} 必须是整数")
    if value < minimum or (maximum is not None and value > maximum):
        bound = f"{minimum}..{maximum}" if maximum is not None else f">={minimum}"
        raise ValueError(f"{name} 必须在 {bound}")
    return value


def _validate_positive_float(value: object, name: str, *, allow_zero: bool = False) -> float:
    if not _is_number(value):
        raise ValueError(f"{name} 必须是数值")
    number = float(value)  # type: ignore[arg-type]
    if number != number or number in (float("inf"), float("-inf")):
        raise ValueError(f"{name} 必须为有限数")
    if number < 0 or (not allow_zero and number == 0):
        raise ValueError(f"{name} 必须{'为非负数' if allow_zero else '大于 0'}")
    return number


def _validate_config(
    *,
    timeout: float,
    max_retries: int,
    retry_backoff: float,
    max_response_bytes: int,
    max_request_bytes: int,
    image_max_side: int,
    image_quality: int,
    max_tokens: int,
    max_image_bytes: int,
) -> None:
    _validate_positive_float(timeout, "timeout")
    _validate_int(max_retries, "max_retries", minimum=0)
    _validate_positive_float(retry_backoff, "retry_backoff", allow_zero=True)
    _validate_int(max_response_bytes, "max_response_bytes", minimum=1)
    _validate_int(max_request_bytes, "max_request_bytes", minimum=1)
    _validate_int(image_max_side, "image_max_side", minimum=64)
    _validate_int(image_quality, "image_quality", minimum=1, maximum=95)
    _validate_int(max_tokens, "max_tokens", minimum=1)
    _validate_int(max_image_bytes, "max_image_bytes", minimum=1024)


def _looks_local(url: str) -> bool:
    try:
        host = (urllib.parse.urlsplit(url).hostname or "").lower()
    except ValueError:
        return False
    return host in ("localhost", "127.0.0.1", "::1")


class _NoRedirectHandler(urllib.request.HTTPRedirectHandler):
    @staticmethod
    def _reject(code: int) -> NoReturn:
        raise _TransportFailure(
            "vlm_http_error",
            f"VLM 服务返回重定向（redirect）HTTP {code}，已拒绝跟随以保护 Authorization",
            retryable=False,
        )

    def redirect_request(
        self,
        req: Any,
        fp: Any,
        code: int,
        msg: Any,
        headers: Any,
        newurl: Any,
    ) -> Any:
        self._reject(code)

    def http_error_301(
        self, req: Any, fp: Any, code: int, msg: Any, headers: Any
    ) -> Any:
        self._reject(code)

    http_error_302 = http_error_301
    http_error_303 = http_error_301
    http_error_307 = http_error_301
    http_error_308 = http_error_301


def _default_transport(
    url: str,
    headers: dict[str, str],
    body: bytes,
    *,
    timeout: float,
    max_response_bytes: int,
) -> tuple[int, bytes]:
    request = urllib.request.Request(url, data=body, headers=headers, method="POST")
    opener = urllib.request.build_opener(_NoRedirectHandler())
    try:
        with opener.open(request, timeout=timeout) as response:
            data = response.read(max_response_bytes + 1)
            if len(data) > max_response_bytes:
                raise _TransportFailure(
                    "vlm_response_too_large",
                    f"VLM 响应超过大小上限 {max_response_bytes} 字节",
                    retryable=False,
                )
            return int(response.status), data
    except _TransportFailure:
        raise
    except urllib.error.HTTPError as exc:
        try:
            raw = exc.read(min(max_response_bytes, 65536) + 1)
        except Exception:
            raw = b""
        if len(raw) > min(max_response_bytes, 65536):
            raw = raw[: min(max_response_bytes, 65536)]
        return int(exc.code), raw
    except TimeoutError as exc:
        raise _TransportFailure(
            "vlm_timeout", "VLM 请求超时", retryable=True
        ) from exc
    except urllib.error.URLError as exc:
        reason = exc.reason
        if isinstance(reason, (TimeoutError, socket.timeout)):
            raise _TransportFailure(
                "vlm_timeout", "VLM 请求超时", retryable=True
            ) from exc
        raise _TransportFailure(
            "vlm_network_error", "VLM 网络请求失败", retryable=True
        ) from exc
    except OSError as exc:
        raise _TransportFailure(
            "vlm_network_error", "VLM 网络请求失败", retryable=True
        ) from exc


def _extract_message_content(response_obj: Any) -> str:
    if not isinstance(response_obj, Mapping):
        raise CriticError("vlm_invalid_json", "VLM HTTP 响应顶层必须是 JSON 对象")
    choices = response_obj.get("choices")
    if not isinstance(choices, list) or not choices:
        raise CriticError("vlm_missing_field", "VLM 响应缺少 choices")
    first = choices[0]
    if not isinstance(first, Mapping):
        raise CriticError("vlm_invalid_response", "VLM 响应 choices[0] 必须是对象")
    finish_reason = first.get("finish_reason")
    if finish_reason == "length":
        raise CriticError("vlm_truncated", "VLM 响应因长度被截断，拒绝形成完整评审")
    message = first.get("message")
    if not isinstance(message, Mapping):
        raise CriticError("vlm_missing_field", "VLM 响应缺少 choices[0].message")
    content = message.get("content")
    if isinstance(content, list):
        parts: list[str] = []
        for item in content:
            if isinstance(item, Mapping):
                text = item.get("text")
                if isinstance(text, str):
                    parts.append(text)
            elif isinstance(item, str):
                parts.append(item)
        content_text = "".join(parts)
    elif isinstance(content, str):
        content_text = content
    else:
        raise CriticError(
            "vlm_missing_field", "VLM 响应缺少 choices[0].message.content"
        )
    if not content_text.strip():
        raise CriticError("vlm_missing_field", "VLM 响应 content 为空")
    return content_text


def _parse_content_json(content: str) -> dict[str, Any]:
    text = content.strip()
    fenced = _FENCE_RE.match(text)
    if fenced is not None:
        text = fenced.group(1).strip()
    try:
        parsed = json.loads(text)
    except (json.JSONDecodeError, ValueError) as exc:
        raise CriticError(
            "vlm_invalid_json", "VLM 响应 content 不是合法 JSON 对象"
        ) from exc
    if not isinstance(parsed, dict):
        raise CriticError("vlm_invalid_json", "VLM 响应 content 顶层必须是 JSON 对象")
    return parsed


def _normalize_review_payload(payload: dict[str, Any]) -> dict[str, Any]:
    normalized = dict(payload)
    status = normalized.get("status")
    error_obj = normalized.get("error")
    if normalized.get("timed_out") is True or status == "timeout":
        raise CriticError("vlm_timeout", "VLM 响应状态标记为超时")
    if status == "truncated" or normalized.get("truncated") is True:
        raise CriticError("vlm_truncated", "VLM 响应被截断，拒绝形成完整评审")
    if status == "error" or error_obj not in (None, "", {}):
        hint = ""
        if isinstance(error_obj, Mapping):
            hint = str(error_obj.get("code", "") or error_obj.get("message", ""))
        elif error_obj is not None:
            hint = str(error_obj)
        if "timeout" in hint.lower():
            raise CriticError("vlm_timeout", "VLM 响应错误类型为 timeout")
        raise CriticError(
            "vlm_response_error",
            "VLM 响应标记为错误" + (f"：{hint[:200]}" if hint else ""),
        )
    if normalized.get("error") in (None, "", {}):
        normalized.pop("error", None)
    if normalized.get("input_sha256") in (None, ""):
        normalized.pop("input_sha256", None)
    required_envelope = (
        "schema_version",
        "status",
        "critic",
        "confidence",
        "dimension_scores",
        "findings",
    )
    for key in required_envelope:
        if key not in normalized:
            raise CriticError("vlm_missing_field", f"VLM 响应缺少必填 envelope 字段 {key}")
    schema_version = normalized["schema_version"]
    if isinstance(schema_version, bool) or not isinstance(schema_version, int):
        raise CriticError("vlm_invalid_response", "VLM 响应 schema_version 必须是整数")
    if schema_version != REPLAY_SCHEMA_VERSION:
        raise CriticError(
            "vlm_invalid_response",
            f"不支持的 VLM 响应 schema_version={schema_version}",
        )
    status_value = normalized["status"]
    if not isinstance(status_value, str) or status_value != "ok":
        raise CriticError(
            "vlm_invalid_response", "VLM 响应 status 必须是 'ok'"
        )
    critic_value = normalized["critic"]
    if not isinstance(critic_value, Mapping):
        raise CriticError("vlm_invalid_response", "VLM 响应 critic 必须是对象")
    for critic_key in ("name", "version"):
        if critic_key not in critic_value:
            raise CriticError(
                "vlm_missing_field", f"VLM 响应缺少必填 envelope 字段 critic.{critic_key}"
            )
        if (
            not isinstance(critic_value[critic_key], str)
            or not critic_value[critic_key].strip()
        ):
            raise CriticError(
                "vlm_invalid_response",
                f"VLM 响应 critic.{critic_key} 必须是非空字符串",
            )
    if "kind" in critic_value and (
        not isinstance(critic_value["kind"], str) or not critic_value["kind"].strip()
    ):
        raise CriticError(
            "vlm_invalid_response", "VLM 响应 critic.kind 必须是非空字符串"
        )
    summary = normalized.get("summary")
    if summary is not None and not isinstance(summary, str):
        raise CriticError("vlm_invalid_response", "VLM 响应 summary 必须是字符串")
    if "metadata" in normalized and normalized["metadata"] is not None:
        if not isinstance(normalized["metadata"], Mapping):
            raise CriticError("vlm_invalid_response", "VLM 响应 metadata 必须是对象")
    return normalized


def _encode_page_image(
    path: Path,
    *,
    max_side: int,
    quality: int,
    max_bytes: int,
) -> bytes:
    if not path.is_file():
        raise CriticError("vlm_missing_renders", "VLM 评审所需渲染图不存在")
    try:
        with Image.open(path) as raw:
            image = raw.convert("RGB")
    except Exception as exc:
        raise CriticError(
            "vlm_invalid_render", "VLM 评审所需渲染图无法解析"
        ) from exc
    image.thumbnail((max_side, max_side), Image.Resampling.LANCZOS)
    current = image
    for _ in range(5):
        for attempt_quality in (quality, max(40, quality - 20), 40):
            buffer = io.BytesIO()
            current.save(buffer, format="JPEG", quality=attempt_quality, optimize=True)
            data = buffer.getvalue()
            if len(data) <= max_bytes:
                return data
        next_side = max(64, int(max(current.width, current.height) * 0.75))
        if next_side >= max(current.width, current.height):
            break
        resized = image.copy()
        resized.thumbnail((next_side, next_side), Image.Resampling.LANCZOS)
        current = resized
    raise CriticError(
        "vlm_image_too_large",
        f"单页渲染图压缩后仍超过大小上限 {max_bytes} 字节",
    )


def _profile_prompt(request: ReviewRequest) -> str:
    profile: DesignProfile = request.profile
    lines: list[str] = [
        f"profile_id={profile.profile_id} version={profile.version}",
        f"display_name={profile.display_name}",
        f"description={profile.description}",
        "dimensions=" + ", ".join(item.id for item in profile.dimensions),
        "weights=" + ", ".join(f"{dim}:{profile.weights[dim]}" for dim in DIMENSIONS),
        f"thresholds: pass_score={profile.thresholds.pass_score}, "
        f"min_confidence={profile.thresholds.min_confidence}, "
        f"disagreement_spread={profile.thresholds.disagreement_spread}, "
        f"max_critical={profile.thresholds.max_critical}",
        "rubric/criteria（评分锚点）:",
    ]
    for criterion in profile.criteria:
        anchors = " | ".join(
            f"{anchor.score:g}={anchor.descriptor}" for anchor in criterion.scoring_anchors
        )
        redlines = ",".join(criterion.redline_rule_ids) or "无"
        lines.append(
            f"- [{criterion.dimension}] {criterion.id} {criterion.name}: "
            f"{criterion.description} 正面规则：{criterion.positive_rule}；"
            f"锚点：{anchors}；红线：{redlines}"
        )
    lines.append("positive_rules（正面风格规则）:")
    lines.extend(f"- {rule}" for rule in profile.positive_rules)
    lines.append("ai_slop_banned（禁用清单）:")
    for slop in profile.ai_slop_banned:
        lines.append(
            f"- {slop.rule_id} {slop.name} ({slop.severity}): {slop.description}"
        )
    lines.append("redlines（一票否决红线）:")
    for redline in profile.redlines:
        lines.append(f"- {redline.rule_id} {redline.name}: {redline.description}")
    lines.append(
        "layout_constraints: max_elements_per_page="
        f"{profile.layout_constraints.max_elements_per_page}, "
        f"max_text_chars_per_page={profile.layout_constraints.max_text_chars_per_page}, "
        f"max_title_chars={profile.layout_constraints.max_title_chars}, "
        f"max_same_layout_ratio={profile.layout_constraints.max_same_layout_ratio}, "
        f"allow_rounded_cards={profile.layout_constraints.allow_rounded_cards}, "
        f"allow_title_underline={profile.layout_constraints.allow_title_underline}"
    )
    lines.append(
        "typography_constraints: allowed_fonts="
        f"{', '.join(profile.typography_constraints.allowed_fonts)}, "
        f"min_font_pt={profile.typography_constraints.min_font_pt}, "
        f"min_body_pt={profile.typography_constraints.min_body_pt}, "
        f"min_title_pt={profile.typography_constraints.min_title_pt}"
    )
    lines.append(
        "color_constraints: min_contrast_body="
        f"{profile.color_constraints.min_contrast_body}, "
        f"min_contrast_large={profile.color_constraints.min_contrast_large}, "
        f"max_accent_colors={profile.color_constraints.max_accent_colors}"
    )
    return "\n".join(lines)


def _build_prompts(
    request: ReviewRequest,
    *,
    image_count: int,
    input_sha256: str | None,
) -> tuple[str, str]:
    rule_lines: list[str] = []
    for rule_id in _VLM_RULE_IDS:
        info = RULE_CATALOG[rule_id]
        rule_lines.append(
            f"{rule_id} [{info.dimension}/{info.default_severity}] {info.title}: "
            f"{info.description} 修复：{info.actionable_fix}"
        )
    schema_example = {
        "schema_version": 1,
        "status": "ok",
        "critic": {"name": "vlm_visual", "version": VLM_CRITIC_VERSION, "kind": "vlm"},
        "confidence": 0.85,
        "dimension_scores": {dim: 85 for dim in DIMENSIONS},
        "findings": [
            {
                "severity": "warning",
                "dimension": "layout",
                "rule_id": "VIS002",
                "page": 1,
                "element": "p1-e1",
                "evidence": "客观视觉证据",
                "message": "问题事实",
                "actionable_fix": "可执行修复",
            }
        ],
        "capabilities": ["visual_aesthetics", "visual_craft"],
        "needs_human": False,
        "needs_human_reasons": [],
        "input_sha256": input_sha256 or "",
        "summary": "一句话结论",
        "metadata": {},
    }
    system = "\n".join(
        [
            "你是 PPTForge 的 VLMVisualCritic（多模态视觉设计评审器）。",
            "根据随附逐页渲染图与 profile rubric 评审整套幻灯片，只输出一个 JSON 对象，"
            "不要 Markdown 代码块、解释或前后缀文本。",
            "必须严格符合以下 JSON Schema/字段契约（所有 7 个维度分数必填 0..100，"
            "findings 每项必须含全部 8 个字段）：",
            json.dumps(schema_example, ensure_ascii=False),
            "硬性要求：",
            "1. 必填 envelope 字段（不得省略或更改类型）：schema_version=1、"
            "status='ok'、critic={name,version,kind}（name/version 非空）、"
            "confidence、dimension_scores、findings。",
            "2. 只允许使用下方规则目录中的 rule_id，且 dimension 必须与规则维度一致；"
            "page 为 1-based 页码或 null（deck 级）；severity 仅限 redline/critical/warning/info。",
            "3. 禁止编造未观察到的页面事实；证据不足时设置 needs_human=true 并写明原因。",
            "4. 自由文本中禁止出现绝对路径、内部 URL、API key 或凭据。",
            "5. confidence 为 0..1 有限数；capabilities 至少包含 visual_aesthetics。",
            "6. 不得输出 verdict 字段替代评分；评审结论由确定性聚合器根据分数/findings/红线计算。",
            "7. summary 为可选字符串、metadata 为可选对象；其余未列顶层字段会被忽略，"
            "findings/自由文本禁止包含绝对路径、用户名路径、密钥或 token。",
            f"8. 若提供 input_sha256（{input_sha256 or '未提供'}），原样回写到响应 input_sha256。",
            "",
            "=== Profile rubric ===",
            _profile_prompt(request),
            "",
            "=== 规则目录（仅可引用以下 rule_id） ===",
            *rule_lines,
        ]
    )
    page_lines: list[str] = [
        f"input_sha256={input_sha256 or '未提供'}",
        f"渲染页数={image_count}",
    ]
    structure = request.structure
    if structure is not None and structure.pages:
        page_lines.append("逐页摘要（文字仅用于帮助对齐画面，事实以渲染图为准）:")
        for page in structure.pages:
            texts = [
                redact_report_text(element.text.strip()[:120])
                for element in page.elements
                if element.text and element.text.strip()
            ][:4]
            role = (
                request.roles[page.page - 1]
                if request.roles is not None and page.page - 1 < len(request.roles)
                else (page.role or "")
            )
            page_lines.append(
                f"- 第 {page.page} 页 role={role or 'unknown'}: "
                + (" / ".join(texts) if texts else "（无可见文字）")
            )
    if request.render_features is not None:
        features = []
        for page_feature in request.render_features.pages:
            features.append(
                f"P{page_feature.page}: ink={page_feature.ink_ratio}, "
                f"max_empty={page_feature.max_empty_ratio}, "
                f"empty_page={page_feature.empty_page}, "
                f"excess_whitespace={page_feature.excess_whitespace}"
            )
        page_lines.append("渲染像素特征: " + "; ".join(features))
    contract = request.content_contract
    if contract.protected_fields:
        page_lines.append(
            "受保护字段（不得缺失）："
            + ", ".join(redact_report_text(item) for item in contract.protected_fields)
        )
    if contract.require_notes:
        page_lines.append("要求逐页备注（current deck notes 需人工复核）。")
    page_lines.append(
        f"请按页序查看随附 {image_count} 张逐页渲染图并输出完整 JSON 评审。"
    )
    return system, "\n".join(page_lines)


class VLMVisualCritic(VisualCritic):
    """OpenAI-compatible multimodal VLM 视觉评审器（显式 opt-in，默认不发网络）。"""

    def __init__(
        self,
        *,
        base_url: str | None = None,
        api_key: str | None = None,
        model: str | None = None,
        timeout: float = DEFAULT_TIMEOUT,
        max_retries: int = DEFAULT_MAX_RETRIES,
        retry_backoff: float = DEFAULT_RETRY_BACKOFF,
        max_response_bytes: int = DEFAULT_MAX_RESPONSE_BYTES,
        max_request_bytes: int = DEFAULT_MAX_REQUEST_BYTES,
        image_max_side: int = DEFAULT_IMAGE_MAX_SIDE,
        image_quality: int = DEFAULT_IMAGE_QUALITY,
        max_image_bytes: int = DEFAULT_MAX_IMAGE_BYTES,
        max_tokens: int = DEFAULT_MAX_TOKENS,
        transport: VLMTransport | None = None,
        sleep: Callable[[float], None] | None = None,
        images: Sequence[str | Path] | None = None,
        env: Mapping[str, str] | None = None,
        reuse_llm_env: bool | None = None,
    ) -> None:
        _validate_config(
            timeout=timeout,
            max_retries=max_retries,
            retry_backoff=retry_backoff,
            max_response_bytes=max_response_bytes,
            max_request_bytes=max_request_bytes,
            image_max_side=image_max_side,
            image_quality=image_quality,
            max_tokens=max_tokens,
            max_image_bytes=max_image_bytes,
        )
        source_env = dict(os.environ) if env is None else dict(env)
        if reuse_llm_env is None:
            reuse_llm_env = (
                source_env.get("PPTFORGE_VISION_REUSE_LLM", "").strip().lower()
                in _TRUTHY
            )

        def resolve(explicit: str | None, vision_key: str, llm_key: str) -> str | None:
            if explicit is not None:
                value = explicit.strip()
                return value or None
            value = source_env.get(vision_key, "").strip()
            if value:
                return value
            if reuse_llm_env:
                value = source_env.get(llm_key, "").strip()
                return value or None
            return None

        resolved_base = resolve(
            base_url, "PPTFORGE_VISION_BASE_URL", "PPTFORGE_LLM_BASE_URL"
        )
        resolved_key = resolve(
            api_key, "PPTFORGE_VISION_API_KEY", "PPTFORGE_LLM_API_KEY"
        )
        resolved_model = resolve(
            model, "PPTFORGE_VISION_MODEL", "PPTFORGE_LLM_MODEL"
        )
        missing: list[str] = []
        if not resolved_base:
            missing.append("PPTFORGE_VISION_BASE_URL")
        if not resolved_model:
            missing.append("PPTFORGE_VISION_MODEL")
        if not resolved_key and not (resolved_base and _looks_local(resolved_base)):
            missing.append("PPTFORGE_VISION_API_KEY")
        if missing:
            raise CriticError(
                "vlm_not_configured",
                "VLM 视觉评审未配置：缺少 "
                + "/".join(missing)
                + "（默认不访问网络；如需复用 PPTFORGE_LLM_* 请显式设置 "
                "PPTFORGE_VISION_REUSE_LLM=1）",
            )
        assert resolved_base is not None and resolved_model is not None
        parsed = urllib.parse.urlsplit(resolved_base)
        if parsed.scheme not in ("http", "https") or not parsed.netloc:
            raise CriticError(
                "vlm_not_configured",
                "PPTFORGE_VISION_BASE_URL 必须是 http(s) 端点 URL",
            )
        if parsed.scheme == "http" and not _looks_local(resolved_base):
            raise CriticError(
                "vlm_not_configured",
                "非本机 VLM 端点必须使用 https（拒绝明文 http 以保护 API key）；"
                "仅 127.0.0.1/localhost/::1 允许 http 本地测试",
            )
        if any(ch.isspace() for ch in resolved_base):
            raise CriticError(
                "vlm_not_configured", "PPTFORGE_VISION_BASE_URL 不能包含空白字符"
            )
        self._base_url = resolved_base.rstrip("/")
        self._api_key = resolved_key or ""
        self._model = resolved_model
        self._timeout = float(timeout)
        self._max_retries = max_retries
        self._retry_backoff = float(retry_backoff)
        self._max_response_bytes = max_response_bytes
        self._max_request_bytes = max_request_bytes
        self._image_max_side = image_max_side
        self._image_quality = image_quality
        self._max_image_bytes = max_image_bytes
        self._max_tokens = max_tokens
        self._transport: VLMTransport = transport or _default_transport
        self._sleep = sleep or time.sleep
        self._images: tuple[Path, ...] | None = (
            tuple(Path(item) for item in images) if images is not None else None
        )

    @classmethod
    def from_env(
        cls,
        *,
        env: Mapping[str, str] | None = None,
        reuse_llm_env: bool | None = None,
        **kwargs: Any,
    ) -> VLMVisualCritic:
        return cls(env=env, reuse_llm_env=reuse_llm_env, **kwargs)

    @property
    def name(self) -> str:
        return "vlm_visual"

    def _redact_text(self, text: str) -> str:
        result = text
        if self._api_key:
            result = result.replace(self._api_key, "<redacted-secret>")
        endpoint = self._endpoint()
        if endpoint:
            result = result.replace(endpoint, "<redacted-endpoint>")
        if self._base_url:
            result = result.replace(self._base_url, "<redacted-endpoint>")
        return redact_report_text(result)

    def _redact_value(self, value: Any) -> Any:
        if isinstance(value, str):
            return self._redact_text(value)
        if isinstance(value, list):
            return [self._redact_value(item) for item in value]
        if isinstance(value, tuple):
            return [self._redact_value(item) for item in value]
        if isinstance(value, Mapping):
            cleaned: dict[Any, Any] = {}
            for key, item in value.items():
                redacted_key = (
                    self._redact_text(key) if isinstance(key, str) else key
                )
                if isinstance(key, str) and _SENSITIVE_KEY_RE.search(key):
                    cleaned[redacted_key] = (
                        item
                        if item is None or item == ""
                        else "<redacted-secret>"
                    )
                else:
                    cleaned[redacted_key] = self._redact_value(item)
            return cleaned
        return value

    def _sanitize_error(self, text: str) -> str:
        return self._redact_text(text)

    def _critic_error(self, code: str, message: str) -> CriticError:
        return CriticError(code, self._sanitize_error(message))

    def _endpoint(self) -> str:
        if self._base_url.endswith("/chat/completions"):
            return self._base_url
        return f"{self._base_url}/chat/completions"

    def _resolve_images(self, request: ReviewRequest) -> list[Path]:
        images: Sequence[str | Path] | None = self._images
        if images is None:
            images = getattr(request, "render_paths", None) or getattr(
                request, "renders", None
            )
        if not images:
            raise CriticError(
                "vlm_missing_renders",
                "VLM 评审需要逐页渲染 PNG（请通过 review_deck(renders=...) 或 images 传入）",
            )
        image_paths = [Path(item) for item in images]
        if request.structure is not None:
            slide_count = len(request.structure.pages)
            if len(image_paths) != slide_count:
                raise CriticError(
                    "vlm_render_mismatch",
                    f"渲染图数量（{len(image_paths)}）与幻灯片数（{slide_count}）不一致",
                )
        return image_paths

    def _post_with_retry(
        self,
        url: str,
        headers: dict[str, str],
        body: bytes,
    ) -> tuple[bytes, int]:
        last_error: CriticError | None = None
        total_attempts = self._max_retries + 1
        for attempt in range(1, total_attempts + 1):
            try:
                status, response_body = self._transport(
                    url,
                    headers,
                    body,
                    timeout=self._timeout,
                    max_response_bytes=self._max_response_bytes,
                )
            except _TransportFailure as exc:
                last_error = self._critic_error(exc.code, exc.message)
                if exc.retryable and attempt < total_attempts:
                    if self._retry_backoff > 0:
                        self._sleep(self._retry_backoff)
                    continue
                raise last_error from None
            except TimeoutError as exc:
                last_error = self._critic_error("vlm_timeout", "VLM 请求超时")
                if attempt < total_attempts:
                    if self._retry_backoff > 0:
                        self._sleep(self._retry_backoff)
                    continue
                raise last_error from exc
            except OSError as exc:
                last_error = self._critic_error(
                    "vlm_network_error", "VLM 网络请求失败"
                )
                if attempt < total_attempts:
                    if self._retry_backoff > 0:
                        self._sleep(self._retry_backoff)
                    continue
                raise last_error from exc
            except CriticError as exc:
                raise self._critic_error(exc.code, exc.message) from None
            except Exception as exc:
                raise self._critic_error(
                    "vlm_network_error", f"VLM 请求失败：{exc}"
                ) from None

            if len(response_body) > self._max_response_bytes:
                raise self._critic_error(
                    "vlm_response_too_large",
                    f"VLM 响应超过大小上限 {self._max_response_bytes} 字节",
                )
            if 200 <= status < 300:
                return bytes(response_body), attempt
            snippet = response_body[:300].decode("utf-8", errors="replace").strip()
            message = f"VLM 服务返回 HTTP {status}"
            if snippet:
                message += f"：{snippet}"
            last_error = self._critic_error("vlm_http_error", message)
            if status in (429, 500, 502, 503, 504) and attempt < total_attempts:
                if self._retry_backoff > 0:
                    self._sleep(self._retry_backoff)
                continue
            raise last_error
        if last_error is not None:
            raise last_error
        raise self._critic_error("vlm_http_error", "VLM 请求失败")

    def critique(self, request: ReviewRequest) -> CriticResult:
        image_paths = self._resolve_images(request)
        encoded: list[tuple[str, bytes]] = []
        for image_path in image_paths:
            data = _encode_page_image(
                image_path,
                max_side=self._image_max_side,
                quality=self._image_quality,
                max_bytes=self._max_image_bytes,
            )
            encoded.append(("image/jpeg", data))
        system_prompt, user_text = _build_prompts(
            request,
            image_count=len(encoded),
            input_sha256=request.input_sha256,
        )
        user_content: list[dict[str, Any]] = [{"type": "text", "text": user_text}]
        for idx, (mime, data) in enumerate(encoded, start=1):
            user_content.append(
                {
                    "type": "text",
                    "text": f"第 {idx} 页渲染图（角色：{self._role_for(request, idx)}）",
                }
            )
            user_content.append(
                {
                    "type": "image_url",
                    "image_url": {
                        "url": f"data:{mime};base64,"
                        + base64.b64encode(data).decode("ascii"),
                        "detail": "high",
                    },
                }
            )
        payload = {
            "model": self._model,
            "messages": [
                {"role": "system", "content": system_prompt},
                {"role": "user", "content": user_content},
            ],
            "temperature": 0.0,
            "max_tokens": self._max_tokens,
            "response_format": {"type": "json_object"},
        }
        try:
            body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        except (TypeError, ValueError) as exc:
            raise self._critic_error("vlm_request_invalid", "VLM 请求无法序列化") from exc
        if len(body) > self._max_request_bytes:
            raise self._critic_error(
                "vlm_request_too_large",
                f"VLM 请求体超过大小上限 {self._max_request_bytes} 字节",
            )
        headers = {
            "Content-Type": "application/json",
            "Accept": "application/json",
        }
        if self._api_key:
            headers["Authorization"] = f"Bearer {self._api_key}"

        response_body, attempts = self._post_with_retry(
            self._endpoint(), headers, body
        )
        try:
            response_obj = json.loads(response_body.decode("utf-8"))
        except (UnicodeDecodeError, json.JSONDecodeError) as exc:
            raise self._critic_error(
                "vlm_invalid_json", "VLM HTTP 响应不是合法 JSON"
            ) from exc
        content = _extract_message_content(response_obj)
        try:
            content_payload = _parse_content_json(content)
            normalized = _normalize_review_payload(content_payload)
            replay = ReplayVisualCritic(response=normalized)
            replayed = replay.critique(request)
        except ReplayError as exc:
            code = exc.code
            if code == "replay_missing_field":
                mapped = "vlm_missing_field"
            elif code == "replay_timeout":
                mapped = "vlm_timeout"
            elif code == "replay_truncated":
                mapped = "vlm_truncated"
            elif code == "replay_input_mismatch":
                mapped = "vlm_input_mismatch"
            elif code == "replay_unknown_finding":
                mapped = "vlm_unknown_finding"
            else:
                mapped = "vlm_invalid_response"
            raise self._critic_error(mapped, exc.message) from None
        except CriticError as exc:
            raise self._critic_error(exc.code, exc.message) from None

        response_sha = hashlib.sha256(response_body).hexdigest()
        metadata: dict[str, Any] = {
            "model": self._redact_text(self._model),
            "images": len(encoded),
            "attempts": attempts,
            "prompt_version": VLM_PROMPT_VERSION,
            "response_format": "json_object",
            "response_sha256": response_sha,
        }
        if request.input_sha256:
            metadata["input_sha256"] = request.input_sha256
        replay_metadata = dict(replayed.backend.metadata)
        if "summary" in replay_metadata:
            metadata["summary"] = self._redact_text(str(replay_metadata["summary"]))
        if "replay_metadata" in replay_metadata:
            metadata["response_metadata"] = self._redact_value(
                replay_metadata["replay_metadata"]
            )
        sanitized_findings = [
            ReviewFinding(
                severity=finding.severity,
                dimension=finding.dimension,
                rule_id=finding.rule_id,
                message=self._redact_text(finding.message),
                actionable_fix=self._redact_text(finding.actionable_fix),
                page=finding.page,
                element=(
                    None
                    if finding.element is None
                    else self._redact_text(finding.element)
                ),
                evidence=self._redact_text(finding.evidence),
            )
            for finding in replayed.findings
        ]
        backend = BackendInfo(
            name="vlm_visual",
            version=VLM_CRITIC_VERSION,
            kind="vlm",
            metadata=metadata,
        )
        return CriticResult(
            backend=backend,
            findings=sanitized_findings,
            dimension_scores=dict(replayed.dimension_scores),
            confidence=replayed.confidence,
            coverage=[self._redact_text(item) for item in replayed.coverage],
            capabilities=[self._redact_text(item) for item in replayed.capabilities],
            needs_human=replayed.needs_human,
            needs_human_reasons=[
                self._redact_text(reason) for reason in replayed.needs_human_reasons
            ],
            capability_notes=[
                self._redact_text(
                    "VLM 视觉评审基于逐页渲染图与 profile rubric 生成；"
                    "结论为模型判断，视觉美学最终交付仍需人工确认位。"
                )
            ],
            errors=[],
            truncated=False,
            disagreements={},
            member_backends=[],
        )

    @staticmethod
    def _role_for(request: ReviewRequest, page_no: int) -> str:
        if request.roles is not None and page_no - 1 < len(request.roles):
            return request.roles[page_no - 1]
        if request.structure is not None and page_no - 1 < len(request.structure.pages):
            return request.structure.pages[page_no - 1].role or "unknown"
        return "unknown"


__all__ = [
    "DEFAULT_IMAGE_MAX_SIDE",
    "DEFAULT_MAX_RESPONSE_BYTES",
    "DEFAULT_TIMEOUT",
    "VLM_CRITIC_VERSION",
    "VLM_PROMPT_VERSION",
    "VLMTransport",
    "VLMVisualCritic",
]
