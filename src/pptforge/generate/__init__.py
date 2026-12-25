"""GEN-003/004 文档素材生成：plan/generate 交付链路与模板主题继承。"""

from pptforge.generate.delivery import (
    DEFAULT_AUDIENCE,
    DEFAULT_DPI,
    DELIVERY_FILES,
    DELIVERY_SCHEMA_VERSION,
    DeliveryError,
    DeliveryResult,
    brief_json_text,
    evidence_payload,
    generate_delivery,
    ingest_and_plan,
    load_optional_backend,
    load_replay_backend,
    plan_report_json_text,
)
from pptforge.generate.pages import build_deck_from_report
from pptforge.generate.template import (
    MAX_TEMPLATE_FILE_BYTES,
    ResolvedDeliveryTheme,
    TemplateInfo,
    load_delivery_template,
    resolve_template_theme,
)

__all__ = [
    "DEFAULT_AUDIENCE",
    "DEFAULT_DPI",
    "DELIVERY_FILES",
    "DELIVERY_SCHEMA_VERSION",
    "DeliveryError",
    "DeliveryResult",
    "MAX_TEMPLATE_FILE_BYTES",
    "ResolvedDeliveryTheme",
    "TemplateInfo",
    "brief_json_text",
    "evidence_payload",
    "generate_delivery",
    "ingest_and_plan",
    "load_delivery_template",
    "load_optional_backend",
    "load_replay_backend",
    "plan_report_json_text",
    "resolve_template_theme",
    "build_deck_from_report",
]
