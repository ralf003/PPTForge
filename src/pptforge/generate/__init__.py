"""GEN-003 文档素材生成：plan/generate 交付链路。"""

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

__all__ = [
    "DEFAULT_AUDIENCE",
    "DEFAULT_DPI",
    "DELIVERY_FILES",
    "DELIVERY_SCHEMA_VERSION",
    "DeliveryError",
    "DeliveryResult",
    "brief_json_text",
    "evidence_payload",
    "generate_delivery",
    "ingest_and_plan",
    "load_optional_backend",
    "load_replay_backend",
    "plan_report_json_text",
    "build_deck_from_report",
]
