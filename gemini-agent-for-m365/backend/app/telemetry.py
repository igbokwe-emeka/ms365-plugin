from __future__ import annotations

import logging
import os
from typing import Any

logger = logging.getLogger(__name__)

_TRACER: Any = None
_OTEL_ENABLED = False


def _init_otel() -> None:
    global _TRACER, _OTEL_ENABLED
    endpoint = os.environ.get("OTEL_EXPORTER_OTLP_ENDPOINT", "").strip()
    if not endpoint:
        return
    try:
        from opentelemetry import trace

        _TRACER = trace.get_tracer("gemini-agent-for-m365", "1.0.0")
        _OTEL_ENABLED = True
        logger.info("OpenTelemetry tracer initialized (OTLP endpoint=%s)", endpoint)
    except Exception as exc:
        logger.debug("OpenTelemetry unavailable: %s", exc)


_init_otel()


def otel_enabled() -> bool:
    return _OTEL_ENABLED or bool(os.environ.get("OTEL_EXPORTER_OTLP_ENDPOINT", "").strip())


def record_otel_event(name: str, attributes: dict[str, Any]) -> None:
    """Emit a structured OpenTelemetry span/event when OTEL_EXPORTER_OTLP_ENDPOINT is configured (NFR-COMP-3)."""
    if not otel_enabled():
        return
    try:
        from opentelemetry import trace

        tracer = _TRACER or trace.get_tracer("gemini-agent-for-m365", "1.0.0")
        safe_attrs = {
            k: (v if isinstance(v, (str, int, float, bool)) else str(v)[:500])
            for k, v in attributes.items()
        }
        with tracer.start_as_current_span(name, attributes=safe_attrs) as span:
            span.add_event(name, attributes=safe_attrs)
    except Exception as exc:
        logger.debug("OTel event emit skipped: %s", exc)
