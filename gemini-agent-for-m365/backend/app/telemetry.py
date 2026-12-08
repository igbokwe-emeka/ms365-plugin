from __future__ import annotations

import logging
import os
from typing import Any

logger = logging.getLogger(__name__)

_TRACER: Any = None
_OTEL_ENABLED = False
_OTEL_STATUS = "disabled (OTEL_EXPORTER_OTLP_ENDPOINT not set)"


def _init_otel() -> None:
    """Install a real TracerProvider + OTLP exporter. Without one, ``trace.get_tracer`` is a no-op tracer
    and spans silently go nowhere, so OTel only counts as enabled when the exporter is wired up."""
    global _TRACER, _OTEL_ENABLED, _OTEL_STATUS
    endpoint = os.environ.get("OTEL_EXPORTER_OTLP_ENDPOINT", "").strip()
    if not endpoint:
        return
    try:
        from opentelemetry import trace
        from opentelemetry.sdk.resources import Resource
        from opentelemetry.sdk.trace import TracerProvider
        from opentelemetry.sdk.trace.export import BatchSpanProcessor
    except Exception as exc:
        _OTEL_STATUS = f"unavailable: opentelemetry-sdk not installed ({exc})"
        logger.warning("OTEL_EXPORTER_OTLP_ENDPOINT is set but %s; no spans will be exported.", _OTEL_STATUS)
        return
    try:
        try:
            from opentelemetry.exporter.otlp.proto.http.trace_exporter import OTLPSpanExporter
        except Exception:
            from opentelemetry.exporter.otlp.proto.grpc.trace_exporter import OTLPSpanExporter  # type: ignore[no-redef]
    except Exception as exc:
        _OTEL_STATUS = f"unavailable: no OTLP exporter package installed ({exc})"
        logger.warning("OTEL_EXPORTER_OTLP_ENDPOINT is set but %s; no spans will be exported.", _OTEL_STATUS)
        return
    try:
        service = os.environ.get("OTEL_SERVICE_NAME", "gemini-agent-for-m365")
        provider = TracerProvider(resource=Resource.create({"service.name": service}))
        # The exporter reads OTEL_EXPORTER_OTLP_ENDPOINT / _HEADERS from the environment itself.
        provider.add_span_processor(BatchSpanProcessor(OTLPSpanExporter()))
        trace.set_tracer_provider(provider)
        _TRACER = trace.get_tracer("gemini-agent-for-m365", "1.0.0")
        _OTEL_ENABLED = True
        _OTEL_STATUS = f"enabled (OTLP endpoint={endpoint})"
        logger.info("OpenTelemetry %s", _OTEL_STATUS)
    except Exception as exc:
        _OTEL_STATUS = f"failed to initialise: {exc}"
        logger.warning("OpenTelemetry %s", _OTEL_STATUS)


_init_otel()


def otel_enabled() -> bool:
    """True only when spans are actually exported (provider + exporter installed), not merely configured."""
    return _OTEL_ENABLED


def otel_status() -> str:
    return _OTEL_STATUS


def record_otel_event(name: str, attributes: dict[str, Any]) -> None:
    """Emit a structured OpenTelemetry span/event when OTLP export is live (NFR-COMP-3)."""
    if not _OTEL_ENABLED or _TRACER is None:
        return
    try:
        safe_attrs = {
            k: (v if isinstance(v, (str, int, float, bool)) else str(v)[:500])
            for k, v in attributes.items()
        }
        with _TRACER.start_as_current_span(name, attributes=safe_attrs) as span:
            span.add_event(name, attributes=safe_attrs)
    except Exception as exc:
        logger.debug("OTel event emit skipped: %s", exc)
