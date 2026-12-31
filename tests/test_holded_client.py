"""Tests for HoldedClient pagination, retries, rate limits, GET-only, and log redaction."""

from __future__ import annotations

import asyncio
import logging
from decimal import Decimal
from typing import Any

import httpx
import pytest

from mock_api.app import create_app
from receivables.errors import (
    ApiAuthError,
    ApiPaginationError,
    ApiQuotaExhaustedError,
    ApiUnavailableError,
)
from receivables.i18n import Translator
from receivables.sources.holded import HoldedClient


class SyncASGITransport(httpx.BaseTransport):
    """Synchronous httpx transport bridging sync httpx.Client to an ASGI app."""

    def __init__(self, app: Any) -> None:
        """Wrap an ASGI application with httpx.ASGITransport."""
        self._asgi = httpx.ASGITransport(app=app)

    def handle_request(self, request: httpx.Request) -> httpx.Response:
        """Execute an ASGI request synchronously and return a materialized Response."""

        async def _send() -> httpx.Response:
            """Dispatches the request through the ASGI transport asynchronously.

            Returns:
                An `httpx.Response` populated with the status, headers, and read body.
            """
            resp = await self._asgi.handle_async_request(request)
            body = await resp.aread()
            return httpx.Response(
                status_code=resp.status_code,
                headers=resp.headers,
                content=body,
                request=request,
            )

        return asyncio.run(_send())


def _sample_dataset(count: int = 250) -> dict[str, Any]:
    """Build a synthetic 3-page dataset for fast in-memory ASGI tests."""
    invoices = [
        {
            "id": f"inv_{i:04d}",
            "document_number": f"FAC-2026-{i:04d}",
            "contact_id": f"c_{i % 20:03d}",
            "contact_name": f"Talleres Secretos {i % 20} S.L.",
            "date": "2026-11-01",
            "due_date": "2026-12-01",
            "total": "121.00",
            "payments_total": "0.00",
            "payments_pending": "121.00",
            "currency": "EUR",
            "currency_change": "1",
            "status": "pending",
            "approval_status": "approved",
            "tags": [],
        }
        for i in range(1, count + 1)
    ]
    credit_notes = [
        {
            "id": "cn_0001",
            "document_number": "ABN-2026-0001",
            "contact_id": "c_001",
            "contact_name": "Talleres Secretos 1 S.L.",
            "date": "2026-12-10",
            "due_date": "2026-12-10",
            "total": "50.00",
            "payments_total": "0.00",
            "payments_pending": "50.00",
            "currency": "EUR",
            "currency_change": "1",
            "status": "pending",
            "approval_status": "approved",
            "tags": [],
        }
    ]
    return {"invoices": invoices, "credit_notes": credit_notes}


def test_three_page_pagination_and_decimal_precision() -> None:
    """All 250 invoices across 3 pages (limit=100) are collected with exact Decimal sums."""
    app = create_app(payload_override=_sample_dataset(250))
    client = HoldedClient(
        base_url="http://test",
        api_key="super-secret-key",
        translator=Translator("es"),
        page_limit=100,
        transport=SyncASGITransport(app),
    )
    invoices = client.fetch_invoices()
    notes = client.fetch_credit_notes()

    assert len(invoices) == 250
    assert len(notes) == 1
    assert all(isinstance(inv.payments_pending, Decimal) for inv in invoices)
    assert sum((inv.payments_pending for inv in invoices), Decimal("0.00")) == Decimal("30250.00")


def test_rate_limit_minute_waits_and_continues() -> None:
    """429 with minute window sleeps exactly Retry-After seconds and succeeds."""
    sleeps: list[float] = []
    app = create_app(payload_override=_sample_dataset(5), fail_modes={"rate-limit"})
    client = HoldedClient(
        base_url="http://test",
        api_key="super-secret-key",
        translator=Translator("es"),
        sleep_fn=sleeps.append,
        transport=SyncASGITransport(app),
    )
    invoices = client.fetch_invoices()
    assert len(invoices) == 5
    assert sleeps == [1.0]


def test_rate_limit_month_stops_immediately() -> None:
    """429 with month window stops without sleeping or retrying."""
    sleeps: list[float] = []
    app = create_app(payload_override=_sample_dataset(5), fail_modes={"quota-month"})
    client = HoldedClient(
        base_url="http://test",
        api_key="super-secret-key",
        translator=Translator("es"),
        sleep_fn=sleeps.append,
        transport=SyncASGITransport(app),
    )
    with pytest.raises(ApiQuotaExhaustedError):
        client.fetch_invoices()
    assert sleeps == []


def test_transient_500_retries_with_backoff_and_succeeds() -> None:
    """5xx retries with 1s, 2s (+ jitter) and succeeds when server recovers."""
    sleeps: list[float] = []
    app = create_app(payload_override=_sample_dataset(5), fail_modes={"server-error"})
    client = HoldedClient(
        base_url="http://test",
        api_key="super-secret-key",
        translator=Translator("es"),
        sleep_fn=sleeps.append,
        jitter_fn=lambda: 0.25,
        transport=SyncASGITransport(app),
    )
    invoices = client.fetch_invoices()
    assert len(invoices) == 5
    assert sleeps == [1.25, 2.25]


def test_persistent_500_fails_after_4_attempts() -> None:
    """Persistent 500 raises ApiUnavailableError after 4 attempts (3 sleeps: 1, 2, 4s)."""
    sleeps: list[float] = []
    app = create_app(payload_override=_sample_dataset(5), fail_modes={"server-error-always"})
    client = HoldedClient(
        base_url="http://test",
        api_key="super-secret-key",
        translator=Translator("es"),
        sleep_fn=sleeps.append,
        jitter_fn=lambda: 0.0,
        transport=SyncASGITransport(app),
    )
    with pytest.raises(ApiUnavailableError):
        client.fetch_invoices()
    assert sleeps == [1.0, 2.0, 4.0]


@pytest.mark.parametrize("mode", ["auth-401", "plan-402", "perm-403"])
def test_auth_errors_do_not_retry(mode: str) -> None:
    """401, 402, and 403 fail immediately without retries."""
    sleeps: list[float] = []
    app = create_app(payload_override=_sample_dataset(5), fail_modes={mode})
    client = HoldedClient(
        base_url="http://test",
        api_key="super-secret-key",
        translator=Translator("es"),
        sleep_fn=sleeps.append,
        transport=SyncASGITransport(app),
    )
    with pytest.raises(ApiAuthError):
        client.fetch_invoices()
    assert sleeps == []


def test_cursor_loop_raises_pagination_error() -> None:
    """Repeated cursor stops execution instead of looping forever."""
    app = create_app(payload_override=_sample_dataset(150), fail_modes={"cursor-loop"})
    client = HoldedClient(
        base_url="http://test",
        api_key="super-secret-key",
        translator=Translator("es"),
        page_limit=50,
        transport=SyncASGITransport(app),
    )
    with pytest.raises(ApiPaginationError):
        client.fetch_invoices()


def test_only_get_requests_and_no_secrets_in_logs(caplog: pytest.LogCaptureFixture) -> None:
    """Client issues strictly GET requests and never leaks API keys or debtor names in logs."""
    methods_seen: list[str] = []
    app = create_app(payload_override=_sample_dataset(10), fail_modes={"rate-limit", "server-error"})
    base_transport = SyncASGITransport(app)

    class SpyTransport(httpx.BaseTransport):
        """Transport wrapper recording HTTP methods."""

        def handle_request(self, request: httpx.Request) -> httpx.Response:
            """Record the HTTP method and delegates handling to the wrapped transport.

            Args:
                request: The incoming HTTPX request object.

            Returns:
                The `httpx.Response` returned by `base_transport`.
            """
            methods_seen.append(request.method)
            return base_transport.handle_request(request)

    secret_key = "HOLDED_SECRET_TOKEN_999"
    with caplog.at_level(logging.DEBUG):
        client = HoldedClient(
            base_url="http://test",
            api_key=secret_key,
            translator=Translator("es"),
            sleep_fn=lambda _: None,
            transport=SpyTransport(),
        )
        client.fetch_invoices()
        client.fetch_credit_notes()

    assert methods_seen and all(m == "GET" for m in methods_seen)
    log_text = caplog.text
    assert secret_key not in log_text
    assert "Talleres Secretos" not in log_text

def test_persistent_429_minute_stops_after_max_retries() -> None:
    """Persistent per-minute 429 stops after max_rate_limit_retries instead of looping forever."""
    sleeps: list[float] = []
    app = create_app(payload_override=_sample_dataset(5), fail_modes={"rate-limit-always"})
    client = HoldedClient(
        base_url="http://test",
        api_key="super-secret-key",
        translator=Translator("es"),
        max_rate_limit_retries=3,
        sleep_fn=sleeps.append,
        transport=SyncASGITransport(app),
    )
    with pytest.raises(ApiUnavailableError):
        client.fetch_invoices()
    assert sleeps == [1.0, 1.0, 1.0]