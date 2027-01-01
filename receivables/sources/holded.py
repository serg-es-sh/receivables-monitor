"""Read-only Holded API v2 client with pagination, retries, and secret redaction."""

from __future__ import annotations

import logging
import random
import re
import time
from datetime import date
from decimal import Decimal, ROUND_HALF_UP
from typing import Any, Callable

import httpx

from receivables.errors import (
    ApiAuthError,
    ApiPaginationError,
    ApiQuotaExhaustedError,
    ApiUnavailableError,
    UserFacingError,
)
from receivables.i18n import Translator
from receivables.models import CreditNote, Invoice

logger = logging.getLogger(__name__)

# Holded sends plain decimal strings without thousands separators: "1.085" is a rate, not 1085
API_DECIMAL_RE = re.compile(r"-?\d+(?:[.,]\d+)?")


def _parse_decimal(raw: Any) -> Decimal:
    """Parse a Holded decimal string strictly, never guessing thousands separators.

    Args:
        raw: API value such as "121.00", "1.085" or "1234,56".

    Returns:
        Exact Decimal value.

    Raises:
        ValueError: If the value is not a plain decimal number.
    """
    text = str(raw).strip()
    if not API_DECIMAL_RE.fullmatch(text):
        raise ValueError(f"Invalid decimal amount: {raw!r}")
    return Decimal(text.replace(",", "."))


def _to_base_eur(amount: Decimal, currency_change: Decimal) -> Decimal:
    """Convert document currency amount to base currency and round to cents."""
    converted = amount if currency_change in (Decimal("0"), Decimal("1")) else amount / currency_change
    return converted.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def _parse_date(raw: Any) -> date | None:
    """Parse an ISO YYYY-MM-DD date string or return None."""
    if not raw:
        return None
    return date.fromisoformat(str(raw)[:10])


def _parse_retry_after(raw: str | None, default: float = 1.0) -> float:
    """Safely parse Retry-After header seconds with a positive fallback."""
    if not raw:
        return default
    try:
        val = float(raw.strip())
        return val if val >= 0 else default
    except ValueError:
        return default


class HoldedClient:
    """Read-only HTTP client for Holded API v2."""

    def __init__(
        self,
        base_url: str,
        api_key: str,
        translator: Translator,
        page_limit: int = 100,
        timeout_seconds: float = 15.0,
        max_retries: int = 4,
        max_rate_limit_retries: int = 5,
        backoff_base_seconds: float = 1.0,
        default_currency: str = "EUR",
        sleep_fn: Callable[[float], None] = time.sleep,
        jitter_fn: Callable[[], float] | None = None,
        transport: httpx.BaseTransport | None = None,
    ) -> None:
        """Initialize the Holded API client.

        Args:
            base_url: API root URL (production Holded or local mock server).
            api_key: Bearer token (never logged).
            translator: Active Translator for localized errors and CLI warnings.
            page_limit: Maximum items requested per page (1..200).
            timeout_seconds: Per-request HTTP timeout in seconds.
            max_retries: Maximum attempts on 5xx or transport errors.
            max_rate_limit_retries: Maximum consecutive retries on per-minute HTTP 429.
            backoff_base_seconds: Base delay for exponential backoff (1, 2, 4 s...).
            default_currency: Fallback ISO 4217 currency code if omitted by API.
            sleep_fn: Injectable sleep function for deterministic tests.
            jitter_fn: Injectable jitter generator returning seconds.
            transport: Optional httpx transport for in-memory testing.
        """
        self._base_url = base_url.rstrip("/")
        self._api_key = api_key
        self._t = translator
        self._page_limit = page_limit
        self._timeout = timeout_seconds
        self._max_retries = max_retries
        self._max_rate_limit_retries = max_rate_limit_retries
        self._backoff_base = backoff_base_seconds
        self._default_currency = default_currency
        self._sleep = sleep_fn
        self._jitter = jitter_fn or (lambda: random.uniform(0.0, 0.5))
        self._transport = transport

    def _headers(self) -> dict[str, str]:
        """Build read-only request headers with predictable dot decimal format."""
        return {
            "Authorization": f"Bearer {self._api_key}",
            "Accept": "application/json",
            "X-Number-Format": "dot",
            "X-Decimals": "6",  # exchange rates lose precision when rounded to 2 decimals
        }

    def _sleep_for_retry(self, attempt: int, reason: str) -> None:
        """Log a transient error and sleep with exponential backoff + jitter."""
        delay = self._backoff_base * (2 ** (attempt - 1)) + self._jitter()
        logger.warning(
            self._t.t(
                "cli.retry_wait",
                reason=reason,
                attempt=attempt,
                max_attempts=self._max_retries,
                seconds=delay,
            )
        )
        self._sleep(delay)

    def _request_get(
        self,
        client: httpx.Client,
        endpoint: str,
        params: dict[str, Any],
    ) -> dict[str, Any]:
        """Execute a single GET request with retry and rate-limit handling."""
        attempt = 0
        rate_limit_attempts = 0

        while True:
            try:
                response = client.request(
                    method="GET",
                    url=f"{self._base_url}{endpoint}",
                    params=params,
                    headers=self._headers(),
                )
            except (httpx.TimeoutException, httpx.TransportError) as exc:
                attempt += 1
                reason = type(exc).__name__
                if attempt >= self._max_retries:
                    raise ApiUnavailableError(
                        self._t.t("errors.api_unavailable", attempts=attempt, status=reason)
                    ) from exc
                self._sleep_for_retry(attempt, reason)
                continue

            status = response.status_code
            if status == 200:
                try:
                    payload = response.json()
                except ValueError as exc:
                    raise ApiPaginationError(
                        self._t.t("errors.api_bad_payload", endpoint=endpoint)
                    ) from exc
                if not isinstance(payload, dict) or "items" not in payload:
                    raise ApiPaginationError(
                        self._t.t("errors.api_bad_payload", endpoint=endpoint)
                    )
                return payload

            if status == 401:
                raise ApiAuthError(self._t.t("errors.api_401"))
            if status == 402:
                raise ApiAuthError(self._t.t("errors.api_402"))
            if status == 403:
                raise ApiAuthError(self._t.t("errors.api_403"))

            if status == 429:
                window = response.headers.get("X-RateLimit-Window", "").lower()
                remaining = response.headers.get("X-Api-Usage-Remaining")
                if window == "month" or remaining == "0":
                    raise ApiQuotaExhaustedError(self._t.t("errors.api_429_month"))
                rate_limit_attempts += 1
                if rate_limit_attempts > self._max_rate_limit_retries:
                    raise ApiUnavailableError(
                        self._t.t("errors.api_429_retries_exhausted", attempts=self._max_rate_limit_retries)
                    )
                retry_after = _parse_retry_after(response.headers.get("Retry-After"))
                logger.warning(self._t.t("cli.rate_limit_wait", seconds=int(retry_after)))
                self._sleep(retry_after)
                continue

            if status >= 500:
                attempt += 1
                if attempt >= self._max_retries:
                    raise ApiUnavailableError(
                        self._t.t("errors.api_unavailable", attempts=attempt, status=str(status))
                    )
                self._sleep_for_retry(attempt, f"HTTP {status}")
                continue

            raise UserFacingError(
                self._t.t("errors.api_unavailable", attempts=attempt + 1, status=status)
            )

    def _paginate(self, endpoint: str, base_params: dict[str, Any]) -> list[dict[str, Any]]:
        """Fetch all pages for an endpoint, guarding against cursor loops and duplicates."""
        items: list[dict[str, Any]] = []
        seen_ids: set[str] = set()
        seen_cursors: set[str] = set()
        cursor: str | None = None

        with httpx.Client(timeout=self._timeout, transport=self._transport) as client:
            while True:
                params = dict(base_params)
                params["limit"] = self._page_limit
                if cursor is not None:
                    params["cursor"] = cursor

                payload = self._request_get(client, endpoint, params)
                for raw in payload["items"]:
                    doc_id = str(raw["id"])
                    if doc_id not in seen_ids:
                        seen_ids.add(doc_id)
                        items.append(raw)

                has_more = bool(payload.get("has_more", False))
                next_cursor = payload.get("cursor")
                if not has_more:
                    break
                if not next_cursor:
                    raise ApiPaginationError(
                        self._t.t("errors.api_cursor_missing", endpoint=endpoint)
                    )
                if next_cursor in seen_cursors or next_cursor == cursor:
                    raise ApiPaginationError(
                        self._t.t("errors.api_cursor_loop", endpoint=endpoint)
                    )
                seen_cursors.add(str(next_cursor))
                cursor = str(next_cursor)

        return items

    def _parse_document_fields(self, raw: dict[str, Any]) -> dict[str, Any]:
        """Parse common fields shared by Invoice and CreditNote."""
        rate = _parse_decimal(raw.get("currency_change", "1") or "1")
        return {
            "id": str(raw["id"]),
            "document_number": str(raw.get("document_number") or ""),
            "contact_id": str(raw.get("contact_id") or ""),
            "contact_name": str(raw.get("contact_name") or ""),
            "issue_date": _parse_date(raw.get("date")),
            "due_date": _parse_date(raw.get("due_date")),
            "total": _to_base_eur(_parse_decimal(raw["total"]), rate),
            "payments_total": _to_base_eur(_parse_decimal(raw.get("payments_total", "0")), rate),
            "payments_pending": _to_base_eur(_parse_decimal(raw["payments_pending"]), rate),
            "currency": str(raw.get("currency") or self._default_currency),
            "currency_change": rate,
            "status": str(raw.get("status") or "pending"),
            "tags": tuple(str(t) for t in (raw.get("tags") or [])),
        }

    def _parse_document(self, raw: dict[str, Any]) -> dict[str, Any]:
        """Parse a document, turning malformed fields into a localized error."""
        try:
            return self._parse_document_fields(raw)
        except (KeyError, ValueError) as exc:
            raise ApiPaginationError(
                self._t.t("errors.api_bad_document", document=str(raw.get("id")))
            ) from exc

    def fetch_invoices(self) -> list[Invoice]:
        """Fetch all approved outstanding sales invoices."""
        raw_items = self._paginate(
            "/api/v2/invoices",
            {"status": "outstanding", "approval_status": "approved", "sort": "dueDate"},
        )
        return [Invoice(**self._parse_document(raw)) for raw in raw_items]

    def fetch_credit_notes(self) -> list[CreditNote]:
        """Fetch all approved outstanding credit notes (abonos)."""
        raw_items = self._paginate(
            "/api/v2/credit-notes",
            {"status": "outstanding", "approval_status": "approved"},
        )
        return [CreditNote(**self._parse_document(raw)) for raw in raw_items]