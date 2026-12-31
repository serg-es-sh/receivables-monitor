"""FastAPI application mimicking Holded API v2 endpoints and failure injection."""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

from fastapi import FastAPI, Header, Query, Request
from fastapi.responses import JSONResponse

DEFAULT_DATA_PATH = Path(__file__).resolve().parent.parent / "data" / "mock_holded_data.json"


def _problem(status: int, title: str, detail: str, headers: dict[str, str] | None = None) -> JSONResponse:
    """Return an RFC 7807 problem response matching Holded API v2."""
    slug = title.lower().replace(" ", "-")
    return JSONResponse(
        status_code=status,
        content={
            "type": f"https://api.holded.com/problems/{slug}",
            "title": title,
            "status": status,
            "detail": detail,
        },
        headers=headers or {},
    )


def create_app(
    data_path: Path = DEFAULT_DATA_PATH,
    fail_modes: set[str] | None = None,
    payload_override: dict[str, Any] | None = None,
) -> FastAPI:
    """Create a configured FastAPI mock app.

    Args:
        data_path: Path to mock_holded_data.json.
        fail_modes: Set of fault-injection flags (e.g. 'rate-limit', 'server-error',
            'quota-month', 'server-error-always', 'cursor-loop', 'auth-401', 'plan-402', 'perm-403').
        payload_override: Optional in-memory dataset for fast unit tests.

    Returns:
        Configured FastAPI instance.
    """
    app = FastAPI(title="Holded API v2 Mock", version="1.0.0")
    modes: set[str] = set(fail_modes or set())
    state: dict[str, int] = {
        "rate_limit_hits": 0,
        "server_error_hits": 0,
    }

    if payload_override is not None:
        dataset = payload_override
    else:
        dataset = json.loads(data_path.read_text(encoding="utf-8"))

    def _check_faults(request: Request) -> JSONResponse | None:
        """Evaluate active fault-injection modes and returns an error response if triggered.
        
        Args:
            request: The incoming FastAPI/Starlette request object.

        Returns:
            A `JSONResponse` representing a simulated HTTP error (401, 402, 403, 429,
            or 500) if a fault mode matches, or `None` if the request should proceed.
        """
        if "auth-401" in modes:
            return _problem(401, "Unauthorized", "Invalid or missing API key")
        if "plan-402" in modes:
            return _problem(402, "Payment required", "Plan does not include API access")
        if "perm-403" in modes:
            return _problem(403, "Forbidden", "Missing permission sales:invoices.read")
        if "quota-month" in modes:
            return _problem(
                429,
                "Too many requests",
                "Monthly API call quota exceeded",
                headers={
                    "X-RateLimit-Window": "month",
                    "X-Api-Usage": "500",
                    "X-Api-Usage-Remaining": "0",
                    "Retry-After": "86400",
                },
            )
        if "rate-limit-always" in modes:
            return _problem(
                429,
                "Too many requests",
                "Persistent per-minute rate limit",
                headers={"X-RateLimit-Window": "minute", "Retry-After": "1"},
            )
        if "server-error-always" in modes:
            return _problem(500, "Internal Server Error", "Simulated persistent failure")
        if "rate-limit" in modes and state["rate_limit_hits"] == 0:
            state["rate_limit_hits"] += 1
            return _problem(
                429,
                "Too many requests",
                "Per-minute rate limit exceeded",
                headers={
                    "X-RateLimit-Window": "minute",
                    "Retry-After": "1",
                },
            )
        if "server-error" in modes and state["server_error_hits"] < 2:
            state["server_error_hits"] += 1
            return _problem(500, "Internal Server Error", "Simulated transient server error")
        return None

    def _paginate(
        items: list[dict[str, Any]],
        limit: int,
        cursor: str | None,
    ) -> tuple[list[dict[str, Any]], bool, str | None] | JSONResponse:
        """Slice a list of items using cursor-based pagination.

        Args:
            items: Full list of resource dictionaries to paginate.
            limit: Maximum number of items to return (must be between 1 and 200).
            cursor: Optional pagination cursor formatted as `cur_<offset>`.

        Returns:
            A tuple of `(page_items, has_more, next_cursor)`, or a 400 `JSONResponse`
            if the limit or cursor format is invalid.
        """
        if limit < 1 or limit > 200:
            return _problem(400, "Bad request", "limit must be between 1 and 200")
        offset = 0
        if cursor is not None:
            if not cursor.startswith("cur_"):
                return _problem(400, "Bad request", "Invalid cursor")
            offset = int(cursor.removeprefix("cur_"))
        page = items[offset : offset + limit]
        next_offset = offset + limit
        has_more = next_offset < len(items)
        if "cursor-loop" in modes and has_more:
            next_cursor = cursor or f"cur_{next_offset}"
        else:
            next_cursor = f"cur_{next_offset}" if has_more else None
        return page, has_more, next_cursor

    def _format_money_fields(
        items: list[dict[str, Any]],
        number_format: str | None,
    ) -> list[dict[str, Any]]:
        """Format decimal separators in monetary fields based on locale preferences.

        Args:
            items: List of resource dictionaries containing monetary string fields.
            number_format: Format identifier; replaces `.` with `,` when set to `"comma"`.

        Returns:
            A list of shallow-copied item dictionaries with updated monetary strings,
            or the original list unchanged if `number_format != "comma"`.
        """
        if number_format != "comma":
            return items
        formatted: list[dict[str, Any]] = []
        for item in items:
            copy = dict(item)
            for key in ("total", "payments_total", "payments_pending"):
                if key in copy and isinstance(copy[key], str):
                    copy[key] = copy[key].replace(".", ",")
            formatted.append(copy)
        return formatted

    def _handle_list(
        request: Request,
        collection_key: str,
        status: str | None,
        approval_status: str | None,
        sort: str | None,
        limit: int,
        cursor: str | None,
        x_number_format: str | None,
    ) -> JSONResponse:
        """Filters, sorts, paginates, and formats a mock dataset collection.

        Args:
            request: Incoming HTTP request object.
            collection_key: Key identifying the target collection in `dataset`.
            status: Optional status filter (e.g., `"outstanding"`).
            approval_status: Optional filter for item approval state.
            sort: Optional sort order identifier (e.g., `"dueDate"`).
            limit: Maximum number of records per page.
            cursor: Optional pagination cursor string.
            x_number_format: Optional header value controlling decimal formatting.

        Returns:
            A `JSONResponse` containing paginated `items`, `has_more`, and `cursor`,
            or an error response if fault injection or validation fails.
        """
        fault = _check_faults(request)
        if fault is not None:
            return fault

        items: list[dict[str, Any]] = list(dataset.get(collection_key, []))
        if status == "outstanding":
            items = [i for i in items if i.get("status") in ("pending", "partial")]
        if approval_status is not None:
            items = [i for i in items if i.get("approval_status", "approved") == approval_status]
        if sort == "dueDate":
            items.sort(key=lambda i: (i.get("due_date") is None, i.get("due_date") or "9999-12-31", i["id"]))

        result = _paginate(items, limit, cursor)
        if isinstance(result, JSONResponse):
            return result
        page, has_more, next_cursor = result
        return JSONResponse(
            content={
                "items": _format_money_fields(page, x_number_format),
                "has_more": has_more,
                "cursor": next_cursor,
            }
        )

    @app.get("/api/v2/invoices")
    def list_invoices(
        request: Request,
        status: str | None = Query(default=None),
        approval_status: str | None = Query(default=None),
        sort: str | None = Query(default=None),
        limit: int = Query(default=50),
        cursor: str | None = Query(default=None),
        x_number_format: str | None = Header(default=None, alias="X-Number-Format"),
    ) -> JSONResponse:
        """List sales invoices with filtering and cursor pagination."""
        return _handle_list(request, "invoices", status, approval_status, sort, limit, cursor, x_number_format)

    @app.get("/api/v2/credit-notes")
    def list_credit_notes(
        request: Request,
        status: str | None = Query(default=None),
        approval_status: str | None = Query(default=None),
        limit: int = Query(default=50),
        cursor: str | None = Query(default=None),
        x_number_format: str | None = Header(default=None, alias="X-Number-Format"),
    ) -> JSONResponse:
        """List credit notes with filtering and cursor pagination."""
        return _handle_list(request, "credit_notes", status, approval_status, None, limit, cursor, x_number_format)
    
    return app