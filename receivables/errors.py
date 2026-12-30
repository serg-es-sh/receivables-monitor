"""Custom exception hierarchy with user-facing localized messages."""

from __future__ import annotations


class UserFacingError(Exception):
    """Exception carrying a safe, localized message for CLI output."""


class ApiAuthError(UserFacingError):
    """Raised on HTTP 401, 402, or 403 responses (no retries)."""


class ApiQuotaExhaustedError(UserFacingError):
    """Raised when the monthly API call quota is exhausted (HTTP 429)."""


class ApiPaginationError(UserFacingError):
    """Raised when cursor pagination loops or returns malformed payloads."""


class ApiUnavailableError(UserFacingError):
    """Raised when the API fails after all retry attempts."""