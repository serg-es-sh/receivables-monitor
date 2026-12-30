"""Abstract interface for ERP receivables data sources."""

from __future__ import annotations

from typing import Protocol

from receivables.models import CreditNote, Invoice


class ReceivablesSource(Protocol):
    """Read-only ERP adapter interface."""

    def fetch_invoices(self) -> list[Invoice]:
        """Fetch all approved outstanding sales invoices."""
        ...

    def fetch_credit_notes(self) -> list[CreditNote]:
        """Fetch all approved outstanding credit notes."""
        ...