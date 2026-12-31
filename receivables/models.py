"""Typed domain models using Decimal for all monetary values."""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date
from decimal import Decimal
from typing import Literal

AuditAction = Literal["info", "converted", "corrected", "discarded", "warning"]
AgingBucket = Literal["not_due", "1_30", "31_60", "61_90", "over_90", "no_due_date"]


@dataclass(frozen=True)
class Invoice:
    """Open sales invoice fetched from the ERP."""

    id: str
    document_number: str
    contact_id: str
    contact_name: str
    issue_date: date | None
    due_date: date | None
    total: Decimal
    payments_total: Decimal
    payments_pending: Decimal
    currency: str
    currency_change: Decimal
    status: str
    tags: tuple[str, ...] = ()


@dataclass(frozen=True)
class CreditNote:
    """Unapplied credit note (abono) reducing customer balance."""

    id: str
    document_number: str
    contact_id: str
    contact_name: str
    issue_date: date | None
    due_date: date | None
    total: Decimal
    payments_total: Decimal
    payments_pending: Decimal
    currency: str
    currency_change: Decimal
    status: str
    tags: tuple[str, ...] = ()


@dataclass(frozen=True)
class ClientRecord:
    """Client metadata from cartera_clientes.xlsx (sheet Clientes)."""

    contact_id: str
    name: str
    manager: str
    phone: str
    credit_limit: Decimal | None  # None = blank or unreadable, never treated as a real limit


@dataclass(frozen=True)
class PaymentPromise:
    """Customer payment promise from cartera_clientes.xlsx (sheet Promesas)."""

    contact_id: str
    promise_date: date
    amount: Decimal
    note: str


@dataclass(frozen=True)
class InvoiceDispute:
    """Disputed invoice entry from cartera_clientes.xlsx (sheet Disputas)."""

    document_number: str
    reason: str


@dataclass(frozen=True)
class AuditEvent:
    """Single data-quality audit event for the 'Calidad de datos' sheet."""

    action: AuditAction
    category: str
    count: int
    detail: str


@dataclass(frozen=True)
class PortfolioData:
    """Parsed and validated contents of cartera_clientes.xlsx."""

    clients: dict[str, ClientRecord] = field(default_factory=dict)
    promises: dict[str, list[PaymentPromise]] = field(default_factory=dict)
    disputes: dict[str, InvoiceDispute] = field(default_factory=dict)
    audit_events: list[AuditEvent] = field(default_factory=list)