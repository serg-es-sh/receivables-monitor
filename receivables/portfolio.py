"""Direct openpyxl reader and validator for cartera_clientes.xlsx (zero float contact)."""

from __future__ import annotations

import re
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

from receivables.errors import UserFacingError
from receivables.i18n import Translator
from receivables.models import (
    AuditEvent,
    ClientRecord,
    InvoiceDispute,
    PaymentPromise,
    PortfolioData,
)

MONEY_CLEAN_RE = re.compile(r"[^\d,.\-]")


def format_id_list(ids: list[str], limit: int = 5) -> str:
    """Format up to `limit` unique identifiers as 'ID1, ID2 (+N)'."""
    unique = list(dict.fromkeys(ids))
    if not unique:
        return "—"
    shown = unique[:limit]
    extra = len(unique) - len(shown)
    base = ", ".join(shown)
    return f"{base} (+{extra})" if extra > 0 else base


def parse_money_cell(value: Any) -> tuple[Decimal, bool]:
    """Parse an Excel cell into Decimal without passing through float.

    Args:
        value: Raw openpyxl cell value.

    Returns:
        Tuple of (Decimal amount rounded to 2 decimals, was_text_converted).
    """
    if value is None or value == "":
        return Decimal("0.00"), False
    if isinstance(value, Decimal):
        return value.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP), False
    if isinstance(value, int):
        return Decimal(value).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP), False
    if isinstance(value, float):
        return Decimal(str(value)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP), False

    raw_text = str(value).strip()
    cleaned = MONEY_CLEAN_RE.sub("", raw_text)
    if not cleaned:
        return Decimal("0.00"), True

    if "," in cleaned and "." in cleaned:
        # Spanish format: 3.000,50 -> 3000.50
        normalized = cleaned.replace(".", "").replace(",", ".")
    elif "." in cleaned:
        parts = cleaned.split(".")
        # Treat '3.000' or '12.500' as thousands separator when 3 digits follow dot
        if len(parts[-1]) == 3 and all(len(p) == 3 for p in parts[1:]):
            normalized = "".join(parts)
        else:
            normalized = cleaned
    elif "," in cleaned:
        normalized = cleaned.replace(",", ".")
    else:
        normalized = cleaned

    try:
        amount = Decimal(normalized).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    except InvalidOperation:
        return Decimal("0.00"), True
    return amount, True


def _parse_excel_date(value: Any) -> date | None:
    """Parse an Excel date, datetime, or ISO string cell into a date."""
    if value is None or value == "":
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = str(value).strip()
    if not text:
        return None
    return date.fromisoformat(text[:10])


def load_portfolio(
    path: Path,
    translator: Translator,
    director_name: str,
) -> PortfolioData:
    """Load and validate cartera_clientes.xlsx using openpyxl.

    Args:
        path: Path to cartera_clientes.xlsx.
        translator: Active Translator instance.
        director_name: Fallback manager name when 'comercial' is blank.

    Returns:
        Validated PortfolioData with audit events.
    """
    if not path.exists():
        raise UserFacingError(translator.t("errors.portfolio_not_found", path=str(path)))

    wb = load_workbook(path, data_only=True, read_only=True)
    try:
        for required_sheet in ("Clientes", "Promesas", "Disputas"):
            if required_sheet not in wb.sheetnames:
                raise UserFacingError(
                    translator.t("errors.portfolio_missing_sheet", sheet=required_sheet)
                )

        clients: dict[str, ClientRecord] = {}
        text_limit_ids: list[str] = []
        duplicate_ids: list[str] = []
        missing_manager_ids: list[str] = []
        raw_client_rows = 0

        ws_clients = wb["Clientes"]
        for row in ws_clients.iter_rows(min_row=2, values_only=True):
            if not row or not row[0]:
                continue
            raw_client_rows += 1
            cid = str(row[0]).strip()
            name = str(row[1] or "").strip()
            raw_manager = str(row[2] or "").strip()
            phone = str(row[3] or "").strip()
            limit_val, was_text = parse_money_cell(row[4] if len(row) > 4 else None)

            if was_text:
                text_limit_ids.append(cid)

            if not raw_manager:
                manager = director_name
                missing_manager_ids.append(cid)
            else:
                manager = raw_manager

            record = ClientRecord(
                contact_id=cid,
                name=name,
                manager=manager,
                phone=phone,
                credit_limit=limit_val,
            )

            if cid in clients:
                duplicate_ids.append(cid)
                existing = clients[cid]
                # Conservative credit control: keep the lower credit limit
                chosen_limit = min(existing.credit_limit, record.credit_limit)
                clients[cid] = ClientRecord(
                    contact_id=cid,
                    name=existing.name or record.name,
                    manager=existing.manager if existing.manager != director_name else record.manager,
                    phone=existing.phone or record.phone,
                    credit_limit=chosen_limit,
                )
            else:
                clients[cid] = record

        promises: dict[str, list[PaymentPromise]] = {}
        ws_promises = wb["Promesas"]
        for row in ws_promises.iter_rows(min_row=2, values_only=True):
            if not row or not row[0]:
                continue
            cid = str(row[0]).strip()
            p_date = _parse_excel_date(row[1] if len(row) > 1 else None)
            if p_date is None:
                continue
            p_amount, _ = parse_money_cell(row[2] if len(row) > 2 else None)
            note = str(row[3] or "").strip() if len(row) > 3 else ""
            promises.setdefault(cid, []).append(
                PaymentPromise(contact_id=cid, promise_date=p_date, amount=p_amount, note=note)
            )

        disputes: dict[str, InvoiceDispute] = {}
        ws_disputes = wb["Disputas"]
        for row in ws_disputes.iter_rows(min_row=2, values_only=True):
            if not row or not row[0]:
                continue
            doc_num = str(row[0]).strip()
            reason = str(row[1] or "").strip() if len(row) > 1 else ""
            disputes[doc_num] = InvoiceDispute(document_number=doc_num, reason=reason)
    finally:
        wb.close()

    audit_events: list[AuditEvent] = [
        AuditEvent(
            action="info",
            category=translator.t("audit.categories.excel_clients_loaded"),
            count=raw_client_rows,
            detail=translator.t("audit.detail_all_ok", count=raw_client_rows),
        )
    ]
    if text_limit_ids:
        audit_events.append(
            AuditEvent(
                action="converted",
                category=translator.t("audit.categories.text_limit_parsed"),
                count=len(text_limit_ids),
                detail=format_id_list(text_limit_ids),
            )
        )
    if duplicate_ids:
        audit_events.append(
            AuditEvent(
                action="corrected",
                category=translator.t("audit.categories.duplicate_client_resolved"),
                count=len(duplicate_ids),
                detail=format_id_list(duplicate_ids),
            )
        )
    if missing_manager_ids:
        audit_events.append(
            AuditEvent(
                action="corrected",
                category=translator.t("audit.categories.missing_manager_assigned"),
                count=len(missing_manager_ids),
                detail=format_id_list(missing_manager_ids),
            )
        )

    return PortfolioData(
        clients=clients,
        promises=promises,
        disputes=disputes,
        audit_events=audit_events,
    )