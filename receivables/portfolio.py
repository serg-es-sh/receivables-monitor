"""Direct openpyxl reader and validator for cartera_clientes.xlsx (zero float contact)."""

from __future__ import annotations

import re
import unicodedata
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.worksheet.worksheet import Worksheet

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
DATE_TEXT_FORMATS: tuple[str, ...] = ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y", "%d/%m/%y")


def format_id_list(ids: list[str], limit: int = 5) -> str:
    """Format up to `limit` unique identifiers as 'ID1, ID2 (+N)'."""
    unique = list(dict.fromkeys(ids))
    if not unique:
        return "—"
    shown = unique[:limit]
    extra = len(unique) - len(shown)
    base = ", ".join(shown)
    return f"{base} (+{extra})" if extra > 0 else base


def normalize_numeric_text(raw: str) -> str:
    """Normalize a localized numeric string (ES or EN) to standard dot-decimal format."""
    cleaned = MONEY_CLEAN_RE.sub("", raw.strip())
    if not cleaned:
        return ""

    has_comma = "," in cleaned
    has_dot = "." in cleaned

    if has_comma and has_dot:
        # Whichever separator appears last is the decimal separator
        if cleaned.rfind(",") > cleaned.rfind("."):
            return cleaned.replace(".", "").replace(",", ".")
        return cleaned.replace(",", "")

    if has_dot:
        parts = cleaned.split(".")
        if len(parts[-1]) == 3 and all(len(p) == 3 for p in parts[1:]):
            return "".join(parts)
        return cleaned

    if has_comma:
        parts = cleaned.split(",")
        if len(parts[-1]) == 3 and all(len(p) == 3 for p in parts[1:]):
            return "".join(parts)
        return cleaned.replace(",", ".")

    return cleaned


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

    normalized = normalize_numeric_text(str(value))
    if not normalized:
        return Decimal("0.00"), True
    try:
        amount = Decimal(normalized).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    except InvalidOperation:
        return Decimal("0.00"), True
    return amount, True


def parse_date_text(text: str) -> date | None:
    """Parse ISO or day-first text (08/01/2027 = 8 January); return None if unrecognized."""
    cleaned = text.strip().split("T")[0].split(" ")[0]
    for fmt in DATE_TEXT_FORMATS:
        try:
            return datetime.strptime(cleaned, fmt).date()
        except ValueError:
            continue
    return None


def _parse_limit_cell(value: Any) -> tuple[Decimal | None, bool]:
    """Parse a credit limit cell.

    Args:
        value: Raw openpyxl cell value.

    Returns:
        Tuple of (positive limit or None when blank, zero or unreadable, was_text_converted).
    """
    amount, was_text = parse_money_cell(value)
    if amount <= Decimal("0.00"):
        return None, False
    return amount, was_text


def _name_key(name: str) -> str:
    """Return a comparison key ignoring case, accents and extra spaces."""
    decomposed = unicodedata.normalize("NFKD", name)
    without_accents = "".join(ch for ch in decomposed if not unicodedata.combining(ch))
    return " ".join(without_accents.casefold().split())


def _strictest_limit(first: Decimal | None, second: Decimal | None) -> Decimal | None:
    """Return the lowest known limit; a missing limit never overrides a real one."""
    known = [limit for limit in (first, second) if limit is not None]
    return min(known) if known else None


def _parse_excel_date(value: Any) -> date | None:
    """Parse an Excel date, datetime, or text cell; return None if blank or unrecognized."""
    if value is None or value == "":
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    return parse_date_text(str(value))


def _load_clients(
    ws: Worksheet,
    director_name: str,
    known_managers: tuple[str, ...] | None = None,
) -> tuple[dict[str, ClientRecord], int, list[str], list[str], list[str], list[str]]:
    """Parse the Clientes sheet and collect data-quality anomalies."""
    clients: dict[str, ClientRecord] = {}
    canonical = {_name_key(name): name for name in (*(known_managers or ()), director_name)}
    unknown_managers: list[str] = []
    text_limit_ids: list[str] = []
    duplicate_ids: list[str] = []
    missing_manager_ids: list[str] = []
    raw_rows = 0

    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or not row[0]:
            continue
        raw_rows += 1
        cid = str(row[0]).strip()
        name = str(row[1] or "").strip()
        raw_manager = str(row[2] or "").strip()
        phone = str(row[3] or "").strip()
        limit_val, was_text = _parse_limit_cell(row[4] if len(row) > 4 else None)

        if was_text:
            text_limit_ids.append(cid)

        if not raw_manager:
            manager = director_name
            missing_manager_ids.append(cid)
        elif known_managers is None:
            manager = raw_manager
        elif _name_key(raw_manager) in canonical:
            manager = canonical[_name_key(raw_manager)]
        else:
            # Nobody would receive this client: hand it over to the director and report it
            manager = director_name
            unknown_managers.append(f"{raw_manager} ({cid})")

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
            clients[cid] = ClientRecord(
                contact_id=cid,
                name=existing.name or record.name,
                manager=existing.manager if existing.manager != director_name else record.manager,
                phone=existing.phone or record.phone,
                credit_limit=_strictest_limit(existing.credit_limit, record.credit_limit),
            )
        else:
            clients[cid] = record

    return clients, raw_rows, text_limit_ids, duplicate_ids, missing_manager_ids, unknown_managers


def _load_promises(ws: Worksheet) -> tuple[dict[str, list[PaymentPromise]], list[str]]:
    """Parse the Promesas sheet; also return client IDs whose promise date is unreadable."""
    promises: dict[str, list[PaymentPromise]] = {}
    bad_date_ids: list[str] = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or not row[0]:
            continue
        cid = str(row[0]).strip()
        p_date = _parse_excel_date(row[1] if len(row) > 1 else None)
        if p_date is None:
            bad_date_ids.append(cid)
            continue
        p_amount, _ = parse_money_cell(row[2] if len(row) > 2 else None)
        note = str(row[3] or "").strip() if len(row) > 3 else ""
        promises.setdefault(cid, []).append(
            PaymentPromise(contact_id=cid, promise_date=p_date, amount=p_amount, note=note)
        )
    return promises, bad_date_ids


def _load_disputes(ws: Worksheet) -> dict[str, InvoiceDispute]:
    """Parse the Disputas sheet."""
    disputes: dict[str, InvoiceDispute] = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or not row[0]:
            continue
        doc_num = str(row[0]).strip()
        reason = str(row[1] or "").strip() if len(row) > 1 else ""
        disputes[doc_num] = InvoiceDispute(document_number=doc_num, reason=reason)
    return disputes


def load_portfolio(
    path: Path,
    translator: Translator,
    director_name: str,
    sheet_names: dict[str, str] | None = None,
    known_managers: tuple[str, ...] | None = None,
) -> PortfolioData:
    """Load and validate cartera_clientes.xlsx using openpyxl.

    Args:
        path: Path to cartera_clientes.xlsx.
        translator: Active Translator instance.
        director_name: Fallback manager name when 'comercial' is blank.
        sheet_names: Optional mapping for keys 'clients', 'promises', 'disputes'.
        known_managers: Manager names from settings. Names are matched ignoring case and
            accents; clients of unknown managers go to the director. None disables the check.

    Returns:
        Validated PortfolioData with audit events.
    """
    if not path.exists():
        raise UserFacingError(translator.t("errors.portfolio_not_found", path=str(path)))

    names = sheet_names or {"clients": "Clientes", "promises": "Promesas", "disputes": "Disputas"}
    wb = load_workbook(path, data_only=True, read_only=True)
    try:
        for sheet_key in ("clients", "promises", "disputes"):
            sheet_title = names[sheet_key]
            if sheet_title not in wb.sheetnames:
                raise UserFacingError(
                    translator.t("errors.portfolio_missing_sheet", sheet=sheet_title)
                )

        clients, raw_rows, text_ids, dup_ids, missing_mgr_ids, unknown_mgrs = _load_clients(
            wb[names["clients"]], director_name, known_managers
        )
        promises, bad_date_ids = _load_promises(wb[names["promises"]])
        disputes = _load_disputes(wb[names["disputes"]])
    finally:
        wb.close()

    audit_events: list[AuditEvent] = [
        AuditEvent(
            action="info",
            category=translator.t("audit.categories.excel_clients_loaded"),
            count=raw_rows,
            detail=translator.t("audit.detail_all_ok", count=raw_rows),
        )
    ]
    if text_ids:
        audit_events.append(
            AuditEvent(
                action="converted",
                category=translator.t("audit.categories.text_limit_parsed"),
                count=len(text_ids),
                detail=format_id_list(text_ids),
            )
        )
    if dup_ids:
        audit_events.append(
            AuditEvent(
                action="corrected",
                category=translator.t("audit.categories.duplicate_client_resolved"),
                count=len(dup_ids),
                detail=format_id_list(dup_ids),
            )
        )
    if missing_mgr_ids:
        audit_events.append(
            AuditEvent(
                action="corrected",
                category=translator.t("audit.categories.missing_manager_assigned"),
                count=len(missing_mgr_ids),
                detail=format_id_list(missing_mgr_ids),
            )
        )

    no_limit_ids = [cid for cid, rec in clients.items() if rec.credit_limit is None]
    for key, ids in (
        ("audit.categories.unknown_manager_reassigned", unknown_mgrs),
        ("audit.categories.client_without_limit", no_limit_ids),
        ("audit.categories.promise_bad_date", bad_date_ids),
    ):
        if ids:
            audit_events.append(
                AuditEvent(
                    action="warning",
                    category=translator.t(key),
                    count=len(ids),
                    detail=format_id_list(ids),
                )
            )

    return PortfolioData(
        clients=clients,
        promises=promises,
        disputes=disputes,
        audit_events=audit_events,
    )