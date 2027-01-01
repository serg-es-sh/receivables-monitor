"""Pure-Python Decimal business rules for receivables aging, calls, and credit holds."""

from __future__ import annotations

from dataclasses import dataclass, field, replace
from datetime import date
from decimal import Decimal, ROUND_HALF_UP

from receivables.i18n import Translator
from receivables.models import (
    AgingBucket,
    AuditEvent,
    CreditNote,
    Invoice,
    PaymentPromise,
    PortfolioData,
)
from receivables.portfolio import format_id_list

ZERO = Decimal("0.00")
BUCKET_ORDER: tuple[AgingBucket, ...] = (
    "not_due",
    "1_30",
    "31_60",
    "61_90",
    "over_90",
    "no_due_date",
)


def _d2(val: Decimal) -> Decimal:
    """Round Decimal to 2 decimal places (EUR cents) using ROUND_HALF_UP."""
    return val.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def classify_aging(as_of: date, due_date: date | None) -> tuple[int | None, AgingBucket]:
    """Compute overdue days and aging bucket for an invoice."""
    if due_date is None:
        return None, "no_due_date"
    days = (as_of - due_date).days
    if days <= 0:
        return days, "not_due"
    if days <= 30:
        return days, "1_30"
    if days <= 60:
        return days, "31_60"
    if days <= 90:
        return days, "61_90"
    return days, "over_90"


@dataclass(frozen=True)
class RulesConfig:
    """Thresholds loaded from config/settings.yaml."""

    min_overdue_to_call_eur: Decimal = Decimal("50.00")
    max_clients_per_manager: int = 10
    credit_hold_overdue_days: int = 60
    credit_hold_overdue_eur: Decimal = Decimal("300.00")
    director_name: str = ""


@dataclass(frozen=True)
class EvaluatedInvoice:
    """Single invoice enriched with aging, dispute status, and euro-days."""

    invoice: Invoice
    days_overdue: int | None
    bucket: AgingBucket
    euro_days: int
    is_disputed: bool
    dispute_reason: str
    manager: str


@dataclass(frozen=True)
class CallListItem:
    """Action row for the 'Llamar hoy' sheet and Telegram manager alerts."""

    contact_id: str
    client_name: str
    phone: str
    manager: str
    overdue_eur: Decimal
    credits_eur: Decimal
    oldest_days: int
    invoice_numbers: tuple[str, ...]
    euro_days: int
    broken_promise_date: date | None
    reason: str


@dataclass(frozen=True)
class CreditHoldItem:
    """Action row for the 'Retener crédito' sheet."""

    contact_id: str
    client_name: str
    manager: str
    net_debt_eur: Decimal
    credit_limit_eur: Decimal | None
    excess_eur: Decimal
    credits_eur: Decimal
    over_60d_eur: Decimal
    reason: str


@dataclass(frozen=True)
class BucketSummary:
    """Aggregated totals for one aging bucket."""

    bucket: AgingBucket
    invoice_count: int
    amount_eur: Decimal
    share_pct: Decimal


@dataclass(frozen=True)
class AnalysisResult:
    """Complete analytical output ready for Excel export and Telegram delivery."""

    as_of: date
    total_gross_debt_eur: Decimal
    total_credits_eur: Decimal
    total_net_debt_eur: Decimal
    total_overdue_eur: Decimal
    overdue_pct: Decimal
    over_60d_eur: Decimal
    over_60d_threshold_days: int
    top5_share_pct: Decimal
    total_euro_days: int
    buckets: list[BucketSummary]
    call_today: list[CallListItem]
    credit_holds: list[CreditHoldItem]
    evaluated_invoices: list[EvaluatedInvoice]
    max_clients_per_message: int = 10
    audit_events: list[AuditEvent] = field(default_factory=list)


def _evaluate_invoices(
    invoices: list[Invoice],
    portfolio: PortfolioData,
    as_of: date,
    director_name: str,
) -> tuple[list[EvaluatedInvoice], list[str], list[str], set[str]]:
    """Enrich invoices with aging, dispute flags, and assigned managers."""
    evaluated: list[EvaluatedInvoice] = []
    no_due_ids: list[str] = []
    erp_missing_client_ids: list[str] = []
    open_doc_numbers: set[str] = set()

    for inv in invoices:
        open_doc_numbers.add(inv.document_number)
        days, bucket = classify_aging(as_of, inv.due_date)
        if bucket == "no_due_date":
            no_due_ids.append(inv.document_number or inv.id)

        euro_days = (
            int((inv.payments_pending * Decimal(days)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
            if days is not None and days > 0
            else 0
        )

        dispute = portfolio.disputes.get(inv.document_number)
        client_rec = portfolio.clients.get(inv.contact_id)
        if client_rec is None:
            erp_missing_client_ids.append(inv.contact_id)
            manager = director_name
        else:
            manager = client_rec.manager

        evaluated.append(
            EvaluatedInvoice(
                invoice=inv,
                days_overdue=days,
                bucket=bucket,
                euro_days=euro_days,
                is_disputed=dispute is not None,
                dispute_reason=dispute.reason if dispute is not None else "",
                manager=manager,
            )
        )
    return evaluated, no_due_ids, erp_missing_client_ids, open_doc_numbers


def _uncovered_by_promises(
    claimable: Decimal,
    promises: list[PaymentPromise],
    as_of: date,
) -> Decimal:
    """Return the overdue amount not covered by promises that are still in force.

    Args:
        claimable: Overdue amount to claim, net of credit notes.
        promises: All payment promises of the client.
        as_of: Reference date; promises dated today or later are in force.

    Returns:
        Remaining amount, never negative. A promise without amount covers everything.
    """
    active = [p for p in promises if p.promise_date >= as_of]
    if any(p.amount <= ZERO for p in active):
        return ZERO
    return max(claimable - sum((p.amount for p in active), ZERO), ZERO)


def _evaluate_clients(
    evaluated: list[EvaluatedInvoice],
    credits_by_client: dict[str, Decimal],
    portfolio: PortfolioData,
    as_of: date,
    translator: Translator,
    cfg: RulesConfig,
) -> tuple[dict[str, Decimal], list[CallListItem], list[CreditHoldItem]]:
    """Aggregate client balances, prioritized call list, and credit-hold recommendations."""
    inv_by_client: dict[str, list[EvaluatedInvoice]] = {}
    for ev in evaluated:
        inv_by_client.setdefault(ev.invoice.contact_id, []).append(ev)

    all_client_ids = sorted(set(inv_by_client.keys()) | set(credits_by_client.keys()))
    client_net_debts: dict[str, Decimal] = {}
    raw_call_items: list[CallListItem] = []
    credit_holds: list[CreditHoldItem] = []

    for cid in all_client_ids:
        c_invs = inv_by_client.get(cid, [])
        gross = sum((e.invoice.payments_pending for e in c_invs), ZERO)
        credits = credits_by_client.get(cid, ZERO)
        net_debt = _d2(gross - credits)
        client_net_debts[cid] = net_debt

        client_rec = portfolio.clients.get(cid)
        client_name = (
            client_rec.name
            if client_rec is not None and client_rec.name
            else (c_invs[0].invoice.contact_name if c_invs else cid)
        )
        phone = client_rec.phone if client_rec is not None else ""
        manager = client_rec.manager if client_rec is not None else cfg.director_name
        credit_limit = client_rec.credit_limit if client_rec is not None else None

        undisputed_overdue = [
            e for e in c_invs if e.days_overdue is not None and e.days_overdue > 0 and not e.is_disputed
        ]
        undisputed_overdue_sum = _d2(
            sum((e.invoice.payments_pending for e in undisputed_overdue), ZERO)
        )
        undisputed_euro_days = sum(e.euro_days for e in undisputed_overdue)
        oldest_days = max((e.days_overdue or 0 for e in undisputed_overdue), default=0)

        c_promises: list[PaymentPromise] = portfolio.promises.get(cid, [])
        # Credit notes offset the oldest debt first: do not chase what we owe the client
        claimable = max(_d2(undisputed_overdue_sum - credits), ZERO)
        uncovered = _uncovered_by_promises(claimable, c_promises, as_of)
        broken_promises = [p for p in c_promises if p.promise_date < as_of]
        latest_broken = max((p.promise_date for p in broken_promises), default=None)

        if uncovered > ZERO and uncovered >= cfg.min_overdue_to_call_eur:
            if latest_broken is not None:
                reason = translator.t("reasons.call_broken_promise", date=latest_broken.strftime("%d/%m"))
            elif uncovered < claimable:
                reason = translator.t(
                    "reasons.call_partial_promise", amount=translator.format_eur(uncovered)
                )
            else:
                reason = translator.t("reasons.call_overdue", days=oldest_days)
            raw_call_items.append(
                CallListItem(
                    contact_id=cid,
                    client_name=client_name,
                    phone=phone,
                    manager=manager,
                    overdue_eur=undisputed_overdue_sum,
                    credits_eur=credits,
                    oldest_days=oldest_days,
                    invoice_numbers=tuple(e.invoice.document_number for e in undisputed_overdue),
                    euro_days=undisputed_euro_days,
                    broken_promise_date=latest_broken,
                    reason=reason,
                )
            )

        over_threshold_undisputed = _d2(
            sum(
                (
                    e.invoice.payments_pending
                    for e in undisputed_overdue
                    if (e.days_overdue or 0) > cfg.credit_hold_overdue_days
                ),
                ZERO,
            )
        )
        excess = (
            _d2(net_debt - credit_limit)
            if credit_limit is not None and net_debt > credit_limit
            else ZERO
        )
        over_limit = excess > ZERO
        over_days_trigger = (
            max(over_threshold_undisputed - credits, ZERO) >= cfg.credit_hold_overdue_eur
        )

        if over_limit or over_days_trigger:
            if over_limit and over_days_trigger:
                hold_reason = translator.t(
                    "reasons.hold_both",
                    excess=translator.format_eur(excess),
                    days=cfg.credit_hold_overdue_days,
                    amount=translator.format_eur(over_threshold_undisputed),
                )
            elif over_limit:
                hold_reason = translator.t("reasons.hold_over_limit", excess=translator.format_eur(excess))
            else:
                hold_reason = translator.t(
                    "reasons.hold_over_60d",
                    days=cfg.credit_hold_overdue_days,
                    amount=translator.format_eur(over_threshold_undisputed),
                )
            credit_holds.append(
                CreditHoldItem(
                    contact_id=cid,
                    client_name=client_name,
                    manager=manager,
                    net_debt_eur=net_debt,
                    credit_limit_eur=credit_limit,
                    excess_eur=excess,
                    credits_eur=credits,
                    over_60d_eur=over_threshold_undisputed,
                    reason=hold_reason,
                )
            )

    raw_call_items.sort(
        key=lambda item: (item.broken_promise_date is None, -item.euro_days, item.client_name)
    )

    credit_holds.sort(key=lambda h: (-h.excess_eur, -h.over_60d_eur, h.client_name))
    return client_net_debts, raw_call_items, credit_holds


def _compute_kpis_and_buckets(
    evaluated: list[EvaluatedInvoice],
    credits_by_client: dict[str, Decimal],
    client_net_debts: dict[str, Decimal],
    overdue_days_threshold: int,
) -> tuple[Decimal, Decimal, Decimal, Decimal, Decimal, Decimal, Decimal, int, list[BucketSummary]]:
    """Compute portfolio-level KPIs and aging bucket summaries."""
    total_gross = _d2(sum((e.invoice.payments_pending for e in evaluated), ZERO))
    total_credits = _d2(sum(credits_by_client.values(), ZERO))
    total_net = _d2(total_gross - total_credits)
    total_overdue = _d2(
        sum(
            (e.invoice.payments_pending for e in evaluated if e.days_overdue is not None and e.days_overdue > 0),
            ZERO,
        )
    )
    overdue_pct = _d2((total_overdue * Decimal("100")) / total_gross) if total_gross > ZERO else ZERO
    over_threshold_total = _d2(
        sum(
            (
                e.invoice.payments_pending
                for e in evaluated
                if e.days_overdue is not None and e.days_overdue > overdue_days_threshold
            ),
            ZERO,
        )
    )
    total_euro_days = sum(e.euro_days for e in evaluated)

    positive_debts = sorted((d for d in client_net_debts.values() if d > ZERO), reverse=True)
    top5_sum = _d2(sum(positive_debts[:5], ZERO))
    top5_share_pct = _d2((top5_sum * Decimal("100")) / total_net) if total_net > ZERO else ZERO

    buckets: list[BucketSummary] = []
    for b in BUCKET_ORDER:
        b_invs = [e for e in evaluated if e.bucket == b]
        b_amount = _d2(sum((e.invoice.payments_pending for e in b_invs), ZERO))
        b_share = _d2((b_amount * Decimal("100")) / total_gross) if total_gross > ZERO else ZERO
        buckets.append(BucketSummary(bucket=b, invoice_count=len(b_invs), amount_eur=b_amount, share_pct=b_share))

    return (
        total_gross,
        total_credits,
        total_net,
        total_overdue,
        overdue_pct,
        over_threshold_total,
        top5_share_pct,
        total_euro_days,
        buckets,
    )


def _build_audit_events(
    invoices_count: int,
    credit_notes_count: int,
    portfolio: PortfolioData,
    erp_missing_client_ids: list[str],
    open_doc_numbers: set[str],
    no_due_ids: list[str],
    translator: Translator,
) -> list[AuditEvent]:
    """Assemble the complete data-quality audit trail."""
    audit_events: list[AuditEvent] = [
        AuditEvent(
            action="info",
            category=translator.t("audit.categories.api_invoices_loaded"),
            count=invoices_count,
            detail=translator.t("audit.detail_all_ok", count=invoices_count),
        ),
        AuditEvent(
            action="info",
            category=translator.t("audit.categories.api_credit_notes_loaded"),
            count=credit_notes_count,
            detail=translator.t("audit.detail_all_ok", count=credit_notes_count),
        ),
        *portfolio.audit_events,
    ]
    if erp_missing_client_ids:
        audit_events.append(
            AuditEvent(
                action="warning",
                category=translator.t("audit.categories.erp_client_missing_in_excel"),
                count=len(set(erp_missing_client_ids)),
                detail=format_id_list(erp_missing_client_ids),
            )
        )
    orphan_disputes = [doc for doc in portfolio.disputes if doc not in open_doc_numbers]
    if orphan_disputes:
        audit_events.append(
            AuditEvent(
                action="discarded",
                category=translator.t("audit.categories.dispute_on_paid_invoice"),
                count=len(orphan_disputes),
                detail=format_id_list(orphan_disputes),
            )
        )
    if no_due_ids:
        audit_events.append(
            AuditEvent(
                action="warning",
                category=translator.t("audit.categories.invoice_without_due_date"),
                count=len(no_due_ids),
                detail=format_id_list(no_due_ids),
            )
        )
    return audit_events


def analyze_receivables(
    invoices: list[Invoice],
    credit_notes: list[CreditNote],
    portfolio: PortfolioData,
    as_of: date,
    translator: Translator,
    config: RulesConfig | None = None,
) -> AnalysisResult:
    """Evaluate all open invoices and credit notes against portfolio rules.

    Args:
        invoices: Outstanding approved invoices fetched from the ERP.
        credit_notes: Outstanding approved credit notes (abonos) from the ERP.
        portfolio: Validated client, promise, and dispute data from Excel.
        as_of: Reference date for aging and promise evaluation.
        translator: Active Translator for localized reasons and audit entries.
        config: Optional business rule thresholds; defaults to RulesConfig().

    Returns:
        Complete AnalysisResult with KPIs, buckets, action lists, and audit log.
    """
    cfg = config or RulesConfig()
    if not cfg.director_name:
        cfg = replace(cfg, director_name=translator.t("roles.director"))
    evaluated, no_due_ids, erp_missing_client_ids, open_doc_numbers = _evaluate_invoices(
        invoices, portfolio, as_of, cfg.director_name
    )

    credits_by_client: dict[str, Decimal] = {}
    for cn in credit_notes:
        credits_by_client[cn.contact_id] = _d2(
            credits_by_client.get(cn.contact_id, ZERO) + abs(cn.payments_pending)
        )

    client_net_debts, call_today, credit_holds = _evaluate_clients(
        evaluated, credits_by_client, portfolio, as_of, translator, cfg
    )
    (
        total_gross,
        total_credits,
        total_net,
        total_overdue,
        overdue_pct,
        over_60d_total,
        top5_share_pct,
        total_euro_days,
        buckets,
    ) = _compute_kpis_and_buckets(
        evaluated, credits_by_client, client_net_debts, cfg.credit_hold_overdue_days
    )
    audit_events = _build_audit_events(
        len(invoices),
        len(credit_notes),
        portfolio,
        erp_missing_client_ids,
        open_doc_numbers,
        no_due_ids,
        translator,
    )

    return AnalysisResult(
        as_of=as_of,
        total_gross_debt_eur=total_gross,
        total_credits_eur=total_credits,
        total_net_debt_eur=total_net,
        total_overdue_eur=total_overdue,
        overdue_pct=overdue_pct,
        over_60d_eur=over_60d_total,
        over_60d_threshold_days=cfg.credit_hold_overdue_days,
        top5_share_pct=top5_share_pct,
        total_euro_days=total_euro_days,
        buckets=buckets,
        call_today=call_today,
        credit_holds=credit_holds,
        evaluated_invoices=evaluated,
        max_clients_per_message=cfg.max_clients_per_manager,
        audit_events=audit_events,
    )