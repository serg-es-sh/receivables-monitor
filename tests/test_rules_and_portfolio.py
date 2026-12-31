"""Tests for business rules, spec control example, and portfolio Excel parsing."""

from __future__ import annotations

from datetime import date
from decimal import Decimal
from pathlib import Path

from generate_demo import generate_demo_data
from receivables.i18n import Translator
from receivables.models import (
    ClientRecord,
    CreditNote,
    Invoice,
    InvoiceDispute,
    PaymentPromise,
    PortfolioData,
)
from receivables.portfolio import load_portfolio, parse_money_cell
from receivables.rules import analyze_receivables


def _make_invoice(
    doc_num: str,
    amount: str,
    due: date | None,
    contact_id: str = "c_001",
    contact_name: str = "Talleres Ría",
) -> Invoice:
    """Create a minimal Invoice for rule testing."""
    dec = Decimal(amount)
    return Invoice(
        id=f"id_{doc_num}",
        document_number=doc_num,
        contact_id=contact_id,
        contact_name=contact_name,
        issue_date=date(2026, 9, 1),
        due_date=due,
        total=dec,
        payments_total=Decimal("0.00"),
        payments_pending=dec,
        currency="EUR",
        currency_change=Decimal("1"),
        status="pending",
    )


def test_spec_control_example_exact_numbers() -> None:
    """Control example (as_of=2027-01-11) matches spec to the exact cent and euro-day."""
    as_of = date(2027, 1, 11)
    invoices = [
        _make_invoice("F-1", "900.00", date(2027, 1, 11)),   # 0 days -> not_due -> 0
        _make_invoice("F-2", "500.00", date(2026, 12, 31)),  # 11 days -> 1_30 -> 5,500
        _make_invoice("F-3", "1200.00", date(2026, 11, 12)), # 60 days -> 31_60 -> 72,000
        _make_invoice("F-4", "300.00", date(2026, 11, 11)),  # 61 days -> 61_90 -> 18,300
        _make_invoice("F-5", "250.00", date(2026, 10, 13)),  # 90 days -> 61_90 -> 22,500
        _make_invoice("F-6", "100.00", date(2026, 10, 12)),  # 91 days -> over_90 -> 9,100
        _make_invoice("F-7", "400.00", None),                # no due_date -> Calidad de datos
    ]
    portfolio = PortfolioData(
        clients={
            "c_001": ClientRecord(
                contact_id="c_001",
                name="Talleres Ría",
                manager="Marta",
                phone="+34 981 111 222",
                credit_limit=Decimal("5000.00"),
            )
        }
    )

    res = analyze_receivables(invoices, [], portfolio, as_of, Translator("es"))

    assert res.total_net_debt_eur == Decimal("3650.00")
    assert res.total_overdue_eur == Decimal("2350.00")
    assert res.total_euro_days == 127400
    assert res.over_60d_eur == Decimal("650.00")

    bucket_map = {b.bucket: b.amount_eur for b in res.buckets}
    assert bucket_map["not_due"] == Decimal("900.00")
    assert bucket_map["1_30"] == Decimal("500.00")
    assert bucket_map["31_60"] == Decimal("1200.00")
    assert bucket_map["61_90"] == Decimal("550.00")
    assert bucket_map["over_90"] == Decimal("100.00")
    assert bucket_map["no_due_date"] == Decimal("400.00")


def test_credit_notes_disputes_and_promises_rules() -> None:
    """Credit notes reduce net debt; disputes & active promises exclude from Llamar hoy."""
    as_of = date(2027, 1, 11)
    invoices = [
        # Client A: disputed overdue invoice -> must NOT appear in Llamar hoy
        _make_invoice("FAC-A1", "800.00", date(2026, 12, 1), contact_id="c_A", contact_name="Cliente A"),
        # Client B: active promise -> must NOT appear in Llamar hoy
        _make_invoice("FAC-B1", "600.00", date(2026, 12, 1), contact_id="c_B", contact_name="Cliente B"),
        # Client C: broken promise -> MUST be at the very top of Llamar hoy
        _make_invoice("FAC-C1", "300.00", date(2026, 12, 20), contact_id="c_C", contact_name="Cliente C"),
        # Client D: huge overdue without promise -> second after broken promise
        _make_invoice("FAC-D1", "2000.00", date(2026, 11, 1), contact_id="c_D", contact_name="Cliente D"),
    ]
    credit_notes = [
        CreditNote(
            id="cn_1",
            document_number="ABN-1",
            contact_id="c_D",
            contact_name="Cliente D",
            issue_date=date(2026, 12, 15),
            due_date=date(2026, 12, 15),
            total=Decimal("500.00"),
            payments_total=Decimal("0.00"),
            payments_pending=Decimal("500.00"),
            currency="EUR",
            currency_change=Decimal("1"),
            status="pending",
        )
    ]
    portfolio = PortfolioData(
        clients={
            "c_A": ClientRecord("c_A", "Cliente A", "Marta", "111", Decimal("5000.00")),
            "c_B": ClientRecord("c_B", "Cliente B", "Marta", "222", Decimal("5000.00")),
            "c_C": ClientRecord("c_C", "Cliente C", "Marta", "333", Decimal("5000.00")),
            "c_D": ClientRecord("c_D", "Cliente D", "Marta", "444", Decimal("1000.00")),
        },
        promises={
            "c_B": [PaymentPromise("c_B", date(2027, 1, 15), Decimal("600.00"), "Transferencia")],
            "c_C": [PaymentPromise("c_C", date(2027, 1, 8), Decimal("300.00"), "Prometido")],
        },
        disputes={"FAC-A1": InvoiceDispute("FAC-A1", "Precio incorrecto")},
    )

    res = analyze_receivables(invoices, credit_notes, portfolio, as_of, Translator("es"))

    # Net debt = 3700 - 500 = 3200
    assert res.total_net_debt_eur == Decimal("3200.00")
    assert res.total_credits_eur == Decimal("500.00")

    # Llamar hoy: only C (broken promise first) and D
    call_ids = [c.contact_id for c in res.call_today]
    assert call_ids == ["c_C", "c_D"]
    assert res.call_today[1].credits_eur == Decimal("500.00")

    # Retener crédito: D has net_debt 1500 > limit 1000 AND > 60 days overdue
    hold_ids = [h.contact_id for h in res.credit_holds]
    assert hold_ids == ["c_D"]
    assert res.credit_holds[0].net_debt_eur == Decimal("1500.00")
    assert res.credit_holds[0].excess_eur == Decimal("500.00")


def test_parse_money_cell_and_portfolio_audit(tmp_path: Path) -> None:
    """Text limits like '3.000 €' parse cleanly to Decimal and dirty cases are audited."""
    assert parse_money_cell("3.000 €") == (Decimal("3000.00"), True)
    assert parse_money_cell("12.500,75 €") == (Decimal("12500.75"), True)
    assert parse_money_cell("3,000.50 €") == (Decimal("3000.50"), True)
    assert parse_money_cell("3,000 €") == (Decimal("3000.00"), True)
    assert parse_money_cell(Decimal("4000")) == (Decimal("4000.00"), False)
    
    generate_demo_data(output_dir=tmp_path)
    portfolio = load_portfolio(tmp_path / "cartera_clientes.xlsx", Translator("es"), "Dirección")
    
    actions = {ev.action for ev in portfolio.audit_events}
    assert {"info", "converted", "corrected"}.issubset(actions)
    assert all(ev.detail and ev.detail.strip() for ev in portfolio.audit_events)