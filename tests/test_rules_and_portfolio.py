"""Tests for business rules, spec control example, and portfolio Excel parsing."""

from __future__ import annotations

from datetime import date
from decimal import Decimal
from pathlib import Path
from typing import Any

import pytest
from openpyxl import Workbook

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
from receivables.portfolio import load_portfolio, parse_date_text, parse_money_cell
from receivables.notifier import build_manager_message
from receivables.rules import AnalysisResult, RulesConfig, analyze_receivables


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


def _write_portfolio(
    path: Path,
    clients: list[list[Any]],
    promises: list[list[Any]] | None = None,
) -> Path:
    """Write a minimal cartera_clientes.xlsx for parsing tests."""
    wb = Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Clientes"
    for row in [["contact_id", "cliente", "comercial", "teléfono", "límite_crédito"], *clients]:
        ws.append(row)
    ws_promises = wb.create_sheet("Promesas")
    for row in [["contact_id", "fecha_promesa", "importe", "nota"], *(promises or [])]:
        ws_promises.append(row)
    wb.create_sheet("Disputas").append(["nº factura", "motivo"])
    wb.save(path)
    return path


@pytest.mark.parametrize(
    ("text", "expected"),
    [
        ("2027-01-08", date(2027, 1, 8)),
        ("08/01/2027", date(2027, 1, 8)),
        ("8-1-2027", date(2027, 1, 8)),
        ("08.01.2027", date(2027, 1, 8)),
        ("08/01/27", date(2027, 1, 8)),
        ("31/02/2027", None),
        ("la semana que viene", None),
    ],
)
def test_parse_date_text_is_day_first(text: str, expected: date | None) -> None:
    """Spanish day-first dates are accepted; nonsense returns None instead of raising."""
    assert parse_date_text(text) == expected


def test_unreadable_promise_date_is_audited_not_fatal(tmp_path: Path) -> None:
    """A free-text promise date is reported in the audit and the promise is ignored."""
    path = _write_portfolio(
        tmp_path / "c.xlsx",
        [["c1", "A", "Marta", "1", 5000], ["c2", "B", "Marta", "2", 5000]],
        [["c1", "08/01/2027", 100, ""], ["c2", "pronto", 100, ""]],
    )
    t = Translator("es")
    data = load_portfolio(path, t, "Dirección")
    assert data.promises["c1"][0].promise_date == date(2027, 1, 8)
    assert "c2" not in data.promises
    event = next(e for e in data.audit_events if e.category == t.t("audit.categories.promise_bad_date"))
    assert (event.action, event.count, event.detail) == ("warning", 1, "c2")


def test_manager_names_are_matched_and_unknown_go_to_director(tmp_path: Path) -> None:
    """Case, spaces and accents are tolerated; a manager missing from settings is never lost."""
    path = _write_portfolio(
        tmp_path / "c.xlsx",
        [["c1", "A", " marta ", "1", 5000], ["c2", "B", "LUCIA", "2", 5000], ["c3", "C", "Pedro", "3", 5000]],
    )
    t = Translator("es")
    data = load_portfolio(path, t, "Dirección", known_managers=("Marta", "Lucía"))
    assert [data.clients[c].manager for c in ("c1", "c2", "c3")] == ["Marta", "Lucía", "Dirección"]
    details = [e.detail for e in data.audit_events if e.action == "warning"]
    assert details == ["Pedro (c3)"]


def test_blank_limit_never_becomes_unlimited_silently(tmp_path: Path) -> None:
    """Blank or textual limits are audited; a blank duplicate keeps the real limit."""
    path = _write_portfolio(
        tmp_path / "c.xlsx",
        [
            ["c1", "A", "Marta", "1", 5000],
            ["c1", "A", "Marta", "1", None],
            ["c2", "B", "Marta", "2", "pendiente"],
            ["c3", "C", "Marta", "3", "3.000 €"],
        ],
    )
    t = Translator("es")
    data = load_portfolio(path, t, "Dirección")
    assert data.clients["c1"].credit_limit == Decimal("5000.00")
    assert data.clients["c2"].credit_limit is None
    assert data.clients["c3"].credit_limit == Decimal("3000.00")
    by_category = {e.category: e.detail for e in data.audit_events}
    assert by_category[t.t("audit.categories.client_without_limit")] == "c2"
    assert by_category[t.t("audit.categories.text_limit_parsed")] == "c3"


AS_OF = date(2027, 1, 11)


def _analyze_one(
    overdue: str,
    credit: str | None = None,
    promises: list[tuple[date, str]] | None = None,
) -> AnalysisResult:
    """Analyze one client with a single invoice overdue since 2026-10-01."""
    notes = (
        [
            CreditNote("cn", "ABN", "c1", "A", None, None, Decimal(credit), Decimal("0"),
                       Decimal(credit), "EUR", Decimal("1"), "pending")
        ]
        if credit
        else []
    )
    portfolio = PortfolioData(
        clients={"c1": ClientRecord("c1", "A", "Marta", "1", Decimal("50000"))},
        promises={"c1": [PaymentPromise("c1", d, Decimal(a), "") for d, a in promises or []]},
    )
    invoices = [_make_invoice("F1", overdue, date(2026, 10, 1), "c1", "A")]
    return analyze_receivables(invoices, notes, portfolio, AS_OF, Translator("es"))


@pytest.mark.parametrize(
    ("overdue", "credit", "called", "held"),
    [
        ("500.00", "800.00", False, False),  # we owe the client
        ("500.00", "460.00", False, False),  # 40 EUR left, below the 50 EUR threshold
        ("500.00", "450.00", True, False),   # exactly 50 EUR left
        ("500.00", "200.00", True, True),    # exactly 300 EUR left over 60 days
        ("500.00", None, True, True),
    ],
)
def test_credit_notes_offset_overdue_debt(
    overdue: str, credit: str | None, called: bool, held: bool
) -> None:
    """Open credit notes reduce the debt that triggers calls and credit holds."""
    res = _analyze_one(overdue, credit)
    assert (bool(res.call_today), bool(res.credit_holds)) == (called, held)


@pytest.mark.parametrize(
    ("promises", "called"),
    [
        ([(date(2027, 1, 20), "5000")], False),
        ([(date(2027, 1, 20), "100")], True),
        ([(date(2027, 1, 20), "0")], False),                                # no amount: covers all
        ([(date(2027, 1, 11), "3000"), (date(2027, 1, 20), "2000")], False),  # instalments
        ([(date(2027, 1, 10), "5000")], True),                              # broken yesterday
    ],
)
def test_promise_covers_only_its_amount(promises: list[tuple[date, str]], called: bool) -> None:
    """A small promise does not hide a large overdue balance."""
    assert bool(_analyze_one("5000.00", promises=promises).call_today) is called


def test_partial_promise_reason_shows_uncovered_amount() -> None:
    """The call reason states how much has no payment commitment."""
    res = _analyze_one("5000.00", promises=[(date(2027, 1, 20), "100")])
    assert "4.900,00 €" in res.call_today[0].reason


def test_excel_lists_everyone_and_telegram_states_the_rest() -> None:
    """The per-manager limit shortens the message but never hides clients from the report."""
    ids = [f"c{i:02d}" for i in range(13)]
    portfolio = PortfolioData(
        clients={c: ClientRecord(c, f"Cliente {c}", "Marta", "1", Decimal("5000")) for c in ids}
    )
    invoices = [_make_invoice(f"F-{c}", "100.00", date(2026, 12, 1), c, c) for c in ids]
    t = Translator("es")
    res = analyze_receivables(
        invoices, [], portfolio, AS_OF, t, RulesConfig(max_clients_per_manager=10)
    )
    msg = build_manager_message("Marta", res, t)
    assert len(res.call_today) == 13
    assert "13 clientes para llamar hoy · 1.300 € vencidos" in msg
    assert msg.count("Cliente c") == 10
    assert "… y 3 más en el informe Excel (300 €)" in msg
