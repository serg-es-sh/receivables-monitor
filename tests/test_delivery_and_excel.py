"""Tests for SQLite delivery state, Telegram notifier, Excel builder, and end-to-end pipeline."""

from __future__ import annotations

import json
import logging
from datetime import date
from decimal import Decimal
from pathlib import Path

import httpx
import pytest
from openpyxl import load_workbook

from generate_demo import generate_demo_data
from mock_api.app import create_app
import receivables.__main__ as cli
from receivables.__main__ import run_pipeline
from receivables.errors import ApiUnavailableError, UserFacingError
from receivables.i18n import Translator
from receivables.models import ClientRecord, Invoice, PortfolioData
from receivables.notifier import TelegramNotifier, build_manager_message, build_director_message
from receivables.rules import analyze_receivables
from receivables.state import DeliveryStateStore
from tests.test_holded_client import SyncASGITransport


class FakeTelegramTransport(httpx.BaseTransport):
    """In-memory mock transport for Telegram Bot API."""

    def __init__(self, status_code: int = 200) -> None:
        """Initialize the fake transport."""
        self.status_code = status_code
        self.sent_payloads: list[bytes] = []

    def handle_request(self, request: httpx.Request) -> httpx.Response:
        """Record the request payload and returns a simulated Telegram API response."""
        self.sent_payloads.append(request.content)
        return httpx.Response(status_code=self.status_code, json={"ok": self.status_code == 200})


def test_telegram_idempotency_and_stuck_sending(
    tmp_path: Path, caplog: pytest.LogCaptureFixture
) -> None:
    """Second run on same day skips; stuck 'sending' warns and does not auto-resend; --force overrides 'sent'."""
    store = DeliveryStateStore(tmp_path / "state.db")
    transport = FakeTelegramTransport()
    secret_token = "123456:TELEGRAM_SECRET_BOT_TOKEN"
    notifier = TelegramNotifier(
        bot_token=secret_token,
        state_store=store,
        translator=Translator("es"),
        transport=transport,
    )
    run_day = date(2027, 1, 11)

    with caplog.at_level(logging.INFO):
        assert notifier.send_message(run_day, "Marta", "chat_1", "Hola Marta") == "sent"
        assert notifier.send_message(run_day, "Marta", "chat_1", "Hola Marta") == "skipped_sent"
        assert notifier.send_message(run_day, "Marta", "chat_1", "Hola Marta", force=True) == "sent"

        # Simulate a crash mid-send leaving 'sending' in SQLite
        store.mark_status(run_day.isoformat(), "Carlos", "sending")
        assert notifier.send_message(run_day, "Carlos", "chat_2", "Hola Carlos") == "skipped_stuck"
        assert notifier.send_message(run_day, "Carlos", "chat_2", "Hola Carlos", force=True) == "sent"

    assert len(transport.sent_payloads) == 3
    assert secret_token not in caplog.text


def test_manager_message_contains_only_own_clients() -> None:
    """Each manager receives strictly their own clients."""
    as_of = date(2027, 1, 11)
    invoices = [
        Invoice("i1", "FAC-1", "c1", "Talleres Marta", date(2026, 11, 1), date(2026, 12, 1),
                Decimal("500.00"), Decimal("0.00"), Decimal("500.00"), "EUR", Decimal("1"), "pending"),
        Invoice("i2", "FAC-2", "c2", "Talleres Carlos", date(2026, 11, 1), date(2026, 12, 1),
                Decimal("700.00"), Decimal("0.00"), Decimal("700.00"), "EUR", Decimal("1"), "pending"),
    ]
    portfolio = PortfolioData(
        clients={
            "c1": ClientRecord("c1", "Talleres Marta", "Marta", "111", Decimal("5000.00")),
            "c2": ClientRecord("c2", "Talleres Carlos", "Carlos", "222", Decimal("5000.00")),
        }
    )
    t = Translator("es")
    res = analyze_receivables(invoices, [], portfolio, as_of, t)
    msg_marta = build_manager_message("Marta", res, t)

    assert "Talleres Marta" in msg_marta
    assert "Talleres Carlos" not in msg_marta


@pytest.mark.parametrize("locale", ["es", "en"])
def test_e2e_pipeline_excel_structure_and_print_setup(tmp_path: Path, locale: str) -> None:
    """Full pipeline generates 5 print-ready A4 sheets with zero formulas in ES and EN."""
    generate_demo_data()
    app = create_app()
    out_file = tmp_path / f"report_{locale}.xlsx"

    saved = run_pipeline(
        source="mock",
        as_of=date(2027, 1, 11),
        locale=locale,
        send_telegram=False,
        output_path=out_file,
        api_transport=SyncASGITransport(app),
    )
    assert saved.exists()

    wb = load_workbook(saved)
    assert len(wb.sheetnames) == 5

    for idx, ws in enumerate(wb.worksheets):
        assert ws.page_setup.orientation == ws.ORIENTATION_LANDSCAPE
        assert str(ws.page_setup.paperSize) == str(ws.PAPERSIZE_A4)
        assert ws.sheet_properties.pageSetUpPr is not None
        assert ws.sheet_properties.pageSetUpPr.fitToPage is True
        assert ws.page_setup.fitToWidth == 1
        if idx == 0:
            assert ws.page_setup.fitToHeight == 1
            assert ws.print_area is not None
        else:
            assert ws.page_setup.fitToHeight == 0
        # Zero formulas policy
        for row in ws.iter_rows(values_only=True):
            for val in row:
                if isinstance(val, str):
                    assert not val.startswith("="), f"Unexpected formula in {ws.title}: {val}"
    wb.close()


def test_persistent_500_creates_no_report(tmp_path: Path) -> None:
    """On persistent HTTP 500, pipeline raises ApiUnavailableError and writes no Excel file."""
    generate_demo_data()
    app = create_app(fail_modes={"server-error-always"})
    out_file = tmp_path / "should_not_exist.xlsx"

    with pytest.raises(ApiUnavailableError):
        run_pipeline(
            source="mock",
            as_of=date(2027, 1, 11),
            locale="es",
            output_path=out_file,
            api_transport=SyncASGITransport(app),
        )
    assert not out_file.exists()


def test_director_message_lists_unassigned_clients() -> None:
    """Director receives summary plus explicit list of clients without an assigned manager."""
    as_of = date(2027, 1, 11)
    invoices = [
        Invoice(
            "i1", "FAC-1", "c_erp_only", "Construcciones Sin Gestor",
            date(2026, 9, 1), date(2026, 10, 1),
            Decimal("1200.00"), Decimal("0.00"), Decimal("1200.00"),
            "EUR", Decimal("1"), "pending",
        ),
    ]
    t = Translator("es")
    director_name = t.t("roles.director")
    res = analyze_receivables(invoices, [], PortfolioData(), as_of, t)
    msg = build_director_message(director_name, res, t)

    assert "Construcciones Sin Gestor" in msg
    assert "[Retener crédito]" in msg
    assert "100,0%" in msg


@pytest.mark.parametrize(
    ("error", "expected_status"),
    [(httpx.ConnectError("dns"), "failed"), (httpx.ReadTimeout("slow"), "sending")],
)
def test_connection_failure_is_retryable_but_uncertain_delivery_is_not(
    tmp_path: Path, error: Exception, expected_status: str
) -> None:
    """Never-connected attempts may be retried; a read timeout may have been delivered."""

    def _raise(_request: httpx.Request) -> httpx.Response:
        """Simulate a transport-level failure."""
        raise error

    store = DeliveryStateStore(tmp_path / "state.db")
    notifier = TelegramNotifier("T", store, Translator("es"), transport=httpx.MockTransport(_raise))
    with pytest.raises(UserFacingError):
        notifier.send_message(date(2027, 1, 11), "Marta", "1", "Hola")
    assert store.get_status("2027-01-11", "Marta") == expected_status


def test_one_bad_chat_id_does_not_block_other_recipients(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
) -> None:
    """Remaining managers and the director still get their message; the run ends with an error."""
    chats = {"MARTA": "bad", "CARLOS": "2", "LUCIA": "", "JAVIER": "4"}
    monkeypatch.setenv("TELEGRAM_BOT_TOKEN", "T")
    for name, chat in chats.items():
        monkeypatch.setenv(f"TELEGRAM_CHAT_MANAGER_{name}", chat)
    monkeypatch.setenv("TELEGRAM_CHAT_DIRECTOR", "5")
    monkeypatch.setattr(
        cli, "DeliveryStateStore", lambda _path: DeliveryStateStore(tmp_path / "state.db")
    )
    reached: list[str] = []

    def _telegram(request: httpx.Request) -> httpx.Response:
        """Reject only the invalid chat."""
        chat_id = json.loads(request.content)["chat_id"]
        reached.append(chat_id)
        return httpx.Response(400 if chat_id == "bad" else 200, json={})

    generate_demo_data()
    out_file = tmp_path / "report.xlsx"
    with pytest.raises(UserFacingError, match="Marta"):
        run_pipeline(
            source="mock",
            as_of=date(2027, 1, 11),
            locale="es",
            send_telegram=True,
            output_path=out_file,
            api_transport=SyncASGITransport(create_app()),
            telegram_transport=httpx.MockTransport(_telegram),
        )
    assert reached == ["bad", "2", "4", "5"]
    assert out_file.exists()
    assert "TELEGRAM_CHAT_MANAGER_LUCIA" in capsys.readouterr().out
