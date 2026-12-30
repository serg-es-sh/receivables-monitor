"""Telegram notification builder and idempotent sender."""

from __future__ import annotations

import logging
from datetime import date
from decimal import Decimal
from typing import Any

import httpx

from receivables.errors import UserFacingError
from receivables.i18n import Translator
from receivables.rules import AnalysisResult, CallListItem
from receivables.state import DeliveryStateStore

logger = logging.getLogger(__name__)


def _weekday_name(day: date, translator: Translator) -> str:
    """Return localized weekday name for a date."""
    names = [w.strip() for w in translator.t("telegram.weekdays").split(",")]
    return names[day.weekday()]


def build_manager_message(
    manager: str,
    result: AnalysisResult,
    translator: Translator,
) -> str:
    """Format the daily Telegram message for a single sales manager.

    Args:
        manager: Sales manager name.
        result: Completed AnalysisResult.
        translator: Active Translator.

    Returns:
        Localized plain-text message.
    """
    my_calls: list[CallListItem] = [c for c in result.call_today if c.manager == manager]
    my_holds = [h.client_name for h in result.credit_holds if h.manager == manager]

    header = translator.t(
        "telegram.manager_header",
        weekday=_weekday_name(result.as_of, translator),
        date=result.as_of.strftime("%d/%m/%Y"),
        manager=manager,
    )
    lines: list[str] = [header]

    if not my_calls:
        lines.append(translator.t("telegram.manager_no_calls"))
    else:
        total_overdue = sum((c.overdue_eur for c in my_calls), Decimal("0.00"))
        lines.append(
            translator.t(
                "telegram.manager_summary",
                count=len(my_calls),
                amount=translator.format_eur(total_overdue, decimals=0),
            )
        )
        lines.append("")
        for idx, item in enumerate(my_calls, start=1):
            lines.append(
                translator.t(
                    "telegram.manager_item",
                    idx=idx,
                    client=item.client_name,
                    amount=translator.format_eur(item.overdue_eur, decimals=0),
                    days=item.oldest_days,
                )
            )
            if item.broken_promise_date is not None:
                lines.append(
                    translator.t(
                        "telegram.manager_promise_note",
                        date=item.broken_promise_date.strftime("%d/%m"),
                    )
                )

    if my_holds:
        lines.append("")
        lines.append(
            translator.t(
                "telegram.manager_hold_footer",
                clients=", ".join(my_holds),
            )
        )

    return "\n".join(lines)


def build_director_message(
    director_name: str,
    result: AnalysisResult,
    translator: Translator,
) -> str:
    """Format the daily executive summary message for the director."""
    header = translator.t(
        "telegram.director_header",
        weekday=_weekday_name(result.as_of, translator),
        date=result.as_of.strftime("%d/%m/%Y"),
    )
    body = translator.t(
        "telegram.director_body",
        total_debt=translator.format_eur(result.total_net_debt_eur, decimals=0),
        overdue=translator.format_eur(result.total_overdue_eur, decimals=0),
        overdue_pct=result.overdue_pct,
        over_60d=translator.format_eur(result.over_60d_eur, decimals=0),
        call_count=len(result.call_today),
        hold_count=len(result.credit_holds),
    )
    lines = [header, body]

    unassigned_calls = [c for c in result.call_today if c.manager == director_name]
    if unassigned_calls:
        lines.append(
            translator.t("telegram.director_unassigned", count=len(unassigned_calls))
        )

    return "\n".join(lines)


class TelegramNotifier:
    """Idempotent Telegram Bot API sender backed by DeliveryStateStore."""

    def __init__(
        self,
        bot_token: str,
        state_store: DeliveryStateStore,
        translator: Translator,
        timeout_seconds: float = 10.0,
        transport: httpx.BaseTransport | None = None,
    ) -> None:
        """Initialize the Telegram notifier.

        Args:
            bot_token: Telegram Bot API token (never logged).
            state_store: SQLite state store for idempotency.
            translator: Active Translator.
            timeout_seconds: HTTP request timeout.
            transport: Optional httpx transport for testing.
        """
        self._token = bot_token
        self._state = state_store
        self._t = translator
        self._timeout = timeout_seconds
        self._transport = transport
        logging.getLogger("httpx").setLevel(logging.WARNING)
        logging.getLogger("httpcore").setLevel(logging.WARNING)
        
    def send_message(
        self,
        run_date: date,
        recipient: str,
        chat_id: str,
        text: str,
        force: bool = False,
    ) -> str:
        """Send a Telegram message with idempotency and stuck-send protection.

        Args:
            run_date: Reference report date.
            recipient: Logical recipient name (manager or director).
            chat_id: Target Telegram chat_id.
            text: Message body.
            force: If True, resend even if already marked 'sent' today.

        Returns:
            Outcome string: 'sent', 'skipped_sent', or 'skipped_stuck'.
        """
        date_key = run_date.isoformat()
        existing = self._state.get_status(date_key, recipient)

        if existing == "sending":
            logger.warning(
                self._t.t("cli.telegram_skipped_stuck", recipient=recipient, date=date_key)
            )
            return "skipped_stuck"

        if existing == "sent" and not force:
            logger.info(
                self._t.t("cli.telegram_skipped_sent", recipient=recipient, date=date_key)
            )
            return "skipped_sent"

        self._state.mark_status(date_key, recipient, "sending")
        url = f"https://api.telegram.org/bot{self._token}/sendMessage"
        payload: dict[str, Any] = {"chat_id": chat_id, "text": text}

        try:
            with httpx.Client(timeout=self._timeout, transport=self._transport) as client:
                response = client.post(url, json=payload)
            if response.status_code != 200:
                self._state.mark_status(date_key, recipient, "failed")
                raise UserFacingError(
                    self._t.t("errors.telegram_send_failed", recipient=recipient)
                )
        except UserFacingError:
            raise
        except Exception as exc:
            # Leave status as 'sending' on network ambiguity or mark failed?
            # Spec: status 'sending' is written before send; if it hangs/crashes mid-flight,
            # next run warns and does not auto-resend.
            raise UserFacingError(
                self._t.t("errors.telegram_send_failed", recipient=recipient)
            ) from exc

        self._state.mark_status(date_key, recipient, "sent")
        logger.info(self._t.t("cli.telegram_sent", recipient=recipient))
        return "sent"