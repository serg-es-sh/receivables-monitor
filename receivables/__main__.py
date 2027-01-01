"""CLI entry point for receivables-monitor."""

from __future__ import annotations

import argparse
import logging
import os
import sys
from datetime import date
from decimal import Decimal
from pathlib import Path
from typing import Any

import httpx
import yaml
from dotenv import load_dotenv

from receivables.errors import UserFacingError
from receivables.excel_builder import build_excel_report
from receivables.i18n import SUPPORTED_LOCALES, Translator
from receivables.notifier import (
    SendOutcome,
    TelegramNotifier,
    build_director_message,
    build_manager_message,
)
from receivables.portfolio import load_portfolio, parse_date_text
from receivables.rules import AnalysisResult, RulesConfig, analyze_receivables
from receivables.sources.base import ReceivablesSource
from receivables.sources.holded import HoldedClient
from receivables.state import DeliveryStateStore

ROOT_DIR = Path(__file__).resolve().parent.parent
DEFAULT_SETTINGS = ROOT_DIR / "config" / "settings.yaml"


def _load_settings(settings_path: Path) -> dict[str, Any]:
    """Load YAML settings from disk."""
    with settings_path.open("r", encoding="utf-8") as fh:
        return yaml.safe_load(fh)


def _build_source(
    source: str,
    cfg: dict[str, Any],
    translator: Translator,
    api_transport: httpx.BaseTransport | None = None,
) -> ReceivablesSource:
    """Instantiate the configured read-only ERP data source."""
    api_cfg = cfg["api"]
    if source == "mock":
        base_url = os.getenv("MOCK_API_URL", "http://127.0.0.1:8099")
        api_key = "mock-key"
    else:
        base_url = os.getenv("HOLDED_BASE_URL", "https://api.holded.com")
        api_key = os.getenv("HOLDED_API_KEY", "").strip()
        if not api_key:
            raise UserFacingError(translator.t("errors.missing_api_key"))

    return HoldedClient(
        base_url=base_url,
        api_key=api_key,
        translator=translator,
        page_limit=int(api_cfg["page_limit"]),
        timeout_seconds=float(api_cfg["timeout_seconds"]),
        max_retries=int(api_cfg["max_retries"]),
        max_rate_limit_retries=int(api_cfg.get("max_rate_limit_retries", 5)),
        backoff_base_seconds=float(api_cfg["backoff_base_seconds"]),
        default_currency=str(cfg.get("currency", "EUR")),
        transport=api_transport,
    )


def _dispatch_telegram(
    cfg: dict[str, Any],
    analysis: AnalysisResult,
    as_of: date,
    director_name: str,
    translator: Translator,
    force_send: bool,
    telegram_transport: httpx.BaseTransport | None = None,
) -> None:
    """Send daily Telegram messages to managers and director with CLI status feedback.

    One failing recipient never blocks the others: failures are collected and raised
    together at the end, so the process still exits with a non-zero code.
    """
    bot_token = os.getenv("TELEGRAM_BOT_TOKEN", "").strip()
    if not bot_token:
        raise UserFacingError(translator.t("errors.missing_telegram_token"))

    state_store = DeliveryStateStore(ROOT_DIR / cfg["paths"]["state_db"])
    tg_timeout = float(cfg.get("telegram", {}).get("timeout_seconds", 10.0))
    notifier = TelegramNotifier(
        bot_token=bot_token,
        state_store=state_store,
        translator=translator,
        timeout_seconds=tg_timeout,
        transport=telegram_transport,
    )

    def _report_outcome(recipient: str, outcome: SendOutcome) -> None:
        """Print a localized CLI status message for a Telegram notification attempt."""
        if outcome == "sent":
            print(translator.t("cli.telegram_sent", recipient=recipient))
        elif outcome == "skipped_sent":
            print(translator.t("cli.telegram_skipped_sent", recipient=recipient, date=as_of.isoformat()))
        elif outcome == "skipped_stuck":
            print(translator.t("cli.telegram_skipped_stuck", recipient=recipient, date=as_of.isoformat()))

    messages: list[tuple[str, str, str]] = [
        (
            str(mgr["name"]),
            str(mgr["chat_id_env"]),
            build_manager_message(str(mgr["name"]), analysis, translator),
        )
        for mgr in cfg["managers"]
    ]
    messages.append(
        (
            director_name,
            str(cfg["director"]["chat_id_env"]),
            build_director_message(director_name, analysis, translator),
        )
    )

    failed: list[str] = []
    for recipient, chat_env, text in messages:
        chat_id = os.getenv(chat_env, "").strip()
        if not chat_id:
            print(translator.t("cli.telegram_no_chat", recipient=recipient, variable=chat_env))
            continue
        try:
            outcome = notifier.send_message(as_of, recipient, chat_id, text, force=force_send)
        except UserFacingError as exc:
            print(str(exc), file=sys.stderr)
            failed.append(recipient)
            continue
        _report_outcome(recipient, outcome)

    if failed:
        raise UserFacingError(
            translator.t("errors.telegram_partial_failure", recipients=", ".join(failed))
        )


def run_pipeline(
    source: str,
    as_of: date,
    locale: str | None = None,
    send_telegram: bool = False,
    force_send: bool = False,
    settings_path: Path = DEFAULT_SETTINGS,
    output_path: Path | None = None,
    api_transport: httpx.BaseTransport | None = None,
    telegram_transport: httpx.BaseTransport | None = None,
) -> Path:
    """Execute the full receivables monitoring pipeline.

    Args:
        source: ERP data source ('mock' or 'holded').
        as_of: Reference date for aging and promise calculations.
        locale: Output language ('es' or 'en'); defaults to settings.yaml.
        send_telegram: Whether to deliver Telegram summaries.
        force_send: Resend Telegram messages even if already sent or stuck today.
        settings_path: Path to config/settings.yaml.
        output_path: Optional override path for the generated Excel workbook.
        api_transport: Optional httpx transport for testing HoldedClient.
        telegram_transport: Optional httpx transport for testing TelegramNotifier.

    Returns:
        Path to the saved Excel report.
    """
    load_dotenv(ROOT_DIR / ".env")
    cfg = _load_settings(settings_path)

    active_locale = locale or str(cfg.get("default_locale", "es"))
    t = Translator(active_locale)
    paths_cfg = cfg["paths"]
    rules_cfg = cfg["rules"]
    currency = str(cfg.get("currency", "EUR"))
    director_name = t.t("roles.director")

    client = _build_source(source, cfg, t, api_transport=api_transport)

    print(t.t("cli.fetching_invoices", source=source))
    invoices = client.fetch_invoices()
    print(t.t("cli.fetching_credit_notes", source=source))
    credit_notes = client.fetch_credit_notes()
    print(t.t("cli.fetched_summary", invoices=len(invoices), credit_notes=len(credit_notes)))

    portfolio_path = ROOT_DIR / paths_cfg["portfolio_excel"]
    portfolio = load_portfolio(
        portfolio_path,
        t,
        director_name=director_name,
        sheet_names=cfg.get("portfolio_sheets"),
        known_managers=tuple(str(mgr["name"]) for mgr in cfg["managers"]),
    )

    analysis = analyze_receivables(
        invoices=invoices,
        credit_notes=credit_notes,
        portfolio=portfolio,
        as_of=as_of,
        translator=t,
        config=RulesConfig(
            min_overdue_to_call_eur=Decimal(str(rules_cfg["min_overdue_to_call_eur"])),
            max_clients_per_manager=int(rules_cfg["max_clients_per_manager"]),
            credit_hold_overdue_days=int(rules_cfg["credit_hold_overdue_days"]),
            credit_hold_overdue_eur=Decimal(str(rules_cfg["credit_hold_overdue_eur"])),
            director_name=director_name,
        ),
    )

    resolved_output: Path = (
        output_path
        if output_path is not None
        else ROOT_DIR / paths_cfg["output_dir"] / f"cobros_{as_of.isoformat()}_{active_locale}.xlsx"
    )

    saved_path = build_excel_report(
        result=analysis,
        output_path=resolved_output,
        company=str(cfg["company"]),
        translator=t,
        currency=currency,
    )
    print(t.t("cli.report_saved", path=str(saved_path)))

    if send_telegram:
        _dispatch_telegram(
            cfg=cfg,
            analysis=analysis,
            as_of=as_of,
            director_name=director_name,
            translator=t,
            force_send=force_send,
            telegram_transport=telegram_transport,
        )
    else:
        print(t.t("cli.telegram_dry_run"))

    return saved_path


def _parse_cli_date(text: str) -> date:
    """Parse --date as YYYY-MM-DD or DD/MM/YYYY for argparse."""
    parsed = parse_date_text(text)
    if parsed is None:
        raise argparse.ArgumentTypeError(f"invalid date {text!r}, use YYYY-MM-DD or DD/MM/YYYY")
    return parsed


def main(argv: list[str] | None = None) -> int:
    """Parse CLI arguments and run the pipeline."""
    logging.basicConfig(level=logging.WARNING, format="%(levelname)s: %(message)s")
    logging.getLogger("httpx").setLevel(logging.WARNING)
    logging.getLogger("httpcore").setLevel(logging.WARNING)

    cfg = _load_settings(DEFAULT_SETTINGS)
    default_locale = str(cfg.get("default_locale", "es"))

    parser = argparse.ArgumentParser(description="Receivables & Credit Risk Monitor")
    parser.add_argument("--source", choices=["mock", "holded"], default="mock")
    parser.add_argument(
        "--date",
        dest="as_of",
        type=_parse_cli_date,
        default=date.today(),
        help="Reference date YYYY-MM-DD or DD/MM/YYYY (defaults to today)",
    )
    parser.add_argument("--locale", choices=list(SUPPORTED_LOCALES), default=default_locale)
    parser.add_argument("--send", action="store_true", help="Send Telegram notifications")
    parser.add_argument("--force", action="store_true", help="Resend Telegram even if already sent today")
    parser.add_argument("--output", type=Path, default=None, help="Custom output .xlsx path")
    args = parser.parse_args(argv)

    try:
        run_pipeline(
            source=args.source,
            as_of=args.as_of,
            locale=args.locale,
            send_telegram=args.send,
            force_send=args.force,
            output_path=args.output,
        )
        return 0
    except UserFacingError as exc:
        print(str(exc), file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())