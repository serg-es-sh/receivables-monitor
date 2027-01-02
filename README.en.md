# Receivables Monitor · Suministros Atlántico

[![CI](https://github.com/serg-es-sh/receivables-monitor/actions/workflows/ci.yml/badge.svg?branch=main)](https://github.com/serg-es-sh/receivables-monitor/actions/workflows/ci.yml)
![Python 3.11](https://img.shields.io/badge/python-3.11-blue.svg)
[![License: MIT](https://img.shields.io/badge/license-MIT-green.svg)](LICENSE)

**Who to call today and who should not be shipped on credit.**  
A read-only Python pipeline that fetches open invoices and credit notes from **Holded API v2**, joins them with the sales team's portfolio workbook (`cartera_clientes.xlsx`), builds a print-ready A4 Excel report, and delivers per-manager call lists via Telegram.

[Versión en español (README.md)](README.md)

---

## Why not "automatic payment reminders"?

Holded already sends payment reminders to customers and filters overdue invoices. This tool **never writes to the ERP and never contacts debtors**: it combines ERP balances with internal sales context (assigned manager, credit limits, phone payment promises, and disputed invoices) and notifies your internal team.

- Strictly `GET` read-only API calls.
- "Credit hold" is a recommendation; humans make the final call.
- 100% `Decimal` monetary arithmetic (zero `float` or `pandas` contact).
- **Privacy:** customer data never leaves your machine, except for Telegram summaries (disabled unless `--send` is passed).

> **Validation status:** Tested against a local simulation built from the official OpenAPI spec (`mock_api/openapi_holded.json`); pending validation against a live Holded account.  
> **Note on `--date`:** The API returns current pending balances, so `--date` only shifts aging calculations and does not reconstruct historical balances.

---

## Decision rules

- **Call today:** undisputed overdue debt, minus open credit notes and promises in force, from €50. A promise without an amount covers the whole debt; a partial one covers only its amount.
- **Priority:** broken promises first, then euro-days (amount × days overdue).
- **Credit hold:** net debt above the limit, or €300 or more overdue by more than 60 days.
- Excel lists **every** client; the Telegram message shows the first 10 and states how many are left.
- An unknown manager, a blank limit or an unreadable date is never silently ignored: it appears in "Data quality".

Thresholds and managers are configured in `config/settings.yaml`.

---

## Before & After

![Before: invoices in Holded, agreements in a manual spreadsheet](docs/antes.png)

![Excel Call Today action sheet](docs/llamar_hoy.png)

![Daily Telegram summary](docs/despues.png)

---

## Quickstart (no Holded account required)

```bash
python -m venv .venv
source .venv/bin/activate        # Windows: .venv\Scripts\Activate.ps1
pip install -r requirements.txt

python generate_demo.py
python -m mock_api --fail rate-limit,server-error
```

In a second terminal:

```bash
python -m receivables --source mock --date 2027-01-11 --locale en
```

The report is written to `out/cobros_2027-01-11_en.xlsx` with 5 sheets (`Summary`, `Call today`, `Credit hold`, `Invoices`, `Data quality`).

To enable Telegram delivery, copy `.env.example` to `.env`, set `TELEGRAM_BOT_TOKEN` and chat IDs, and pass `--send`. Duplicate sends on the same day are prevented via SQLite (`out/state.db`); pass `--force` to override.

## Tests

```bash
pytest -v
```