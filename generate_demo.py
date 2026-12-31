"""Deterministic demo data generator for Suministros Atlántico."""

from __future__ import annotations

import json
import random
from datetime import date, timedelta
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from typing import Any

import yaml
from openpyxl import Workbook

ROOT_DIR = Path(__file__).resolve().parent
DEFAULT_GENERATOR_CFG = ROOT_DIR / "config" / "generator.yaml"
DEFAULT_SETTINGS_CFG = ROOT_DIR / "config" / "settings.yaml"

BUSINESS_PREFIXES = (
    "Talleres",
    "Instalaciones",
    "Ferretería",
    "Suministros",
    "Construcciones",
    "Electricidad",
    "Fontanería",
    "Carpintería",
    "Reformas",
    "Mantenimientos",
    "Climatización",
    "Metalúrgica",
)

BUSINESS_NAMES = (
    "Ría",
    "Breogán",
    "Canido",
    "Narón",
    "Ares",
    "Mugardos",
    "Fene",
    "Cedeira",
    "Ortigueira",
    "Betanzos",
    "Sada",
    "Arteixo",
    "Culleredo",
    "Cambre",
    "Oleiros",
    "Carballo",
    "Pontedeume",
    "Miño",
    "Valdoviño",
    "Neda",
    "San Sadurniño",
    "As Pontes",
    "Vilalba",
    "Viveiro",
    "Burela",
    "Foz",
    "Ribadeo",
    "Sarria",
    "Monforte",
    "Chantada",
)

DISPUTE_REASONS = (
    "Diferencia de precio en albarán",
    "Material recibido con defecto",
    "Cantidad facturada no coincide con entrega",
    "Pendiente abono por devolución parcial",
    "Factura duplicada en revisión",
)

PROMISE_NOTES = (
    "Confirmado pago por transferencia",
    "Pendiente firma de administración",
    "Promete abonar tras cobro de obra",
    "Acordado pago en dos plazos",
)


def is_working_day(
    day: date,
    fixed_holidays: set[str],
    floating_holidays: set[date],
) -> bool:
    """Return True if day is Monday-Friday and not a configured holiday."""
    if day.weekday() >= 5:
        return False
    if day.strftime("%m-%d") in fixed_holidays:
        return False
    return day not in floating_holidays


def shift_to_working_day(
    day: date,
    fixed_holidays: set[str],
    floating_holidays: set[date],
    direction: int = 1,
) -> date:
    """Shift a date forward (1) or backward (-1) until it lands on a working day."""
    step = timedelta(days=1 if direction >= 0 else -1)
    current = day
    while not is_working_day(current, fixed_holidays, floating_holidays):
        current += step
    return current


def _d2(value: Decimal) -> Decimal:
    """Quantize a Decimal to 2 decimal places using ROUND_HALF_UP."""
    return value.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def _format_es_limit_text(amount: Decimal) -> str:
    """Format an integer EUR limit as dirty Spanish text, e.g. '3.000 €'."""
    whole = int(amount.quantize(Decimal("1"), rounding=ROUND_HALF_UP))
    return f"{whole:,}".replace(",", ".") + " €"


def generate_demo_data(
    generator_cfg_path: Path = DEFAULT_GENERATOR_CFG,
    settings_cfg_path: Path = DEFAULT_SETTINGS_CFG,
    output_dir: Path | None = None,
) -> dict[str, Any]:
    """Generate mock Holded JSON and cartera_clientes.xlsx deterministically.

    Args:
        generator_cfg_path: Path to config/generator.yaml.
        settings_cfg_path: Path to config/settings.yaml.
        output_dir: Optional override directory for generated files.

    Returns:
        Summary dictionary with counts and exact Decimal totals.
    """
    with generator_cfg_path.open("r", encoding="utf-8") as fh:
        gen_cfg: dict[str, Any] = yaml.safe_load(fh)
    with settings_cfg_path.open("r", encoding="utf-8") as fh:
        set_cfg: dict[str, Any] = yaml.safe_load(fh)

    rng = random.Random(int(gen_cfg["seed"]))
    as_of = date.fromisoformat(str(gen_cfg["as_of_date"]))

    fixed_holidays: set[str] = set(gen_cfg["holidays"]["fixed"])
    floating_holidays: set[date] = {
        date.fromisoformat(d) for d in gen_cfg["holidays"]["floating"]
    }
    managers: list[str] = [m["name"] for m in set_cfg["managers"]]

    clients_count = int(gen_cfg["clients_count"])
    open_invoices_target = int(gen_cfg["open_invoices_target"])
    overdue_ratio = float(gen_cfg["overdue_ratio"])
    partial_ratio = float(gen_cfg["partial_payment_ratio"])
    credit_notes_count = int(gen_cfg["credit_notes_count"])
    vat_rate = Decimal(str(gen_cfg.get("vat_rate", "0.21")))
    dirty_cfg: dict[str, int] = gen_cfg["dirty_cases"]

    # 1. Generate clients with realistic B2B names and correlated credit limits
    clients: list[dict[str, Any]] = []
    used_names: set[str] = set()
    for idx in range(1, clients_count + 1):
        while True:
            name = f"{rng.choice(BUSINESS_PREFIXES)} {rng.choice(BUSINESS_NAMES)}"
            if idx % 3 == 0:
                name += " S.L."
            if name not in used_names:
                used_names.add(name)
                break

        # Segment determines typical invoice size and correlated credit limit
        tier = rng.choices(["small", "medium", "large"], weights=[55, 32, 13], k=1)[0]
        if tier == "small":
            avg_order = Decimal(rng.randint(350, 900))
            credit_limit = Decimal(rng.choice([2000, 2500, 3000, 4000]))
        elif tier == "medium":
            avg_order = Decimal(rng.randint(900, 1800))
            credit_limit = Decimal(rng.choice([5000, 6000, 8000, 10000]))
        else:
            avg_order = Decimal(rng.randint(1800, 3500))
            credit_limit = Decimal(rng.choice([12000, 15000, 20000, 25000]))

        phone = f"+34 981 {rng.randint(100, 999)} {rng.randint(100, 999)}"
        clients.append(
            {
                "contact_id": f"67000000000000000000{idx:04d}",
                "cliente": name,
                "comercial": rng.choice(managers),
                "telefono": phone,
                "limite_credito": credit_limit,
                "tier": tier,
                "avg_order": avg_order,
            }
        )

    # 2. Generate open invoices
    invoices: list[dict[str, Any]] = []
    overdue_count = int(round(open_invoices_target * overdue_ratio))
    invoice_seq = 1001
    
    for i in range(open_invoices_target):
        client = rng.choice(clients)
        is_overdue = i < overdue_count

        if is_overdue:
            overdue_days = rng.choices(
                [rng.randint(2, 28), rng.randint(31, 59), rng.randint(61, 89), rng.randint(92, 135)],
                weights=[45, 25, 18, 12],
                k=1,
            )[0]
            due_dt = shift_to_working_day(
                as_of - timedelta(days=overdue_days),
                fixed_holidays,
                floating_holidays,
                direction=-1,
            )
        else:
            future_days = rng.randint(0, 55)
            due_dt = shift_to_working_day(
                as_of + timedelta(days=future_days),
                fixed_holidays,
                floating_holidays,
                direction=1,
            )

        term_days = rng.choice([30, 45, 60])
        issue_dt = shift_to_working_day(
            due_dt - timedelta(days=term_days),
            fixed_holidays,
            floating_holidays,
            direction=-1,
        )

        # Realistic total around client's avg_order (with 21% IVA)
        
        factor = Decimal(str(round(rng.uniform(0.65, 1.45), 2)))
        subtotal = _d2(client["avg_order"] * factor)
        tax = _d2(subtotal * vat_rate)
        total = _d2(subtotal + tax)
        
        if rng.random() < partial_ratio:
            paid_ratio = Decimal(str(round(rng.uniform(0.20, 0.70), 2)))
            payments_total = _d2(total * paid_ratio)
            payments_pending = _d2(total - payments_total)
            status = "partial"
        else:
            payments_total = Decimal("0.00")
            payments_pending = total
            status = "pending"

        doc_year = issue_dt.year
        doc_number = f"FAC-{doc_year}-{invoice_seq:04d}"
        invoice_seq += 1

        invoices.append(
            {
                "id": f"68000000000000000000{i + 1:04d}",
                "document_number": doc_number,
                "contact_id": client["contact_id"],
                "contact_name": client["cliente"],
                "date": issue_dt.isoformat(),
                "due_date": due_dt.isoformat(),
                "total": f"{total:.2f}",
                "payments_total": f"{payments_total:.2f}",
                "payments_pending": f"{payments_pending:.2f}",
                "currency": "EUR",
                "currency_change": "1",
                "status": status,
                "approval_status": "approved",
                "tags": [],
            }
        )

    # Dirty case: invoices without due_date (pick from non-overdue pool)
    no_due_count = int(dirty_cfg["invoice_without_due_date_count"])
    non_overdue_indices = list(range(overdue_count, len(invoices)))
    for idx in rng.sample(non_overdue_indices, k=min(no_due_count, len(non_overdue_indices))):
        invoices[idx]["due_date"] = None

    # Sort invoices by due_date ascending (nulls last), matching API sort=dueDate
    invoices.sort(key=lambda inv: (inv["due_date"] is None, inv["due_date"] or "9999-12-31", inv["id"]))

    # 3. Generate unapplied credit notes (positive amounts per Holded OpenAPI v2)
    clients_with_invoices = sorted({inv["contact_id"] for inv in invoices})
    client_by_id = {c["contact_id"]: c for c in clients}
    credit_notes: list[dict[str, Any]] = []

    for idx, cid in enumerate(rng.sample(clients_with_invoices, k=min(credit_notes_count, len(clients_with_invoices))), start=1):
        client = client_by_id[cid]
        issue_dt = shift_to_working_day(
            as_of - timedelta(days=rng.randint(5, 45)),
            fixed_holidays,
            floating_holidays,
            direction=-1,
        )
        amount = _d2(Decimal(rng.randint(80, 480)) * (Decimal("1") + vat_rate))
        credit_notes.append(
            {
                "id": f"69000000000000000000{idx:04d}",
                "document_number": f"ABN-{issue_dt.year}-{idx:04d}",
                "contact_id": cid,
                "contact_name": client["cliente"],
                "date": issue_dt.isoformat(),
                "due_date": issue_dt.isoformat(),
                "total": f"{amount:.2f}",
                "payments_total": "0.00",
                "payments_pending": f"{amount:.2f}",
                "currency": "EUR",
                "currency_change": "1",
                "status": "pending",
                "approval_status": "approved",
                "tags": [],
            }
        )

    # 4. Prepare dirty cases on cartera_clientes.xlsx using non-overlapping pools
    all_client_indices = list(range(len(clients)))
    rng.shuffle(all_client_indices)

    erp_only_n = int(dirty_cfg["erp_only_clients_count"])
    missing_mgr_n = int(dirty_cfg["missing_manager_count"])
    text_limit_n = int(dirty_cfg["text_limit_count"])
    dup_clients_n = int(dirty_cfg["duplicate_clients_count"])

    cursor_idx = 0
    erp_only_ids = {clients[i]["contact_id"] for i in all_client_indices[cursor_idx : cursor_idx + erp_only_n]}
    cursor_idx += erp_only_n
    missing_mgr_ids = {clients[i]["contact_id"] for i in all_client_indices[cursor_idx : cursor_idx + missing_mgr_n]}
    cursor_idx += missing_mgr_n
    text_limit_ids = {clients[i]["contact_id"] for i in all_client_indices[cursor_idx : cursor_idx + text_limit_n]}
    cursor_idx += text_limit_n
    dup_client_ids = [clients[i]["contact_id"] for i in all_client_indices[cursor_idx : cursor_idx + dup_clients_n]]

    excel_clients: list[list[Any]] = []
    for c in clients:
        cid = c["contact_id"]
        if cid in erp_only_ids:
            continue
        manager_val = "" if cid in missing_mgr_ids else c["comercial"]
        limit_val: Any = (
            _format_es_limit_text(c["limite_credito"])
            if cid in text_limit_ids
            else c["limite_credito"]
        )
        excel_clients.append([cid, c["cliente"], manager_val, c["telefono"], limit_val])

    # Insert duplicates in reverse index order to avoid shifting indices
    dup_positions = sorted(
        [i for i, row in enumerate(excel_clients) if row[0] in dup_client_ids],
        reverse=True,
    )
    for pos in dup_positions:
        orig = excel_clients[pos]
        alt_limit = Decimal(client_by_id[orig[0]]["limite_credito"]) + Decimal("1500")
        excel_clients.insert(pos + 1, [orig[0], orig[1], orig[2], orig[3], alt_limit])

    # 5. Promises (mix of active future promises and broken past promises)
    overdue_client_ids = sorted(
        {
            inv["contact_id"]
            for inv in invoices
            if inv["due_date"] is not None and date.fromisoformat(inv["due_date"]) < as_of
        }
    )
    promises_rows: list[list[Any]] = []
    promises_count = int(gen_cfg.get("promises_count", 12))
    chosen_promise_clients = rng.sample(overdue_client_ids, k=min(promises_count, len(overdue_client_ids)))
    for idx, cid in enumerate(chosen_promise_clients):
        if idx < promises_count // 2:
            # Broken promise (date in the past)
            p_date = shift_to_working_day(
                as_of - timedelta(days=rng.randint(2, 8)),
                fixed_holidays,
                floating_holidays,
                direction=-1,
            )
        else:
            # Active promise (date today or in the future)
            p_date = shift_to_working_day(
                as_of + timedelta(days=rng.randint(1, 7)),
                fixed_holidays,
                floating_holidays,
                direction=1,
            )
        p_amount = _d2(Decimal(rng.randint(400, 2500)))
        promises_rows.append([cid, p_date.isoformat(), p_amount, rng.choice(PROMISE_NOTES)])

    # 6. Disputes (open overdue invoices + dirty disputes on already-paid invoices)
    disputes_count = int(gen_cfg.get("disputes_count", 6))
    overdue_invoice_nums = [
        inv["document_number"]
        for inv in invoices
        if inv["due_date"] is not None and date.fromisoformat(inv["due_date"]) < as_of
    ]
    disputes_rows: list[list[Any]] = []
    for doc_num in rng.sample(overdue_invoice_nums, k=min(disputes_count, len(overdue_invoice_nums))):
        disputes_rows.append([doc_num, rng.choice(DISPUTE_REASONS)])

    paid_disputes_n = int(dirty_cfg["dispute_on_paid_invoice_count"])
    for idx in range(1, paid_disputes_n + 1):
        disputes_rows.append([f"FAC-2026-0{idx:03d}", rng.choice(DISPUTE_REASONS)])

    # 7. Write outputs
    base_out = output_dir if output_dir is not None else ROOT_DIR
    json_path = (
        base_out / "mock_holded_data.json"
        if output_dir is not None
        else ROOT_DIR / set_cfg["paths"]["mock_data_json"]
    )
    xlsx_path = (
        base_out / "cartera_clientes.xlsx"
        if output_dir is not None
        else ROOT_DIR / set_cfg["paths"]["portfolio_excel"]
    )
    json_path.parent.mkdir(parents=True, exist_ok=True)
    xlsx_path.parent.mkdir(parents=True, exist_ok=True)

    payload = {
        "meta": {"company": set_cfg["company"], "seed": gen_cfg["seed"], "as_of_date": as_of.isoformat()},
        "invoices": invoices,
        "credit_notes": credit_notes,
    }
    json_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")

    wb = Workbook()
    ws_clients = wb.active
    assert ws_clients is not None
    ws_clients.title = "Clientes"
    ws_clients.append(["contact_id", "cliente", "comercial", "teléfono", "límite_crédito"])
    for row in excel_clients:
        ws_clients.append(row)

    ws_promises = wb.create_sheet("Promesas")
    ws_promises.append(["contact_id", "fecha_promesa", "importe", "nota"])
    for row in promises_rows:
        ws_promises.append(row)

    ws_disputes = wb.create_sheet("Disputas")
    ws_disputes.append(["nº factura", "motivo"])
    for row in disputes_rows:
        ws_disputes.append(row)

    wb.save(xlsx_path)

    total_pending = sum((Decimal(inv["payments_pending"]) for inv in invoices), Decimal("0.00"))
    total_credits = sum((Decimal(cn["payments_pending"]) for cn in credit_notes), Decimal("0.00"))
    return {
        "invoices_count": len(invoices),
        "credit_notes_count": len(credit_notes),
        "clients_excel_rows": len(excel_clients),
        "total_pending_eur": _d2(total_pending),
        "total_credits_eur": _d2(total_credits),
        "json_path": str(json_path),
        "xlsx_path": str(xlsx_path),
    }


if __name__ == "__main__":
    summary = generate_demo_data()
    print(
        f"Demo data generated: {summary['invoices_count']} invoices, "
        f"{summary['credit_notes_count']} credit notes, "
        f"pending={summary['total_pending_eur']} EUR."
    )