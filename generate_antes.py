"""Generate docs/antes.png collage directly from real generated demo files."""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

from matplotlib.backends.backend_agg import FigureCanvasAgg
from matplotlib.figure import Figure
from matplotlib.patches import FancyBboxPatch
from matplotlib.axes import Axes

from openpyxl import load_workbook

ROOT_DIR = Path(__file__).resolve().parent
DATA_JSON = ROOT_DIR / "data" / "mock_holded_data.json"
DATA_XLSX = ROOT_DIR / "data" / "cartera_clientes.xlsx"
OUTPUT_PATH = ROOT_DIR / "docs" / "antes.png"

NAVY = "#1B365D"
SLATE = "#334155"
BG = "#F8FAFC"
CARD_BG = "#FFFFFF"
BORDER = "#CBD5E1"
RED_BG = "#FEE2E2"
RED_TXT = "#991B1B"
AMBER_BG = "#FEF3C7"
AMBER_TXT = "#92400E"
TERM_BG = "#0F172A"
TERM_TXT = "#E2E8F0"


def _draw_card(ax: Axes, x: float, y: float, w: float, h: float, title: str, bg: str = CARD_BG) -> None:
    """Draw a rounded panel with a navy header strip."""
    patch = FancyBboxPatch(
        (x, y),
        w,
        h,
        boxstyle="round,pad=0.01,rounding_size=0.015",
        facecolor=bg,
        edgecolor=BORDER,
        linewidth=1.2,
    )
    ax.add_patch(patch)
    header = FancyBboxPatch(
        (x, y + h - 0.065),
        w,
        0.065,
        boxstyle="round,pad=0.01,rounding_size=0.012",
        facecolor=NAVY,
        edgecolor=NAVY,
    )
    ax.add_patch(header)
    ax.text(
        x + 0.018,
        y + h - 0.033,
        title,
        color="white",
        fontsize=10.5,
        fontweight="bold",
        va="center",
        family="DejaVu Sans",
    )


def _extract_real_examples() -> tuple[dict[str, Any], dict[str, Any], list[tuple[str, str, str, str, str | None]], int, int]:
    """Read real sample records and anomalies from data/mock_holded_data.json and cartera_clientes.xlsx."""
    payload = json.loads(DATA_JSON.read_text(encoding="utf-8"))
    invoices: list[dict[str, Any]] = payload["invoices"]
    credit_notes: list[dict[str, Any]] = payload["credit_notes"]

    overdue_sample = next((i for i in invoices if i.get("due_date") is not None), invoices[0])
    no_due_sample = next((i for i in invoices if i.get("due_date") is None), invoices[-1])

    wb = load_workbook(DATA_XLSX, data_only=True, read_only=True)
    try:
        ws_clients = wb["Clientes"]
        seen: dict[str, tuple[str, str, str]] = {}
        excel_ids: set[str] = set()
        text_row: tuple[str, str, str, str, str | None] | None = None
        missing_mgr_row: tuple[str, str, str, str, str | None] | None = None
        dup_rows: list[tuple[str, str, str, str, str | None]] = []

        for row in ws_clients.iter_rows(min_row=2, values_only=True):
            if not row or not row[0]:
                continue
            cid = str(row[0]).strip()
            short_id = f"...{cid[-4:]}"
            name = _clip(str(row[1] or ""))
            mgr = str(row[2] or "").strip()
            limit_val = row[4]
            excel_ids.add(cid)

            if text_row is None and isinstance(limit_val, str) and "€" in limit_val:
                text_row = (short_id, name, mgr or "(vacío)", f"{limit_val} [texto]", AMBER_BG)
            if missing_mgr_row is None and not mgr:
                missing_mgr_row = (short_id, name, "(vacío)", str(limit_val), RED_BG)
            if cid in seen and not dup_rows:
                prev_name, prev_mgr, prev_lim = seen[cid]
                dup_rows.append((short_id, prev_name, prev_mgr, f"{prev_lim} [dup]", RED_BG))
                dup_rows.append((short_id, name, mgr, f"{limit_val} [dup]", RED_BG))
            else:
                seen[cid] = (name, mgr or "(vacío)", str(limit_val))

        erp_only = next((i for i in invoices if i["contact_id"] not in excel_ids), None)
        erp_only_row = (
            f"...{erp_only['contact_id'][-4:]}",
            _clip(str(erp_only["contact_name"])),
            "—",
            "(sin ficha Excel)",
            AMBER_BG,
        ) if erp_only else None

        open_docs = {i["document_number"] for i in invoices}
        orphan_dispute = None
        for row in wb["Disputas"].iter_rows(min_row=2, values_only=True):
            if row and row[0] and str(row[0]).strip() not in open_docs:
                orphan_dispute = ("Disputa", str(row[0]).strip(), "—", "Factura cobrada", AMBER_BG)
                break
    finally:
        wb.close()

    table_rows: list[tuple[str, str, str, str, str | None]] = [
        ("contact_id", "cliente", "comercial", "límite_crédito", None),
    ]
    for item in (text_row, missing_mgr_row, *dup_rows, erp_only_row, orphan_dispute):
        if item is not None:
            table_rows.append(item)

    return overdue_sample, no_due_sample, table_rows, len(invoices), len(credit_notes)


def _clip(text: str, max_len: int = 21) -> str:
    """Truncate a string to a specific length."""
    return text if len(text) <= max_len else text[: max_len - 1].rstrip() + "…"


def generate_antes(output_path: Path = OUTPUT_PATH) -> Path:
    """Render docs/antes.png using headless FigureCanvasAgg from real demo data."""
    overdue_inv, no_due_inv, table_rows, inv_count, cn_count = _extract_real_examples()

    output_path.parent.mkdir(parents=True, exist_ok=True)
    fig = Figure(figsize=(14, 8.2), dpi=150, facecolor=BG)
    FigureCanvasAgg(fig)
    ax = fig.add_axes((0.0, 0.0, 1.0, 1.0))
    ax.set_xlim(0, 1)
    ax.set_ylim(0, 1)
    ax.axis("off")

    ax.text(
        0.03,
        0.95,
        "ANTES · Datos dispersos entre Holded API y Excel manual (Suministros Atlántico)",
        color=NAVY,
        fontsize=14,
        fontweight="bold",
        va="center",
        family="DejaVu Sans",
    )

    _draw_card(ax, 0.03, 0.48, 0.44, 0.42, "1. Holded API v2 (GET /api/v2/invoices)")
    json_lines = [
        "{",
        '  "items": [',
        "    {",
        f'      "document_number": "{overdue_inv["document_number"]}",',
        f'      "contact_name": "{overdue_inv["contact_name"]}",',
        f'      "due_date": "{overdue_inv["due_date"]}",',
        f'      "payments_pending": "{overdue_inv["payments_pending"]}",',
        f'      "status": "{overdue_inv["status"]}"',
        "    },",
        "    {",
        f'      "document_number": "{no_due_inv["document_number"]}",',
        '      "due_date": null,   // Sin vencimiento',
        f'      "payments_pending": "{no_due_inv["payments_pending"]}"',
        "    }",
        "  ],",
        '  "has_more": true, "cursor": "cur_100"',
        "}",
    ]
    y_pos = 0.805
    for line in json_lines:
        color = RED_TXT if "null" in line else SLATE
        ax.text(0.05, y_pos, line, color=color, fontsize=8.5, family="DejaVu Sans Mono", va="top")
        y_pos -= 0.019

    _draw_card(ax, 0.50, 0.48, 0.47, 0.42, "2. cartera_clientes.xlsx (errores reales detectados)")
    y_row = 0.80
    col_x = [0.515, 0.59, 0.745, 0.825]
    for idx, (c1, c2, c3, c4, bg_hl) in enumerate(table_rows):
        if bg_hl:
            hl = FancyBboxPatch(
                (0.51, y_row - 0.032),
                0.45,
                0.042,
                boxstyle="round,pad=0.002,rounding_size=0.006",
                facecolor=bg_hl,
                edgecolor="none",
            )
            ax.add_patch(hl)
        weight = "bold" if idx == 0 else "normal"
        txt_col = NAVY if idx == 0 else (RED_TXT if bg_hl == RED_BG else (AMBER_TXT if bg_hl == AMBER_BG else SLATE))
        for cx, val in zip(col_x, (c1, c2, c3, c4)):
            ax.text(cx, y_row - 0.01, val, color=txt_col, fontsize=8.2, fontweight=weight, family="DejaVu Sans", va="center")
        y_row -= 0.046

    _draw_card(ax, 0.03, 0.05, 0.94, 0.38, "3. Resiliencia ante fallos (--fail rate-limit,server-error)", bg=TERM_BG)
    log_lines = [
        ("$ python -m receivables --source mock --date 2027-01-11 --send", "#38BDF8"),
        ("Descargando facturas pendientes (mock)...", TERM_TXT),
        ("WARNING: Límite por minuto alcanzado (429). Esperando 1 s...", "#FBBF24"),
        ("WARNING: Error temporal (HTTP 500). Reintento 1/4 en 1.1 s...", "#F87171"),
        ("WARNING: Error temporal (HTTP 500). Reintento 2/4 en 2.4 s...", "#F87171"),
        ("Descargando abonos pendientes (mock)...", TERM_TXT),
        (f"Datos cargados: {inv_count} facturas, {cn_count} abonos.", "#4ADE80"),
        ("Informe Excel guardado en: out/cobros_2027-01-11_es.xlsx", "#4ADE80"),
        ("Telegram enviado a Marta, Carlos, Lucía, Javier y Dirección (idempotente vía SQLite).", "#4ADE80"),
    ]
    y_log = 0.345
    for line, color in log_lines:
        ax.text(0.05, y_log, line, color=color, fontsize=9.0, family="DejaVu Sans Mono", va="top")
        y_log -= 0.031

    fig.savefig(output_path, dpi=150, facecolor=BG)
    return output_path


if __name__ == "__main__":
    out = generate_antes()
    print(f"Generated {out}")