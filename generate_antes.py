"""Generate docs/antes.png collage illustrating raw inputs and API fault recovery."""

from __future__ import annotations

from pathlib import Path

from matplotlib.backends.backend_agg import FigureCanvasAgg
from matplotlib.figure import Figure
from matplotlib.patches import FancyBboxPatch

ROOT_DIR = Path(__file__).resolve().parent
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
GREEN_TXT = "#166534"
TERM_BG = "#0F172A"
TERM_TXT = "#E2E8F0"


def _draw_card(ax: object, x: float, y: float, w: float, h: float, title: str, bg: str = CARD_BG) -> None:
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
    ax.add_patch(patch)  # type: ignore[attr-defined]
    header = FancyBboxPatch(
        (x, y + h - 0.065),
        w,
        0.065,
        boxstyle="round,pad=0.01,rounding_size=0.012",
        facecolor=NAVY,
        edgecolor=NAVY,
    )
    ax.add_patch(header)  # type: ignore[attr-defined]
    ax.text(  # type: ignore[attr-defined]
        x + 0.018,
        y + h - 0.033,
        title,
        color="white",
        fontsize=10.5,
        fontweight="bold",
        va="center",
        family="DejaVu Sans",
    )


def generate_antes(output_path: Path = OUTPUT_PATH) -> Path:
    """Render docs/antes.png using headless FigureCanvasAgg."""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    fig = Figure(figsize=(14, 8.2), dpi=150, facecolor=BG)
    FigureCanvasAgg(fig)
    ax = fig.add_axes((0.0, 0.0, 1.0, 1.0))
    ax.set_xlim(0, 1)
    ax.set_ylim(0, 1)
    ax.axis("off")

    # Main title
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

    # Panel 1 (top-left): Holded API v2 JSON
    _draw_card(ax, 0.03, 0.48, 0.44, 0.42, "1. Holded API v2 (GET /api/v2/invoices)")
    json_lines = [
        '{',
        '  "items": [',
        '    {',
        '      "document_number": "FAC-2026-1042",',
        '      "contact_name": "Reformas Fene S.L.",',
        '      "due_date": "2026-09-21",',
        '      "payments_pending": "3451.00",',
        '      "status": "pending"',
        '    },',
        '    {',
        '      "document_number": "FAC-2026-1198",',
        '      "due_date": null,   // Sin vencimiento',
        '      "payments_pending": "400.00"',
        '    }',
        '  ],',
        '  "has_more": true, "cursor": "cur_100"',
        '}',
    ]
    y_pos = 0.805
    for line in json_lines:
        color = RED_TXT if "null" in line else SLATE
        ax.text(0.05, y_pos, line, color=color, fontsize=8.5, family="DejaVu Sans Mono", va="top")
        y_pos -= 0.019

    # Panel 2 (top-right): Dirty cartera_clientes.xlsx
    _draw_card(ax, 0.50, 0.48, 0.47, 0.42, "2. cartera_clientes.xlsx (errores reales detectados)")
    rows = [
        ("contact_id", "cliente", "comercial", "límite_crédito", None),
        ("...0014", "Talleres Ría", "Marta", "3.000 €  [texto]", AMBER_BG),
        ("...0027", "Ferretería Neda", "(vacío)", "5000", RED_BG),
        ("...0042", "Reformas Fene", "Marta", "4000  [duplicado]", RED_BG),
        ("...0042", "Reformas Fene", "Marta", "5500  [duplicado]", RED_BG),
        ("...0089", "Suministros Ares", "—", "(no existe en Excel)", AMBER_BG),
        ("Disputa", "FAC-2026-0001", "—", "Factura ya cobrada", AMBER_BG),
    ]
    y_row = 0.80
    col_x = [0.515, 0.595, 0.72, 0.81]
    for idx, (c1, c2, c3, c4, bg_hl) in enumerate(rows):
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

    # Panel 3 (bottom full-width): CLI fault-recovery log
    _draw_card(ax, 0.03, 0.05, 0.94, 0.38, "3. Resiliencia ante fallos (--fail rate-limit,server-error)", bg=TERM_BG)
    log_lines = [
        ("$ python -m receivables --source mock --send", "#38BDF8"),
        ("Descargando facturas pendientes (mock)...", TERM_TXT),
        ("WARNING: Límite por minuto alcanzado (429). Esperando 1 s...", "#FBBF24"),
        ("WARNING: Error temporal (HTTP 500). Reintento 1/4 en 1.1 s...", "#F87171"),
        ("WARNING: Error temporal (HTTP 500). Reintento 2/4 en 2.4 s...", "#F87171"),
        ("Descargando abonos pendientes (mock)...", TERM_TXT),
        ("Datos cargados: 260 facturas, 14 abonos.", "#4ADE80"),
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