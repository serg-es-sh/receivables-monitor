"""Excel report builder producing 5 print-ready A4 sheets with zero formulas."""

from __future__ import annotations

from datetime import date
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.worksheet.worksheet import Worksheet

from receivables.i18n import Translator
from receivables.rules import AnalysisResult

MAX_COL_WIDTH = 60

NAVY_FILL = PatternFill("solid", fgColor="1B365D")
SUBHEADER_FILL = PatternFill("solid", fgColor="E8EEF5")
ZEBRA_FILL = PatternFill("solid", fgColor="F7F9FC")
ALERT_FILL = PatternFill("solid", fgColor="FDECEC")
WARN_FILL = PatternFill("solid", fgColor="FFF6E5")
OK_FILL = PatternFill("solid", fgColor="EAF7EE")

TITLE_FONT = Font(name="Calibri", size=14, bold=True, color="1B365D")
SUBTITLE_FONT = Font(name="Calibri", size=10, italic=True, color="4A5568")
HEADER_FONT = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
SECTION_FONT = Font(name="Calibri", size=11, bold=True, color="1B365D")
BOLD_FONT = Font(name="Calibri", size=10, bold=True, color="1A202C")
REGULAR_FONT = Font(name="Calibri", size=10, color="1A202C")

THIN_BORDER_SIDE = Side(style="thin", color="D0D7DE")
CELL_BORDER = Border(
    left=THIN_BORDER_SIDE,
    right=THIN_BORDER_SIDE,
    top=THIN_BORDER_SIDE,
    bottom=THIN_BORDER_SIDE,
)

PCT_FMT = '0.0"%"'
INT_FMT = "#,##0"
DATE_FMT = "dd/mm/yyyy"


def _eur_fmt(locale: str) -> str:
    """Return locale-appropriate EUR number format."""
    return '#,##0.00 "€"' if locale == "es" else '"€"#,##0.00'


def _configure_print_a4(
    ws: Worksheet,
    fit_height: int,
    title_rows: str | None = None,
    print_area: str | None = None,
) -> None:
    """Apply A4 landscape print settings to a worksheet."""
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    if ws.sheet_properties.pageSetUpPr is None:
        ws.sheet_properties.pageSetUpPr = PageSetupProperties()
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = fit_height
    ws.page_margins.left = 0.4
    ws.page_margins.right = 0.4
    ws.page_margins.top = 0.5
    ws.page_margins.bottom = 0.5
    if title_rows:
        ws.print_title_rows = title_rows
    if print_area:
        ws.print_area = print_area


def _autofit_columns(ws: Worksheet, min_width: int = 10) -> None:
    """Set column widths based on cell content capped at MAX_COL_WIDTH."""
    for col_idx in range(1, ws.max_column + 1):
        letter = get_column_letter(col_idx)
        max_len = min_width
        for row_idx in range(1, ws.max_row + 1):
            val = ws.cell(row=row_idx, column=col_idx).value
            if val is not None:
                text_len = 12 if isinstance(val, date) else len(str(val)) + 3
                if text_len > max_len:
                    max_len = text_len
        ws.column_dimensions[letter].width = min(max_len, MAX_COL_WIDTH)


def _style_header_row(ws: Worksheet, row_idx: int, col_count: int) -> None:
    """Style a table header row with navy fill and white bold font."""
    ws.row_dimensions[row_idx].height = 24
    for col_idx in range(1, col_count + 1):
        cell = ws.cell(row=row_idx, column=col_idx)
        cell.font = HEADER_FONT
        cell.fill = NAVY_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = CELL_BORDER


def _finalize_table_sheet(ws: Worksheet, freeze_cell: str) -> None:
    """Apply autofit, auto-filter, freeze panes, and A4 print setup to a table sheet."""
    _autofit_columns(ws)
    if ws.max_row >= 1 and ws.max_column >= 1:
        ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
    ws.freeze_panes = freeze_cell
    _configure_print_a4(ws, fit_height=0, title_rows="1:1")


def _build_resumen_sheet(
    ws: Worksheet,
    result: AnalysisResult,
    company: str,
    currency: str,
    translator: Translator,
) -> None:
    """Populate the executive summary sheet with KPIs, aging table, and bar chart."""
    ws.title = translator.t("sheets.resumen")
    eur_fmt = _eur_fmt(translator.locale)

    ws["A1"] = translator.t("excel.report_title", company=company)
    ws["A1"].font = TITLE_FONT
    ws["A2"] = translator.t(
        "excel.report_subtitle",
        date=result.as_of.strftime("%d/%m/%Y"),
        currency=currency,
    )
    ws["A2"].font = SUBTITLE_FONT

    kpis: list[tuple[str, Decimal | int, str]] = [
        (translator.t("excel.kpi_total_debt"), result.total_net_debt_eur, eur_fmt),
        (translator.t("excel.kpi_overdue_eur"), result.total_overdue_eur, eur_fmt),
        (translator.t("excel.kpi_overdue_pct"), result.overdue_pct, PCT_FMT),
        (translator.t("excel.kpi_over_60d"), result.over_60d_eur, eur_fmt),
        (translator.t("excel.kpi_top5_share"), result.top5_share_pct, PCT_FMT),
        (translator.t("excel.kpi_call_today_count"), len(result.call_today), INT_FMT),
        (translator.t("excel.kpi_credit_hold_count"), len(result.credit_holds), INT_FMT),
    ]

    for offset, (label, val, num_fmt) in enumerate(kpis, start=4):
        c_label = ws.cell(row=offset, column=1, value=label)
        c_label.font = BOLD_FONT
        c_label.fill = SUBHEADER_FILL
        c_label.border = CELL_BORDER

        c_val = ws.cell(row=offset, column=2, value=val)
        c_val.font = BOLD_FONT
        c_val.number_format = num_fmt
        c_val.alignment = Alignment(horizontal="right")
        c_val.border = CELL_BORDER

    ws["A12"] = translator.t("excel.aging_section_title")
    ws["A12"].font = SECTION_FONT

    headers = [
        translator.t("excel.col_bucket"),
        translator.t("excel.col_invoices_count"),
        translator.t("excel.col_amount_eur"),
        translator.t("excel.col_share_pct"),
    ]
    for col_idx, h in enumerate(headers, start=1):
        ws.cell(row=13, column=col_idx, value=h)
    _style_header_row(ws, 13, len(headers))

    for row_idx, bucket in enumerate(result.buckets, start=14):
        label = translator.t(f"buckets.{bucket.bucket}")
        row_vals = [label, bucket.invoice_count, bucket.amount_eur, bucket.share_pct]
        for col_idx, val in enumerate(row_vals, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=val)
            cell.font = REGULAR_FONT
            cell.border = CELL_BORDER
            if row_idx % 2 == 1:
                cell.fill = ZEBRA_FILL
            if col_idx == 2:
                cell.number_format = INT_FMT
                cell.alignment = Alignment(horizontal="right")
            elif col_idx == 3:
                cell.number_format = eur_fmt
                cell.alignment = Alignment(horizontal="right")
            elif col_idx == 4:
                cell.number_format = PCT_FMT
                cell.alignment = Alignment(horizontal="right")

    chart = BarChart()
    chart.type = "col"
    chart.style = 10
    chart.legend = None
    chart.title = translator.t("excel.chart_aging_title")
    setattr(chart.title, "overlay", False)
    chart.y_axis.title = translator.t("excel.chart_y_axis")
    setattr(chart.y_axis.title, "overlay", False)
    chart.y_axis.delete = False
    chart.x_axis.delete = False
    chart.y_axis.tickLblPos = "nextTo"
    chart.x_axis.tickLblPos = "nextTo"

    last_bucket_row = 13 + len(result.buckets)
    data_ref = Reference(ws, min_col=3, min_row=13, max_row=last_bucket_row)
    cats_ref = Reference(ws, min_col=1, min_row=14, max_row=last_bucket_row)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)
    chart.width = 16
    chart.height = 10
    ws.add_chart(chart, "E4")

    _autofit_columns(ws, min_width=14)
    ws.column_dimensions["A"].width = 34
    ws.column_dimensions["B"].width = 18
    ws.freeze_panes = "A4"
    _configure_print_a4(ws, fit_height=1, print_area="A1:O24")


def _build_llamar_hoy_sheet(
    ws: Worksheet,
    result: AnalysisResult,
    translator: Translator,
) -> None:
    """Populate the 'Llamar hoy' action list sheet."""
    ws.title = translator.t("sheets.llamar_hoy")
    eur_fmt = _eur_fmt(translator.locale)
    headers = [
        translator.t("excel.col_client"),
        translator.t("excel.col_phone"),
        translator.t("excel.col_manager"),
        translator.t("excel.col_overdue_eur"),
        translator.t("excel.col_credits_eur"),
        translator.t("excel.col_oldest_days"),
        translator.t("excel.col_invoices"),
        translator.t("excel.col_reason"),
    ]
    ws.append(headers)
    _style_header_row(ws, 1, len(headers))

    for row_idx, item in enumerate(result.call_today, start=2):
        ws.append(
            [
                item.client_name,
                item.phone or "—",
                item.manager,
                item.overdue_eur,
                item.credits_eur,
                item.oldest_days,
                ", ".join(item.invoice_numbers),
                item.reason,
            ]
        )
        fill = ALERT_FILL if item.broken_promise_date is not None else (ZEBRA_FILL if row_idx % 2 == 1 else None)
        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.font = BOLD_FONT if item.broken_promise_date is not None and col_idx == 1 else REGULAR_FONT
            cell.border = CELL_BORDER
            if fill is not None:
                cell.fill = fill
            if col_idx == 2:
                cell.number_format = "@"
            elif col_idx in (4, 5):
                cell.number_format = eur_fmt
                cell.alignment = Alignment(horizontal="right")
            elif col_idx == 6:
                cell.number_format = INT_FMT
                cell.alignment = Alignment(horizontal="right")

    _finalize_table_sheet(ws, freeze_cell="B2")


def _build_retener_credito_sheet(
    ws: Worksheet,
    result: AnalysisResult,
    translator: Translator,
) -> None:
    """Populate the 'Retener crédito' recommendation sheet."""
    ws.title = translator.t("sheets.retener_credito")
    eur_fmt = _eur_fmt(translator.locale)
    headers = [
        translator.t("excel.col_client"),
        translator.t("excel.col_manager"),
        translator.t("excel.col_debt_eur"),
        translator.t("excel.col_credits_eur"),
        translator.t("excel.col_limit_eur"),
        translator.t("excel.col_excess_eur"),
        translator.t("excel.col_reason"),
    ]
    ws.append(headers)
    _style_header_row(ws, 1, len(headers))

    for row_idx, item in enumerate(result.credit_holds, start=2):
        limit_val: Decimal | str = item.credit_limit_eur if item.credit_limit_eur is not None else "—"
        ws.append(
            [
                item.client_name,
                item.manager,
                item.net_debt_eur,
                item.credits_eur,
                limit_val,
                item.excess_eur,
                item.reason,
            ]
        )
        fill = ALERT_FILL if item.excess_eur > Decimal("0.00") else WARN_FILL
        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.font = REGULAR_FONT
            cell.border = CELL_BORDER
            cell.fill = fill
            if col_idx in (3, 4, 5, 6) and isinstance(cell.value, Decimal):
                cell.number_format = eur_fmt
                cell.alignment = Alignment(horizontal="right")
            elif col_idx == 5:
                cell.alignment = Alignment(horizontal="center")

    _finalize_table_sheet(ws, freeze_cell="A2")


def _build_facturas_sheet(
    ws: Worksheet,
    result: AnalysisResult,
    translator: Translator,
) -> None:
    """Populate the full open invoices ledger sheet."""
    ws.title = translator.t("sheets.facturas")
    eur_fmt = _eur_fmt(translator.locale)
    headers = [
        translator.t("excel.col_doc_number"),
        translator.t("excel.col_client"),
        translator.t("excel.col_manager"),
        translator.t("excel.col_issue_date"),
        translator.t("excel.col_due_date"),
        translator.t("excel.col_days_overdue"),
        translator.t("excel.col_bucket"),
        translator.t("excel.col_disputed"),
        translator.t("excel.col_pending_eur"),
    ]
    ws.append(headers)
    _style_header_row(ws, 1, len(headers))

    yes_txt = translator.t("excel.yes")
    no_txt = translator.t("excel.no")

    for row_idx, ev in enumerate(result.evaluated_invoices, start=2):
        inv = ev.invoice
        ws.append(
            [
                inv.document_number,
                inv.contact_name,
                ev.manager,
                inv.issue_date if inv.issue_date is not None else "—",
                inv.due_date if inv.due_date is not None else "—",
                ev.days_overdue if ev.days_overdue is not None else "—",
                translator.t(f"buckets.{ev.bucket}"),
                yes_txt if ev.is_disputed else no_txt,
                inv.payments_pending,
            ]
        )
        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.font = REGULAR_FONT
            cell.border = CELL_BORDER
            if row_idx % 2 == 1:
                cell.fill = ZEBRA_FILL
            if col_idx in (4, 5) and isinstance(cell.value, date):
                cell.number_format = DATE_FMT
                cell.alignment = Alignment(horizontal="center")
            elif col_idx == 6 and isinstance(cell.value, int):
                cell.number_format = INT_FMT
                cell.alignment = Alignment(horizontal="right")
            elif col_idx == 9:
                cell.number_format = eur_fmt
                cell.alignment = Alignment(horizontal="right")

    _finalize_table_sheet(ws, freeze_cell="B2")


def _build_calidad_sheet(
    ws: Worksheet,
    result: AnalysisResult,
    translator: Translator,
) -> None:
    """Populate the 'Calidad de datos' audit log sheet."""
    ws.title = translator.t("sheets.calidad_datos")
    headers = [
        translator.t("excel.col_action"),
        translator.t("excel.col_category"),
        translator.t("excel.col_count"),
        translator.t("excel.col_detail"),
    ]
    ws.append(headers)
    _style_header_row(ws, 1, len(headers))

    action_fills = {
        "info": OK_FILL,
        "converted": SUBHEADER_FILL,
        "corrected": WARN_FILL,
        "discarded": ALERT_FILL,
        "warning": ALERT_FILL,
    }

    for row_idx, ev in enumerate(result.audit_events, start=2):
        ws.append(
            [
                translator.t(f"audit.actions.{ev.action}"),
                ev.category,
                ev.count,
                ev.detail,
            ]
        )
        fill = action_fills.get(ev.action, ZEBRA_FILL)
        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.font = REGULAR_FONT
            cell.border = CELL_BORDER
            if col_idx == 1:
                cell.fill = fill
                cell.font = BOLD_FONT
            elif col_idx == 3:
                cell.number_format = INT_FMT
                cell.alignment = Alignment(horizontal="right")

    _finalize_table_sheet(ws, freeze_cell="A2")


def build_excel_report(
    result: AnalysisResult,
    output_path: Path,
    company: str,
    translator: Translator,
    currency: str = "EUR",
) -> Path:
    """Generate the complete 5-sheet Excel workbook and save to output_path.

    Args:
        result: Completed AnalysisResult to render.
        output_path: Destination path for the .xlsx file.
        company: Company display name for the report header.
        translator: Active Translator for sheet names, headers, and formats.
        currency: ISO 4217 currency code shown in the report subtitle.

    Returns:
        Path to the saved Excel workbook.
    """
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()

    ws_resumen = wb.active
    assert ws_resumen is not None
    _build_resumen_sheet(ws_resumen, result, company, currency, translator)
    _build_llamar_hoy_sheet(wb.create_sheet(), result, translator)
    _build_retener_credito_sheet(wb.create_sheet(), result, translator)
    _build_facturas_sheet(wb.create_sheet(), result, translator)
    _build_calidad_sheet(wb.create_sheet(), result, translator)

    wb.save(output_path)
    return output_path