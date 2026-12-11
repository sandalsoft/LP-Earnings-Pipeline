"""Institutional Wall Street Excel workbook writer (`openpyxl`).

Produces single-issuer workbooks (`AMZN_Q4_2024.xlsx`, `AAPL_FQ3_2024.xlsx`) and the
multi-issuer portfolio workbook (`LP_Portfolio_Comp_Master.xlsx`) with:
- Exact 5 required sheets: `Financials`, `Segments`, `Cash Flow`, `Guidance`, `Notes`
- Blue font (`#0000FF`) + cell provenance comments + PDF page hyperlinks for source literals
- Black font (`#000000`) + live Excel formulas (`=...`) for all derived margins, YoY %, mixes, and bridges
- Native `openpyxl.chart.BarChart` charts (never blending distinct issuers into one series)
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from decimal import Decimal
from pathlib import Path
from typing import Any, Literal

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.worksheet import Worksheet

from schemas import CitedNumber, CitedText, DocumentExtractionBundle, IncomeStatementPeriod
from src.validate import BundleValidationReport

PRESENTATION_SHEETS = ("Financials", "Segments", "Cash Flow", "Guidance", "Notes")
BI_FEED_SHEET = "BI_Fact_Feed"
BI_TABLE_NAME = "tbl_Verified_KPIs"
REQUIRED_SHEETS = (*PRESENTATION_SHEETS, BI_FEED_SHEET)

BI_FEED_HEADERS: tuple[str, ...] = (
    "ticker",
    "period_end",
    "fiscal_label",
    "period_scope",
    "statement_tab",
    "metric_id",
    "value_millions",
    "unit",
    "yoy_pct",
    "audit_state",
    "numerical_confidence",
    "source_page",
    "bbox_coords",
    "signoff_status",
)

BiPeriodScope = Literal["3M", "6M", "9M", "FY", "TTM", "POINT_IN_TIME", "FORWARD_3M"]
BiUnitCode = Literal["USD_M", "PCT", "USD_PER_SHARE", "SHARES_M", "COUNT"]
BiAuditState = Literal["PASS", "DERIVED", "EXPLAINED", "FAIL"]


@dataclass(frozen=True)
class FactFeedAnchor:
    """Compile-time cell coordinate and provenance pointer for a single `BI_Fact_Feed` row."""

    ticker: str
    period_end: str
    fiscal_label: str
    period_scope: BiPeriodScope
    statement_tab: Literal["Financials", "Segments", "Cash Flow", "Guidance"]
    metric_id: str
    value_coord: str
    unit: BiUnitCode = "USD_M"
    value_multiplier: float | int = 1
    yoy_coord: str | None = None
    default_audit_state: Literal["PASS", "DERIVED", "EXPLAINED"] = "PASS"
    check_ids: tuple[str, ...] = ()
    primary_citation: CitedNumber | CitedText | None = None
    context_citation: CitedNumber | CitedText | None = None


def _slugify_metric_id(raw: str) -> str:
    return re.sub(r"[^a-z0-9]+", "_", raw.lower()).strip("_")


def _sheet_cell_ref(sheet_name: str, coord: str) -> str:
    if " " in sheet_name or "-" in sheet_name:
        escaped = sheet_name.replace("'", "''")
        return f"'{escaped}'!{coord}"
    return f"{sheet_name}!{coord}"


def _infer_cum_bi_scope(cum_label: str | None, *, is_10q: bool) -> BiPeriodScope:
    if cum_label:
        upper = cum_label.upper()
        if "9M" in upper or "NINE MONTH" in upper:
            return "9M"
        if "6M" in upper or "SIX MONTH" in upper:
            return "6M"
        if "TTM" in upper or "TRAILING" in upper:
            return "TTM"
        if "FY" in upper or "12M" in upper or "FULL" in upper:
            return "FY"
    return "9M" if is_10q else "FY"


def _infer_q_tag(period_label: str) -> str:
    upper = period_label.upper()
    for q in ("Q1", "Q2", "Q3", "Q4"):
        if q in upper:
            return q
    return "Q"


def _extract_provenance_meta(
    primary: CitedNumber | CitedText | None,
    context: CitedNumber | CitedText | None = None,
) -> tuple[float | None, int | None, str | None]:
    """Return `(numerical_confidence, source_page, bbox_coords)` with same-page bbox union when context is provided."""
    chosen = next(
        (c for c in (primary, context) if c is not None and c.page is not None and c.bbox is not None),
        next((c for c in (primary, context) if c is not None and c.page is not None), None),
    )
    if chosen is None:
        return None, None, None

    conf = (
        primary.numerical_confidence
        if (primary is not None and primary.numerical_confidence is not None)
        else (context.numerical_confidence if context is not None else None)
    )
    page = chosen.page
    bbox = chosen.bbox

    if (
        primary is not None
        and context is not None
        and primary.page is not None
        and context.page == primary.page
        and primary.bbox is not None
        and context.bbox is not None
    ):
        l1, t1, w1, h1 = primary.bbox
        l2, t2, w2, h2 = context.bbox
        x0 = max(0.0, min(l1, l2))
        y0 = max(0.0, min(t1, t2))
        x1 = min(1.0, max(l1 + w1, l2 + w2))
        y1 = min(1.0, max(t1 + h1, t2 + h2))
        bbox = (x0, y0, max(0.001, x1 - x0), max(0.001, y1 - y0))

    bbox_str = (
        f"{bbox[0]:.6f},{bbox[1]:.6f},{bbox[2]:.6f},{bbox[3]:.6f}"
        if bbox is not None
        else None
    )
    return conf, page, bbox_str

NEUTRAL_SHEET_SUBTITLE = (
    "Amounts in USD millions except per-share amounts and share counts as labeled. "
    "Blue = source literal; Black = formula."
)

FONT_FAMILY = "Calibri"
FONT_TITLE = Font(name=FONT_FAMILY, size=13, bold=True, color="0F172A")
FONT_SUBTITLE = Font(name=FONT_FAMILY, size=9, italic=True, color="475569")
FONT_HEADER = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
FONT_SECTION = Font(name=FONT_FAMILY, size=10, bold=True, color="0F172A")
FONT_LABEL = Font(name=FONT_FAMILY, size=10, bold=False, color="111827")
FONT_LABEL_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="111827")
FONT_INPUT_BLUE = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
FONT_INPUT_BLUE_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
FONT_FORMULA_BLACK = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
FONT_FORMULA_BLACK_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_MUTED = Font(name=FONT_FAMILY, size=9, italic=True, color="64748B")
FONT_LINK = Font(name=FONT_FAMILY, size=9, underline="single", color="1D4ED8")

FILL_HEADER = PatternFill(fill_type="solid", fgColor="1E293B")
FILL_SECTION = PatternFill(fill_type="solid", fgColor="E2E8F0")
FILL_SUBTOTAL = PatternFill(fill_type="solid", fgColor="F8FAFC")
FILL_PASS = PatternFill(fill_type="solid", fgColor="DCFCE7")
FILL_VARIANCE = PatternFill(fill_type="solid", fgColor="FEF3C7")
FILL_DERIVED = PatternFill(fill_type="solid", fgColor="DBEAFE")
FILL_FAIL = PatternFill(fill_type="solid", fgColor="FEE2E2")

THIN_GRAY = Side(border_style="thin", color="E5E7EB")
TOP_SLATE = Side(border_style="thin", color="64748B")
BOTTOM_DOUBLE = Side(border_style="double", color="1E293B")

BORDER_GRID = Border(left=THIN_GRAY, right=THIN_GRAY, top=THIN_GRAY, bottom=THIN_GRAY)
BORDER_SUBTOTAL = Border(top=TOP_SLATE, bottom=BOTTOM_DOUBLE, left=THIN_GRAY, right=THIN_GRAY)

FMT_CURRENCY = '#,##0;(#,##0);"-"'
FMT_CURRENCY_DEC = '#,##0.0;(#,##0.0);"-"'
FMT_PERCENT = "0.0%"
FMT_PP = '+0.0" pp";(0.0" pp");"-"'
FMT_EPS = '$#,##0.00;($#,##0.00);"-"'
FMT_SHARES = '#,##0;(#,##0);"-"'
FMT_SHARES_MILLIONS_DEC = '#,##0.0;(#,##0.0);"-"'

_BOILERPLATE_OR_PUFFERY_PATTERNS = (
    re.compile(r"forward-looking statements", re.IGNORECASE),
    re.compile(r"subject to substantial uncertainty", re.IGNORECASE),
    re.compile(r"inherently unpredictable", re.IGNORECASE),
    re.compile(r"actual results could differ", re.IGNORECASE),
    re.compile(r"potential risks include outcomes of claims", re.IGNORECASE),
    re.compile(r"historically experienced higher net sales", re.IGNORECASE),
    re.compile(r"macroeconomic conditions,\s*including inflation", re.IGNORECASE),
    re.compile(r"\bthe company believes\b", re.IGNORECASE),
    re.compile(r"\bfastest speeds ever\b", re.IGNORECASE),
    re.compile(r"\brecord-breaking\b", re.IGNORECASE),
    re.compile(r"\bbiggest .* in over a decade\b", re.IGNORECASE),
    re.compile(r"\bworld['’]s largest\b", re.IGNORECASE),
    re.compile(r"\bmost successful yet\b", re.IGNORECASE),
    re.compile(r"\bmost-watched .* ever\b", re.IGNORECASE),
)


def _is_clean_factual_text(text: str | None) -> bool:
    """Return True only if text is non-empty and free of SEC safe-harbor boilerplate and PR superlatives."""
    if not text or not text.strip():
        return False
    return not any(pat.search(text) for pat in _BOILERPLATE_OR_PUFFERY_PATTERNS)


def _sanitize_guidance_assumption(cited: CitedText) -> CitedText:
    """Strip editorial qualifiers ('unusually large ', 'Also, as a reminder, ') from guidance assumptions."""
    if not cited.value:
        return cited
    cleaned = re.sub(r"\ban\s+unusually\s+large,?\s+(?=[aeiou])", "an ", cited.value, flags=re.IGNORECASE)
    cleaned = re.sub(r"\bunusually\s+large,?\s*", "", cleaned, flags=re.IGNORECASE)
    cleaned = re.sub(r"^also,\s*as a reminder,\s*", "", cleaned, flags=re.IGNORECASE)
    if cleaned and cleaned[0].islower():
        cleaned = cleaned[0].upper() + cleaned[1:]
    if cleaned == cited.value:
        return cited
    return cited.model_copy(update={"value": cleaned})


def normalize_tax_provision_sign(period: IncomeStatementPeriod | None) -> CitedNumber | None:
    """Normalize P&L Provision for Income Taxes so tax expense is positive and net tax benefit is negative.

    Uses the deterministic P&L identity `Pre-Tax Income - Tax Expense + Equity-Method == Net Income`
    so issuers that print tax expense in parentheses (e.g., Amazon `(2,325)`) follow the same sign
    convention as issuers that print tax expense positive (e.g., Apple `4,046`), without ever
    misclassifying a genuine tax benefit.
    """
    if period is None:
        return None
    cited_tax = period.income_tax_provision
    if cited_tax.value is None:
        return cited_tax
    pretax = period.pretax_income.value
    net = period.net_income.value
    tax = cited_tax.value
    eq = period.equity_method_investment_net.value or Decimal("0")
    if pretax is not None and net is not None:
        if abs((pretax - tax + eq) - net) <= Decimal("2"):
            return cited_tax
        if abs((pretax + tax + eq) - net) <= Decimal("2"):
            return cited_tax.model_copy(update={"value": -tax})
    return cited_tax


def _normalize_fx_impact_sign(cited: CitedNumber | None) -> CitedNumber | None:
    """Ensure unfavorable FX impacts extracted as positive numbers are signed negative."""
    if cited is None or cited.value is None:
        return cited
    raw = (cited.raw_text or "").lower()
    if cited.value > 0 and "unfavorable" in raw and "favorable (" not in raw:
        return cited.model_copy(update={"value": -cited.value})
    return cited


def _to_excel_number(val: Decimal | None, *, scale_percent: bool = False) -> float | int | None:
    if val is None:
        return None
    if scale_percent:
        return float(val / Decimal("100"))
    if val == val.to_integral_value():
        return int(val)
    return float(val)


def _attach_citation_comment(cell: Any, source_pdf: str, cited: CitedNumber | CitedText | None) -> None:
    if cited is None or cited.value is None or cited.page is None:
        return
    conf = (
        f"{cited.numerical_confidence:.3f}"
        if cited.numerical_confidence is not None
        else str(cited.confidence or "n/a")
    )
    snippet = (cited.raw_text or str(cited.value)).replace("\n", " ")[:180]
    comment_text = f"Source: {source_pdf} p.{cited.page}\nSnippet: {snippet}\nConfidence: {conf}"
    comment = Comment(comment_text, "Filing Provenance")
    comment.width = 320
    comment.height = 75
    cell.comment = comment


def _write_cited_number(
    ws: Worksheet,
    row: int,
    col: int,
    cited: CitedNumber | None,
    *,
    source_pdf: str,
    number_format: str = FMT_CURRENCY,
    scale_percent: bool = False,
    bold: bool = False,
) -> Any:
    cell = ws.cell(row=row, column=col)
    cell.border = BORDER_SUBTOTAL if bold else BORDER_GRID
    if bold:
        cell.fill = FILL_SUBTOTAL
    if cited is None or cited.value is None:
        cell.value = None
        cell.font = FONT_MUTED
        return cell

    cell.value = _to_excel_number(cited.value, scale_percent=scale_percent)
    cell.number_format = number_format
    cell.font = FONT_INPUT_BLUE_BOLD if bold else FONT_INPUT_BLUE
    cell.alignment = Alignment(horizontal="right", vertical="center")
    _attach_citation_comment(cell, source_pdf, cited)
    return cell


def _write_formula(
    ws: Worksheet,
    row: int,
    col: int,
    formula: str,
    *,
    number_format: str = FMT_CURRENCY,
    bold: bool = False,
) -> Any:
    cell = ws.cell(row=row, column=col, value=formula)
    cell.number_format = number_format
    cell.font = FONT_FORMULA_BLACK_BOLD if bold else FONT_FORMULA_BLACK
    cell.alignment = Alignment(horizontal="right", vertical="center")
    cell.border = BORDER_SUBTOTAL if bold else BORDER_GRID
    if bold:
        cell.fill = FILL_SUBTOTAL
    return cell


def _write_citation_link(
    ws: Worksheet,
    row: int,
    col: int,
    ticker: str,
    *cited_candidates: CitedNumber | CitedText | None,
) -> Any:
    cell = ws.cell(row=row, column=col)
    cell.border = BORDER_GRID
    chosen = next((c for c in cited_candidates if c is not None and c.page is not None), None)
    if chosen is None or chosen.page is None:
        cell.value = "Derived / Formula"
        cell.font = FONT_MUTED
        return cell
    pdf_file = f"{ticker.upper()}_Audited.pdf"
    cell.value = f"{pdf_file} (p. {chosen.page})"
    cell.hyperlink = f"./{pdf_file}#page={chosen.page}"
    cell.font = FONT_LINK
    cell.alignment = Alignment(horizontal="left", vertical="center")
    return cell


def _write_multi_page_citation_link(
    ws: Worksheet,
    row: int,
    col: int,
    ticker: str,
    source_pdf: str,
    cited_items: list[CitedNumber | CitedText | None],
    *,
    fallback_page: int | None = None,
    fallback_note: str | None = None,
) -> Any:
    """Write a clickable Audited PDF provenance link (supporting multiple source pages) + hover comment."""
    cell = ws.cell(row=row, column=col)
    cell.border = BORDER_GRID
    valid_items = [c for c in cited_items if c is not None and c.page is not None]
    pages: list[int] = []
    for item in valid_items:
        assert item.page is not None
        if item.page not in pages:
            pages.append(item.page)
    if not pages and fallback_page is not None:
        pages = [fallback_page]
    if not pages:
        cell.value = "Derived / Formula"
        cell.font = FONT_MUTED
        return cell

    pdf_file = f"{ticker.upper()}_Audited.pdf"
    page_label = f"p. {pages[0]}" if len(pages) == 1 else f"pp. {', '.join(str(p) for p in pages)}"
    cell.value = f"{pdf_file} ({page_label})"
    cell.hyperlink = f"./{pdf_file}#page={pages[0]}"
    cell.font = FONT_LINK
    cell.alignment = Alignment(horizontal="left", vertical="center")

    lines: list[str] = [f"Source: {source_pdf} ({page_label})"]
    if valid_items:
        confs: list[str] = []
        for item in valid_items[:3]:
            conf = (
                f"{item.numerical_confidence:.3f}"
                if item.numerical_confidence is not None
                else str(item.confidence or "n/a")
            )
            confs.append(conf)
            snippet = (item.raw_text or str(item.value or "")).replace("\n", " ")[:120]
            lines.append(f"p.{item.page}: {snippet}")
        lines.append(f"Confidence: {', '.join(confs)}")
    else:
        if fallback_note:
            lines.append(fallback_note[:180])
        lines.append("Confidence: deterministic")
    comment = Comment("\n".join(lines), "Filing Provenance")
    comment.width = 360
    comment.height = min(130, 38 + 24 * len(lines))
    cell.comment = comment
    return cell


def _resolve_check_citations(
    b: DocumentExtractionBundle,
    check_id: str,
) -> list[CitedNumber | CitedText | None]:
    """Map any deterministic reconciliation check_id to the exact CitedNumber/CitedText fields it validates."""
    cid = check_id.upper()
    fin = b.financials
    q = fin.current_quarter
    cum = fin.cumulative_period
    seg = b.segments
    cf = b.cash_flow
    is_cum = cid.endswith("_FY") or cid.endswith("_9M") or "_9M_" in cid or "_TTM_" in cid

    if "CASH_RESTRICTED_BRIDGE" in cid:
        return [cf.cfs_ending_cash_and_restricted_cash, cf.bs_cash_and_cash_equivalents]
    if "HEADLINE_ROUNDING" in cid:
        return [fin.headline_q_net_sales_billions, q.total_net_sales]
    if "LIQUIDITY_RESTRICTED_SECURITIES" in cid:
        return [
            cf.restricted_marketable_securities_amount,
            cf.restricted_securities_footnote,
            cf.bs_cash_and_cash_equivalents,
            cf.bs_non_current_marketable_securities,
        ]
    if "SEG_OPINC" in cid:
        items: list[CitedNumber | CitedText | None] = []
        if seg.segment_operating_income_reconciliation:
            rec0 = seg.segment_operating_income_reconciliation[0]
            items.append(rec0.cum_amount if is_cum else rec0.q_amount)
        if seg.reportable_segments:
            s0 = seg.reportable_segments[0]
            items.append(s0.cum_operating_income if is_cum else s0.q_operating_income)
        items.append((cum.operating_income if cum else None) if is_cum else q.operating_income)
        return items
    if "SEG_SALES" in cid:
        items = []
        if seg.reportable_segments:
            s0 = seg.reportable_segments[0]
            items.append(s0.cum_net_sales if is_cum else s0.q_net_sales)
        items.append((cum.total_net_sales if cum else None) if is_cum else q.total_net_sales)
        return items
    if "CATEGORY_SALES" in cid:
        items = []
        if seg.disaggregated_revenue_categories:
            items.append(seg.disaggregated_revenue_categories[0].q_net_sales)
        items.append(q.total_net_sales)
        return items
    if "REV_COMPONENTS" in cid:
        per = cum if (is_cum and cum is not None) else q
        return [per.product_net_sales, per.service_net_sales, per.total_net_sales]
    if "GROSS_MARGIN" in cid:
        return [q.gross_margin_dollars, q.mda_products_gross_margin, q.total_net_sales]
    if "OPEX_SUM" in cid:
        items = [q.total_operating_expenses]
        if q.opex_breakdown:
            items.append(q.opex_breakdown[0].amount)
        return items
    if "OPINC" in cid:
        return [q.operating_income, q.pretax_income, q.total_operating_expenses]
    if "EPS_RECONCILIATION" in cid:
        return [q.eps_diluted, q.weighted_avg_shares_diluted, q.net_income]
    if "NET_INCOME_BRIDGE" in cid:
        per = cum if (is_cum and cum is not None) else q
        return [per.net_income, per.pretax_income, per.income_tax_provision]
    if "BS_IDENTITY" in cid:
        return [cf.bs_total_assets, cf.bs_total_liabilities, cf.bs_total_stockholders_equity]
    if "TERM_DEBT" in cid:
        return [cf.footnote_total_term_debt_billions, cf.bs_current_term_debt, cf.bs_long_term_debt]
    if "FCF_VARIANT_2" in cid and len(cf.free_cash_flow_variants) >= 2:
        v = cf.free_cash_flow_variants[1]
        return [v.current_value, cf.cum_operating_cash_flow, cf.ttm_equipment_finance_leases]
    if "FCF_VARIANT_3" in cid and len(cf.free_cash_flow_variants) >= 3:
        v = cf.free_cash_flow_variants[2]
        return [v.current_value, cf.cum_operating_cash_flow, cf.ttm_other_finance_lease_principal_repayments]
    if "PRIOR_TTM_FCF" in cid:
        items = [cf.cum_prior_operating_cash_flow, cf.cum_prior_gross_capex_ppe_purchases]
        if cf.free_cash_flow_variants:
            items.insert(0, cf.free_cash_flow_variants[0].prior_value)
        return items
    if "TTM_FCF" in cid:
        items = [cf.cum_operating_cash_flow, cf.cum_gross_capex_ppe_purchases]
        if cf.free_cash_flow_variants:
            items.insert(0, cf.free_cash_flow_variants[0].current_value)
        return items
    if "9M_FCF" in cid:
        return [cf.cum_operating_cash_flow, cf.cum_gross_capex_ppe_purchases]
    if "FCF" in cid:
        return [cf.q_operating_cash_flow, cf.q_gross_capex_ppe_purchases, cf.cum_operating_cash_flow]
    return [q.total_net_sales]


def _resolve_omission_citations(
    b: DocumentExtractionBundle,
    field_label: str,
) -> tuple[list[CitedNumber | CitedText | None], int]:
    """Resolve the most relevant source filing page for an omitted-field audit log row."""
    lbl = field_label.lower()
    cf = b.cash_flow
    if "cash flow" in lbl:
        return ([cf.cum_operating_cash_flow, cf.cfs_ending_cash_and_restricted_cash], 1)
    if "lease" in lbl:
        return ([cf.bs_total_liabilities, cf.bs_long_term_debt], 1)
    if "paid unit" in lbl:
        kpi_matches = [k.yoy_pct_disclosed for k in b.financials.operational_kpis if "unit" in k.metric_name.lower()]
        return (kpi_matches or [b.financials.current_quarter.total_net_sales], 1)
    return ([], 1)


def _yoy_pct_formula(cur_cell: str, prior_cell: str) -> str:
    """Excel YoY % formula with explicit sign-flip guard (`Loss-to-Profit` / `Profit-to-Loss`)."""
    return (
        f'=IF(OR(ISBLANK({cur_cell}),ISBLANK({prior_cell}),{prior_cell}=0),"",'
        f'IF(AND({prior_cell}<0,{cur_cell}>0),"Loss-to-Profit",'
        f'IF(AND({prior_cell}>0,{cur_cell}<0),"Profit-to-Loss",'
        f"({cur_cell}-{prior_cell})/ABS({prior_cell}))))"
    )


def _yoy_expense_magnitude_pct_formula(cur_cell: str, prior_cell: str) -> str:
    """Excel YoY % formula for negative-signed expense/deduction lines (`=(ABS(cur)-ABS(prior))/ABS(prior)`)."""
    return (
        f'=IF(OR(ISBLANK({cur_cell}),ISBLANK({prior_cell}),{prior_cell}=0),"",'
        f"(ABS({cur_cell})-ABS({prior_cell}))/ABS({prior_cell}))"
    )


def _yoy_diff_formula(cur_cell: str, prior_cell: str) -> str:
    return f'=IF(OR(ISBLANK({cur_cell}),ISBLANK({prior_cell})),"",{cur_cell}-{prior_cell})'


def _pp_diff_formula(cur_cell: str, prior_cell: str) -> str:
    """Percentage-point difference formula (`=(Cur - Prior)*100` paired with `+0.0" pp"` format)."""
    return f'=IF(OR(ISBLANK({cur_cell}),ISBLANK({prior_cell})),"",({cur_cell}-{prior_cell})*100)'


def _style_sheet_chrome(
    ws: Worksheet,
    title: str,
    subtitle: str,
    headers: list[str],
    header_row: int = 4,
) -> None:
    ws.views.sheetView[0].showGridLines = False
    ws.cell(row=1, column=1, value=title).font = FONT_TITLE
    ws.cell(row=2, column=1, value=subtitle).font = FONT_SUBTITLE

    for idx, text in enumerate(headers, start=1):
        c = ws.cell(row=header_row, column=idx, value=text)
        c.font = FONT_HEADER
        c.fill = FILL_HEADER
        c.alignment = Alignment(
            horizontal="left" if idx <= 4 or idx == len(headers) else "right",
            vertical="center",
            wrap_text=True,
        )
    ws.row_dimensions[header_row].height = 24
    ws.freeze_panes = f"A{header_row + 1}"


def _write_section_banner(ws: Worksheet, row: int, text: str, num_cols: int) -> None:
    for col in range(1, num_cols + 1):
        c = ws.cell(row=row, column=col)
        c.fill = FILL_SECTION
        c.border = BORDER_GRID
    first = ws.cell(row=row, column=1, value=text)
    first.font = FONT_SECTION
    ws.row_dimensions[row].height = 20


def _auto_fit_columns(ws: Worksheet, min_width: int = 12, max_width: int = 44) -> None:
    for col_cells in ws.columns:
        col_idx = col_cells[0].column
        col_letter = get_column_letter(col_idx)
        best = min_width
        for c in col_cells:
            if c.row in (1, 2):
                continue
            val = c.value
            if val is None:
                continue
            s = str(val)
            if s.startswith("="):
                best = max(best, 14)
            else:
                best = max(best, min(max_width, len(s) + 4))
        ws.column_dimensions[col_letter].width = best


def _write_meta_prefix(
    ws: Worksheet,
    row: int,
    bundle: DocumentExtractionBundle,
    metric: str,
    unit: str,
    *,
    bold: bool = False,
) -> None:
    vals = (
        bundle.classification.company_name,
        bundle.classification.ticker,
        metric,
        unit,
    )
    for col_idx, v in enumerate(vals, start=1):
        c = ws.cell(row=row, column=col_idx, value=v)
        c.font = FONT_LABEL_BOLD if (bold and col_idx == 3) else FONT_LABEL
        c.border = BORDER_SUBTOTAL if bold else BORDER_GRID
        if bold:
            c.fill = FILL_SUBTOTAL
        c.alignment = Alignment(horizontal="left", vertical="center")


def _is_duplicate_ttm_cashflow_kpi(metric_name: str, period_scope: str) -> bool:
    lower = metric_name.lower()
    if period_scope == "TTM_12M":
        return True
    if "trailing twelve months" in lower or "-- ttm" in lower or "(ttm)" in lower:
        return True
    if "operating cash flow" in lower or "free cash flow" in lower:
        return True
    return False


def _populate_financials_sheet(
    ws: Worksheet,
    bundles: list[DocumentExtractionBundle],
    *,
    is_master: bool,
    fact_anchors: list[FactFeedAnchor] | None = None,
) -> None:
    headers = [
        "Company",
        "Ticker",
        "Line Item",
        "Unit",
        "Current Quarter",
        "Prior-Year Quarter",
        "YoY Change ($ / pp)",
        "YoY Change (%)",
        "Cumulative (FY / 9M)",
        "Prior Cumulative",
        "Cum Change (% / pp)",
        "Period Scope",
        "Source Citation",
    ]
    title = (
        "LP Portfolio Comparable — Consolidated Statements of Operations & Key Metrics"
        if is_master
        else f"{bundles[0].classification.company_name} ({bundles[0].classification.ticker}) — Consolidated Financials & Key Metrics"
    )
    _style_sheet_chrome(ws, title, NEUTRAL_SHEET_SUBTITLE, headers, header_row=4)

    row = 5
    chart_anchors: list[tuple[str, int, int, int]] = []  # (ticker, header_label_row, rev_row, opinc_row)

    for bundle in bundles:
        cls = bundle.classification
        fin = bundle.financials
        cq = fin.current_quarter
        pq = fin.prior_year_quarter
        cum = fin.cumulative_period
        pcum = fin.prior_year_cumulative
        src = bundle.provenance.source_pdf
        tkr = cls.ticker
        q_tag = _infer_q_tag(cls.primary_quarter_label)
        cum_bi_scope = _infer_cum_bi_scope(
            cls.secondary_cumulative_label,
            is_10q=(cls.document_type == "form_10_q"),
        )
        cum_lbl_display = cls.secondary_cumulative_label or cum_bi_scope
        scope_text = f"{cls.primary_quarter_label} | {cls.secondary_cumulative_label or 'N/A'}"

        _write_section_banner(
            ws,
            row,
            f"{cls.company_name} ({tkr}) — Statement of Operations ({cls.primary_quarter_label} vs. {cls.prior_year_quarter_label}; {cls.secondary_cumulative_label or ''})",
            len(headers),
        )
        ws.cell(row=row, column=5, value=cls.primary_quarter_label).font = FONT_SECTION
        ws.cell(row=row, column=6, value=cls.prior_year_quarter_label).font = FONT_SECTION
        if cls.secondary_cumulative_label:
            ws.cell(row=row, column=9, value=cls.secondary_cumulative_label).font = FONT_SECTION
        if cls.prior_year_cumulative_label:
            ws.cell(row=row, column=10, value=cls.prior_year_cumulative_label).font = FONT_SECTION
        banner_row = row
        row += 1

        def add_pnl_cited_row(
            label: str,
            q_val: CitedNumber | None,
            pq_val: CitedNumber | None,
            c_val: CitedNumber | None,
            pc_val: CitedNumber | None,
            *,
            unit: str = "$M",
            fmt: str = FMT_CURRENCY,
            bold: bool = False,
            include_diff: bool = True,
            metric_id: str | None = None,
            bi_unit: BiUnitCode = "USD_M",
            value_multiplier: float | int = 1,
            q_check_ids: tuple[str, ...] = (),
            cum_check_ids: tuple[str, ...] = (),
            _bundle: DocumentExtractionBundle = bundle,
            _src: str = src,
            _scope_text: str = scope_text,
            _tkr: str = tkr,
            _cum_bi_scope: BiPeriodScope = cum_bi_scope,
            _cum_lbl_display: str = cum_lbl_display,
        ) -> int:
            nonlocal row
            r = row
            _write_meta_prefix(ws, r, _bundle, label, unit, bold=bold)
            _write_cited_number(ws, r, 5, q_val, source_pdf=_src, number_format=fmt, bold=bold)
            _write_cited_number(ws, r, 6, pq_val, source_pdf=_src, number_format=fmt, bold=bold)
            if include_diff:
                _write_formula(ws, r, 7, _yoy_diff_formula(f"E{r}", f"F{r}"), number_format=fmt, bold=bold)
            else:
                ws.cell(row=r, column=7).border = BORDER_GRID
            _write_formula(ws, r, 8, _yoy_pct_formula(f"E{r}", f"F{r}"), number_format=FMT_PERCENT, bold=bold)
            _write_cited_number(ws, r, 9, c_val, source_pdf=_src, number_format=fmt, bold=bold)
            _write_cited_number(ws, r, 10, pc_val, source_pdf=_src, number_format=fmt, bold=bold)
            _write_formula(ws, r, 11, _yoy_pct_formula(f"I{r}", f"J{r}"), number_format=FMT_PERCENT, bold=bold)
            sc = ws.cell(row=r, column=12, value=_scope_text)
            sc.font = FONT_MUTED
            sc.border = BORDER_SUBTOTAL if bold else BORDER_GRID
            _write_citation_link(ws, r, 13, _tkr, q_val, c_val, pq_val, pc_val)
            if fact_anchors is not None and metric_id is not None:
                if q_val is not None and q_val.value is not None:
                    fact_anchors.append(
                        FactFeedAnchor(
                            ticker=_tkr,
                            period_end=_bundle.classification.period_end_date,
                            fiscal_label=_bundle.classification.primary_quarter_label,
                            period_scope="3M",
                            statement_tab="Financials",
                            metric_id=metric_id,
                            value_coord=f"E{r}",
                            unit=bi_unit,
                            value_multiplier=value_multiplier,
                            yoy_coord=f"H{r}",
                            default_audit_state="PASS",
                            check_ids=q_check_ids,
                            primary_citation=q_val,
                        )
                    )
                if c_val is not None and c_val.value is not None:
                    fact_anchors.append(
                        FactFeedAnchor(
                            ticker=_tkr,
                            period_end=_bundle.classification.period_end_date,
                            fiscal_label=_cum_lbl_display,
                            period_scope=_cum_bi_scope,
                            statement_tab="Financials",
                            metric_id=metric_id,
                            value_coord=f"I{r}",
                            unit=bi_unit,
                            value_multiplier=value_multiplier,
                            yoy_coord=f"K{r}",
                            default_audit_state="PASS",
                            check_ids=cum_check_ids,
                            primary_citation=c_val,
                        )
                    )
            row += 1
            return r

        def add_pct_rate_row(
            label: str,
            q_cited: CitedNumber | None,
            pq_cited: CitedNumber | None,
            c_cited: CitedNumber | None,
            pc_cited: CitedNumber | None,
            *,
            q_formula: str,
            pq_formula: str,
            c_formula: str,
            pc_formula: str,
            derived_note: str,
            metric_id: str | None = None,
            has_cum: bool = True,
            _bundle: DocumentExtractionBundle = bundle,
            _src: str = src,
            _scope_text: str = scope_text,
            _tkr: str = tkr,
            _cum_bi_scope: BiPeriodScope = cum_bi_scope,
            _cum_lbl_display: str = cum_lbl_display,
        ) -> int:
            """Write blue cited percentage where explicitly printed in filing; black derived formula otherwise.
            Standardizes `+0.0" pp"` percentage-point change formulas in Col G (quarterly) and Col K (cumulative).
            """
            nonlocal row
            r = row
            _write_meta_prefix(ws, r, _bundle, label, "%")
            any_disclosed = any(
                x is not None and x.value is not None for x in (q_cited, pq_cited, c_cited, pc_cited)
            )
            for col_i, cited_v, fallback_f in (
                (5, q_cited, q_formula),
                (6, pq_cited, pq_formula),
                (9, c_cited, c_formula),
                (10, pc_cited, pc_formula),
            ):
                if cited_v is not None and cited_v.value is not None:
                    _write_cited_number(
                        ws, r, col_i, cited_v, source_pdf=_src, number_format=FMT_PERCENT, scale_percent=True
                    )
                else:
                    _write_formula(ws, r, col_i, fallback_f, number_format=FMT_PERCENT)

            _write_formula(ws, r, 7, _pp_diff_formula(f"E{r}", f"F{r}"), number_format=FMT_PP)
            ws.cell(row=r, column=8).border = BORDER_GRID
            _write_formula(ws, r, 11, _pp_diff_formula(f"I{r}", f"J{r}"), number_format=FMT_PP)

            scope_cell = ws.cell(
                row=r,
                column=12,
                value=f"{_scope_text} (Disclosed %)" if any_disclosed else derived_note,
            )
            scope_cell.font = FONT_MUTED
            scope_cell.border = BORDER_GRID
            _write_citation_link(ws, r, 13, _tkr, q_cited, c_cited, pq_cited, pc_cited)
            if fact_anchors is not None and metric_id is not None:
                fact_anchors.append(
                    FactFeedAnchor(
                        ticker=_tkr,
                        period_end=_bundle.classification.period_end_date,
                        fiscal_label=_bundle.classification.primary_quarter_label,
                        period_scope="3M",
                        statement_tab="Financials",
                        metric_id=metric_id,
                        value_coord=f"E{r}",
                        unit="PCT",
                        default_audit_state="PASS" if (q_cited is not None and q_cited.value is not None) else "DERIVED",
                        primary_citation=q_cited,
                    )
                )
                if has_cum and _bundle.financials.cumulative_period is not None:
                    fact_anchors.append(
                        FactFeedAnchor(
                            ticker=_tkr,
                            period_end=_bundle.classification.period_end_date,
                            fiscal_label=_cum_lbl_display,
                            period_scope=_cum_bi_scope,
                            statement_tab="Financials",
                            metric_id=metric_id,
                            value_coord=f"I{r}",
                            unit="PCT",
                            default_audit_state="PASS" if (c_cited is not None and c_cited.value is not None) else "DERIVED",
                            primary_citation=c_cited,
                        )
                    )
            row += 1
            return r

        prod_sales_row: int | None = None
        serv_sales_row: int | None = None
        if cq.product_net_sales.value is not None or pq.product_net_sales.value is not None:
            prod_sales_row = add_pnl_cited_row(
                "Net Product Sales",
                cq.product_net_sales,
                pq.product_net_sales,
                cum.product_net_sales if cum else None,
                pcum.product_net_sales if pcum else None,
                metric_id="product_net_sales",
                q_check_ids=(f"{tkr}_REV_COMPONENTS_{q_tag}",),
                cum_check_ids=(f"{tkr}_REV_COMPONENTS_FY",),
            )
        if cq.service_net_sales.value is not None or pq.service_net_sales.value is not None:
            serv_sales_row = add_pnl_cited_row(
                "Net Service Sales",
                cq.service_net_sales,
                pq.service_net_sales,
                cum.service_net_sales if cum else None,
                pcum.service_net_sales if pcum else None,
                metric_id="service_net_sales",
                q_check_ids=(f"{tkr}_REV_COMPONENTS_{q_tag}",),
                cum_check_ids=(f"{tkr}_REV_COMPONENTS_FY",),
            )

        rev_row = add_pnl_cited_row(
            "Total Net Sales",
            cq.total_net_sales,
            pq.total_net_sales,
            cum.total_net_sales if cum else None,
            pcum.total_net_sales if pcum else None,
            bold=True,
            metric_id="total_net_sales",
            q_check_ids=(f"{tkr}_REV_COMPONENTS_{q_tag}", f"{tkr}_SEG_SALES_SUM_{q_tag}"),
            cum_check_ids=(f"{tkr}_REV_COMPONENTS_FY", f"{tkr}_SEG_SALES_SUM_{cum_bi_scope}"),
        )

        # Constant-Currency (Ex-FX) Net Sales block (YoY % + FX $ impact + Implied Constant-Currency Sales)
        q_fx_sales = _normalize_fx_impact_sign(fin.q_fx_impact_millions)
        cum_fx_sales = _normalize_fx_impact_sign(fin.cum_fx_impact_millions)
        if (
            fin.disclosed_q_net_sales_ex_fx_yoy_pct.value is not None
            or fin.disclosed_cum_net_sales_ex_fx_yoy_pct.value is not None
        ):
            r = row
            _write_meta_prefix(ws, r, bundle, "Disclosed Net Sales YoY Growth (Ex-FX)", "%")
            for empty_c in (5, 6, 7, 9, 10):
                ws.cell(row=r, column=empty_c).border = BORDER_GRID
            _write_cited_number(
                ws,
                r,
                8,
                fin.disclosed_q_net_sales_ex_fx_yoy_pct,
                source_pdf=src,
                number_format=FMT_PERCENT,
                scale_percent=True,
            )
            _write_cited_number(
                ws,
                r,
                11,
                fin.disclosed_cum_net_sales_ex_fx_yoy_pct,
                source_pdf=src,
                number_format=FMT_PERCENT,
                scale_percent=True,
            )
            ws.cell(
                row=r,
                column=12,
                value=scope_text
                if fin.disclosed_cum_net_sales_ex_fx_yoy_pct.value is not None
                else cls.primary_quarter_label,
            ).font = FONT_MUTED
            ws.cell(row=r, column=12).border = BORDER_GRID
            _write_citation_link(
                ws,
                r,
                13,
                tkr,
                fin.disclosed_q_net_sales_ex_fx_yoy_pct,
                fin.disclosed_cum_net_sales_ex_fx_yoy_pct,
            )
            row += 1

        if (q_fx_sales and q_fx_sales.value is not None) or (cum_fx_sales and cum_fx_sales.value is not None):
            fx_sales_row = row
            _write_meta_prefix(ws, fx_sales_row, bundle, "Disclosed FX Impact on Net Sales", "$M")
            _write_cited_number(ws, fx_sales_row, 5, q_fx_sales, source_pdf=src)
            for empty_c in (6, 7, 8, 10, 11):
                ws.cell(row=fx_sales_row, column=empty_c).border = BORDER_GRID
            _write_cited_number(ws, fx_sales_row, 9, cum_fx_sales, source_pdf=src)
            ws.cell(row=fx_sales_row, column=12, value=f"{scope_text} ($0.1B Rounded FX Impact)").font = FONT_MUTED
            ws.cell(row=fx_sales_row, column=12).border = BORDER_GRID
            _write_citation_link(ws, fx_sales_row, 13, tkr, q_fx_sales, cum_fx_sales)
            row += 1

            cc_sales_row = row
            _write_meta_prefix(
                ws,
                cc_sales_row,
                bundle,
                "Implied Constant-Currency Net Sales (Derived, $0.1B Rounded)",
                "$M",
            )
            _write_formula(
                ws,
                cc_sales_row,
                5,
                f'=IF(ISBLANK(E{fx_sales_row}),"",E{rev_row}-E{fx_sales_row})',
            )
            for empty_c in (6, 7, 8, 10, 11):
                ws.cell(row=cc_sales_row, column=empty_c).border = BORDER_GRID
            _write_formula(
                ws,
                cc_sales_row,
                9,
                f'=IF(ISBLANK(I{fx_sales_row}),"",I{rev_row}-I{fx_sales_row})',
            )
            ws.cell(
                row=cc_sales_row,
                column=12,
                value="Derived (=Total Net Sales - FX Impact; $0.1B Source Rounding)",
            ).font = FONT_MUTED
            ws.cell(row=cc_sales_row, column=12).border = BORDER_GRID
            _write_citation_link(ws, cc_sales_row, 13, tkr)
            row += 1

        # Products & Services Cost of Sales breakdown when disclosed (e.g., Apple p. 4)
        if cq.product_cost_of_sales.value is not None or pq.product_cost_of_sales.value is not None:
            add_pnl_cited_row(
                "Products Cost of Sales",
                cq.product_cost_of_sales,
                pq.product_cost_of_sales,
                cum.product_cost_of_sales if cum else None,
                pcum.product_cost_of_sales if pcum else None,
                metric_id="product_cost_of_sales",
            )
        if cq.service_cost_of_sales.value is not None or pq.service_cost_of_sales.value is not None:
            add_pnl_cited_row(
                "Services Cost of Sales",
                cq.service_cost_of_sales,
                pq.service_cost_of_sales,
                cum.service_cost_of_sales if cum else None,
                pcum.service_cost_of_sales if pcum else None,
                metric_id="service_cost_of_sales",
            )

        cos_row = add_pnl_cited_row(
            "Cost of Sales",
            cq.cost_of_sales_total,
            pq.cost_of_sales_total,
            cum.cost_of_sales_total if cum else None,
            pcum.cost_of_sales_total if pcum else None,
            metric_id="cost_of_sales",
        )

        if cq.gross_margin_dollars.value is not None:
            gm_row = add_pnl_cited_row(
                "Gross Margin",
                cq.gross_margin_dollars,
                pq.gross_margin_dollars,
                cum.gross_margin_dollars if cum else None,
                pcum.gross_margin_dollars if pcum else None,
                bold=True,
                metric_id="gross_margin",
                q_check_ids=(f"{tkr}_GROSS_MARGIN_{q_tag}",),
            )
        else:
            gm_row = row
            _write_meta_prefix(
                ws, gm_row, bundle, "Implied Gross Profit (Derived: Net Sales - Cost of Sales)", "$M", bold=True
            )
            _write_formula(ws, gm_row, 5, f"=E{rev_row}-E{cos_row}", bold=True)
            _write_formula(ws, gm_row, 6, f"=F{rev_row}-F{cos_row}", bold=True)
            _write_formula(ws, gm_row, 7, _yoy_diff_formula(f"E{gm_row}", f"F{gm_row}"), bold=True)
            _write_formula(ws, gm_row, 8, _yoy_pct_formula(f"E{gm_row}", f"F{gm_row}"), number_format=FMT_PERCENT, bold=True)
            _write_formula(ws, gm_row, 9, f'=IF(ISBLANK(I{rev_row}),"",I{rev_row}-I{cos_row})', bold=True)
            _write_formula(ws, gm_row, 10, f'=IF(ISBLANK(J{rev_row}),"",J{rev_row}-J{cos_row})', bold=True)
            _write_formula(ws, gm_row, 11, _yoy_pct_formula(f"I{gm_row}", f"J{gm_row}"), number_format=FMT_PERCENT, bold=True)
            ws.cell(row=gm_row, column=12, value=f"{scope_text} (Derived)").font = FONT_MUTED
            ws.cell(row=gm_row, column=12).border = BORDER_SUBTOTAL
            _write_citation_link(ws, gm_row, 13, tkr)
            if fact_anchors is not None:
                fact_anchors.append(
                    FactFeedAnchor(
                        ticker=tkr,
                        period_end=cls.period_end_date,
                        fiscal_label=cls.primary_quarter_label,
                        period_scope="3M",
                        statement_tab="Financials",
                        metric_id="implied_gross_profit",
                        value_coord=f"E{gm_row}",
                        unit="USD_M",
                        yoy_coord=f"H{gm_row}",
                        default_audit_state="DERIVED",
                    )
                )
                if cum is not None and cum.total_net_sales.value is not None:
                    fact_anchors.append(
                        FactFeedAnchor(
                            ticker=tkr,
                            period_end=cls.period_end_date,
                            fiscal_label=cum_lbl_display,
                            period_scope=cum_bi_scope,
                            statement_tab="Financials",
                            metric_id="implied_gross_profit",
                            value_coord=f"I{gm_row}",
                            unit="USD_M",
                            yoy_coord=f"K{gm_row}",
                            default_audit_state="DERIVED",
                        )
                    )
            row += 1

        # Gross Margin % (blue cited literal when printed in MD&A, else black derived formula)
        add_pct_rate_row(
            "Gross Margin (% of Net Sales)",
            cq.disclosed_gross_margin_pct,
            pq.disclosed_gross_margin_pct,
            cum.disclosed_gross_margin_pct if cum else None,
            pcum.disclosed_gross_margin_pct if pcum else None,
            q_formula=f'=IFERROR(E{gm_row}/E{rev_row},"")',
            pq_formula=f'=IFERROR(F{gm_row}/F{rev_row},"")',
            c_formula=f'=IFERROR(I{gm_row}/I{rev_row},"")',
            pc_formula=f'=IFERROR(J{gm_row}/J{rev_row},"")',
            derived_note="Derived (=Gross Margin / Net Sales)",
            metric_id="gross_margin_pct",
        )

        # Disclosed MD&A Products & Services Gross Margin ($M and %) when present (e.g., Apple p. 19)
        if cq.mda_products_gross_margin.value is not None or pq.mda_products_gross_margin.value is not None:
            pgm_row = add_pnl_cited_row(
                "Products Gross Margin (MD&A)",
                cq.mda_products_gross_margin,
                pq.mda_products_gross_margin,
                cum.mda_products_gross_margin if cum else None,
                pcum.mda_products_gross_margin if pcum else None,
            )
            p_denom = prod_sales_row or rev_row
            add_pct_rate_row(
                "Products Gross Margin (% of Products Net Sales)",
                cq.mda_products_gross_margin_pct,
                pq.mda_products_gross_margin_pct,
                cum.mda_products_gross_margin_pct if cum else None,
                pcum.mda_products_gross_margin_pct if pcum else None,
                q_formula=f'=IFERROR(E{pgm_row}/E{p_denom},"")',
                pq_formula=f'=IFERROR(F{pgm_row}/F{p_denom},"")',
                c_formula=f'=IFERROR(I{pgm_row}/I{p_denom},"")',
                pc_formula=f'=IFERROR(J{pgm_row}/J{p_denom},"")',
                derived_note="Derived (=Products Gross Margin / Products Net Sales)",
            )
        if cq.mda_services_gross_margin.value is not None or pq.mda_services_gross_margin.value is not None:
            sgm_row = add_pnl_cited_row(
                "Services Gross Margin (MD&A)",
                cq.mda_services_gross_margin,
                pq.mda_services_gross_margin,
                cum.mda_services_gross_margin if cum else None,
                pcum.mda_services_gross_margin if pcum else None,
            )
            s_denom = serv_sales_row or rev_row
            add_pct_rate_row(
                "Services Gross Margin (% of Services Net Sales)",
                cq.mda_services_gross_margin_pct,
                pq.mda_services_gross_margin_pct,
                cum.mda_services_gross_margin_pct if cum else None,
                pcum.mda_services_gross_margin_pct if pcum else None,
                q_formula=f'=IFERROR(E{sgm_row}/E{s_denom},"")',
                pq_formula=f'=IFERROR(F{sgm_row}/F{s_denom},"")',
                c_formula=f'=IFERROR(I{sgm_row}/I{s_denom},"")',
                pc_formula=f'=IFERROR(J{sgm_row}/J{s_denom},"")',
                derived_note="Derived (=Services Gross Margin / Services Net Sales)",
            )

        # Individual Operating Expense Breakdown rows (skip Cost of Sales if already rendered above Gross Profit)
        pq_map = {x.line_label.strip().lower(): x.amount for x in pq.opex_breakdown}
        cum_map = {x.line_label.strip().lower(): x.amount for x in (cum.opex_breakdown if cum else [])}
        pcum_map = {x.line_label.strip().lower(): x.amount for x in (pcum.opex_breakdown if pcum else [])}
        skipped_cos_in_opex = False
        for item in cq.opex_breakdown:
            key = item.line_label.strip().lower()
            if key in {"cost of sales", "total cost of sales", "cost of revenue"} and cq.cost_of_sales_total.value is not None:
                skipped_cos_in_opex = True
                continue
            add_pnl_cited_row(
                f"OpEx: {item.line_label}",
                item.amount,
                pq_map.get(key),
                cum_map.get(key),
                pcum_map.get(key),
                metric_id=f"opex_{_slugify_metric_id(item.line_label)}",
            )

        tot_opex_label = (
            "Total Operating Expenses (As Reported, Incl. Cost of Sales)"
            if skipped_cos_in_opex
            else "Total Operating Expenses (As Reported)"
        )
        add_pnl_cited_row(
            tot_opex_label,
            cq.total_operating_expenses,
            pq.total_operating_expenses,
            cum.total_operating_expenses if cum else None,
            pcum.total_operating_expenses if pcum else None,
            bold=True,
            metric_id="total_operating_expenses",
            q_check_ids=(f"{tkr}_OPEX_SUM_{q_tag}",),
        )

        opinc_row = add_pnl_cited_row(
            "Operating Income",
            cq.operating_income,
            pq.operating_income,
            cum.operating_income if cum else None,
            pcum.operating_income if pcum else None,
            bold=True,
            metric_id="operating_income",
            q_check_ids=(f"{tkr}_OPINC_IDENTITY_{q_tag}", f"{tkr}_OPINC_AND_PRETAX_{q_tag}"),
        )

        # Operating Margin % (blue cited literal when printed on Amazon p. 10, else black derived formula)
        add_pct_rate_row(
            "Operating Margin (% of Net Sales)",
            cq.disclosed_operating_margin_pct,
            pq.disclosed_operating_margin_pct,
            cum.disclosed_operating_margin_pct if cum else None,
            pcum.disclosed_operating_margin_pct if pcum else None,
            q_formula=f'=IFERROR(E{opinc_row}/E{rev_row},"")',
            pq_formula=f'=IFERROR(F{opinc_row}/F{rev_row},"")',
            c_formula=f'=IFERROR(I{opinc_row}/I{rev_row},"")',
            pc_formula=f'=IFERROR(J{opinc_row}/J{rev_row},"")',
            derived_note="Derived (=Operating Income / Net Sales)",
            metric_id="operating_margin_pct",
        )

        # Constant-Currency (Ex-FX) Operating Income block (Amazon p. 10)
        if cq.disclosed_operating_income_ex_fx_yoy_pct.value is not None or (
            cum and cum.disclosed_operating_income_ex_fx_yoy_pct.value is not None
        ):
            r = row
            _write_meta_prefix(ws, r, bundle, "Disclosed Operating Income YoY Growth (Ex-FX)", "%")
            for empty_c in (5, 6, 7, 9, 10):
                ws.cell(row=r, column=empty_c).border = BORDER_GRID
            _write_cited_number(
                ws,
                r,
                8,
                cq.disclosed_operating_income_ex_fx_yoy_pct,
                source_pdf=src,
                number_format=FMT_PERCENT,
                scale_percent=True,
            )
            _write_cited_number(
                ws,
                r,
                11,
                cum.disclosed_operating_income_ex_fx_yoy_pct if cum else None,
                source_pdf=src,
                number_format=FMT_PERCENT,
                scale_percent=True,
            )
            ws.cell(row=r, column=12, value=scope_text).font = FONT_MUTED
            ws.cell(row=r, column=12).border = BORDER_GRID
            _write_citation_link(
                ws,
                r,
                13,
                tkr,
                cq.disclosed_operating_income_ex_fx_yoy_pct,
                cum.disclosed_operating_income_ex_fx_yoy_pct if cum else None,
            )
            row += 1

        if cq.operating_income_fx_impact_millions.value is not None or (
            cum and cum.operating_income_fx_impact_millions.value is not None
        ):
            fx_op_row = row
            _write_meta_prefix(ws, fx_op_row, bundle, "Disclosed FX Impact on Operating Income", "$M")
            _write_cited_number(ws, fx_op_row, 5, cq.operating_income_fx_impact_millions, source_pdf=src)
            _write_cited_number(ws, fx_op_row, 6, pq.operating_income_fx_impact_millions, source_pdf=src)
            for empty_c in (7, 8, 11):
                ws.cell(row=fx_op_row, column=empty_c).border = BORDER_GRID
            _write_cited_number(
                ws, fx_op_row, 9, cum.operating_income_fx_impact_millions if cum else None, source_pdf=src
            )
            _write_cited_number(
                ws, fx_op_row, 10, pcum.operating_income_fx_impact_millions if pcum else None, source_pdf=src
            )
            ws.cell(row=fx_op_row, column=12, value=cls.primary_quarter_label).font = FONT_MUTED
            ws.cell(row=fx_op_row, column=12).border = BORDER_GRID
            _write_citation_link(ws, fx_op_row, 13, tkr, cq.operating_income_fx_impact_millions)
            row += 1

            cc_op_row = row
            _write_meta_prefix(
                ws, cc_op_row, bundle, "Implied Constant-Currency Operating Income (Derived)", "$M"
            )
            _write_formula(
                ws,
                cc_op_row,
                5,
                f'=IF(ISBLANK(E{fx_op_row}),"",E{opinc_row}-E{fx_op_row})',
            )
            for empty_c in (6, 7, 8, 10, 11):
                ws.cell(row=cc_op_row, column=empty_c).border = BORDER_GRID
            _write_formula(
                ws,
                cc_op_row,
                9,
                f'=IF(ISBLANK(I{fx_op_row}),"",I{opinc_row}-I{fx_op_row})',
            )
            ws.cell(
                row=cc_op_row,
                column=12,
                value="Derived (=Operating Income - FX Impact)",
            ).font = FONT_MUTED
            ws.cell(row=cc_op_row, column=12).border = BORDER_GRID
            _write_citation_link(ws, cc_op_row, 13, tkr)
            row += 1

        add_pnl_cited_row(
            "Non-Operating Income / (Expense), Net",
            cq.total_non_operating_income_expense,
            pq.total_non_operating_income_expense,
            cum.total_non_operating_income_expense if cum else None,
            pcum.total_non_operating_income_expense if pcum else None,
            metric_id="non_operating_income_expense",
        )
        pretax_row = add_pnl_cited_row(
            "Income Before Income Taxes",
            cq.pretax_income,
            pq.pretax_income,
            cum.pretax_income if cum else None,
            pcum.pretax_income if pcum else None,
            bold=True,
            metric_id="pretax_income",
            q_check_ids=(f"{tkr}_OPINC_AND_PRETAX_{q_tag}",),
        )

        # Normalized Provision for Income Taxes (positive = tax expense, negative = tax benefit)
        tax_row = add_pnl_cited_row(
            "Provision for Income Taxes",
            normalize_tax_provision_sign(cq),
            normalize_tax_provision_sign(pq),
            normalize_tax_provision_sign(cum),
            normalize_tax_provision_sign(pcum),
            metric_id="income_tax_provision",
            q_check_ids=(f"{tkr}_NET_INCOME_BRIDGE_{q_tag}",),
            cum_check_ids=(f"{tkr}_NET_INCOME_BRIDGE_{cum_bi_scope}",),
        )

        # Disclosed Equity-method investment activity, net of tax (between Tax Provision and Net Income)
        if any(
            p is not None and p.equity_method_investment_net.value is not None
            for p in (cq, pq, cum, pcum)
        ):
            add_pnl_cited_row(
                "Equity-Method Investment Activity, Net of Tax",
                cq.equity_method_investment_net,
                pq.equity_method_investment_net,
                cum.equity_method_investment_net if cum else None,
                pcum.equity_method_investment_net if pcum else None,
                metric_id="equity_method_investment_net",
            )

        add_pnl_cited_row(
            "Net Income",
            cq.net_income,
            pq.net_income,
            cum.net_income if cum else None,
            pcum.net_income if pcum else None,
            bold=True,
            metric_id="net_income",
            q_check_ids=(f"{tkr}_NET_INCOME_BRIDGE_{q_tag}",),
            cum_check_ids=(f"{tkr}_NET_INCOME_BRIDGE_{cum_bi_scope}",),
        )

        # Effective Tax Rate % (blue cited literal when printed on Apple p. 20, else black derived formula)
        add_pct_rate_row(
            "Effective Tax Rate (%)",
            cq.disclosed_effective_tax_rate_pct,
            pq.disclosed_effective_tax_rate_pct,
            cum.disclosed_effective_tax_rate_pct if cum else None,
            pcum.disclosed_effective_tax_rate_pct if pcum else None,
            q_formula=f'=IFERROR(E{tax_row}/E{pretax_row},"")',
            pq_formula=f'=IFERROR(F{tax_row}/F{pretax_row},"")',
            c_formula=f'=IFERROR(I{tax_row}/I{pretax_row},"")',
            pc_formula=f'=IFERROR(J{tax_row}/J{pretax_row},"")',
            derived_note="Derived (=Tax Provision / Pre-Tax Income)",
            metric_id="effective_tax_rate_pct",
        )

        add_pnl_cited_row(
            "Basic EPS",
            cq.eps_basic,
            pq.eps_basic,
            cum.eps_basic if cum else None,
            pcum.eps_basic if pcum else None,
            unit="$/sh",
            fmt=FMT_EPS,
            metric_id="eps_basic",
            bi_unit="USD_PER_SHARE",
        )
        add_pnl_cited_row(
            "Diluted EPS",
            cq.eps_diluted,
            pq.eps_diluted,
            cum.eps_diluted if cum else None,
            pcum.eps_diluted if pcum else None,
            unit="$/sh",
            fmt=FMT_EPS,
            bold=True,
            metric_id="eps_diluted",
            bi_unit="USD_PER_SHARE",
            q_check_ids=(f"{tkr}_EPS_RECONCILIATION_{q_tag}",),
        )

        if is_master and fin.shares_unit == "thousands":
            raw_basic_row = add_pnl_cited_row(
                "Weighted-Average Basic Shares (As Reported, thousands)",
                cq.weighted_avg_shares_basic,
                pq.weighted_avg_shares_basic,
                cum.weighted_avg_shares_basic if cum else None,
                pcum.weighted_avg_shares_basic if pcum else None,
                unit="thousands",
                fmt=FMT_SHARES,
            )
            raw_dil_row = add_pnl_cited_row(
                "Weighted-Average Diluted Shares (As Reported, thousands)",
                cq.weighted_avg_shares_diluted,
                pq.weighted_avg_shares_diluted,
                cum.weighted_avg_shares_diluted if cum else None,
                pcum.weighted_avg_shares_diluted if pcum else None,
                unit="thousands",
                fmt=FMT_SHARES,
            )
            for norm_label, src_r, m_id, q_c_obj, c_c_obj in (
                (
                    "Weighted-Average Basic Shares (millions)",
                    raw_basic_row,
                    "weighted_avg_shares_basic_millions",
                    cq.weighted_avg_shares_basic,
                    cum.weighted_avg_shares_basic if cum else None,
                ),
                (
                    "Weighted-Average Diluted Shares (millions)",
                    raw_dil_row,
                    "weighted_avg_shares_diluted_millions",
                    cq.weighted_avg_shares_diluted,
                    cum.weighted_avg_shares_diluted if cum else None,
                ),
            ):
                nr = row
                _write_meta_prefix(ws, nr, bundle, norm_label, "millions")
                _write_formula(ws, nr, 5, f'=IF(ISBLANK(E{src_r}),"",E{src_r}/1000)', number_format=FMT_SHARES_MILLIONS_DEC)
                _write_formula(ws, nr, 6, f'=IF(ISBLANK(F{src_r}),"",F{src_r}/1000)', number_format=FMT_SHARES_MILLIONS_DEC)
                _write_formula(ws, nr, 7, _yoy_diff_formula(f"E{nr}", f"F{nr}"), number_format=FMT_SHARES_MILLIONS_DEC)
                _write_formula(ws, nr, 8, _yoy_pct_formula(f"E{nr}", f"F{nr}"), number_format=FMT_PERCENT)
                _write_formula(ws, nr, 9, f'=IF(ISBLANK(I{src_r}),"",I{src_r}/1000)', number_format=FMT_SHARES_MILLIONS_DEC)
                _write_formula(ws, nr, 10, f'=IF(ISBLANK(J{src_r}),"",J{src_r}/1000)', number_format=FMT_SHARES_MILLIONS_DEC)
                _write_formula(ws, nr, 11, _yoy_pct_formula(f"I{nr}", f"J{nr}"), number_format=FMT_PERCENT)
                ws.cell(row=nr, column=12, value=f"{scope_text} (Normalized = thousands / 1,000)").font = FONT_MUTED
                ws.cell(row=nr, column=12).border = BORDER_GRID
                _write_citation_link(ws, nr, 13, tkr)
                if fact_anchors is not None:
                    if q_c_obj is not None and q_c_obj.value is not None:
                        fact_anchors.append(
                            FactFeedAnchor(
                                ticker=tkr,
                                period_end=cls.period_end_date,
                                fiscal_label=cls.primary_quarter_label,
                                period_scope="3M",
                                statement_tab="Financials",
                                metric_id=m_id,
                                value_coord=f"E{nr}",
                                unit="SHARES_M",
                                yoy_coord=f"H{nr}",
                                default_audit_state="DERIVED",
                                primary_citation=q_c_obj,
                            )
                        )
                    if c_c_obj is not None and c_c_obj.value is not None:
                        fact_anchors.append(
                            FactFeedAnchor(
                                ticker=tkr,
                                period_end=cls.period_end_date,
                                fiscal_label=cum_lbl_display,
                                period_scope=cum_bi_scope,
                                statement_tab="Financials",
                                metric_id=m_id,
                                value_coord=f"I{nr}",
                                unit="SHARES_M",
                                yoy_coord=f"K{nr}",
                                default_audit_state="DERIVED",
                                primary_citation=c_c_obj,
                            )
                        )
                row += 1
        else:
            share_mult = 0.001 if fin.shares_unit == "thousands" else 1
            add_pnl_cited_row(
                f"Weighted-Average Basic Shares ({fin.shares_unit})",
                cq.weighted_avg_shares_basic,
                pq.weighted_avg_shares_basic,
                cum.weighted_avg_shares_basic if cum else None,
                pcum.weighted_avg_shares_basic if pcum else None,
                unit=fin.shares_unit,
                fmt=FMT_SHARES,
                metric_id="weighted_avg_shares_basic_millions",
                bi_unit="SHARES_M",
                value_multiplier=share_mult,
            )
            add_pnl_cited_row(
                f"Weighted-Average Diluted Shares ({fin.shares_unit})",
                cq.weighted_avg_shares_diluted,
                pq.weighted_avg_shares_diluted,
                cum.weighted_avg_shares_diluted if cum else None,
                pcum.weighted_avg_shares_diluted if pcum else None,
                unit=fin.shares_unit,
                fmt=FMT_SHARES,
                metric_id="weighted_avg_shares_diluted_millions",
                bi_unit="SHARES_M",
                value_multiplier=share_mult,
            )

        # Bottom block: Key Business Metrics
        row += 1
        _write_section_banner(
            ws,
            row,
            f"{cls.company_name} ({tkr}) — Key Business Metrics & Factual Highlights",
            len(headers),
        )
        row += 1

        sbc_row = add_pnl_cited_row(
            "Stock-Based Compensation Expense (Expensed)",
            cq.stock_based_compensation_expense,
            pq.stock_based_compensation_expense,
            cum.stock_based_compensation_expense if cum else None,
            pcum.stock_based_compensation_expense if pcum else None,
            metric_id="stock_based_compensation",
        )
        add_pct_rate_row(
            "Stock-Based Compensation (% of Net Sales)",
            None,
            None,
            None,
            None,
            q_formula=f'=IFERROR(E{sbc_row}/E{rev_row},"")',
            pq_formula=f'=IFERROR(F{sbc_row}/F{rev_row},"")',
            c_formula=f'=IFERROR(I{sbc_row}/I{rev_row},"")',
            pc_formula=f'=IFERROR(J{sbc_row}/J{rev_row},"")',
            derived_note="Derived (=SBC / Net Sales)",
            metric_id="stock_based_compensation_pct",
        )

        unit_fmt_map = {
            "usd_millions": ("$M", FMT_CURRENCY, False),
            "usd_billions": ("$B", '$#,##0.0;($#,##0.0);"-"', False),
            "usd_per_share": ("$/sh", FMT_EPS, False),
            "shares_thousands": ("thousands", FMT_SHARES, False),
            "percent": ("%", FMT_PERCENT, True),
            "count": ("count", FMT_SHARES, False),
        }
        for kpi in fin.operational_kpis:
            if _is_duplicate_ttm_cashflow_kpi(kpi.metric_name, kpi.period_scope):
                continue

            lower_name = kpi.metric_name.lower()
            is_yoy_only = (
                kpi.metric_kind == "yoy_growth_only"
                or "y/y growth" in lower_name
                or "yoy growth" in lower_name
            )
            is_ratio_pct = (
                not is_yoy_only
                and (kpi.metric_kind == "ratio_or_share_pct" or kpi.unit == "percent")
            )
            u_label, u_fmt, is_pct = unit_fmt_map.get(kpi.unit, (kpi.unit, FMT_CURRENCY, False))
            r = row
            _write_meta_prefix(ws, r, bundle, f"KPI: {kpi.metric_name}", "%" if is_yoy_only else u_label)

            if is_yoy_only:
                # Route YoY-only % disclosures directly to Col H (`YoY Change (%)`), leaving Cols E-G blank
                for empty_c in (5, 6, 7, 9, 10, 11):
                    ws.cell(row=r, column=empty_c).border = BORDER_GRID
                yoy_cited = (
                    kpi.yoy_pct_disclosed
                    if kpi.yoy_pct_disclosed.value is not None
                    else kpi.value
                )
                _write_cited_number(
                    ws, r, 8, yoy_cited, source_pdf=src, number_format=FMT_PERCENT, scale_percent=True
                )
                ws.cell(
                    row=r,
                    column=12,
                    value=f"{kpi.period_label} (Actual volume undisclosed in source)",
                ).font = FONT_MUTED
                ws.cell(row=r, column=12).border = BORDER_GRID
                _write_citation_link(ws, r, 13, tkr, yoy_cited)
            elif is_ratio_pct:
                _write_cited_number(ws, r, 5, kpi.value, source_pdf=src, number_format=FMT_PERCENT, scale_percent=True)
                _write_cited_number(
                    ws, r, 6, kpi.prior_value, source_pdf=src, number_format=FMT_PERCENT, scale_percent=True
                )
                _write_formula(ws, r, 7, _pp_diff_formula(f"E{r}", f"F{r}"), number_format=FMT_PP)
                ws.cell(row=r, column=8).border = BORDER_GRID
                _write_cited_number(
                    ws, r, 9, kpi.cum_value, source_pdf=src, number_format=FMT_PERCENT, scale_percent=True
                )
                _write_cited_number(
                    ws, r, 10, kpi.cum_prior_value, source_pdf=src, number_format=FMT_PERCENT, scale_percent=True
                )
                _write_formula(ws, r, 11, _pp_diff_formula(f"I{r}", f"J{r}"), number_format=FMT_PP)
                ws.cell(row=r, column=12, value=kpi.period_label).font = FONT_MUTED
                ws.cell(row=r, column=12).border = BORDER_GRID
                _write_citation_link(ws, r, 13, tkr, kpi.value, kpi.prior_value)
            else:
                _write_cited_number(ws, r, 5, kpi.value, source_pdf=src, number_format=u_fmt, scale_percent=is_pct)
                _write_cited_number(
                    ws, r, 6, kpi.prior_value, source_pdf=src, number_format=u_fmt, scale_percent=is_pct
                )
                _write_formula(ws, r, 7, _yoy_diff_formula(f"E{r}", f"F{r}"), number_format=u_fmt)
                if kpi.yoy_pct_disclosed.value is not None and kpi.prior_value.value is None:
                    _write_cited_number(
                        ws,
                        r,
                        8,
                        kpi.yoy_pct_disclosed,
                        source_pdf=src,
                        number_format=FMT_PERCENT,
                        scale_percent=True,
                    )
                else:
                    _write_formula(ws, r, 8, _yoy_pct_formula(f"E{r}", f"F{r}"), number_format=FMT_PERCENT)
                _write_cited_number(ws, r, 9, kpi.cum_value, source_pdf=src, number_format=u_fmt, scale_percent=is_pct)
                _write_cited_number(
                    ws, r, 10, kpi.cum_prior_value, source_pdf=src, number_format=u_fmt, scale_percent=is_pct
                )
                _write_formula(ws, r, 11, _yoy_pct_formula(f"I{r}", f"J{r}"), number_format=FMT_PERCENT)
                kpi_scope = (
                    f"As of {cls.period_end_date}"
                    if kpi.period_scope == "POINT_IN_TIME"
                    else (scope_text if kpi.cum_value.value is not None else kpi.period_label)
                )
                ws.cell(row=r, column=12, value=kpi_scope).font = FONT_MUTED
                ws.cell(row=r, column=12).border = BORDER_GRID
                _write_citation_link(ws, r, 13, tkr, kpi.value, kpi.cum_value, kpi.yoy_pct_disclosed)
            if fact_anchors is not None:
                kpi_bi_unit_map: dict[str, tuple[BiUnitCode, float | int]] = {
                    "usd_millions": ("USD_M", 1),
                    "usd_billions": ("USD_M", 1000),
                    "usd_per_share": ("USD_PER_SHARE", 1),
                    "shares_thousands": ("SHARES_M", 0.001),
                    "shares_millions": ("SHARES_M", 1),
                    "percent": ("PCT", 1),
                    "count": ("COUNT", 1),
                }
                k_slug = f"kpi_{_slugify_metric_id(kpi.metric_name)}"
                k_bi_unit, k_mult = kpi_bi_unit_map.get(kpi.unit, ("USD_M", 1))
                k_scope: BiPeriodScope = "POINT_IN_TIME" if kpi.period_scope == "POINT_IN_TIME" else "3M"
                k_label = f"As of {cls.period_end_date}" if k_scope == "POINT_IN_TIME" else cls.primary_quarter_label
                if is_yoy_only:
                    yoy_c = kpi.yoy_pct_disclosed if kpi.yoy_pct_disclosed.value is not None else kpi.value
                    if yoy_c.value is not None:
                        fact_anchors.append(
                            FactFeedAnchor(
                                ticker=tkr,
                                period_end=cls.period_end_date,
                                fiscal_label=k_label,
                                period_scope=k_scope,
                                statement_tab="Financials",
                                metric_id=k_slug,
                                value_coord=f"H{r}",
                                unit="PCT",
                                yoy_coord=f"H{r}",
                                default_audit_state="PASS",
                                primary_citation=yoy_c,
                            )
                        )
                elif kpi.value.value is not None:
                    fact_anchors.append(
                        FactFeedAnchor(
                            ticker=tkr,
                            period_end=cls.period_end_date,
                            fiscal_label=k_label,
                            period_scope=k_scope,
                            statement_tab="Financials",
                            metric_id=k_slug,
                            value_coord=f"E{r}",
                            unit="PCT" if is_ratio_pct else k_bi_unit,
                            value_multiplier=1 if is_ratio_pct else k_mult,
                            yoy_coord=None if is_ratio_pct else f"H{r}",
                            default_audit_state="PASS",
                            primary_citation=kpi.value,
                        )
                    )
            row += 1

        for hl in fin.qualitative_highlights:
            if not _is_clean_factual_text(hl.summary.value):
                continue
            r = row
            _write_meta_prefix(ws, r, bundle, f"Highlight ({hl.category})", "Fact")
            txt_cell = ws.cell(row=r, column=5, value=hl.summary.value)
            txt_cell.font = FONT_INPUT_BLUE
            txt_cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            _attach_citation_comment(txt_cell, src, hl.summary)
            ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=11)
            for mc in range(5, 12):
                ws.cell(row=r, column=mc).border = BORDER_GRID
            ws.cell(row=r, column=12, value=cls.primary_quarter_label).font = FONT_MUTED
            ws.cell(row=r, column=12).border = BORDER_GRID
            _write_citation_link(ws, r, 13, tkr, hl.summary)
            ws.row_dimensions[r].height = 24
            row += 1

        chart_anchors.append((tkr, banner_row, rev_row, opinc_row))
        row += 2

    if is_master:
        ws.auto_filter.ref = f"A4:M{max(5, row - 1)}"

    chart_start_row = row + 1
    for idx, (tkr, _b_row, rev_r, opinc_r) in enumerate(chart_anchors):
        blk_top = chart_start_row + idx * 17
        b_obj = bundles[idx]
        ws.cell(row=blk_top, column=3, value=f"{tkr} Chart Series").font = FONT_MUTED
        ws.cell(row=blk_top, column=4, value=b_obj.classification.primary_quarter_label).font = FONT_SECTION
        ws.cell(row=blk_top, column=5, value=b_obj.classification.prior_year_quarter_label).font = FONT_SECTION
        ws.cell(row=blk_top + 1, column=3, value="Total Net Sales ($M)").font = FONT_LABEL
        _write_formula(ws, blk_top + 1, 4, f"=E{rev_r}")
        _write_formula(ws, blk_top + 1, 5, f"=F{rev_r}")
        ws.cell(row=blk_top + 2, column=3, value="Operating Income ($M)").font = FONT_LABEL
        _write_formula(ws, blk_top + 2, 4, f"=E{opinc_r}")
        _write_formula(ws, blk_top + 2, 5, f"=F{opinc_r}")

        chart = BarChart()
        chart.type = "col"
        chart.grouping = "clustered"
        chart.title = f"{tkr} — Quarterly Net Sales & Operating Income YoY ($M)"
        chart.y_axis.title = "$ Millions"
        chart.style = 10
        chart.width = 16
        chart.height = 8

        data_ref = Reference(ws, min_col=4, max_col=5, min_row=blk_top, max_row=blk_top + 2)
        cats_ref = Reference(ws, min_col=3, min_row=blk_top + 1, max_row=blk_top + 2)
        chart.add_data(data_ref, titles_from_data=True)
        chart.set_categories(cats_ref)
        ws.add_chart(chart, f"G{blk_top}")

    _auto_fit_columns(ws)


def _populate_segments_sheet(
    ws: Worksheet,
    bundles: list[DocumentExtractionBundle],
    *,
    is_master: bool,
    fact_anchors: list[FactFeedAnchor] | None = None,
) -> None:
    headers = [
        "Company",
        "Ticker",
        "Segment / Category",
        "Unit",
        "Current Q Net Sales",
        "Prior Q Net Sales",
        "Sales YoY (%)",
        "Sales Mix (%)",
        "Current Q Op. Income",
        "Prior Q Op. Income",
        "Op. Income YoY (%)",
        "Op. Margin (%)",
        "Q Sales Ex-FX YoY (%)",
        "Cum Net Sales",
        "Prior Cum Net Sales",
        "Cum Sales YoY (%)",
        "Cum Op. Income",
        "Prior Cum Op. Income",
        "Cum Op. Inc YoY (%)",
        "Cum Op. Margin (%)",
        "Source Citation",
    ]
    title = (
        "LP Portfolio Comparable — Reportable Segments, Corporate Bridge & Product Categories"
        if is_master
        else f"{bundles[0].classification.company_name} ({bundles[0].classification.ticker}) — Segments & Disaggregated Revenue"
    )
    _style_sheet_chrome(ws, title, NEUTRAL_SHEET_SUBTITLE, headers, header_row=4)

    row = 5
    chart_blocks: list[tuple[str, int, int]] = []  # (ticker, first_seg_row, last_seg_row)
    cit_col = len(headers)  # Col 21 (U)

    for bundle in bundles:
        cls = bundle.classification
        seg = bundle.segments
        src = bundle.provenance.source_pdf
        tkr = cls.ticker
        q_tag = _infer_q_tag(cls.primary_quarter_label)
        cum_bi_scope = _infer_cum_bi_scope(
            cls.secondary_cumulative_label,
            is_10q=(cls.document_type == "form_10_q"),
        )
        cum_lbl = cls.secondary_cumulative_label or "Cumulative"
        pcum_lbl = cls.prior_year_cumulative_label or "Prior Cumulative"

        _write_section_banner(
            ws,
            row,
            f"{cls.company_name} ({tkr}) — Reportable Segments ({cls.primary_quarter_label} vs. {cls.prior_year_quarter_label}; {cum_lbl} vs. {pcum_lbl})",
            len(headers),
        )
        ws.cell(row=row, column=5, value=cls.primary_quarter_label).font = FONT_SECTION
        ws.cell(row=row, column=6, value=cls.prior_year_quarter_label).font = FONT_SECTION
        ws.cell(row=row, column=14, value=cum_lbl).font = FONT_SECTION
        ws.cell(row=row, column=15, value=pcum_lbl).font = FONT_SECTION
        row += 1

        first_seg_row = row
        seg_count = len(seg.reportable_segments)
        subtotal_row = first_seg_row + seg_count
        seg_row_by_name: dict[str, int] = {}

        for s in seg.reportable_segments:
            r = row
            seg_row_by_name[s.segment_name] = r
            _write_meta_prefix(ws, r, bundle, s.segment_name, "$M")
            _write_cited_number(ws, r, 5, s.q_net_sales, source_pdf=src)
            _write_cited_number(ws, r, 6, s.q_prior_net_sales, source_pdf=src)
            _write_formula(ws, r, 7, _yoy_pct_formula(f"E{r}", f"F{r}"), number_format=FMT_PERCENT)
            _write_formula(ws, r, 8, f'=IFERROR(E{r}/$E${subtotal_row},"")', number_format=FMT_PERCENT)
            _write_cited_number(ws, r, 9, s.q_operating_income, source_pdf=src)
            _write_cited_number(ws, r, 10, s.q_prior_operating_income, source_pdf=src)
            _write_formula(ws, r, 11, _yoy_pct_formula(f"I{r}", f"J{r}"), number_format=FMT_PERCENT)
            if s.q_disclosed_operating_margin_pct.value is not None:
                _write_cited_number(
                    ws,
                    r,
                    12,
                    s.q_disclosed_operating_margin_pct,
                    source_pdf=src,
                    number_format=FMT_PERCENT,
                    scale_percent=True,
                )
            else:
                _write_formula(ws, r, 12, f'=IFERROR(I{r}/E{r},"")', number_format=FMT_PERCENT)

            _write_cited_number(
                ws,
                r,
                13,
                s.q_disclosed_ex_fx_yoy_pct,
                source_pdf=src,
                number_format=FMT_PERCENT,
                scale_percent=True,
            )
            _write_cited_number(ws, r, 14, s.cum_net_sales, source_pdf=src)
            _write_cited_number(ws, r, 15, s.cum_prior_net_sales, source_pdf=src)
            _write_formula(ws, r, 16, _yoy_pct_formula(f"N{r}", f"O{r}"), number_format=FMT_PERCENT)
            _write_cited_number(ws, r, 17, s.cum_operating_income, source_pdf=src)
            _write_cited_number(ws, r, 18, s.cum_prior_operating_income, source_pdf=src)
            _write_formula(ws, r, 19, _yoy_pct_formula(f"Q{r}", f"R{r}"), number_format=FMT_PERCENT)
            if s.cum_disclosed_operating_margin_pct.value is not None:
                _write_cited_number(
                    ws,
                    r,
                    20,
                    s.cum_disclosed_operating_margin_pct,
                    source_pdf=src,
                    number_format=FMT_PERCENT,
                    scale_percent=True,
                )
            else:
                _write_formula(ws, r, 20, f'=IFERROR(Q{r}/N{r},"")', number_format=FMT_PERCENT)

            _write_citation_link(ws, r, cit_col, tkr, s.q_net_sales, s.q_operating_income, s.cum_net_sales)
            if fact_anchors is not None:
                seg_slug = _slugify_metric_id(s.segment_name)
                if s.q_net_sales.value is not None:
                    fact_anchors.append(
                        FactFeedAnchor(
                            ticker=tkr,
                            period_end=cls.period_end_date,
                            fiscal_label=cls.primary_quarter_label,
                            period_scope="3M",
                            statement_tab="Segments",
                            metric_id=f"segment_{seg_slug}_net_sales",
                            value_coord=f"E{r}",
                            unit="USD_M",
                            yoy_coord=f"G{r}",
                            default_audit_state="PASS",
                            check_ids=(f"{tkr}_SEG_SALES_SUM_{q_tag}",),
                            primary_citation=s.q_net_sales,
                        )
                    )
                    fact_anchors.append(
                        FactFeedAnchor(
                            ticker=tkr,
                            period_end=cls.period_end_date,
                            fiscal_label=cls.primary_quarter_label,
                            period_scope="3M",
                            statement_tab="Segments",
                            metric_id=f"segment_{seg_slug}_sales_mix_pct",
                            value_coord=f"H{r}",
                            unit="PCT",
                            default_audit_state="DERIVED",
                            primary_citation=s.q_net_sales,
                        )
                    )
                if s.q_operating_income.value is not None:
                    fact_anchors.append(
                        FactFeedAnchor(
                            ticker=tkr,
                            period_end=cls.period_end_date,
                            fiscal_label=cls.primary_quarter_label,
                            period_scope="3M",
                            statement_tab="Segments",
                            metric_id=f"segment_{seg_slug}_operating_income",
                            value_coord=f"I{r}",
                            unit="USD_M",
                            yoy_coord=f"K{r}",
                            default_audit_state="PASS",
                            check_ids=(f"{tkr}_SEG_OPINC_SUM_{q_tag}", f"{tkr}_SEG_OPINC_BRIDGE_{q_tag}"),
                            primary_citation=s.q_operating_income,
                        )
                    )
                    fact_anchors.append(
                        FactFeedAnchor(
                            ticker=tkr,
                            period_end=cls.period_end_date,
                            fiscal_label=cls.primary_quarter_label,
                            period_scope="3M",
                            statement_tab="Segments",
                            metric_id=f"segment_{seg_slug}_operating_margin_pct",
                            value_coord=f"L{r}",
                            unit="PCT",
                            default_audit_state="PASS"
                            if s.q_disclosed_operating_margin_pct.value is not None
                            else "DERIVED",
                            primary_citation=s.q_disclosed_operating_margin_pct
                            if s.q_disclosed_operating_margin_pct.value is not None
                            else s.q_operating_income,
                        )
                    )
                if s.cum_net_sales.value is not None:
                    fact_anchors.append(
                        FactFeedAnchor(
                            ticker=tkr,
                            period_end=cls.period_end_date,
                            fiscal_label=cum_lbl,
                            period_scope=cum_bi_scope,
                            statement_tab="Segments",
                            metric_id=f"segment_{seg_slug}_net_sales",
                            value_coord=f"N{r}",
                            unit="USD_M",
                            yoy_coord=f"P{r}",
                            default_audit_state="PASS",
                            check_ids=(f"{tkr}_SEG_SALES_SUM_{cum_bi_scope}",),
                            primary_citation=s.cum_net_sales,
                        )
                    )
                if s.cum_operating_income.value is not None:
                    fact_anchors.append(
                        FactFeedAnchor(
                            ticker=tkr,
                            period_end=cls.period_end_date,
                            fiscal_label=cum_lbl,
                            period_scope=cum_bi_scope,
                            statement_tab="Segments",
                            metric_id=f"segment_{seg_slug}_operating_income",
                            value_coord=f"Q{r}",
                            unit="USD_M",
                            yoy_coord=f"S{r}",
                            default_audit_state="PASS",
                            check_ids=(f"{tkr}_SEG_OPINC_SUM_{cum_bi_scope}", f"{tkr}_SEG_OPINC_BRIDGE_{cum_bi_scope}"),
                            primary_citation=s.cum_operating_income,
                        )
                    )
            row += 1

        last_seg_row = row - 1
        chart_blocks.append((tkr, first_seg_row, last_seg_row))

        # Reportable Segments Subtotal (live SUM formulas across both 3M and Cumulative)
        r = row
        sub_label = (
            "Total Reportable Segments (Pre-Corporate Reconciliation)"
            if seg.segment_operating_income_reconciliation
            else "Total Consolidated (Sum of Reportable Segments)"
        )
        _write_meta_prefix(ws, r, bundle, sub_label, "$M", bold=True)
        _write_formula(ws, r, 5, f"=SUM(E{first_seg_row}:E{last_seg_row})", bold=True)
        _write_formula(ws, r, 6, f"=SUM(F{first_seg_row}:F{last_seg_row})", bold=True)
        _write_formula(ws, r, 7, _yoy_pct_formula(f"E{r}", f"F{r}"), number_format=FMT_PERCENT, bold=True)
        _write_formula(ws, r, 8, f"=SUM(H{first_seg_row}:H{last_seg_row})", number_format=FMT_PERCENT, bold=True)
        _write_formula(ws, r, 9, f"=SUM(I{first_seg_row}:I{last_seg_row})", bold=True)
        _write_formula(ws, r, 10, f"=SUM(J{first_seg_row}:J{last_seg_row})", bold=True)
        _write_formula(ws, r, 11, _yoy_pct_formula(f"I{r}", f"J{r}"), number_format=FMT_PERCENT, bold=True)
        _write_formula(ws, r, 12, f'=IFERROR(I{r}/E{r},"")', number_format=FMT_PERCENT, bold=True)
        ws.cell(row=r, column=13).border = BORDER_SUBTOTAL
        ws.cell(row=r, column=13).fill = FILL_SUBTOTAL
        _write_formula(
            ws,
            r,
            14,
            f'=IF(COUNT(N{first_seg_row}:N{last_seg_row})=0,"",SUM(N{first_seg_row}:N{last_seg_row}))',
            bold=True,
        )
        _write_formula(
            ws,
            r,
            15,
            f'=IF(COUNT(O{first_seg_row}:O{last_seg_row})=0,"",SUM(O{first_seg_row}:O{last_seg_row}))',
            bold=True,
        )
        _write_formula(ws, r, 16, _yoy_pct_formula(f"N{r}", f"O{r}"), number_format=FMT_PERCENT, bold=True)
        _write_formula(
            ws,
            r,
            17,
            f'=IF(COUNT(Q{first_seg_row}:Q{last_seg_row})=0,"",SUM(Q{first_seg_row}:Q{last_seg_row}))',
            bold=True,
        )
        _write_formula(
            ws,
            r,
            18,
            f'=IF(COUNT(R{first_seg_row}:R{last_seg_row})=0,"",SUM(R{first_seg_row}:R{last_seg_row}))',
            bold=True,
        )
        _write_formula(ws, r, 19, _yoy_pct_formula(f"Q{r}", f"R{r}"), number_format=FMT_PERCENT, bold=True)
        _write_formula(ws, r, 20, f'=IFERROR(Q{r}/N{r},"")', number_format=FMT_PERCENT, bold=True)
        _write_citation_link(
            ws, r, cit_col, tkr, seg.disclosed_total_segment_operating_income_q, seg.consolidated_net_sales_q
        )
        row += 1

        # Corporate Reconciliation Bridge (e.g., Apple Note 11 unallocated negative corporate deductions)
        if seg.segment_operating_income_reconciliation:
            first_rec_row = row
            for rec in seg.segment_operating_income_reconciliation:
                r = row
                _write_meta_prefix(ws, r, bundle, f"Reconciling Item: {rec.label}", "$M")
                for empty_c in (5, 6, 7, 8, 12, 13, 14, 15, 16, 20):
                    ws.cell(row=r, column=empty_c).border = BORDER_GRID
                _write_cited_number(ws, r, 9, rec.q_amount, source_pdf=src)
                _write_cited_number(ws, r, 10, rec.q_prior_amount, source_pdf=src)
                # Use expense-magnitude YoY % formula so negative corporate deductions (-8,006 vs -7,442) yield +7.6%
                _write_formula(
                    ws,
                    r,
                    11,
                    _yoy_expense_magnitude_pct_formula(f"I{r}", f"J{r}"),
                    number_format=FMT_PERCENT,
                )
                _write_cited_number(ws, r, 17, rec.cum_amount, source_pdf=src)
                _write_cited_number(ws, r, 18, rec.cum_prior_amount, source_pdf=src)
                _write_formula(
                    ws,
                    r,
                    19,
                    _yoy_expense_magnitude_pct_formula(f"Q{r}", f"R{r}"),
                    number_format=FMT_PERCENT,
                )
                _write_citation_link(ws, r, cit_col, tkr, rec.q_amount, rec.cum_amount)
                if fact_anchors is not None:
                    rec_slug = _slugify_metric_id(rec.label)
                    if rec.q_amount.value is not None:
                        fact_anchors.append(
                            FactFeedAnchor(
                                ticker=tkr,
                                period_end=cls.period_end_date,
                                fiscal_label=cls.primary_quarter_label,
                                period_scope="3M",
                                statement_tab="Segments",
                                metric_id=f"segment_reconciling_{rec_slug}",
                                value_coord=f"I{r}",
                                unit="USD_M",
                                yoy_coord=f"K{r}",
                                default_audit_state="EXPLAINED",
                                check_ids=(f"{tkr}_SEG_OPINC_BRIDGE_{q_tag}",),
                                primary_citation=rec.q_amount,
                            )
                        )
                    if rec.cum_amount.value is not None:
                        fact_anchors.append(
                            FactFeedAnchor(
                                ticker=tkr,
                                period_end=cls.period_end_date,
                                fiscal_label=cum_lbl,
                                period_scope=cum_bi_scope,
                                statement_tab="Segments",
                                metric_id=f"segment_reconciling_{rec_slug}",
                                value_coord=f"Q{r}",
                                unit="USD_M",
                                yoy_coord=f"S{r}",
                                default_audit_state="EXPLAINED",
                                check_ids=(f"{tkr}_SEG_OPINC_BRIDGE_{cum_bi_scope}",),
                                primary_citation=rec.cum_amount,
                            )
                        )
                row += 1
            last_rec_row = row - 1

            r = row
            _write_meta_prefix(ws, r, bundle, "Consolidated Total (Reconciled Segment Bridge)", "$M", bold=True)
            _write_formula(ws, r, 5, f"=E{subtotal_row}", bold=True)
            _write_formula(ws, r, 6, f"=F{subtotal_row}", bold=True)
            _write_formula(ws, r, 7, _yoy_pct_formula(f"E{r}", f"F{r}"), number_format=FMT_PERCENT, bold=True)
            _write_formula(ws, r, 8, f"=H{subtotal_row}", number_format=FMT_PERCENT, bold=True)
            _write_formula(ws, r, 9, f"=I{subtotal_row}+SUM(I{first_rec_row}:I{last_rec_row})", bold=True)
            _write_formula(ws, r, 10, f"=J{subtotal_row}+SUM(J{first_rec_row}:J{last_rec_row})", bold=True)
            _write_formula(ws, r, 11, _yoy_pct_formula(f"I{r}", f"J{r}"), number_format=FMT_PERCENT, bold=True)
            _write_formula(ws, r, 12, f'=IFERROR(I{r}/E{r},"")', number_format=FMT_PERCENT, bold=True)
            ws.cell(row=r, column=13).border = BORDER_SUBTOTAL
            ws.cell(row=r, column=13).fill = FILL_SUBTOTAL
            _write_formula(ws, r, 14, f"=N{subtotal_row}", bold=True)
            _write_formula(ws, r, 15, f"=O{subtotal_row}", bold=True)
            _write_formula(ws, r, 16, _yoy_pct_formula(f"N{r}", f"O{r}"), number_format=FMT_PERCENT, bold=True)
            _write_formula(ws, r, 17, f"=Q{subtotal_row}+SUM(Q{first_rec_row}:Q{last_rec_row})", bold=True)
            _write_formula(ws, r, 18, f"=R{subtotal_row}+SUM(R{first_rec_row}:R{last_rec_row})", bold=True)
            _write_formula(ws, r, 19, _yoy_pct_formula(f"Q{r}", f"R{r}"), number_format=FMT_PERCENT, bold=True)
            _write_formula(ws, r, 20, f'=IFERROR(Q{r}/N{r},"")', number_format=FMT_PERCENT, bold=True)
            _write_citation_link(ws, r, cit_col, tkr, seg.consolidated_operating_income_q)
            row += 1

        # Segment Constant-Currency (Ex-FX) Operating Income schedule when disclosed (Amazon p. 11)
        if any(
            s.q_operating_income_fx_impact_millions.value is not None
            or s.q_disclosed_operating_income_ex_fx_yoy_pct.value is not None
            for s in seg.reportable_segments
        ):
            row += 1
            _write_section_banner(
                ws,
                row,
                f"{cls.company_name} ({tkr}) — Segment Constant-Currency (Ex-FX) Operating Income ({cls.primary_quarter_label})",
                len(headers),
            )
            row += 1
            derived_cc_rows: list[int] = []
            fx_impact_rows: list[int] = []
            for s in seg.reportable_segments:
                if (
                    s.q_operating_income_fx_impact_millions.value is None
                    and s.q_disclosed_operating_income_ex_fx_yoy_pct.value is None
                ):
                    continue
                base_r = seg_row_by_name[s.segment_name]
                fx_r = row
                fx_impact_rows.append(fx_r)
                _write_meta_prefix(ws, fx_r, bundle, f"{s.segment_name} — Disclosed FX Impact on Operating Income", "$M")
                for empty_c in range(5, cit_col):
                    if empty_c != 9:
                        ws.cell(row=fx_r, column=empty_c).border = BORDER_GRID
                _write_cited_number(ws, fx_r, 9, s.q_operating_income_fx_impact_millions, source_pdf=src)
                _write_citation_link(ws, fx_r, cit_col, tkr, s.q_operating_income_fx_impact_millions)
                row += 1

                cc_r = row
                derived_cc_rows.append(cc_r)
                _write_meta_prefix(
                    ws, cc_r, bundle, f"{s.segment_name} — Implied Constant-Currency Operating Income (Derived)", "$M"
                )
                for empty_c in range(5, cit_col):
                    if empty_c not in (9, 11):
                        ws.cell(row=cc_r, column=empty_c).border = BORDER_GRID
                _write_formula(ws, cc_r, 9, f'=IF(ISBLANK(I{fx_r}),"",I{base_r}-I{fx_r})')
                _write_cited_number(
                    ws,
                    cc_r,
                    11,
                    s.q_disclosed_operating_income_ex_fx_yoy_pct,
                    source_pdf=src,
                    number_format=FMT_PERCENT,
                    scale_percent=True,
                )
                _write_citation_link(
                    ws,
                    cc_r,
                    cit_col,
                    tkr,
                    s.q_disclosed_operating_income_ex_fx_yoy_pct,
                    s.q_operating_income_fx_impact_millions,
                )
                row += 1

            if derived_cc_rows:
                tot_cc_r = row
                _write_meta_prefix(
                    ws,
                    tot_cc_r,
                    bundle,
                    "Total Consolidated Implied Constant-Currency Operating Income (Derived)",
                    "$M",
                    bold=True,
                )
                for empty_c in range(5, cit_col):
                    if empty_c != 9:
                        ws.cell(row=tot_cc_r, column=empty_c).border = BORDER_SUBTOTAL
                        ws.cell(row=tot_cc_r, column=empty_c).fill = FILL_SUBTOTAL
                sum_expr = "+".join(f"I{cr}" for cr in derived_cc_rows)
                _write_formula(ws, tot_cc_r, 9, f"={sum_expr}", bold=True)
                _write_citation_link(ws, tot_cc_r, cit_col, tkr)
                row += 1

        # Secondary Block: Disaggregated Product / Service Categories
        if seg.disaggregated_revenue_categories:
            row += 1
            _write_section_banner(
                ws,
                row,
                f"{cls.company_name} ({tkr}) — Disaggregated Revenue by Product / Service Category ({cls.primary_quarter_label} & {cum_lbl})",
                len(headers),
            )
            row += 1
            first_cat_row = row
            cat_total_row = first_cat_row + len(seg.disaggregated_revenue_categories)
            for cat in seg.disaggregated_revenue_categories:
                r = row
                _write_meta_prefix(ws, r, bundle, cat.category_name, "$M")
                _write_cited_number(ws, r, 5, cat.q_net_sales, source_pdf=src)
                _write_cited_number(ws, r, 6, cat.q_prior_net_sales, source_pdf=src)
                _write_formula(ws, r, 7, _yoy_pct_formula(f"E{r}", f"F{r}"), number_format=FMT_PERCENT)
                _write_formula(ws, r, 8, f'=IFERROR(E{r}/$E${cat_total_row},"")', number_format=FMT_PERCENT)
                for empty_c in (9, 10, 11, 12, 17, 18, 19, 20):
                    ws.cell(row=r, column=empty_c).border = BORDER_GRID
                _write_cited_number(
                    ws,
                    r,
                    13,
                    cat.q_disclosed_ex_fx_yoy_pct,
                    source_pdf=src,
                    number_format=FMT_PERCENT,
                    scale_percent=True,
                )
                _write_cited_number(ws, r, 14, cat.cum_net_sales, source_pdf=src)
                _write_cited_number(ws, r, 15, cat.cum_prior_net_sales, source_pdf=src)
                _write_formula(ws, r, 16, _yoy_pct_formula(f"N{r}", f"O{r}"), number_format=FMT_PERCENT)
                _write_citation_link(ws, r, cit_col, tkr, cat.q_net_sales, cat.cum_net_sales)
                if fact_anchors is not None:
                    cat_slug = _slugify_metric_id(cat.category_name)
                    if cat.q_net_sales.value is not None:
                        fact_anchors.append(
                            FactFeedAnchor(
                                ticker=tkr,
                                period_end=cls.period_end_date,
                                fiscal_label=cls.primary_quarter_label,
                                period_scope="3M",
                                statement_tab="Segments",
                                metric_id=f"category_{cat_slug}_net_sales",
                                value_coord=f"E{r}",
                                unit="USD_M",
                                yoy_coord=f"G{r}",
                                default_audit_state="PASS",
                                check_ids=(f"{tkr}_CATEGORY_SALES_SUM_{q_tag}",),
                                primary_citation=cat.q_net_sales,
                            )
                        )
                    if cat.cum_net_sales.value is not None:
                        fact_anchors.append(
                            FactFeedAnchor(
                                ticker=tkr,
                                period_end=cls.period_end_date,
                                fiscal_label=cum_lbl,
                                period_scope=cum_bi_scope,
                                statement_tab="Segments",
                                metric_id=f"category_{cat_slug}_net_sales",
                                value_coord=f"N{r}",
                                unit="USD_M",
                                yoy_coord=f"P{r}",
                                default_audit_state="PASS",
                                primary_citation=cat.cum_net_sales,
                            )
                        )
                row += 1
            last_cat_row = row - 1

            r = row
            _write_meta_prefix(ws, r, bundle, "Total Disaggregated Net Sales", "$M", bold=True)
            _write_formula(ws, r, 5, f"=SUM(E{first_cat_row}:E{last_cat_row})", bold=True)
            _write_formula(ws, r, 6, f"=SUM(F{first_cat_row}:F{last_cat_row})", bold=True)
            _write_formula(ws, r, 7, _yoy_pct_formula(f"E{r}", f"F{r}"), number_format=FMT_PERCENT, bold=True)
            _write_formula(ws, r, 8, f"=SUM(H{first_cat_row}:H{last_cat_row})", number_format=FMT_PERCENT, bold=True)
            for empty_c in (9, 10, 11, 12, 13, 17, 18, 19, 20):
                ws.cell(row=r, column=empty_c).border = BORDER_SUBTOTAL
                ws.cell(row=r, column=empty_c).fill = FILL_SUBTOTAL
            _write_formula(
                ws,
                r,
                14,
                f'=IF(COUNT(N{first_cat_row}:N{last_cat_row})=0,"",SUM(N{first_cat_row}:N{last_cat_row}))',
                bold=True,
            )
            _write_formula(
                ws,
                r,
                15,
                f'=IF(COUNT(O{first_cat_row}:O{last_cat_row})=0,"",SUM(O{first_cat_row}:O{last_cat_row}))',
                bold=True,
            )
            _write_formula(ws, r, 16, _yoy_pct_formula(f"N{r}", f"O{r}"), number_format=FMT_PERCENT, bold=True)
            _write_citation_link(ws, r, cit_col, tkr)
            row += 1

        row += 2

    if is_master:
        last_col_letter = get_column_letter(len(headers))
        ws.auto_filter.ref = f"A4:{last_col_letter}{max(5, row - 1)}"

    chart_top = row + 1
    for idx, (tkr, s_first, s_last) in enumerate(chart_blocks):
        anchor_row = chart_top + idx * 17
        n_segs = s_last - s_first + 1
        ws.cell(row=anchor_row, column=3, value=f"{tkr} Segment").font = FONT_MUTED
        ws.cell(row=anchor_row, column=4, value="Net Sales ($M)").font = FONT_SECTION
        ws.cell(row=anchor_row, column=5, value="Operating Income ($M)").font = FONT_SECTION
        for offset in range(n_segs):
            src_r = s_first + offset
            dst_r = anchor_row + 1 + offset
            ws.cell(row=dst_r, column=3, value=f"=C{src_r}").font = FONT_FORMULA_BLACK
            _write_formula(ws, dst_r, 4, f"=E{src_r}")
            _write_formula(ws, dst_r, 5, f"=I{src_r}")

        chart = BarChart()
        chart.type = "col"
        chart.grouping = "clustered"
        chart.title = f"{tkr} — Reportable Segment Net Sales vs. Operating Income ($M)"
        chart.y_axis.title = "$ Millions"
        chart.style = 11
        chart.width = 17
        chart.height = 8.5

        data_ref = Reference(ws, min_col=4, max_col=5, min_row=anchor_row, max_row=anchor_row + n_segs)
        cats_ref = Reference(ws, min_col=3, min_row=anchor_row + 1, max_row=anchor_row + n_segs)
        chart.add_data(data_ref, titles_from_data=True)
        chart.set_categories(cats_ref)
        ws.add_chart(chart, f"G{anchor_row}")

    _auto_fit_columns(ws)


def _populate_cash_flow_sheet(
    ws: Worksheet,
    bundles: list[DocumentExtractionBundle],
    *,
    is_master: bool,
    fact_anchors: list[FactFeedAnchor] | None = None,
) -> None:
    headers = [
        "Company",
        "Ticker",
        "Cash Flow / Liquidity Metric",
        "Unit",
        "Current Quarter (3M)",
        "Prior Quarter (3M)",
        "3M YoY (%)",
        "Cumulative (FY / 9M)",
        "Prior Cumulative / Prior BS",
        "Cum / Comparative Change (%)",
        "Period / GAAP Scope",
        "Source Citation",
    ]
    title = (
        "LP Portfolio Comparable — Cash Flows, Free Cash Flow, Liquidity & Obligations"
        if is_master
        else f"{bundles[0].classification.company_name} ({bundles[0].classification.ticker}) — Cash Flow & Liquidity"
    )
    _style_sheet_chrome(ws, title, NEUTRAL_SHEET_SUBTITLE, headers, header_row=4)

    row = 5
    chart_refs: list[tuple[str, str, int, int, int]] = []  # (ticker, period_label, ocf_row, capex_row, fcf_row)

    for bundle in bundles:
        cls = bundle.classification
        cf = bundle.cash_flow
        src = bundle.provenance.source_pdf
        tkr = cls.ticker
        q_tag = _infer_q_tag(cls.primary_quarter_label)
        cum_bi_scope = _infer_cum_bi_scope(
            cls.secondary_cumulative_label or cf.cumulative_period_scope,
            is_10q=(cls.document_type == "form_10_q"),
        )
        cum_lbl = cls.secondary_cumulative_label or cf.cumulative_period_scope
        pcum_lbl = cls.prior_year_cumulative_label or "Prior Cumulative"
        prior_bs_date = cf.bs_prior_period_date or (
            "2023-09-30" if cls.document_type == "form_10_q" else "2023-12-31"
        )
        bs_delta_label = (
            f"9M Change vs. {prior_bs_date}"
            if cls.document_type == "form_10_q"
            else f"YoY Change vs. {prior_bs_date}"
        )

        _write_section_banner(
            ws,
            row,
            f"{cls.company_name} ({tkr}) — Cash Flows & Free Cash Flow ({cls.primary_quarter_label if cf.has_quarterly_cash_flow_column else '3M Not Disclosed in 10-Q'} | {cum_lbl})",
            len(headers),
        )
        if cf.has_quarterly_cash_flow_column:
            ws.cell(row=row, column=5, value=cls.primary_quarter_label).font = FONT_SECTION
            ws.cell(row=row, column=6, value=cls.prior_year_quarter_label).font = FONT_SECTION
        ws.cell(row=row, column=8, value=cum_lbl).font = FONT_SECTION
        ws.cell(row=row, column=9, value=pcum_lbl).font = FONT_SECTION
        row += 1

        def add_cf_row(
            label: str,
            q_v: CitedNumber | None,
            pq_v: CitedNumber | None,
            c_v: CitedNumber | None,
            pc_v: CitedNumber | None,
            scope_note: str,
            *,
            unit: str = "$M",
            fmt: str = FMT_CURRENCY,
            bold: bool = False,
            metric_id: str | None = None,
            bi_unit: BiUnitCode = "USD_M",
            value_multiplier: float | int = 1,
            cum_scope_override: BiPeriodScope | None = None,
            cum_label_override: str | None = None,
            default_audit_state: Literal["PASS", "DERIVED", "EXPLAINED"] = "PASS",
            q_check_ids: tuple[str, ...] = (),
            cum_check_ids: tuple[str, ...] = (),
            context_citation: CitedNumber | CitedText | None = None,
            _bundle: DocumentExtractionBundle = bundle,
            _src: str = src,
            _tkr: str = tkr,
            _cum_bi_scope: BiPeriodScope = cum_bi_scope,
            _cum_lbl: str = cum_lbl,
        ) -> int:
            nonlocal row
            r = row
            _write_meta_prefix(ws, r, _bundle, label, unit, bold=bold)
            _write_cited_number(ws, r, 5, q_v, source_pdf=_src, number_format=fmt, bold=bold)
            _write_cited_number(ws, r, 6, pq_v, source_pdf=_src, number_format=fmt, bold=bold)
            if (q_v and q_v.value is not None) or (pq_v and pq_v.value is not None):
                _write_formula(ws, r, 7, _yoy_pct_formula(f"E{r}", f"F{r}"), number_format=FMT_PERCENT, bold=bold)
            else:
                ws.cell(row=r, column=7).border = BORDER_SUBTOTAL if bold else BORDER_GRID
                if bold:
                    ws.cell(row=r, column=7).fill = FILL_SUBTOTAL
            _write_cited_number(ws, r, 8, c_v, source_pdf=_src, number_format=fmt, bold=bold)
            _write_cited_number(ws, r, 9, pc_v, source_pdf=_src, number_format=fmt, bold=bold)
            if (c_v and c_v.value is not None) or (pc_v and pc_v.value is not None):
                _write_formula(ws, r, 10, _yoy_pct_formula(f"H{r}", f"I{r}"), number_format=FMT_PERCENT, bold=bold)
            else:
                ws.cell(row=r, column=10).border = BORDER_SUBTOTAL if bold else BORDER_GRID
                if bold:
                    ws.cell(row=r, column=10).fill = FILL_SUBTOTAL
            sc = ws.cell(row=r, column=11, value=scope_note)
            sc.font = FONT_MUTED
            sc.border = BORDER_SUBTOTAL if bold else BORDER_GRID
            _write_citation_link(ws, r, 12, _tkr, c_v, q_v, pc_v, pq_v)
            if fact_anchors is not None and metric_id is not None:
                if q_v is not None and q_v.value is not None:
                    fact_anchors.append(
                        FactFeedAnchor(
                            ticker=_tkr,
                            period_end=_bundle.classification.period_end_date,
                            fiscal_label=_bundle.classification.primary_quarter_label,
                            period_scope="3M",
                            statement_tab="Cash Flow",
                            metric_id=metric_id,
                            value_coord=f"E{r}",
                            unit=bi_unit,
                            value_multiplier=value_multiplier,
                            yoy_coord=f"G{r}",
                            default_audit_state=default_audit_state,
                            check_ids=q_check_ids,
                            primary_citation=q_v,
                            context_citation=context_citation,
                        )
                    )
                if c_v is not None and c_v.value is not None:
                    fact_anchors.append(
                        FactFeedAnchor(
                            ticker=_tkr,
                            period_end=_bundle.classification.period_end_date,
                            fiscal_label=cum_label_override or _cum_lbl,
                            period_scope=cum_scope_override or _cum_bi_scope,
                            statement_tab="Cash Flow",
                            metric_id=metric_id,
                            value_coord=f"H{r}",
                            unit=bi_unit,
                            value_multiplier=value_multiplier,
                            yoy_coord=f"J{r}" if (pc_v is not None and pc_v.value is not None) else None,
                            default_audit_state=default_audit_state,
                            check_ids=cum_check_ids,
                            primary_citation=c_v,
                            context_citation=context_citation,
                        )
                    )
            row += 1
            return r

        ocf_row = add_cf_row(
            "Operating Cash Flow (Cash Provided by Operating Activities)",
            cf.q_operating_cash_flow if cf.has_quarterly_cash_flow_column else None,
            cf.q_prior_operating_cash_flow if cf.has_quarterly_cash_flow_column else None,
            cf.cum_operating_cash_flow,
            cf.cum_prior_operating_cash_flow,
            f"{cls.primary_quarter_label} & {cum_lbl}"
            if cf.has_quarterly_cash_flow_column
            else f"{cum_lbl} Only (3M Omitted in 10-Q)",
            bold=True,
            metric_id="operating_cash_flow",
            cum_check_ids=(f"{tkr}_TTM_FCF_IDENTITY", f"{tkr}_9M_FCF_DERIVED"),
        )

        capex_row = add_cf_row(
            "Gross CapEx (Purchases / Payments for Property & Equipment)",
            cf.q_gross_capex_ppe_purchases if cf.has_quarterly_cash_flow_column else None,
            cf.q_prior_gross_capex_ppe_purchases if cf.has_quarterly_cash_flow_column else None,
            cf.cum_gross_capex_ppe_purchases,
            cf.cum_prior_gross_capex_ppe_purchases,
            f"{cls.primary_quarter_label} & {cum_lbl}"
            if cf.has_quarterly_cash_flow_column
            else f"{cum_lbl} Only (3M Omitted in 10-Q)",
            metric_id="gross_capex",
        )

        proc_row: int | None = None
        if (
            cf.cum_ppe_sales_and_incentives_proceeds.value is not None
            or cf.q_ppe_sales_and_incentives_proceeds.value is not None
        ):
            proc_row = add_cf_row(
                "Proceeds from Property & Equipment Sales and Incentives",
                cf.q_ppe_sales_and_incentives_proceeds if cf.has_quarterly_cash_flow_column else None,
                cf.q_prior_ppe_sales_and_incentives_proceeds if cf.has_quarterly_cash_flow_column else None,
                cf.cum_ppe_sales_and_incentives_proceeds,
                cf.cum_prior_ppe_sales_and_incentives_proceeds,
                f"{cls.primary_quarter_label} & {cum_lbl}",
                metric_id="ppe_sales_proceeds",
            )

        # Derived Net CapEx row across all 4 periods (E, F, H, I)
        net_capex_row = row
        _write_meta_prefix(ws, net_capex_row, bundle, "Net CapEx (Gross CapEx Less PPE Proceeds)", "$M")
        if cf.has_quarterly_cash_flow_column:
            q_net_f = f"=E{capex_row}-IF(ISNUMBER(E{proc_row}),E{proc_row},0)" if proc_row else f"=E{capex_row}"
            pq_net_f = (
                f'=IF(ISBLANK(F{capex_row}),"",F{capex_row}-IF(ISNUMBER(F{proc_row}),F{proc_row},0))'
                if proc_row
                else f'=IF(ISBLANK(F{capex_row}),"",F{capex_row})'
            )
            _write_formula(ws, net_capex_row, 5, q_net_f)
            _write_formula(ws, net_capex_row, 6, pq_net_f)
            _write_formula(
                ws, net_capex_row, 7, _yoy_pct_formula(f"E{net_capex_row}", f"F{net_capex_row}"), number_format=FMT_PERCENT
            )
        else:
            for empty_c in (5, 6, 7):
                ws.cell(row=net_capex_row, column=empty_c).border = BORDER_GRID

        cum_net_f = f"=H{capex_row}-IF(ISNUMBER(H{proc_row}),H{proc_row},0)" if proc_row else f"=H{capex_row}"
        pcum_net_f = (
            f'=IF(ISBLANK(I{capex_row}),"",I{capex_row}-IF(ISNUMBER(I{proc_row}),I{proc_row},0))'
            if proc_row
            else f'=IF(ISBLANK(I{capex_row}),"",I{capex_row})'
        )
        _write_formula(ws, net_capex_row, 8, cum_net_f)
        _write_formula(ws, net_capex_row, 9, pcum_net_f)
        _write_formula(
            ws, net_capex_row, 10, _yoy_pct_formula(f"H{net_capex_row}", f"I{net_capex_row}"), number_format=FMT_PERCENT
        )
        ws.cell(row=net_capex_row, column=11, value="Derived (=Gross CapEx - Proceeds)").font = FONT_MUTED
        ws.cell(row=net_capex_row, column=11).border = BORDER_GRID
        _write_citation_link(ws, net_capex_row, 12, tkr, cf.net_capex_disclosed_ttm, cf.prior_net_capex_disclosed_ttm)
        if fact_anchors is not None:
            if cf.has_quarterly_cash_flow_column and cf.q_gross_capex_ppe_purchases.value is not None:
                fact_anchors.append(
                    FactFeedAnchor(
                        ticker=tkr,
                        period_end=cls.period_end_date,
                        fiscal_label=cls.primary_quarter_label,
                        period_scope="3M",
                        statement_tab="Cash Flow",
                        metric_id="net_capex",
                        value_coord=f"E{net_capex_row}",
                        unit="USD_M",
                        yoy_coord=f"G{net_capex_row}",
                        default_audit_state="DERIVED",
                        primary_citation=cf.q_gross_capex_ppe_purchases,
                    )
                )
            if cf.cum_gross_capex_ppe_purchases.value is not None:
                fact_anchors.append(
                    FactFeedAnchor(
                        ticker=tkr,
                        period_end=cls.period_end_date,
                        fiscal_label=cum_lbl,
                        period_scope=cum_bi_scope,
                        statement_tab="Cash Flow",
                        metric_id="net_capex",
                        value_coord=f"H{net_capex_row}",
                        unit="USD_M",
                        yoy_coord=f"J{net_capex_row}",
                        default_audit_state="DERIVED",
                        primary_citation=cf.net_capex_disclosed_ttm
                        if cf.net_capex_disclosed_ttm.value is not None
                        else cf.cum_gross_capex_ppe_purchases,
                    )
                )
        row += 1

        # Derived Free Cash Flow row across all 4 periods (=OCF - Net CapEx)
        derived_fcf_row = row
        _write_meta_prefix(
            ws,
            derived_fcf_row,
            bundle,
            "Free Cash Flow — Derived (=Operating Cash Flow - Net CapEx)",
            "$M",
            bold=True,
        )
        if cf.has_quarterly_cash_flow_column:
            _write_formula(
                ws,
                derived_fcf_row,
                5,
                f'=IF(OR(ISBLANK(E{ocf_row}),ISBLANK(E{net_capex_row})),"",E{ocf_row}-E{net_capex_row})',
                bold=True,
            )
            _write_formula(
                ws,
                derived_fcf_row,
                6,
                f'=IF(OR(ISBLANK(F{ocf_row}),ISBLANK(F{net_capex_row})),"",F{ocf_row}-F{net_capex_row})',
                bold=True,
            )
            _write_formula(
                ws,
                derived_fcf_row,
                7,
                _yoy_pct_formula(f"E{derived_fcf_row}", f"F{derived_fcf_row}"),
                number_format=FMT_PERCENT,
                bold=True,
            )
        else:
            for empty_c in (5, 6, 7):
                ws.cell(row=derived_fcf_row, column=empty_c).border = BORDER_SUBTOTAL
                ws.cell(row=derived_fcf_row, column=empty_c).fill = FILL_SUBTOTAL

        _write_formula(ws, derived_fcf_row, 8, f"=H{ocf_row}-H{net_capex_row}", bold=True)
        _write_formula(
            ws,
            derived_fcf_row,
            9,
            f'=IF(OR(ISBLANK(I{ocf_row}),ISBLANK(I{net_capex_row})),"",I{ocf_row}-I{net_capex_row})',
            bold=True,
        )
        _write_formula(
            ws,
            derived_fcf_row,
            10,
            _yoy_pct_formula(f"H{derived_fcf_row}", f"I{derived_fcf_row}"),
            number_format=FMT_PERCENT,
            bold=True,
        )
        ws.cell(
            row=derived_fcf_row,
            column=11,
            value=f"Derived ({cls.primary_quarter_label} & {cum_lbl})"
            if cf.has_quarterly_cash_flow_column
            else f"Derived ({cum_lbl} Only; Quarterly FCF Omitted)",
        ).font = FONT_MUTED
        ws.cell(row=derived_fcf_row, column=11).border = BORDER_SUBTOTAL
        _write_citation_link(ws, derived_fcf_row, 12, tkr)
        if fact_anchors is not None:
            if cf.has_quarterly_cash_flow_column and cf.q_operating_cash_flow.value is not None:
                fact_anchors.append(
                    FactFeedAnchor(
                        ticker=tkr,
                        period_end=cls.period_end_date,
                        fiscal_label=cls.primary_quarter_label,
                        period_scope="3M",
                        statement_tab="Cash Flow",
                        metric_id="free_cash_flow_derived",
                        value_coord=f"E{derived_fcf_row}",
                        unit="USD_M",
                        yoy_coord=f"G{derived_fcf_row}",
                        default_audit_state="DERIVED",
                        check_ids=(f"{tkr}_{q_tag}_FCF_DERIVED",),
                        primary_citation=cf.q_operating_cash_flow,
                    )
                )
            if cf.cum_operating_cash_flow.value is not None:
                fact_anchors.append(
                    FactFeedAnchor(
                        ticker=tkr,
                        period_end=cls.period_end_date,
                        fiscal_label=cum_lbl,
                        period_scope=cum_bi_scope,
                        statement_tab="Cash Flow",
                        metric_id="free_cash_flow_derived",
                        value_coord=f"H{derived_fcf_row}",
                        unit="USD_M",
                        yoy_coord=f"J{derived_fcf_row}",
                        default_audit_state="DERIVED",
                        check_ids=(f"{tkr}_TTM_FCF_IDENTITY", f"{tkr}_9M_FCF_DERIVED"),
                        primary_citation=cf.cum_operating_cash_flow,
                    )
                )
        row += 1

        # Disclosed Management FCF Variants (e.g., Amazon's 3 TTM FCF lines)
        for v_idx, v in enumerate(cf.free_cash_flow_variants):
            v_check = (
                (f"{tkr}_TTM_FCF_IDENTITY",)
                if v_idx == 0
                else (f"{tkr}_FCF_VARIANT_{v_idx + 1}_IDENTITY",)
            )
            add_cf_row(
                f"Disclosed {v.variant_name}",
                None,
                None,
                v.current_value,
                v.prior_value,
                f"Disclosed ({v.period_scope}) — see Notes for verbatim footnote",
                metric_id=f"disclosed_{_slugify_metric_id(v.variant_name)}",
                cum_scope_override="TTM",
                cum_label_override=f"TTM Ended {cls.period_end_date}",
                cum_check_ids=v_check,
            )

        # Financing Cash Flow Outflows & Capital Returns (with full prior-period comparatives)
        if cf.cum_long_term_debt_repayments.value is not None or cf.q_long_term_debt_repayments.value is not None:
            add_cf_row(
                "Repayments of Long-Term / Term Debt",
                cf.q_long_term_debt_repayments if cf.has_quarterly_cash_flow_column else None,
                cf.q_prior_long_term_debt_repayments if cf.has_quarterly_cash_flow_column else None,
                cf.cum_long_term_debt_repayments,
                cf.cum_prior_long_term_debt_repayments,
                f"Cash Flow Financing Outflow ({cls.primary_quarter_label} & {cum_lbl})"
                if cf.has_quarterly_cash_flow_column
                else f"Cash Flow Financing Outflow ({cum_lbl})",
            )
        if (
            cf.cum_commercial_paper_repayments_net.value is not None
            or cf.cum_prior_commercial_paper_repayments_net.value is not None
        ):
            add_cf_row(
                "Repayments of Commercial Paper, Net",
                None,
                None,
                cf.cum_commercial_paper_repayments_net,
                cf.cum_prior_commercial_paper_repayments_net,
                f"Cash Flow Financing Outflow ({cum_lbl})",
            )
        if (
            cf.cum_finance_lease_principal_repayments.value is not None
            or cf.q_finance_lease_principal_repayments.value is not None
        ):
            add_cf_row(
                "Principal Repayments of Finance Leases",
                cf.q_finance_lease_principal_repayments if cf.has_quarterly_cash_flow_column else None,
                cf.q_prior_finance_lease_principal_repayments if cf.has_quarterly_cash_flow_column else None,
                cf.cum_finance_lease_principal_repayments,
                cf.cum_prior_finance_lease_principal_repayments,
                f"Cash Flow Financing Outflow ({cls.primary_quarter_label} & {cum_lbl})",
            )
        if (
            cf.cum_financing_obligations_principal_repayments.value is not None
            or cf.q_financing_obligations_principal_repayments.value is not None
        ):
            add_cf_row(
                "Principal Repayments of Financing Obligations",
                cf.q_financing_obligations_principal_repayments if cf.has_quarterly_cash_flow_column else None,
                cf.q_prior_financing_obligations_principal_repayments if cf.has_quarterly_cash_flow_column else None,
                cf.cum_financing_obligations_principal_repayments,
                cf.cum_prior_financing_obligations_principal_repayments,
                f"Cash Flow Financing Outflow ({cls.primary_quarter_label} & {cum_lbl})",
            )
        if (
            cf.cum_common_stock_repurchased_cfs.value is not None
            or cf.cum_prior_common_stock_repurchased_cfs.value is not None
        ):
            add_cf_row(
                "Repurchases of Common Stock (Cash Settled)",
                None,
                None,
                cf.cum_common_stock_repurchased_cfs,
                cf.cum_prior_common_stock_repurchased_cfs,
                f"Cash Flow Financing Outflow ({cum_lbl})",
            )
        if cf.cum_dividends_paid_cfs.value is not None or cf.cum_prior_dividends_paid_cfs.value is not None:
            add_cf_row(
                "Dividends & Dividend Equivalents Paid",
                None,
                None,
                cf.cum_dividends_paid_cfs,
                cf.cum_prior_dividends_paid_cfs,
                f"Cash Flow Financing Outflow ({cum_lbl})",
            )

        chart_refs.append((tkr, cum_lbl, ocf_row, net_capex_row, derived_fcf_row))

        # Liquidity, Restricted Cash Bridge & Balance Sheet Debt/Leases (with explicit comparative BS date header)
        row += 1
        _write_section_banner(
            ws,
            row,
            f"{cls.company_name} ({tkr}) — Liquidity, Restricted Assets Bridge & Debt / Lease Obligations ({cls.period_end_date} vs. {prior_bs_date} — {bs_delta_label})",
            len(headers),
        )
        ws.cell(row=row, column=8, value=f"As of {cls.period_end_date}").font = FONT_SECTION
        ws.cell(row=row, column=9, value=f"As of {prior_bs_date}").font = FONT_SECTION
        ws.cell(row=row, column=10, value=bs_delta_label).font = FONT_SECTION
        row += 1

        cfs_prior_matches_bs_date = cls.document_type != "form_10_q"
        as_of_lbl = f"As of {cls.period_end_date}"
        cfs_cash_row = add_cf_row(
            "CFS Ending Cash, Cash Equivalents & Restricted Cash",
            None,
            None,
            cf.cfs_ending_cash_and_restricted_cash,
            cf.cfs_prior_ending_cash_and_restricted_cash if cfs_prior_matches_bs_date else None,
            f"As of {cls.period_end_date} (Includes Restricted Cash per ASC 230)"
            if not cfs_prior_matches_bs_date
            else f"As of {cls.period_end_date} vs. {prior_bs_date} (Includes Restricted Cash per ASC 230)",
            metric_id="cfs_ending_cash_and_restricted",
            cum_scope_override="POINT_IN_TIME",
            cum_label_override=as_of_lbl,
            cum_check_ids=(f"{tkr}_CASH_RESTRICTED_BRIDGE",),
        )
        bs_cash_row = add_cf_row(
            "Balance Sheet Cash & Cash Equivalents (Unrestricted)",
            None,
            None,
            cf.bs_cash_and_cash_equivalents,
            cf.bs_prior_cash_and_cash_equivalents,
            f"Balance Sheet ({bs_delta_label})",
            metric_id="bs_cash_and_equivalents",
            cum_scope_override="POINT_IN_TIME",
            cum_label_override=as_of_lbl,
            cum_check_ids=(f"{tkr}_BS_IDENTITY",),
        )

        # Restricted Cash Bridge formula (=CFS Ending Cash - BS Cash & Equivalents)
        rc_row = row
        _write_meta_prefix(ws, rc_row, bundle, "Implied Restricted Cash (ASC 230 Bridge: CFS - BS Cash)", "$M")
        for empty_c in (5, 6, 7):
            ws.cell(row=rc_row, column=empty_c).border = BORDER_GRID
        _write_formula(ws, rc_row, 8, f"=H{cfs_cash_row}-H{bs_cash_row}")
        if cfs_prior_matches_bs_date and cf.cfs_prior_ending_cash_and_restricted_cash.value is not None:
            _write_formula(ws, rc_row, 9, f'=IF(OR(ISBLANK(I{cfs_cash_row}),ISBLANK(I{bs_cash_row})),"",I{cfs_cash_row}-I{bs_cash_row})')
            _write_formula(ws, rc_row, 10, _yoy_pct_formula(f"H{rc_row}", f"I{rc_row}"), number_format=FMT_PERCENT)
        else:
            ws.cell(row=rc_row, column=9).border = BORDER_GRID
            ws.cell(row=rc_row, column=10).border = BORDER_GRID
        ws.cell(row=rc_row, column=11, value="Explained GAAP Variance (ASC 230)").font = FONT_MUTED
        ws.cell(row=rc_row, column=11).border = BORDER_GRID
        _write_citation_link(ws, rc_row, 12, tkr)
        if fact_anchors is not None:
            fact_anchors.append(
                FactFeedAnchor(
                    ticker=tkr,
                    period_end=cls.period_end_date,
                    fiscal_label=as_of_lbl,
                    period_scope="POINT_IN_TIME",
                    statement_tab="Cash Flow",
                    metric_id="implied_restricted_cash_asc230",
                    value_coord=f"H{rc_row}",
                    unit="USD_M",
                    yoy_coord=f"J{rc_row}"
                    if (cfs_prior_matches_bs_date and cf.cfs_prior_ending_cash_and_restricted_cash.value is not None)
                    else None,
                    default_audit_state="EXPLAINED",
                    check_ids=(f"{tkr}_CASH_RESTRICTED_BRIDGE",),
                    primary_citation=cf.cfs_ending_cash_and_restricted_cash,
                )
            )
        row += 1

        cur_ms_row = add_cf_row(
            "Balance Sheet Current Marketable Securities",
            None,
            None,
            cf.bs_current_marketable_securities,
            cf.bs_prior_current_marketable_securities,
            f"Balance Sheet ({bs_delta_label})",
            metric_id="bs_current_marketable_securities",
            cum_scope_override="POINT_IN_TIME",
            cum_label_override=as_of_lbl,
        )
        nc_ms_row: int | None = None
        if (
            cf.bs_non_current_marketable_securities.value is not None
            or cf.bs_prior_non_current_marketable_securities.value is not None
        ):
            nc_ms_row = add_cf_row(
                "Balance Sheet Non-Current Marketable Securities",
                None,
                None,
                cf.bs_non_current_marketable_securities,
                cf.bs_prior_non_current_marketable_securities,
                f"Balance Sheet ({bs_delta_label})",
                metric_id="bs_non_current_marketable_securities",
                cum_scope_override="POINT_IN_TIME",
                cum_label_override=as_of_lbl,
            )

        # Gross Cash + Marketable Securities formula across current & prior Balance Sheet dates
        gross_liq_row = row
        _write_meta_prefix(ws, gross_liq_row, bundle, "Gross Cash & Marketable Securities", "$M", bold=True)
        for empty_c in (5, 6, 7):
            ws.cell(row=gross_liq_row, column=empty_c).border = BORDER_SUBTOTAL
            ws.cell(row=gross_liq_row, column=empty_c).fill = FILL_SUBTOTAL
        gross_f_cur = (
            f"=H{bs_cash_row}+H{cur_ms_row}+H{nc_ms_row}"
            if nc_ms_row
            else f"=H{bs_cash_row}+H{cur_ms_row}"
        )
        gross_f_prior = (
            f'=IF(ISBLANK(I{bs_cash_row}),"",I{bs_cash_row}+IF(ISNUMBER(I{cur_ms_row}),I{cur_ms_row},0)+IF(ISNUMBER(I{nc_ms_row}),I{nc_ms_row},0))'
            if nc_ms_row
            else f'=IF(ISBLANK(I{bs_cash_row}),"",I{bs_cash_row}+IF(ISNUMBER(I{cur_ms_row}),I{cur_ms_row},0))'
        )
        _write_formula(ws, gross_liq_row, 8, gross_f_cur, bold=True)
        _write_formula(ws, gross_liq_row, 9, gross_f_prior, bold=True)
        _write_formula(
            ws, gross_liq_row, 10, _yoy_pct_formula(f"H{gross_liq_row}", f"I{gross_liq_row}"), number_format=FMT_PERCENT, bold=True
        )
        ws.cell(row=gross_liq_row, column=11, value=f"Derived Sum ({bs_delta_label})").font = FONT_MUTED
        ws.cell(row=gross_liq_row, column=11).border = BORDER_SUBTOTAL
        _write_citation_link(ws, gross_liq_row, 12, tkr)
        if fact_anchors is not None:
            fact_anchors.append(
                FactFeedAnchor(
                    ticker=tkr,
                    period_end=cls.period_end_date,
                    fiscal_label=as_of_lbl,
                    period_scope="POINT_IN_TIME",
                    statement_tab="Cash Flow",
                    metric_id="gross_cash_and_marketable_securities",
                    value_coord=f"H{gross_liq_row}",
                    unit="USD_M",
                    yoy_coord=f"J{gross_liq_row}",
                    default_audit_state="DERIVED",
                    primary_citation=cf.bs_cash_and_cash_equivalents,
                )
            )
        row += 1

        if cf.restricted_marketable_securities_amount.value is not None:
            restr_row = add_cf_row(
                "Less: Restricted Marketable Securities Held in Escrow (Footnote)",
                None,
                None,
                cf.restricted_marketable_securities_amount,
                cf.prior_restricted_marketable_securities_amount,
                f"Footnote Restriction (State Aid Escrow — {bs_delta_label})",
                metric_id="restricted_escrow_securities",
                cum_scope_override="POINT_IN_TIME",
                cum_label_override=as_of_lbl,
                default_audit_state="EXPLAINED",
                cum_check_ids=(f"{tkr}_LIQUIDITY_RESTRICTED_SECURITIES",),
                context_citation=cf.restricted_securities_footnote,
            )
            unrestr_row = row
            _write_meta_prefix(
                ws, unrestr_row, bundle, "Unrestricted Cash & Marketable Securities Liquidity", "$M", bold=True
            )
            for empty_c in (5, 6, 7):
                ws.cell(row=unrestr_row, column=empty_c).border = BORDER_SUBTOTAL
                ws.cell(row=unrestr_row, column=empty_c).fill = FILL_SUBTOTAL
            _write_formula(ws, unrestr_row, 8, f"=H{gross_liq_row}-H{restr_row}", bold=True)
            _write_formula(
                ws,
                unrestr_row,
                9,
                f'=IF(OR(ISBLANK(I{gross_liq_row}),ISBLANK(I{restr_row})),"",I{gross_liq_row}-I{restr_row})',
                bold=True,
            )
            _write_formula(
                ws, unrestr_row, 10, _yoy_pct_formula(f"H{unrestr_row}", f"I{unrestr_row}"), number_format=FMT_PERCENT, bold=True
            )
            ws.cell(
                row=unrestr_row,
                column=11,
                value=f"Derived (=Gross Liquidity - Restricted Escrow; {bs_delta_label})",
            ).font = FONT_MUTED
            ws.cell(row=unrestr_row, column=11).border = BORDER_SUBTOTAL
            _write_citation_link(ws, unrestr_row, 12, tkr, cf.restricted_marketable_securities_amount)
            if fact_anchors is not None:
                fact_anchors.append(
                    FactFeedAnchor(
                        ticker=tkr,
                        period_end=cls.period_end_date,
                        fiscal_label=as_of_lbl,
                        period_scope="POINT_IN_TIME",
                        statement_tab="Cash Flow",
                        metric_id="unrestricted_liquidity",
                        value_coord=f"H{unrestr_row}",
                        unit="USD_M",
                        yoy_coord=f"J{unrestr_row}",
                        default_audit_state="EXPLAINED",
                        check_ids=(f"{tkr}_LIQUIDITY_RESTRICTED_SECURITIES",),
                        primary_citation=cf.restricted_marketable_securities_amount,
                        context_citation=cf.restricted_securities_footnote,
                    )
                )
            row += 1

        # Comparative Balance Sheet Debt & Lease Obligations
        if cf.bs_commercial_paper.value is not None or cf.bs_prior_commercial_paper.value is not None:
            add_cf_row(
                "Commercial Paper (Balance Sheet)",
                None,
                None,
                cf.bs_commercial_paper,
                cf.bs_prior_commercial_paper,
                f"Balance Sheet ({bs_delta_label})",
                metric_id="bs_commercial_paper",
                cum_scope_override="POINT_IN_TIME",
                cum_label_override=as_of_lbl,
            )
        if cf.bs_current_term_debt.value is not None or cf.bs_prior_current_term_debt.value is not None:
            add_cf_row(
                "Current Term Debt (Balance Sheet)",
                None,
                None,
                cf.bs_current_term_debt,
                cf.bs_prior_current_term_debt,
                f"Balance Sheet ({bs_delta_label})",
                metric_id="bs_current_term_debt",
                cum_scope_override="POINT_IN_TIME",
                cum_label_override=as_of_lbl,
                cum_check_ids=(f"{tkr}_TERM_DEBT_FOOTNOTE_TIE",),
            )
        add_cf_row(
            "Long-Term / Non-Current Debt (Balance Sheet)",
            None,
            None,
            cf.bs_long_term_debt,
            cf.bs_prior_long_term_debt,
            f"Balance Sheet ({bs_delta_label})",
            metric_id="bs_long_term_debt",
            cum_scope_override="POINT_IN_TIME",
            cum_label_override=as_of_lbl,
            cum_check_ids=(f"{tkr}_TERM_DEBT_FOOTNOTE_TIE",),
        )
        if (
            cf.bs_long_term_lease_liabilities.value is not None
            or cf.bs_prior_long_term_lease_liabilities.value is not None
        ):
            add_cf_row(
                "Long-Term Lease Liabilities (Balance Sheet)",
                None,
                None,
                cf.bs_long_term_lease_liabilities,
                cf.bs_prior_long_term_lease_liabilities,
                f"Balance Sheet ({bs_delta_label})",
                metric_id="bs_long_term_lease_liabilities",
                cum_scope_override="POINT_IN_TIME",
                cum_label_override=as_of_lbl,
            )
        if cf.off_balance_sheet_purchase_obligations_billions.value is not None:
            add_cf_row(
                "Off-Balance-Sheet Manufacturing Purchase Obligations",
                None,
                None,
                cf.off_balance_sheet_purchase_obligations_billions,
                None,
                f"MD&A Contractual Obligations as of {cls.period_end_date} ($B)",
                unit="$B",
                fmt='$#,##0.0;($#,##0.0);"-"',
                metric_id="off_balance_sheet_purchase_obligations",
                bi_unit="USD_M",
                value_multiplier=1000,
                cum_scope_override="POINT_IN_TIME",
                cum_label_override=as_of_lbl,
            )

        row += 2

    if is_master:
        ws.auto_filter.ref = f"A4:L{max(5, row - 1)}"

    chart_top = row + 1
    for idx, (tkr, cum_lbl, ocf_r, cap_r, fcf_r) in enumerate(chart_refs):
        blk = chart_top + idx * 17
        ws.cell(row=blk, column=3, value=f"{tkr} Cash Flow Component").font = FONT_MUTED
        ws.cell(row=blk, column=4, value=f"{cum_lbl} ($M)").font = FONT_SECTION
        ws.cell(row=blk + 1, column=3, value="Operating Cash Flow").font = FONT_LABEL
        _write_formula(ws, blk + 1, 4, f"=H{ocf_r}")
        ws.cell(row=blk + 2, column=3, value="Net CapEx").font = FONT_LABEL
        _write_formula(ws, blk + 2, 4, f"=H{cap_r}")
        ws.cell(row=blk + 3, column=3, value="Free Cash Flow").font = FONT_LABEL
        _write_formula(ws, blk + 3, 4, f"=H{fcf_r}")

        chart = BarChart()
        chart.type = "col"
        chart.grouping = "clustered"
        chart.title = f"{tkr} — {cum_lbl} Operating Cash Flow, Net CapEx & Free Cash Flow ($M)"
        chart.y_axis.title = "$ Millions"
        chart.style = 12
        chart.width = 16
        chart.height = 8

        data_ref = Reference(ws, min_col=4, max_col=4, min_row=blk, max_row=blk + 3)
        cats_ref = Reference(ws, min_col=3, min_row=blk + 1, max_row=blk + 3)
        chart.add_data(data_ref, titles_from_data=True)
        chart.set_categories(cats_ref)
        ws.add_chart(chart, f"F{blk}")

    _auto_fit_columns(ws)


def _populate_guidance_sheet(
    ws: Worksheet,
    bundles: list[DocumentExtractionBundle],
    *,
    is_master: bool,
    fact_anchors: list[FactFeedAnchor] | None = None,
) -> None:
    headers = [
        "Company",
        "Ticker",
        "Guidance / Outlook Item",
        "Target Period",
        "Unit",
        "Low Bound",
        "High Bound",
        "Midpoint (Formula)",
        "Prior Benchmark",
        "Source Citation",
    ]
    title = (
        "LP Portfolio Comparable — Forward Guidance, Assumptions & Contingencies"
        if is_master
        else f"{bundles[0].classification.company_name} ({bundles[0].classification.ticker}) — Forward Guidance & Contingencies"
    )
    _style_sheet_chrome(ws, title, NEUTRAL_SHEET_SUBTITLE, headers, header_row=4)

    row = 5
    for bundle in bundles:
        cls = bundle.classification
        g = bundle.guidance
        src = bundle.provenance.source_pdf
        tkr = cls.ticker

        if g.has_quantitative_guidance:
            _write_section_banner(
                ws,
                row,
                f"{cls.company_name} ({tkr}) — Quantitative Guidance ({g.guidance_period_label or 'Next Quarter'})",
                len(headers),
            )
            row += 1

            tgt = g.guidance_period_label or "Next Quarter"
            # Net Sales Guidance ($M) + Prior-Year Net Sales Benchmark in Col I
            rev_g_row = row
            _write_meta_prefix(ws, rev_g_row, bundle, "Net Sales Guidance Range", tgt)
            ws.cell(row=rev_g_row, column=5, value="$M").font = FONT_LABEL
            ws.cell(row=rev_g_row, column=5).border = BORDER_GRID
            _write_cited_number(ws, rev_g_row, 6, g.revenue_guidance_low, source_pdf=src)
            _write_cited_number(ws, rev_g_row, 7, g.revenue_guidance_high, source_pdf=src)
            _write_formula(ws, rev_g_row, 8, f"=AVERAGE(F{rev_g_row},G{rev_g_row})", bold=True)
            _write_cited_number(ws, rev_g_row, 9, g.prior_period_revenue_benchmark, source_pdf=src)
            _write_citation_link(
                ws,
                rev_g_row,
                10,
                tkr,
                g.revenue_guidance_low,
                g.revenue_guidance_high,
                g.prior_period_revenue_benchmark,
            )
            if fact_anchors is not None:
                if g.revenue_guidance_low.value is not None:
                    fact_anchors.append(
                        FactFeedAnchor(
                            ticker=tkr,
                            period_end=cls.period_end_date,
                            fiscal_label=tgt,
                            period_scope="FORWARD_3M",
                            statement_tab="Guidance",
                            metric_id="revenue_guidance_low",
                            value_coord=f"F{rev_g_row}",
                            unit="USD_M",
                            default_audit_state="PASS",
                            primary_citation=g.revenue_guidance_low,
                        )
                    )
                if g.revenue_guidance_high.value is not None:
                    fact_anchors.append(
                        FactFeedAnchor(
                            ticker=tkr,
                            period_end=cls.period_end_date,
                            fiscal_label=tgt,
                            period_scope="FORWARD_3M",
                            statement_tab="Guidance",
                            metric_id="revenue_guidance_high",
                            value_coord=f"G{rev_g_row}",
                            unit="USD_M",
                            default_audit_state="PASS",
                            primary_citation=g.revenue_guidance_high,
                        )
                    )
                if g.revenue_guidance_low.value is not None and g.revenue_guidance_high.value is not None:
                    fact_anchors.append(
                        FactFeedAnchor(
                            ticker=tkr,
                            period_end=cls.period_end_date,
                            fiscal_label=tgt,
                            period_scope="FORWARD_3M",
                            statement_tab="Guidance",
                            metric_id="revenue_guidance_midpoint",
                            value_coord=f"H{rev_g_row}",
                            unit="USD_M",
                            default_audit_state="DERIVED",
                            primary_citation=g.revenue_guidance_low,
                            context_citation=g.revenue_guidance_high,
                        )
                    )
            row += 1

            # Derived Net Sales YoY Dollar Change Bounds (=Low - Prior Benchmark; =High - Prior Benchmark)
            if g.prior_period_revenue_benchmark.value is not None:
                r = row
                _write_meta_prefix(ws, r, bundle, "Implied Net Sales YoY Dollar Change Range (Derived)", tgt)
                ws.cell(row=r, column=5, value="$M").font = FONT_LABEL
                ws.cell(row=r, column=5).border = BORDER_GRID
                _write_formula(ws, r, 6, f"=F{rev_g_row}-I{rev_g_row}")
                _write_formula(ws, r, 7, f"=G{rev_g_row}-I{rev_g_row}")
                _write_formula(ws, r, 8, f"=AVERAGE(F{r},G{r})", bold=True)
                ws.cell(row=r, column=9).border = BORDER_GRID
                _write_citation_link(ws, r, 10, tkr)
                row += 1

            # Disclosed Net Sales YoY % Guidance
            r = row
            _write_meta_prefix(ws, r, bundle, "Disclosed Net Sales YoY Growth Range", tgt)
            ws.cell(row=r, column=5, value="%").font = FONT_LABEL
            ws.cell(row=r, column=5).border = BORDER_GRID
            _write_cited_number(
                ws, r, 6, g.revenue_yoy_pct_low, source_pdf=src, number_format=FMT_PERCENT, scale_percent=True
            )
            _write_cited_number(
                ws, r, 7, g.revenue_yoy_pct_high, source_pdf=src, number_format=FMT_PERCENT, scale_percent=True
            )
            _write_formula(ws, r, 8, f"=AVERAGE(F{r},G{r})", number_format=FMT_PERCENT, bold=True)
            ws.cell(row=r, column=9).border = BORDER_GRID
            _write_citation_link(ws, r, 10, tkr, g.revenue_yoy_pct_low, g.revenue_yoy_pct_high)
            row += 1

            # Operating Income Guidance ($M)
            op_g_row = row
            _write_meta_prefix(ws, op_g_row, bundle, "Operating Income Guidance Range", tgt)
            ws.cell(row=op_g_row, column=5, value="$M").font = FONT_LABEL
            ws.cell(row=op_g_row, column=5).border = BORDER_GRID
            _write_cited_number(ws, op_g_row, 6, g.operating_income_guidance_low, source_pdf=src)
            _write_cited_number(ws, op_g_row, 7, g.operating_income_guidance_high, source_pdf=src)
            _write_formula(ws, op_g_row, 8, f"=AVERAGE(F{op_g_row},G{op_g_row})", bold=True)
            _write_cited_number(ws, op_g_row, 9, g.prior_period_operating_income_benchmark, source_pdf=src)
            _write_citation_link(
                ws,
                op_g_row,
                10,
                tkr,
                g.operating_income_guidance_low,
                g.operating_income_guidance_high,
            )
            if fact_anchors is not None:
                if g.operating_income_guidance_low.value is not None:
                    fact_anchors.append(
                        FactFeedAnchor(
                            ticker=tkr,
                            period_end=cls.period_end_date,
                            fiscal_label=tgt,
                            period_scope="FORWARD_3M",
                            statement_tab="Guidance",
                            metric_id="operating_income_guidance_low",
                            value_coord=f"F{op_g_row}",
                            unit="USD_M",
                            default_audit_state="PASS",
                            primary_citation=g.operating_income_guidance_low,
                        )
                    )
                if g.operating_income_guidance_high.value is not None:
                    fact_anchors.append(
                        FactFeedAnchor(
                            ticker=tkr,
                            period_end=cls.period_end_date,
                            fiscal_label=tgt,
                            period_scope="FORWARD_3M",
                            statement_tab="Guidance",
                            metric_id="operating_income_guidance_high",
                            value_coord=f"G{op_g_row}",
                            unit="USD_M",
                            default_audit_state="PASS",
                            primary_citation=g.operating_income_guidance_high,
                        )
                    )
                if (
                    g.operating_income_guidance_low.value is not None
                    and g.operating_income_guidance_high.value is not None
                ):
                    fact_anchors.append(
                        FactFeedAnchor(
                            ticker=tkr,
                            period_end=cls.period_end_date,
                            fiscal_label=tgt,
                            period_scope="FORWARD_3M",
                            statement_tab="Guidance",
                            metric_id="operating_income_guidance_midpoint",
                            value_coord=f"H{op_g_row}",
                            unit="USD_M",
                            default_audit_state="DERIVED",
                            primary_citation=g.operating_income_guidance_low,
                            context_citation=g.operating_income_guidance_high,
                        )
                    )
            row += 1

            if g.prior_period_operating_income_benchmark.value is not None:
                r = row
                _write_meta_prefix(ws, r, bundle, "Implied Operating Income YoY Dollar Change Range (Derived)", tgt)
                ws.cell(row=r, column=5, value="$M").font = FONT_LABEL
                ws.cell(row=r, column=5).border = BORDER_GRID
                _write_formula(ws, r, 6, f"=F{op_g_row}-I{op_g_row}")
                _write_formula(ws, r, 7, f"=G{op_g_row}-I{op_g_row}")
                _write_formula(ws, r, 8, f"=AVERAGE(F{r},G{r})", bold=True)
                ws.cell(row=r, column=9).border = BORDER_GRID
                _write_citation_link(ws, r, 10, tkr)
                row += 1

        clean_assumptions = [
            _sanitize_guidance_assumption(a)
            for a in g.fx_and_calendar_assumptions
            if _is_clean_factual_text(a.value)
        ]
        if clean_assumptions:
            _write_section_banner(
                ws,
                row,
                f"{cls.company_name} ({tkr}) — Guidance FX, Calendar & Scope Assumptions",
                len(headers),
            )
            row += 1
            for assumption in clean_assumptions:
                r = row
                _write_meta_prefix(
                    ws, r, bundle, "Guidance Assumption", g.guidance_period_label or cls.primary_quarter_label
                )
                c = ws.cell(row=r, column=5, value=assumption.value)
                c.font = FONT_INPUT_BLUE
                c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                _attach_citation_comment(c, src, assumption)
                ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=9)
                for mc in range(5, 10):
                    ws.cell(row=r, column=mc).border = BORDER_GRID
                _write_citation_link(ws, r, 10, tkr, assumption)
                ws.row_dimensions[r].height = 24
                row += 1

        clean_outlook = [
            item for item in g.qualitative_outlook_and_risks if _is_clean_factual_text(item.summary.value)
        ]
        if clean_outlook:
            _write_section_banner(
                ws,
                row,
                f"{cls.company_name} ({tkr}) — Disclosed Capital Return Policy, Contingencies & Accounting Standards",
                len(headers),
            )
            row += 1
            for item in clean_outlook:
                r = row
                _write_meta_prefix(ws, r, bundle, f"Disclosed Item ({item.category})", cls.primary_quarter_label)
                c = ws.cell(row=r, column=5, value=item.summary.value)
                c.font = FONT_INPUT_BLUE
                c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                _attach_citation_comment(c, src, item.summary)
                ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=9)
                for mc in range(5, 10):
                    ws.cell(row=r, column=mc).border = BORDER_GRID
                _write_citation_link(ws, r, 10, tkr, item.summary)
                ws.row_dimensions[r].height = 28
                row += 1

        row += 2

    if is_master:
        ws.auto_filter.ref = f"A4:J{max(5, row - 1)}"

    _auto_fit_columns(ws)


def _build_omitted_fields_log(bundle: DocumentExtractionBundle) -> list[tuple[str, str]]:
    """Inspect extracted bundle to generate a factual log of undisclosed / omitted fields."""
    omissions: list[tuple[str, str]] = []
    cf = bundle.cash_flow
    g = bundle.guidance
    fin = bundle.financials
    cls = bundle.classification

    if not cf.has_quarterly_cash_flow_column:
        omissions.append((
            "Quarterly (3-Month) Operating Cash Flow, CapEx & Free Cash Flow",
            f"{bundle.provenance.source_pdf} (SEC Form 10-Q) presents a Nine-Month YTD Cash Flow Statement only; 3-month figures are not disclosed.",
        ))
    if not cf.free_cash_flow_variants:
        omissions.append((
            "Management-Labeled Free Cash Flow Definition",
            "Non-GAAP Free Cash Flow is not labeled in this filing; cumulative FCF is computed via formula (=Operating Cash Flow - PPE Payments) and marked DERIVED.",
        ))
    if cf.bs_long_term_lease_liabilities.value is None:
        omissions.append((
            "Balance Sheet Lease Liabilities & Lease Principal Repayments",
            "Operating and finance lease liabilities are not separately stated on the Condensed Consolidated Balance Sheet or footnotes in this Form 10-Q.",
        ))
    if not g.has_quantitative_guidance:
        omissions.append((
            "Quantitative Forward Revenue & Operating Income Guidance",
            "SEC Form 10-Q filing contains no quantitative next-quarter revenue or operating income guidance ranges.",
        ))
    if cls.document_type == "form_10_q":
        omissions.append((
            "Full-Year (12-Month) Consolidated Totals",
            "Q3 Form 10-Q reports Three Months Ended and Nine Months Ended periods only, not a 12-month fiscal year.",
        ))
        kpi_names = " ".join(k.metric_name.lower() for k in fin.operational_kpis)
        if "unit" not in kpi_names and "employee" not in kpi_names:
            omissions.append((
                "Product Unit Volumes & Employee Headcount",
                "Hardware unit shipment volumes and quarterly employee headcount are not disclosed in Form 10-Q.",
            ))
    if fin.current_quarter.gross_margin_dollars.value is None:
        omissions.append((
            "Disclosed Statement-Face Gross Margin Line",
            "Cost of sales is grouped under Operating expenses without a printed Gross Margin subtotal; implied gross profit is computed via Excel formula (=Net Sales - Cost of Sales).",
        ))
    if any(
        k.metric_kind == "yoy_growth_only" or "y/y growth" in k.metric_name.lower()
        for k in fin.operational_kpis
    ):
        omissions.append((
            "Absolute Worldwide Paid Unit Volume",
            "Source schedule discloses Worldwide paid units YoY % growth only without disclosing underlying absolute unit volume.",
        ))
    return omissions


def _populate_notes_sheet(
    ws: Worksheet,
    bundles: list[DocumentExtractionBundle],
    reports: dict[str, BundleValidationReport],
    *,
    is_master: bool,
) -> None:
    headers = [
        "Company",
        "Ticker",
        "Section / Check ID",
        "Status / Attribute",
        "Details / Formula / Verbatim Definition",
        "LHS / Disclosed",
        "RHS / Benchmark",
        "Variance",
        "Source Provenance",
    ]
    title = (
        "LP Portfolio Comparable — Filing Metadata, Accounting Definitions, Reconciliations & Omissions"
        if is_master
        else f"{bundles[0].classification.company_name} ({bundles[0].classification.ticker}) — Filing Metadata, Reconciliations & Omissions"
    )
    _style_sheet_chrome(ws, title, NEUTRAL_SHEET_SUBTITLE, headers, header_row=4)

    row = 5

    # Section 1: Filing Metadata & Reporting Calendar (no Reducto job IDs, Studio links, or credit spend)
    _write_section_banner(ws, row, "1. Source Filing Metadata & Reporting Scope", len(headers))
    row += 1
    for b in bundles:
        cls = b.classification
        p = b.provenance
        meta_rows = [
            ("Source Document & SHA-256", p.source_pdf, f"SHA-256: {p.pdf_sha256[:24]}... ({p.num_pages} pages)"),
            (
                "Filing Type & Reporting Period",
                cls.document_type,
                f"Period End: {cls.period_end_date} | Primary Quarter: {cls.primary_quarter_label} | Cumulative: {cls.secondary_cumulative_label or 'N/A'} | Column Order: {cls.table_column_chronology}",
            ),
            (
                "Currency & Unit Conventions",
                cls.currency,
                f"Primary Statements: USD {cls.primary_table_unit} | Share Counts: {b.financials.shares_unit}",
            ),
        ]
        for attr, stat, detail in meta_rows:
            ws.cell(row=row, column=1, value=cls.company_name).font = FONT_LABEL
            ws.cell(row=row, column=2, value=cls.ticker).font = FONT_LABEL
            ws.cell(row=row, column=3, value=attr).font = FONT_LABEL_BOLD
            ws.cell(row=row, column=4, value=stat).font = FONT_LABEL
            ws.cell(row=row, column=5, value=detail).font = FONT_LABEL
            _write_multi_page_citation_link(
                ws,
                row,
                9,
                cls.ticker,
                p.source_pdf,
                [b.financials.current_quarter.total_net_sales] if "Currency" in attr else [],
                fallback_page=1,
                fallback_note=f"Filing cover / header metadata ({p.source_pdf})",
            )
            for col_i in range(1, 10):
                ws.cell(row=row, column=col_i).border = BORDER_GRID
            row += 1

    row += 1
    # Section 2: Accounting Policies, Calendar Comparability & Verbatim FCF Definitions
    _write_section_banner(ws, row, "2. Accounting Policies, Calendar Comparability & FCF Definitions", len(headers))
    row += 1
    for b in bundles:
        cls = b.classification
        if cls.calendar_comparability_note:
            ws.cell(row=row, column=1, value=cls.company_name).font = FONT_LABEL
            ws.cell(row=row, column=2, value=cls.ticker).font = FONT_LABEL
            ws.cell(row=row, column=3, value="Fiscal Calendar Comparability").font = FONT_LABEL_BOLD
            ws.cell(row=row, column=4, value="Disclosed Note").font = FONT_LABEL
            c = ws.cell(row=row, column=5, value=cls.calendar_comparability_note)
            c.font = FONT_INPUT_BLUE
            c.alignment = Alignment(wrap_text=True)
            _write_multi_page_citation_link(
                ws,
                row,
                9,
                cls.ticker,
                b.provenance.source_pdf,
                [],
                fallback_page=1,
                fallback_note=f"Fiscal calendar disclosure ({cls.period_end_date})",
            )
            for col_i in range(1, 10):
                ws.cell(row=row, column=col_i).border = BORDER_GRID
            ws.row_dimensions[row].height = 26
            row += 1

        if b.cash_flow.free_cash_flow_variants:
            for v in b.cash_flow.free_cash_flow_variants:
                ws.cell(row=row, column=1, value=cls.company_name).font = FONT_LABEL
                ws.cell(row=row, column=2, value=cls.ticker).font = FONT_LABEL
                ws.cell(row=row, column=3, value=v.variant_name).font = FONT_LABEL_BOLD
                ws.cell(row=row, column=4, value=v.period_scope).font = FONT_LABEL
                defn = ws.cell(row=row, column=5, value=v.verbatim_definition.value or "Disclosed non-GAAP FCF measure")
                defn.font = FONT_INPUT_BLUE
                defn.alignment = Alignment(wrap_text=True)
                _write_cited_number(ws, row, 6, v.current_value, source_pdf=b.provenance.source_pdf)
                _write_cited_number(ws, row, 7, v.prior_value, source_pdf=b.provenance.source_pdf)
                _write_multi_page_citation_link(
                    ws,
                    row,
                    9,
                    cls.ticker,
                    b.provenance.source_pdf,
                    [v.verbatim_definition, v.current_value, v.prior_value],
                )
                for col_i in range(1, 10):
                    ws.cell(row=row, column=col_i).border = BORDER_GRID
                ws.row_dimensions[row].height = 32
                row += 1
        else:
            ws.cell(row=row, column=1, value=cls.company_name).font = FONT_LABEL
            ws.cell(row=row, column=2, value=cls.ticker).font = FONT_LABEL
            ws.cell(row=row, column=3, value="Derived 9M Free Cash Flow Convention").font = FONT_LABEL_BOLD
            ws.cell(row=row, column=4, value="DERIVED").font = FONT_LABEL
            ws.cell(
                row=row,
                column=5,
                value="Filing does not label Free Cash Flow; 9M YTD FCF is computed via Excel formula (=Cash generated by operating activities - Payments for acquisition of property, plant and equipment).",
            ).font = FONT_LABEL
            _write_multi_page_citation_link(
                ws,
                row,
                9,
                cls.ticker,
                b.provenance.source_pdf,
                [b.cash_flow.cum_operating_cash_flow, b.cash_flow.cum_gross_capex_ppe_purchases],
                fallback_page=1,
            )
            for col_i in range(1, 10):
                ws.cell(row=row, column=col_i).border = BORDER_GRID
            row += 1

    row += 1
    # Section 3: Deterministic Accounting Reconciliation Summary
    _write_section_banner(ws, row, "3. Deterministic Accounting Reconciliation Summary", len(headers))
    row += 1
    status_fills = {
        "PASS": FILL_PASS,
        "DERIVED": FILL_DERIVED,
        "EXPLAINED_VARIANCE": FILL_VARIANCE,
        "FAIL": FILL_FAIL,
    }
    for b in bundles:
        cls = b.classification
        rep = reports[cls.ticker.upper()]
        for chk in rep.checks:
            ws.cell(row=row, column=1, value=cls.company_name).font = FONT_LABEL
            ws.cell(row=row, column=2, value=cls.ticker).font = FONT_LABEL
            ws.cell(row=row, column=3, value=chk.check_id).font = FONT_LABEL_BOLD
            st_cell = ws.cell(row=row, column=4, value=chk.status)
            st_cell.font = FONT_LABEL_BOLD
            st_cell.fill = status_fills.get(chk.status, FILL_SUBTOTAL)
            det = ws.cell(row=row, column=5, value=f"[{chk.formula_description}] {chk.explanation}")
            det.font = FONT_LABEL
            det.alignment = Alignment(wrap_text=True)
            if chk.lhs_value is not None:
                c6 = ws.cell(row=row, column=6, value=float(chk.lhs_value))
                c6.number_format = FMT_CURRENCY
                c6.font = FONT_FORMULA_BLACK
            if chk.rhs_value is not None:
                c7 = ws.cell(row=row, column=7, value=float(chk.rhs_value))
                c7.number_format = FMT_CURRENCY
                c7.font = FONT_FORMULA_BLACK
            if chk.difference is not None:
                c8 = ws.cell(row=row, column=8, value=float(chk.difference))
                c8.number_format = FMT_CURRENCY
                c8.font = FONT_FORMULA_BLACK
            _write_multi_page_citation_link(
                ws,
                row,
                9,
                cls.ticker,
                b.provenance.source_pdf,
                _resolve_check_citations(b, chk.check_id),
                fallback_page=1,
            )
            for col_i in range(1, 10):
                ws.cell(row=row, column=col_i).border = BORDER_GRID
            ws.row_dimensions[row].height = 28
            row += 1

    row += 1
    # Section 4: Omitted Undisclosed Fields
    _write_section_banner(ws, row, "4. Omitted Undisclosed Fields", len(headers))
    row += 1
    for b in bundles:
        cls = b.classification
        for field_label, reason in _build_omitted_fields_log(b):
            ws.cell(row=row, column=1, value=cls.company_name).font = FONT_LABEL
            ws.cell(row=row, column=2, value=cls.ticker).font = FONT_LABEL
            ws.cell(row=row, column=3, value=field_label).font = FONT_LABEL_BOLD
            ws.cell(row=row, column=4, value="OMITTED").font = FONT_MUTED
            rc = ws.cell(row=row, column=5, value=reason)
            rc.font = FONT_LABEL
            rc.alignment = Alignment(wrap_text=True)
            omission_cites, fallback_pg = _resolve_omission_citations(b, field_label)
            _write_multi_page_citation_link(
                ws,
                row,
                9,
                cls.ticker,
                b.provenance.source_pdf,
                omission_cites,
                fallback_page=fallback_pg,
                fallback_note=f"Confirmed undisclosed in {b.provenance.source_pdf}",
            )
            for col_i in range(1, 10):
                ws.cell(row=row, column=col_i).border = BORDER_GRID
            ws.row_dimensions[row].height = 24
            row += 1

    if is_master:
        ws.auto_filter.ref = f"A4:I{max(5, row - 1)}"

    _auto_fit_columns(ws, min_width=14, max_width=58)


def _populate_bi_fact_feed_sheet(
    ws: Worksheet,
    fact_anchors: list[FactFeedAnchor],
    reports: dict[str, BundleValidationReport],
    *,
    visibility: Literal["visible", "hidden"] = "visible",
) -> None:
    """Populate the machine-normalized `BI_Fact_Feed` tab (`tbl_Verified_KPIs` Excel Named Table).

    Every `value_millions` and `yoy_pct` cell points via a live cross-sheet `=` formula to the
    corresponding analyst-reviewed cell on `Financials`, `Segments`, `Cash Flow`, or `Guidance`.
    """
    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = "A2"
    if visibility == "hidden":
        ws.sheet_state = "hidden"

    for col_idx, header in enumerate(BI_FEED_HEADERS, start=1):
        c = ws.cell(row=1, column=col_idx, value=header)
        c.font = FONT_HEADER
        c.fill = FILL_HEADER
        c.alignment = Alignment(
            horizontal="right" if col_idx in (7, 9, 11, 12) else "left",
            vertical="center",
        )
    ws.row_dimensions[1].height = 22

    check_status_by_ticker: dict[str, dict[str, str]] = {}
    for tkr, rep in reports.items():
        check_status_by_ticker[tkr.upper()] = {chk.check_id: chk.status for chk in rep.checks}

    unit_fmt_lookup: dict[BiUnitCode, str] = {
        "USD_M": FMT_CURRENCY_DEC,
        "PCT": FMT_PERCENT,
        "USD_PER_SHARE": FMT_EPS,
        "SHARES_M": FMT_SHARES_MILLIONS_DEC,
        "COUNT": FMT_SHARES,
    }
    state_fills: dict[BiAuditState, PatternFill] = {
        "PASS": FILL_PASS,
        "DERIVED": FILL_DERIVED,
        "EXPLAINED": FILL_VARIANCE,
        "FAIL": FILL_FAIL,
    }

    seen_keys: set[tuple[str, str, str]] = set()
    row = 2
    for anchor in fact_anchors:
        tkr = anchor.ticker.upper()
        metric_id = anchor.metric_id
        pk = (tkr, anchor.period_scope, metric_id)
        suffix = 2
        while pk in seen_keys:
            metric_id = f"{anchor.metric_id}_{suffix}"
            pk = (tkr, anchor.period_scope, metric_id)
            suffix += 1
        seen_keys.add(pk)

        chk_map = check_status_by_ticker.get(tkr, {})
        resolved_state: BiAuditState = anchor.default_audit_state
        if any(chk_map.get(cid) == "FAIL" for cid in anchor.check_ids):
            resolved_state = "FAIL"
        elif any(chk_map.get(cid) == "EXPLAINED_VARIANCE" for cid in anchor.check_ids):
            resolved_state = "EXPLAINED"

        val_ref = _sheet_cell_ref(anchor.statement_tab, anchor.value_coord)
        if anchor.value_multiplier == 1000:
            val_formula = f"={val_ref}*1000"
        elif anchor.value_multiplier == 0.001:
            val_formula = f"={val_ref}/1000"
        else:
            val_formula = f"={val_ref}"

        yoy_formula = (
            f"={_sheet_cell_ref(anchor.statement_tab, anchor.yoy_coord)}"
            if anchor.yoy_coord
            else None
        )

        num_conf, src_page, bbox_coords = _extract_provenance_meta(
            anchor.primary_citation, anchor.context_citation
        )
        signoff = "QUARANTINED" if resolved_state == "FAIL" else "APPROVED"

        ws.cell(row=row, column=1, value=tkr).font = FONT_LABEL_BOLD
        ws.cell(row=row, column=2, value=anchor.period_end).font = FONT_LABEL
        ws.cell(row=row, column=3, value=anchor.fiscal_label).font = FONT_LABEL
        ws.cell(row=row, column=4, value=anchor.period_scope).font = FONT_LABEL
        ws.cell(row=row, column=5, value=anchor.statement_tab).font = FONT_LABEL
        ws.cell(row=row, column=6, value=metric_id).font = FONT_LABEL

        _write_formula(
            ws,
            row,
            7,
            val_formula,
            number_format=unit_fmt_lookup.get(anchor.unit, FMT_CURRENCY_DEC),
        )
        ws.cell(row=row, column=8, value=anchor.unit).font = FONT_LABEL
        if yoy_formula is not None:
            _write_formula(ws, row, 9, yoy_formula, number_format=FMT_PERCENT)

        st_cell = ws.cell(row=row, column=10, value=resolved_state)
        st_cell.font = FONT_LABEL_BOLD
        st_cell.fill = state_fills.get(resolved_state, FILL_SUBTOTAL)

        conf_cell = ws.cell(row=row, column=11, value=round(float(num_conf), 4) if num_conf is not None else None)
        conf_cell.font = FONT_LABEL
        if num_conf is not None:
            conf_cell.number_format = "0.000"
            conf_cell.alignment = Alignment(horizontal="right", vertical="center")

        pg_cell = ws.cell(row=row, column=12, value=src_page)
        pg_cell.font = FONT_LABEL
        if src_page is not None:
            pg_cell.number_format = "0"
            pg_cell.alignment = Alignment(horizontal="right", vertical="center")

        ws.cell(row=row, column=13, value=bbox_coords).font = FONT_MUTED

        so_cell = ws.cell(row=row, column=14, value=signoff)
        so_cell.font = FONT_LABEL_BOLD
        so_cell.protection = Protection(locked=False)

        for col_i in range(1, 15):
            ws.cell(row=row, column=col_i).border = BORDER_GRID

        row += 1

    last_row = max(2, row - 1)
    dv = DataValidation(
        type="list",
        formula1='"APPROVED,PENDING_REVIEW,REJECTED,QUARANTINED"',
        allow_blank=False,
    )
    ws.add_data_validation(dv)
    dv.add(f"N2:N{last_row}")

    tbl = Table(displayName=BI_TABLE_NAME, ref=f"A1:N{last_row}")
    tbl.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    ws.add_table(tbl)

    col_widths = {
        "A": 10,
        "B": 13,
        "C": 20,
        "D": 15,
        "E": 15,
        "F": 40,
        "G": 16,
        "H": 15,
        "I": 14,
        "J": 13,
        "K": 20,
        "L": 13,
        "M": 36,
        "N": 18,
    }
    for col_l, width in col_widths.items():
        ws.column_dimensions[col_l].width = width


def build_issuer_workbook(
    bundle: DocumentExtractionBundle,
    report: BundleValidationReport,
    *,
    bi_feed_visibility: Literal["visible", "hidden"] = "visible",
) -> Workbook:
    """Build an in-memory single-issuer institutional workbook (5 presentation tabs + `BI_Fact_Feed`)."""
    wb = Workbook()
    default_ws = wb.active
    assert default_ws is not None
    default_ws.title = "Financials"
    ws_seg = wb.create_sheet("Segments")
    ws_cf = wb.create_sheet("Cash Flow")
    ws_guid = wb.create_sheet("Guidance")
    ws_notes = wb.create_sheet("Notes")
    ws_bi = wb.create_sheet(BI_FEED_SHEET)

    bundles = [bundle]
    reports = {bundle.classification.ticker.upper(): report}
    fact_anchors: list[FactFeedAnchor] = []

    _populate_financials_sheet(default_ws, bundles, is_master=False, fact_anchors=fact_anchors)
    _populate_segments_sheet(ws_seg, bundles, is_master=False, fact_anchors=fact_anchors)
    _populate_cash_flow_sheet(ws_cf, bundles, is_master=False, fact_anchors=fact_anchors)
    _populate_guidance_sheet(ws_guid, bundles, is_master=False, fact_anchors=fact_anchors)
    _populate_notes_sheet(ws_notes, bundles, reports, is_master=False)
    _populate_bi_fact_feed_sheet(ws_bi, fact_anchors, reports, visibility=bi_feed_visibility)

    assert tuple(wb.sheetnames) == REQUIRED_SHEETS
    return wb


def write_issuer_workbook(
    bundle: DocumentExtractionBundle,
    report: BundleValidationReport,
    output_path: Path,
    *,
    bi_feed_visibility: Literal["visible", "hidden"] = "visible",
) -> Path:
    """Write a single-issuer institutional workbook directly to `output_path`."""
    wb = build_issuer_workbook(bundle, report, bi_feed_visibility=bi_feed_visibility)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    return output_path


def build_master_comp_workbook(
    bundles: list[DocumentExtractionBundle],
    reports: dict[str, BundleValidationReport],
    *,
    bi_feed_visibility: Literal["visible", "hidden"] = "visible",
) -> Workbook:
    """Build an in-memory unified LP Portfolio Multi-Issuer Comparable Master `openpyxl.Workbook`."""
    wb = Workbook()
    default_ws = wb.active
    assert default_ws is not None
    default_ws.title = "Financials"
    ws_seg = wb.create_sheet("Segments")
    ws_cf = wb.create_sheet("Cash Flow")
    ws_guid = wb.create_sheet("Guidance")
    ws_notes = wb.create_sheet("Notes")
    ws_bi = wb.create_sheet(BI_FEED_SHEET)

    fact_anchors: list[FactFeedAnchor] = []
    _populate_financials_sheet(default_ws, bundles, is_master=True, fact_anchors=fact_anchors)
    _populate_segments_sheet(ws_seg, bundles, is_master=True, fact_anchors=fact_anchors)
    _populate_cash_flow_sheet(ws_cf, bundles, is_master=True, fact_anchors=fact_anchors)
    _populate_guidance_sheet(ws_guid, bundles, is_master=True, fact_anchors=fact_anchors)
    _populate_notes_sheet(ws_notes, bundles, reports, is_master=True)
    _populate_bi_fact_feed_sheet(ws_bi, fact_anchors, reports, visibility=bi_feed_visibility)

    assert tuple(wb.sheetnames) == REQUIRED_SHEETS
    return wb


def write_master_comp_workbook(
    bundles: list[DocumentExtractionBundle],
    reports: dict[str, BundleValidationReport],
    output_path: Path,
    *,
    bi_feed_visibility: Literal["visible", "hidden"] = "visible",
) -> Path:
    """Write the unified LP Portfolio Multi-Issuer Comparable Master workbook directly to `output_path`."""
    wb = build_master_comp_workbook(bundles, reports, bi_feed_visibility=bi_feed_visibility)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    return output_path
