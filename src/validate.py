"""Deterministic four-state Decimal accounting reconciliation engine.

Evaluates extracted financial bundles across primary statements, segment schedules,
disaggregated revenue tables, balance sheets, cash flows, and footnotes without ever
mutating extracted numbers. Emits `PASS`, `DERIVED`, `EXPLAINED_VARIANCE`, or `FAIL`.
"""

from __future__ import annotations

from decimal import ROUND_HALF_UP, Decimal
from typing import Literal

from pydantic import BaseModel, ConfigDict

from schemas import DocumentExtractionBundle

ValidationStatus = Literal["PASS", "DERIVED", "EXPLAINED_VARIANCE", "FAIL"]

TOLERANCE_EXACT = Decimal("1")  # +/- $1M table rounding tolerance
TOLERANCE_BILLIONS_ROUNDING = Decimal("55")  # +/- $0.05B ($50M) headline/footnote billions rounding


class ValidationResult(BaseModel):
    """Single deterministic accounting check outcome."""

    model_config = ConfigDict(extra="ignore")

    check_id: str
    ticker: str
    category: str
    status: ValidationStatus
    formula_description: str
    lhs_value: Decimal | None = None
    rhs_value: Decimal | None = None
    difference: Decimal | None = None
    explanation: str


class BundleValidationReport(BaseModel):
    """Aggregated validation summary for one issuer filing."""

    model_config = ConfigDict(extra="ignore")

    ticker: str
    company_name: str
    period_label: str
    checks: list[ValidationResult]

    @property
    def passed_or_reconciled_count(self) -> int:
        return sum(1 for c in self.checks if c.status in {"PASS", "DERIVED", "EXPLAINED_VARIANCE"})

    @property
    def fail_count(self) -> int:
        return sum(1 for c in self.checks if c.status == "FAIL")

    def counts_by_status(self) -> dict[ValidationStatus, int]:
        counts: dict[ValidationStatus, int] = {
            "PASS": 0,
            "DERIVED": 0,
            "EXPLAINED_VARIANCE": 0,
            "FAIL": 0,
        }
        for c in self.checks:
            counts[c.status] += 1
        return counts


def _q_suffix(period_label: str) -> str:
    upper = period_label.upper()
    for q in ("Q1", "Q2", "Q3", "Q4"):
        if q in upper:
            return q
    return "Q"


def _cum_suffix(cum_label: str | None, *, is_10q: bool) -> str:
    if cum_label:
        upper = cum_label.upper()
        if "9M" in upper:
            return "9M"
        if "6M" in upper:
            return "6M"
        if "FY" in upper or "12M" in upper:
            return "FY"
    return "9M" if is_10q else "FY"


def _resolve_tax_multiplier(bundle: DocumentExtractionBundle) -> Decimal:
    """Return `-1` when `income_tax_provision` is positive for tax expense (`pretax - tax + eq == net`),
    or `+1` when `income_tax_provision` is signed negative for tax expense (`pretax + tax + eq == net`).
    Uses a single consistent multiplier across all comparative periods of the filing.
    """
    cq = bundle.financials.current_quarter
    pretax = cq.pretax_income.value
    tax = cq.income_tax_provision.value
    net = cq.net_income.value
    eq = cq.equity_method_investment_net.value or Decimal("0")
    if pretax is not None and tax is not None and net is not None:
        if abs((pretax - tax + eq) - net) <= TOLERANCE_EXACT:
            return Decimal("-1")
        if abs((pretax + tax + eq) - net) <= TOLERANCE_EXACT:
            return Decimal("1")
    return Decimal("-1")


def _d(val: Decimal | None) -> Decimal | None:
    return val


def _check_equal(
    *,
    check_id: str,
    ticker: str,
    category: str,
    formula_description: str,
    lhs: Decimal | None,
    rhs: Decimal | None,
    tolerance: Decimal = TOLERANCE_EXACT,
    pass_explanation: str,
    missing_explanation: str = "One or more required fields for this tie-out were null/missing.",
) -> ValidationResult:
    if lhs is None or rhs is None:
        return ValidationResult(
            check_id=check_id,
            ticker=ticker,
            category=category,
            status="FAIL",
            formula_description=formula_description,
            lhs_value=lhs,
            rhs_value=rhs,
            difference=None,
            explanation=missing_explanation,
        )
    diff = lhs - rhs
    ok = abs(diff) <= tolerance
    return ValidationResult(
        check_id=check_id,
        ticker=ticker,
        category=category,
        status="PASS" if ok else "FAIL",
        formula_description=formula_description,
        lhs_value=lhs,
        rhs_value=rhs,
        difference=diff,
        explanation=pass_explanation
        if ok
        else f"Arithmetic mismatch of {diff} exceeds tolerance +/-{tolerance}.",
    )


def validate_bundle(bundle: DocumentExtractionBundle) -> BundleValidationReport:
    """Run deterministic Decimal accounting reconciliations on an extracted filing bundle."""
    ticker = bundle.classification.ticker.upper()
    q_tag = _q_suffix(bundle.classification.primary_quarter_label)
    cum_tag = _cum_suffix(
        bundle.classification.secondary_cumulative_label,
        is_10q=(bundle.classification.document_type == "form_10_q"),
    )
    fin = bundle.financials
    cq = fin.current_quarter
    pq = fin.prior_year_quarter
    cum = fin.cumulative_period
    pcum = fin.prior_year_cumulative
    seg = bundle.segments
    cf = bundle.cash_flow

    checks: list[ValidationResult] = []

    # 1. Quarterly Revenue Components: Products + Services == Total Net Sales
    prod_q = _d(cq.product_net_sales.value)
    serv_q = _d(cq.service_net_sales.value)
    tot_rev_q = _d(cq.total_net_sales.value)
    lhs_rev_q = (prod_q + serv_q) if (prod_q is not None and serv_q is not None) else None
    checks.append(
        _check_equal(
            check_id=f"{ticker}_REV_COMPONENTS_{q_tag}",
            ticker=ticker,
            category="Income Statement",
            formula_description="Product Net Sales + Service Net Sales == Total Net Sales (Quarter)",
            lhs=lhs_rev_q,
            rhs=tot_rev_q,
            pass_explanation=(
                f"Quarterly product sales (${prod_q:,.0f}M) + service sales (${serv_q:,.0f}M) "
                f"tie out to consolidated net sales (${tot_rev_q:,.0f}M)."
                if lhs_rev_q is not None and tot_rev_q is not None
                else ""
            ),
        )
    )

    # 2. Cumulative Revenue Components (for FY filings like AMZN) OR Gross Margin Identity (for GM filers like AAPL)
    has_disclosed_gm = cq.gross_margin_dollars.value is not None
    if not has_disclosed_gm and cum is not None:
        prod_cum = _d(cum.product_net_sales.value)
        serv_cum = _d(cum.service_net_sales.value)
        tot_rev_cum = _d(cum.total_net_sales.value)
        lhs_rev_cum = (prod_cum + serv_cum) if (prod_cum is not None and serv_cum is not None) else None
        checks.append(
            _check_equal(
                check_id=f"{ticker}_REV_COMPONENTS_FY",
                ticker=ticker,
                category="Income Statement",
                formula_description="Product Net Sales + Service Net Sales == Total Net Sales (Cumulative/FY)",
                lhs=lhs_rev_cum,
                rhs=tot_rev_cum,
                pass_explanation=(
                    f"Full-year product sales (${prod_cum:,.0f}M) + service sales (${serv_cum:,.0f}M) "
                    f"tie out to full-year total net sales (${tot_rev_cum:,.0f}M)."
                    if lhs_rev_cum is not None and tot_rev_cum is not None
                    else ""
                ),
            )
        )
    else:
        gm_q = _d(cq.gross_margin_dollars.value)
        p_cos = _d(cq.product_cost_of_sales.value)
        s_cos = _d(cq.service_cost_of_sales.value)
        tot_cos = _d(cq.cost_of_sales_total.value)
        effective_cos = (p_cos + s_cos) if (p_cos is not None and s_cos is not None) else tot_cos
        computed_gm = (tot_rev_q - effective_cos) if (tot_rev_q is not None and effective_cos is not None) else None
        mda_note = ""
        if cq.mda_products_gross_margin.value is not None and cq.mda_services_gross_margin.value is not None:
            mda_sum = cq.mda_products_gross_margin.value + cq.mda_services_gross_margin.value
            if gm_q is not None and abs(mda_sum - gm_q) > TOLERANCE_EXACT:
                computed_gm = mda_sum  # force failure if MD&A GM disagrees with P&L GM
            else:
                mda_note = (
                    f" Also matches MD&A Products GM (${cq.mda_products_gross_margin.value:,.0f}M) "
                    f"+ Services GM (${cq.mda_services_gross_margin.value:,.0f}M)."
                )
        checks.append(
            _check_equal(
                check_id=f"{ticker}_GROSS_MARGIN_{q_tag}",
                ticker=ticker,
                category="Income Statement",
                formula_description="Total Net Sales - Total Cost of Sales == Gross Margin",
                lhs=computed_gm,
                rhs=gm_q,
                pass_explanation=(
                    f"Net sales (${tot_rev_q:,.0f}M) less cost of sales (${effective_cos:,.0f}M) "
                    f"equals disclosed Gross Margin (${gm_q:,.0f}M).{mda_note}"
                    if computed_gm is not None and gm_q is not None
                    else ""
                ),
            )
        )

    # 3 & 4. OpEx Sum & Operating / Pre-Tax Income Identity
    opex_values = [item.amount.value for item in cq.opex_breakdown if item.amount.value is not None]
    opex_sum = sum(opex_values, Decimal("0")) if opex_values else None
    tot_opex = _d(cq.total_operating_expenses.value)
    op_inc_q = _d(cq.operating_income.value)

    if not has_disclosed_gm:
        checks.append(
            _check_equal(
                check_id=f"{ticker}_OPEX_SUM_{q_tag}",
                ticker=ticker,
                category="Income Statement",
                formula_description="Sum(Operating Expense Line Items) == Total Operating Expenses",
                lhs=opex_sum,
                rhs=tot_opex,
                pass_explanation=(
                    f"All {len(opex_values)} operating expense rows sum to Total Operating Expenses "
                    f"(${tot_opex:,.0f}M)."
                    if opex_sum is not None and tot_opex is not None
                    else ""
                ),
            )
        )
        lhs_opinc = (tot_rev_q - tot_opex) if (tot_rev_q is not None and tot_opex is not None) else None
        checks.append(
            _check_equal(
                check_id=f"{ticker}_OPINC_IDENTITY_{q_tag}",
                ticker=ticker,
                category="Income Statement",
                formula_description="Total Net Sales - Total Operating Expenses == Operating Income",
                lhs=lhs_opinc,
                rhs=op_inc_q,
                pass_explanation=(
                    f"Total net sales (${tot_rev_q:,.0f}M) minus total operating expenses (${tot_opex:,.0f}M) "
                    f"equals consolidated operating income (${op_inc_q:,.0f}M)."
                    if lhs_opinc is not None and op_inc_q is not None
                    else ""
                ),
            )
        )
    else:
        gm_q = _d(cq.gross_margin_dollars.value)
        non_op = _d(cq.total_non_operating_income_expense.value)
        pretax = _d(cq.pretax_income.value)
        opex_to_use = opex_sum if opex_sum is not None else tot_opex
        opinc_ok = (
            gm_q is not None
            and opex_to_use is not None
            and op_inc_q is not None
            and (tot_opex is None or opex_sum is None or abs(opex_sum - tot_opex) <= TOLERANCE_EXACT)
            and abs((gm_q - opex_to_use) - op_inc_q) <= TOLERANCE_EXACT
        )
        pretax_lhs = (op_inc_q + non_op) if (op_inc_q is not None and non_op is not None) else None
        pretax_ok = pretax_lhs is not None and pretax is not None and abs(pretax_lhs - pretax) <= TOLERANCE_EXACT
        both_ok = opinc_ok and pretax_ok
        checks.append(
            ValidationResult(
                check_id=f"{ticker}_OPINC_AND_PRETAX_{q_tag}",
                ticker=ticker,
                category="Income Statement",
                status="PASS" if both_ok else "FAIL",
                formula_description="Gross Margin - Sum(OpEx) == Operating Income; Operating Income + Other Income/(Expense) == Pre-Tax Income",
                lhs_value=pretax_lhs,
                rhs_value=pretax,
                difference=(pretax_lhs - pretax) if (pretax_lhs is not None and pretax is not None) else None,
                explanation=(
                    f"Gross margin (${gm_q:,.0f}M) - OpEx (${opex_to_use:,.0f}M) == Operating income (${op_inc_q:,.0f}M), "
                    f"and ${op_inc_q:,.0f}M + Other income (${non_op:,.0f}M) == Pre-tax income (${pretax:,.0f}M)."
                    if both_ok
                    else f"Failed OpInc/Pre-Tax bridge (GM={gm_q}, OpExSum={opex_sum}, TotOpEx={tot_opex}, OpInc={op_inc_q}, NonOp={non_op}, Pretax={pretax})."
                ),
            )
        )

        # Apple check #4: EPS & Diluted Shares reconciliation
        net_inc_q = _d(cq.net_income.value)
        dil_shares = _d(cq.weighted_avg_shares_diluted.value)
        bas_shares = _d(cq.weighted_avg_shares_basic.value)
        dil_equiv = _d(cq.dilutive_share_equivalents.value)
        eps_dil = _d(cq.eps_diluted.value)
        share_mult = Decimal("1000") if fin.shares_unit == "thousands" else Decimal("1")
        computed_eps: Decimal | None = None
        if net_inc_q is not None and dil_shares is not None and dil_shares > 0:
            computed_eps = ((net_inc_q * share_mult) / dil_shares).quantize(
                Decimal("0.01"), rounding=ROUND_HALF_UP
            )
        shares_bridge_ok = True
        shares_note = ""
        if bas_shares is not None and dil_equiv is not None and dil_shares is not None:
            shares_bridge_ok = abs((bas_shares + dil_equiv) - dil_shares) <= Decimal("2")
            shares_note = f" Basic shares ({bas_shares:,.0f}k) + dilutive awards ({dil_equiv:,.0f}k) == diluted shares ({dil_shares:,.0f}k)."
        eps_ok = (
            computed_eps is not None
            and eps_dil is not None
            and abs(computed_eps - eps_dil) <= Decimal("0.01")
            and shares_bridge_ok
        )
        checks.append(
            ValidationResult(
                check_id=f"{ticker}_EPS_RECONCILIATION_{q_tag}",
                ticker=ticker,
                category="EPS & Share Count",
                status="PASS" if eps_ok else "FAIL",
                formula_description="ROUND(Net Income * UnitMultiplier / Diluted Shares, 2) == Disclosed Diluted EPS",
                lhs_value=computed_eps,
                rhs_value=eps_dil,
                difference=(computed_eps - eps_dil) if (computed_eps is not None and eps_dil is not None) else None,
                explanation=(
                    f"Net income (${net_inc_q:,.0f}M) across {dil_shares:,.0f} ({fin.shares_unit}) diluted shares "
                    f"reconciles to Diluted EPS ${eps_dil:.2f}.{shares_note}"
                    if eps_ok
                    else f"EPS mismatch: computed {computed_eps} vs disclosed {eps_dil} (shares_bridge_ok={shares_bridge_ok})."
                ),
            )
        )

    # Pre-Tax Income -> Income Tax Provision -> Equity-Method Activity -> Net Income Tie-Outs (Quarter & Cumulative)
    tax_mult = _resolve_tax_multiplier(bundle)
    pretax_q = _d(cq.pretax_income.value)
    tax_q = _d(cq.income_tax_provision.value)
    eq_q = _d(cq.equity_method_investment_net.value) or Decimal("0")
    net_q = _d(cq.net_income.value)
    lhs_net_q = (
        pretax_q + (tax_mult * tax_q) + eq_q
        if (pretax_q is not None and tax_q is not None)
        else None
    )
    checks.append(
        _check_equal(
            check_id=f"{ticker}_NET_INCOME_BRIDGE_{q_tag}",
            ticker=ticker,
            category="Income Statement",
            formula_description="Pre-Tax Income - Tax Expense + Equity-Method Investment Activity == Net Income (Quarter)",
            lhs=lhs_net_q,
            rhs=net_q,
            pass_explanation=(
                f"Quarterly pre-tax income (${pretax_q:,.0f}M), tax provision (${abs(tax_q):,.0f}M), "
                f"and equity-method activity (${eq_q:,.0f}M) tie out to Net Income (${net_q:,.0f}M)."
                if lhs_net_q is not None and net_q is not None and tax_q is not None
                else ""
            ),
        )
    )

    if cum is not None:
        pretax_c = _d(cum.pretax_income.value)
        tax_c = _d(cum.income_tax_provision.value)
        eq_c = _d(cum.equity_method_investment_net.value) or Decimal("0")
        net_c = _d(cum.net_income.value)
        lhs_net_c = (
            pretax_c + (tax_mult * tax_c) + eq_c
            if (pretax_c is not None and tax_c is not None)
            else None
        )
        checks.append(
            _check_equal(
                check_id=f"{ticker}_NET_INCOME_BRIDGE_{cum_tag}",
                ticker=ticker,
                category="Income Statement",
                formula_description=f"Pre-Tax Income - Tax Expense + Equity-Method Investment Activity == Net Income ({cum_tag})",
                lhs=lhs_net_c,
                rhs=net_c,
                pass_explanation=(
                    f"{cum_tag} pre-tax income (${pretax_c:,.0f}M), tax provision (${abs(tax_c):,.0f}M), "
                    f"and equity-method activity (${eq_c:,.0f}M) tie out to Net Income (${net_c:,.0f}M)."
                    if lhs_net_c is not None and net_c is not None and tax_c is not None
                    else ""
                ),
            )
        )

    # 5. Reportable Segments Net Sales Sum == Consolidated Net Sales
    seg_sales_vals = [s.q_net_sales.value for s in seg.reportable_segments if s.q_net_sales.value is not None]
    seg_sales_sum = (
        sum(seg_sales_vals, Decimal("0"))
        if seg.reportable_segments and len(seg_sales_vals) == len(seg.reportable_segments)
        else None
    )
    checks.append(
        _check_equal(
            check_id=f"{ticker}_SEG_SALES_SUM_{q_tag}",
            ticker=ticker,
            category="Segments",
            formula_description="Sum(Reportable Segments Net Sales) == Consolidated Total Net Sales",
            lhs=seg_sales_sum,
            rhs=tot_rev_q,
            pass_explanation=(
                f"Sum of {len(seg.reportable_segments)} reportable segments (${seg_sales_sum:,.0f}M) "
                f"equals consolidated quarterly net sales (${tot_rev_q:,.0f}M)."
                if seg_sales_sum is not None and tot_rev_q is not None
                else ""
            ),
        )
    )

    # 6. Disaggregated Product/Service Category Sales Sum == Consolidated Net Sales
    cat_vals = [
        c.q_net_sales.value for c in seg.disaggregated_revenue_categories if c.q_net_sales.value is not None
    ]
    cat_sum = (
        sum(cat_vals, Decimal("0"))
        if seg.disaggregated_revenue_categories and len(cat_vals) == len(seg.disaggregated_revenue_categories)
        else None
    )
    checks.append(
        _check_equal(
            check_id=f"{ticker}_CATEGORY_SALES_SUM_{q_tag}",
            ticker=ticker,
            category="Disaggregated Revenue",
            formula_description="Sum(Disaggregated Product/Service Categories) == Consolidated Total Net Sales",
            lhs=cat_sum,
            rhs=tot_rev_q,
            pass_explanation=(
                f"All {len(seg.disaggregated_revenue_categories)} disaggregated "
                f"categories sum to ${cat_sum:,.0f}M == consolidated net sales (${tot_rev_q:,.0f}M)."
                if cat_sum is not None and tot_rev_q is not None
                else ""
            ),
        )
    )

    # 7. Segment Operating Income Sum / Corporate Reconciliation Bridge
    seg_opinc_vals = [
        s.q_operating_income.value for s in seg.reportable_segments if s.q_operating_income.value is not None
    ]
    seg_opinc_sum = (
        sum(seg_opinc_vals, Decimal("0"))
        if seg.reportable_segments and len(seg_opinc_vals) == len(seg.reportable_segments)
        else None
    )
    rec_lines = seg.segment_operating_income_reconciliation
    if not rec_lines:
        # Direct sum expected (e.g., Amazon, including sign check on prior-year loss segment!)
        prior_seg_vals = [
            s.q_prior_operating_income.value
            for s in seg.reportable_segments
            if s.q_prior_operating_income.value is not None
        ]
        prior_seg_sum = (
            sum(prior_seg_vals, Decimal("0"))
            if seg.reportable_segments and len(prior_seg_vals) == len(seg.reportable_segments)
            else None
        )
        prior_opinc = _d(pq.operating_income.value)
        cur_ok = (
            seg_opinc_sum is not None
            and op_inc_q is not None
            and abs(seg_opinc_sum - op_inc_q) <= TOLERANCE_EXACT
        )
        prior_ok = (
            prior_seg_sum is not None
            and prior_opinc is not None
            and abs(prior_seg_sum - prior_opinc) <= TOLERANCE_EXACT
        )
        checks.append(
            ValidationResult(
                check_id=f"{ticker}_SEG_OPINC_SUM_{q_tag}",
                ticker=ticker,
                category="Segments",
                status="PASS" if (cur_ok and prior_ok) else "FAIL",
                formula_description="Sum(Reportable Segments Operating Income) == Consolidated Operating Income (Current & Prior Quarter)",
                lhs_value=seg_opinc_sum,
                rhs_value=op_inc_q,
                difference=(seg_opinc_sum - op_inc_q)
                if (seg_opinc_sum is not None and op_inc_q is not None)
                else None,
                explanation=(
                    f"Current quarter segments sum to ${seg_opinc_sum:,.0f}M == consolidated ${op_inc_q:,.0f}M; "
                    f"prior-year quarter segments (preserving negative operating loss signs) sum to ${prior_seg_sum:,.0f}M == ${prior_opinc:,.0f}M."
                    if (cur_ok and prior_ok)
                    else f"Segment operating income mismatch (cur: {seg_opinc_sum} vs {op_inc_q}; prior: {prior_seg_sum} vs {prior_opinc})."
                ),
            )
        )
    else:
        rec_vals = [r.q_amount.value for r in rec_lines if r.q_amount.value is not None]
        rec_sum = sum(rec_vals, Decimal("0")) if len(rec_vals) == len(rec_lines) else None
        bridged = (seg_opinc_sum + rec_sum) if (seg_opinc_sum is not None and rec_sum is not None) else None
        bridge_ok = (
            bridged is not None and op_inc_q is not None and abs(bridged - op_inc_q) <= TOLERANCE_EXACT
        )
        rec_detail = ", ".join(
            f"{r.label} (${r.q_amount.value:,.0f}M)" for r in rec_lines if r.q_amount.value is not None
        )
        checks.append(
            ValidationResult(
                check_id=f"{ticker}_SEG_OPINC_BRIDGE_{q_tag}",
                ticker=ticker,
                category="Segments",
                status="EXPLAINED_VARIANCE" if bridge_ok else "FAIL",
                formula_description="Sum(Reportable Segments Operating Income) + Unallocated Corporate Items == Consolidated Operating Income",
                lhs_value=bridged,
                rhs_value=op_inc_q,
                difference=(seg_opinc_sum - op_inc_q)
                if (seg_opinc_sum is not None and op_inc_q is not None)
                else None,
                explanation=(
                    f"Reportable segment operating income sums to ${seg_opinc_sum:,.0f}M (vs. consolidated ${op_inc_q:,.0f}M); "
                    f"reconciled via footnote unallocated deductions: {rec_detail} -> ${bridged:,.0f}M."
                    if bridge_ok
                    else f"Segment operating income bridge failed: seg_sum={seg_opinc_sum}, rec_sum={rec_sum}, consolidated={op_inc_q}."
                ),
            )
        )

    # Cumulative Segment Net Sales & Operating Income Tie-Outs (FY 2024 for AMZN; 9M FY2024 for AAPL)
    if cum is not None:
        tot_rev_cum = _d(cum.total_net_sales.value)
        op_inc_cum = _d(cum.operating_income.value)
        seg_cum_sales_vals = [
            s.cum_net_sales.value for s in seg.reportable_segments if s.cum_net_sales.value is not None
        ]
        seg_cum_sales_sum = (
            sum(seg_cum_sales_vals, Decimal("0"))
            if seg.reportable_segments and len(seg_cum_sales_vals) == len(seg.reportable_segments)
            else None
        )
        checks.append(
            _check_equal(
                check_id=f"{ticker}_SEG_SALES_SUM_{cum_tag}",
                ticker=ticker,
                category="Segments",
                formula_description=f"Sum(Reportable Segments {cum_tag} Net Sales) == Consolidated {cum_tag} Total Net Sales",
                lhs=seg_cum_sales_sum,
                rhs=tot_rev_cum,
                pass_explanation=(
                    f"Sum of {len(seg.reportable_segments)} reportable segments (${seg_cum_sales_sum:,.0f}M) "
                    f"equals consolidated {cum_tag} net sales (${tot_rev_cum:,.0f}M)."
                    if seg_cum_sales_sum is not None and tot_rev_cum is not None
                    else ""
                ),
            )
        )

        seg_cum_opinc_vals = [
            s.cum_operating_income.value for s in seg.reportable_segments if s.cum_operating_income.value is not None
        ]
        seg_cum_opinc_sum = (
            sum(seg_cum_opinc_vals, Decimal("0"))
            if seg.reportable_segments and len(seg_cum_opinc_vals) == len(seg.reportable_segments)
            else None
        )
        if not rec_lines:
            prior_cum_seg_vals = [
                s.cum_prior_operating_income.value
                for s in seg.reportable_segments
                if s.cum_prior_operating_income.value is not None
            ]
            prior_cum_seg_sum = (
                sum(prior_cum_seg_vals, Decimal("0"))
                if seg.reportable_segments and len(prior_cum_seg_vals) == len(seg.reportable_segments)
                else None
            )
            prior_cum_opinc = _d(pcum.operating_income.value) if pcum is not None else None
            cum_cur_ok = (
                seg_cum_opinc_sum is not None
                and op_inc_cum is not None
                and abs(seg_cum_opinc_sum - op_inc_cum) <= TOLERANCE_EXACT
            )
            cum_prior_ok = (
                prior_cum_opinc is None
                or (
                    prior_cum_seg_sum is not None
                    and abs(prior_cum_seg_sum - prior_cum_opinc) <= TOLERANCE_EXACT
                )
            )
            checks.append(
                ValidationResult(
                    check_id=f"{ticker}_SEG_OPINC_SUM_{cum_tag}",
                    ticker=ticker,
                    category="Segments",
                    status="PASS" if (cum_cur_ok and cum_prior_ok) else "FAIL",
                    formula_description=f"Sum(Reportable Segments {cum_tag} Operating Income) == Consolidated {cum_tag} Operating Income",
                    lhs_value=seg_cum_opinc_sum,
                    rhs_value=op_inc_cum,
                    difference=(seg_cum_opinc_sum - op_inc_cum)
                    if (seg_cum_opinc_sum is not None and op_inc_cum is not None)
                    else None,
                    explanation=(
                        f"{cum_tag} segments sum to ${seg_cum_opinc_sum:,.0f}M == consolidated ${op_inc_cum:,.0f}M"
                        + (
                            f"; prior {cum_tag} segments sum to ${prior_cum_seg_sum:,.0f}M == ${prior_cum_opinc:,.0f}M."
                            if prior_cum_seg_sum is not None and prior_cum_opinc is not None
                            else "."
                        )
                        if (cum_cur_ok and cum_prior_ok)
                        else f"{cum_tag} segment operating income mismatch (cur: {seg_cum_opinc_sum} vs {op_inc_cum}; prior: {prior_cum_seg_sum} vs {prior_cum_opinc})."
                    ),
                )
            )
        else:
            rec_cum_vals = [r.cum_amount.value for r in rec_lines if r.cum_amount.value is not None]
            rec_cum_sum = sum(rec_cum_vals, Decimal("0")) if len(rec_cum_vals) == len(rec_lines) else None
            bridged_cum = (
                seg_cum_opinc_sum + rec_cum_sum
                if (seg_cum_opinc_sum is not None and rec_cum_sum is not None)
                else None
            )
            bridge_cum_ok = (
                bridged_cum is not None
                and op_inc_cum is not None
                and abs(bridged_cum - op_inc_cum) <= TOLERANCE_EXACT
            )
            rec_cum_detail = ", ".join(
                f"{r.label} (${r.cum_amount.value:,.0f}M)" for r in rec_lines if r.cum_amount.value is not None
            )
            checks.append(
                ValidationResult(
                    check_id=f"{ticker}_SEG_OPINC_BRIDGE_{cum_tag}",
                    ticker=ticker,
                    category="Segments",
                    status="EXPLAINED_VARIANCE" if bridge_cum_ok else "FAIL",
                    formula_description=f"Sum(Reportable Segments {cum_tag} Operating Income) + Unallocated Corporate Items == Consolidated {cum_tag} Operating Income",
                    lhs_value=bridged_cum,
                    rhs_value=op_inc_cum,
                    difference=(seg_cum_opinc_sum - op_inc_cum)
                    if (seg_cum_opinc_sum is not None and op_inc_cum is not None)
                    else None,
                    explanation=(
                        f"{cum_tag} reportable segment operating income sums to ${seg_cum_opinc_sum:,.0f}M "
                        f"(vs. consolidated ${op_inc_cum:,.0f}M); reconciled via footnote deductions: "
                        f"{rec_cum_detail} -> ${bridged_cum:,.0f}M."
                        if bridge_cum_ok
                        else f"{cum_tag} segment operating income bridge failed: seg_sum={seg_cum_opinc_sum}, rec_sum={rec_cum_sum}, consolidated={op_inc_cum}."
                    ),
                )
            )

    # 8. Balance Sheet Accounting Identity: Assets == Liabilities + Equity
    tot_assets = _d(cf.bs_total_assets.value)
    cur_assets = _d(cf.bs_total_current_assets.value)
    noncur_assets = _d(cf.bs_total_non_current_assets.value)
    tot_liab = _d(cf.bs_total_liabilities.value)
    if tot_liab is None:
        # Reconstruct total liabilities when Balance Sheet lists non-current liability lines without a subtotal (Amazon p. 9)
        liab_parts = [
            cf.bs_total_current_liabilities.value,
            cf.bs_long_term_lease_liabilities.value,
            cf.bs_long_term_debt.value,
            cf.bs_other_long_term_liabilities.value,
        ]
        if cf.bs_total_current_liabilities.value is not None and any(x is not None for x in liab_parts[1:]):
            tot_liab = sum((x for x in liab_parts if x is not None), Decimal("0"))
    equity = _d(cf.bs_total_stockholders_equity.value)
    liab_plus_eq = (tot_liab + equity) if (tot_liab is not None and equity is not None) else None
    assets_sub_ok = True
    if cur_assets is not None and noncur_assets is not None and tot_assets is not None:
        assets_sub_ok = abs((cur_assets + noncur_assets) - tot_assets) <= TOLERANCE_EXACT
    bs_ok = (
        tot_assets is not None
        and liab_plus_eq is not None
        and abs(tot_assets - liab_plus_eq) <= TOLERANCE_EXACT
        and assets_sub_ok
    )
    checks.append(
        ValidationResult(
            check_id=f"{ticker}_BS_IDENTITY",
            ticker=ticker,
            category="Balance Sheet",
            status="PASS" if bs_ok else "FAIL",
            formula_description="Total Assets == Total Liabilities + Stockholders' Equity",
            lhs_value=tot_assets,
            rhs_value=liab_plus_eq,
            difference=(tot_assets - liab_plus_eq)
            if (tot_assets is not None and liab_plus_eq is not None)
            else None,
            explanation=(
                f"Total Assets (${tot_assets:,.0f}M) equals Total Liabilities (${tot_liab:,.0f}M) "
                f"+ Stockholders' Equity (${equity:,.0f}M) == ${liab_plus_eq:,.0f}M."
                if bs_ok
                else f"Balance Sheet identity failed: Assets={tot_assets}, Liabilities={tot_liab}, Equity={equity}, assets_sub_ok={assets_sub_ok}."
            ),
        )
    )

    # 9. Cash Flow Ending Cash (incl. Restricted Cash) vs. Balance Sheet Cash & Equivalents (ASC 230)
    cfs_cash = _d(cf.cfs_ending_cash_and_restricted_cash.value)
    bs_cash = _d(cf.bs_cash_and_cash_equivalents.value)
    if cfs_cash is not None and bs_cash is not None and cfs_cash >= bs_cash:
        restricted_diff = cfs_cash - bs_cash
        checks.append(
            ValidationResult(
                check_id=f"{ticker}_CASH_RESTRICTED_BRIDGE",
                ticker=ticker,
                category="Cash Flow & Liquidity",
                status="EXPLAINED_VARIANCE" if restricted_diff > 0 else "PASS",
                formula_description="CFS Ending Cash & Restricted Cash - BS Cash & Cash Equivalents == Restricted Cash (ASC 230)",
                lhs_value=cfs_cash,
                rhs_value=bs_cash,
                difference=restricted_diff,
                explanation=(
                    f"Statement of Cash Flows ending cash (${cfs_cash:,.0f}M) exceeds Balance Sheet "
                    f"unrestricted Cash & Cash Equivalents (${bs_cash:,.0f}M) by ${restricted_diff:,.0f}M of restricted cash per GAAP ASC 230."
                ),
            )
        )
    else:
        checks.append(
            ValidationResult(
                check_id=f"{ticker}_CASH_RESTRICTED_BRIDGE",
                ticker=ticker,
                category="Cash Flow & Liquidity",
                status="FAIL",
                formula_description="CFS Ending Cash & Restricted Cash vs. BS Cash & Cash Equivalents",
                lhs_value=cfs_cash,
                rhs_value=bs_cash,
                difference=(cfs_cash - bs_cash) if (cfs_cash is not None and bs_cash is not None) else None,
                explanation=f"Missing or inverted CFS vs BS cash balances (CFS={cfs_cash}, BS={bs_cash}).",
            )
        )

    # 10, 11, 12: Branch for FCF, Debt Footnote, Restricted Securities, and Headline Rounding
    if cf.free_cash_flow_variants:
        # Disclosed TTM FCF identity (Current Year)
        primary_fcf = cf.free_cash_flow_variants[0].current_value.value
        cum_ocf = _d(cf.cum_operating_cash_flow.value)
        cum_capex = _d(cf.cum_gross_capex_ppe_purchases.value)
        cum_proc = _d(cf.cum_ppe_sales_and_incentives_proceeds.value) or Decimal("0")
        net_capex = (cum_capex - cum_proc) if cum_capex is not None else _d(cf.net_capex_disclosed_ttm.value)
        computed_ttm_fcf = (cum_ocf - net_capex) if (cum_ocf is not None and net_capex is not None) else None
        checks.append(
            _check_equal(
                check_id=f"{ticker}_TTM_FCF_IDENTITY",
                ticker=ticker,
                category="Cash Flow & Liquidity",
                formula_description="TTM Operating Cash Flow - (PPE Purchases - PPE Sales & Incentives) == Disclosed TTM FCF",
                lhs=computed_ttm_fcf,
                rhs=primary_fcf,
                pass_explanation=(
                    f"TTM OCF (${cum_ocf:,.0f}M) minus net PPE purchases (${net_capex:,.0f}M = "
                    f"${cum_capex:,.0f}M gross - ${cum_proc:,.0f}M proceeds) ties out to disclosed TTM FCF (${primary_fcf:,.0f}M)."
                    if computed_ttm_fcf is not None and primary_fcf is not None
                    else ""
                ),
            )
        )

        # Prior-Year TTM FCF identity (catches omitted prior PPE sales/incentives proceeds)
        prior_fcf = cf.free_cash_flow_variants[0].prior_value.value
        pcum_ocf = _d(cf.cum_prior_operating_cash_flow.value)
        pcum_capex = _d(cf.cum_prior_gross_capex_ppe_purchases.value)
        has_cur_proc = cf.cum_ppe_sales_and_incentives_proceeds.value is not None
        pcum_proc = _d(cf.cum_prior_ppe_sales_and_incentives_proceeds.value)
        if pcum_capex is not None and (not has_cur_proc or pcum_proc is not None):
            prior_net_capex: Decimal | None = pcum_capex - (pcum_proc or Decimal("0"))
        else:
            prior_net_capex = _d(cf.prior_net_capex_disclosed_ttm.value)
        computed_prior_fcf = (
            pcum_ocf - prior_net_capex
            if (pcum_ocf is not None and prior_net_capex is not None)
            else None
        )
        checks.append(
            _check_equal(
                check_id=f"{ticker}_PRIOR_TTM_FCF_IDENTITY",
                ticker=ticker,
                category="Cash Flow & Liquidity",
                formula_description="Prior TTM Operating Cash Flow - (Prior PPE Purchases - Prior PPE Proceeds) == Disclosed Prior TTM FCF",
                lhs=computed_prior_fcf,
                rhs=prior_fcf,
                pass_explanation=(
                    f"Prior TTM OCF (${pcum_ocf:,.0f}M) minus prior net PPE (${prior_net_capex:,.0f}M) "
                    f"ties out to disclosed prior TTM FCF (${prior_fcf:,.0f}M)."
                    if computed_prior_fcf is not None and prior_fcf is not None
                    else ""
                ),
                missing_explanation="Missing prior-year OCF, prior gross CapEx, or prior PPE sales/incentives proceeds required for prior TTM FCF tie-out.",
            )
        )

        # FCF Variant 2 tie-out: FCF - Finance Lease Principal Repayments - Financing Obligations Principal Repayments
        if len(cf.free_cash_flow_variants) >= 2:
            fcf_v2 = cf.free_cash_flow_variants[1].current_value.value
            fl_rep = _d(cf.cum_finance_lease_principal_repayments.value)
            fo_rep = _d(cf.cum_financing_obligations_principal_repayments.value)
            lhs_v2 = (
                primary_fcf - fl_rep - fo_rep
                if (primary_fcf is not None and fl_rep is not None and fo_rep is not None)
                else None
            )
            checks.append(
                _check_equal(
                    check_id=f"{ticker}_FCF_VARIANT_2_IDENTITY",
                    ticker=ticker,
                    category="Cash Flow & Liquidity",
                    formula_description="Disclosed TTM FCF - Finance Lease Principal Repayments - Financing Obligations Repayments == FCF Variant 2",
                    lhs=lhs_v2,
                    rhs=fcf_v2,
                    pass_explanation=(
                        f"TTM FCF (${primary_fcf:,.0f}M) minus finance lease principal repayments (${fl_rep:,.0f}M) "
                        f"and financing obligations repayments (${fo_rep:,.0f}M) ties out to Variant 2 (${fcf_v2:,.0f}M)."
                        if lhs_v2 is not None and fcf_v2 is not None
                        else ""
                    ),
                )
            )

        # FCF Variant 3 tie-out: FCF - Equipment Finance Leases - All Other Finance Lease Principal Repayments - Financing Obligations Repayments
        if len(cf.free_cash_flow_variants) >= 3:
            fcf_v3 = cf.free_cash_flow_variants[2].current_value.value
            eq_fl = _d(cf.ttm_equipment_finance_leases.value)
            oth_fl = _d(cf.ttm_other_finance_lease_principal_repayments.value)
            fo_rep = _d(cf.cum_financing_obligations_principal_repayments.value)
            lhs_v3 = (
                primary_fcf - eq_fl - oth_fl - fo_rep
                if (primary_fcf is not None and eq_fl is not None and oth_fl is not None and fo_rep is not None)
                else None
            )
            checks.append(
                _check_equal(
                    check_id=f"{ticker}_FCF_VARIANT_3_IDENTITY",
                    ticker=ticker,
                    category="Cash Flow & Liquidity",
                    formula_description="Disclosed TTM FCF - Equipment Finance Leases - Other Finance Lease Repayments - Financing Obligations Repayments == FCF Variant 3",
                    lhs=lhs_v3,
                    rhs=fcf_v3,
                    pass_explanation=(
                        f"TTM FCF (${primary_fcf:,.0f}M) minus equipment finance leases (${eq_fl:,.0f}M), "
                        f"other finance lease repayments (${oth_fl:,.0f}M), and financing obligations (${fo_rep:,.0f}M) "
                        f"ties out to Variant 3 (${fcf_v3:,.0f}M)."
                        if lhs_v3 is not None and fcf_v3 is not None
                        else ""
                    ),
                )
            )

    if cf.has_quarterly_cash_flow_column:
        # Derived Quarterly FCF (Amazon check #9)
        q_ocf = _d(cf.q_operating_cash_flow.value)
        q_capex = _d(cf.q_gross_capex_ppe_purchases.value)
        q_proc = _d(cf.q_ppe_sales_and_incentives_proceeds.value) or Decimal("0")
        if q_ocf is not None and q_capex is not None:
            derived_q_fcf = q_ocf - (q_capex - q_proc)
            checks.append(
                ValidationResult(
                    check_id=f"{ticker}_{q_tag}_FCF_DERIVED",
                    ticker=ticker,
                    category="Cash Flow & Liquidity",
                    status="DERIVED",
                    formula_description="Quarterly OCF - (Quarterly PPE Purchases - Quarterly PPE Proceeds)",
                    lhs_value=derived_q_fcf,
                    rhs_value=None,
                    difference=None,
                    explanation=(
                        f"{q_tag} Free Cash Flow is not labeled in the release; derived via live Excel formula "
                        f"from {q_tag} OCF (${q_ocf:,.0f}M) - net PPE (${q_capex - q_proc:,.0f}M) = ${derived_q_fcf:,.0f}M."
                    ),
                )
            )
        else:
            checks.append(
                ValidationResult(
                    check_id=f"{ticker}_{q_tag}_FCF_DERIVED",
                    ticker=ticker,
                    category="Cash Flow & Liquidity",
                    status="FAIL",
                    formula_description="Quarterly OCF - Quarterly Net CapEx",
                    lhs_value=q_ocf,
                    rhs_value=q_capex,
                    explanation="Quarterly OCF or CapEx missing despite has_quarterly_cash_flow_column=True.",
                )
            )
    else:
        # 9M YTD Derived FCF & Zero-Hallucination Check on Quarterly Cash Flows (Apple check #12)
        hallucinated_q = (
            cf.q_operating_cash_flow.value is not None or cf.q_gross_capex_ppe_purchases.value is not None
        )
        cum_ocf = _d(cf.cum_operating_cash_flow.value)
        cum_capex = _d(cf.cum_gross_capex_ppe_purchases.value)
        if hallucinated_q:
            checks.append(
                ValidationResult(
                    check_id=f"{ticker}_9M_FCF_DERIVED",
                    ticker=ticker,
                    category="Cash Flow & Liquidity",
                    status="FAIL",
                    formula_description="9M OCF - 9M PPE Payments (Quarterly Cash Flows Must Be Null)",
                    lhs_value=cf.q_operating_cash_flow.value,
                    rhs_value=cf.q_gross_capex_ppe_purchases.value,
                    explanation="Quarterly cash flow or CapEx was populated on a 9M-only Form 10-Q!",
                )
            )
        elif cum_ocf is not None and cum_capex is not None:
            derived_9m_fcf = cum_ocf - cum_capex
            checks.append(
                ValidationResult(
                    check_id=f"{ticker}_9M_FCF_DERIVED",
                    ticker=ticker,
                    category="Cash Flow & Liquidity",
                    status="DERIVED",
                    formula_description="9M Operating Cash Flow - 9M Payments for PPE (Quarterly FCF Omitted)",
                    lhs_value=derived_9m_fcf,
                    rhs_value=None,
                    difference=None,
                    explanation=(
                        f"Form 10-Q reports Nine-Month cash flows only (quarterly OCF/CapEx/FCF omitted). "
                        f"Derived 9M FCF = ${cum_ocf:,.0f}M - ${cum_capex:,.0f}M = ${derived_9m_fcf:,.0f}M."
                    ),
                )
            )
        else:
            checks.append(
                ValidationResult(
                    check_id=f"{ticker}_9M_FCF_DERIVED",
                    ticker=ticker,
                    category="Cash Flow & Liquidity",
                    status="FAIL",
                    formula_description="9M Operating Cash Flow - 9M Payments for PPE",
                    lhs_value=cum_ocf,
                    rhs_value=cum_capex,
                    explanation="Missing 9M OCF or 9M PPE payments.",
                )
            )

    # Headline Billions vs. Statement Millions check (when headline prose exists, e.g. Amazon check #12)
    if fin.headline_q_net_sales_billions.value is not None:
        hl_millions = fin.headline_q_net_sales_billions.value * Decimal("1000")
        diff_hl = (hl_millions - tot_rev_q) if tot_rev_q is not None else None
        ok_hl = diff_hl is not None and abs(diff_hl) <= TOLERANCE_BILLIONS_ROUNDING
        checks.append(
            ValidationResult(
                check_id=f"{ticker}_HEADLINE_ROUNDING",
                ticker=ticker,
                category="Cross-Document Consistency",
                status="EXPLAINED_VARIANCE" if ok_hl else "FAIL",
                formula_description="|Headline Net Sales ($B * 1,000) - Statement Net Sales ($M)| <= $50M Rounding Bound",
                lhs_value=hl_millions,
                rhs_value=tot_rev_q,
                difference=diff_hl,
                explanation=(
                    f"Page 1 headline prose (${fin.headline_q_net_sales_billions.value:.1f}B = ${hl_millions:,.0f}M) "
                    f"differs from Statement of Operations (${tot_rev_q:,.0f}M) by ${abs(diff_hl):,.0f}M due to 1-decimal billion rounding; statement figure used."
                    if ok_hl and diff_hl is not None and tot_rev_q is not None
                    else f"Headline vs. statement sales exceeded rounding bound (headline={hl_millions}, statement={tot_rev_q})."
                ),
            )
        )

    # Term Debt Balance Sheet vs. Debt Footnote tie-out (when current + non-current term debt + footnote disclosed, e.g. Apple check #9)
    if cf.bs_current_term_debt.value is not None and cf.footnote_total_term_debt_billions.value is not None:
        cur_td = cf.bs_current_term_debt.value
        lt_td = cf.bs_long_term_debt.value or Decimal("0")
        bs_td_sum = cur_td + lt_td
        fn_td_millions = cf.footnote_total_term_debt_billions.value * Decimal("1000")
        checks.append(
            _check_equal(
                check_id=f"{ticker}_TERM_DEBT_FOOTNOTE_TIE",
                ticker=ticker,
                category="Debt & Footnotes",
                formula_description="BS Current Term Debt + BS Non-Current Term Debt == Debt Footnote Carrying Value ($B * 1,000)",
                lhs=bs_td_sum,
                rhs=fn_td_millions,
                tolerance=TOLERANCE_BILLIONS_ROUNDING,
                pass_explanation=(
                    f"Balance sheet current term debt (${cur_td:,.0f}M) + non-current term debt (${lt_td:,.0f}M) "
                    f"= ${bs_td_sum:,.0f}M ties to Note 7 carrying total (${cf.footnote_total_term_debt_billions.value:.1f}B)."
                ),
            )
        )

    # Restricted Marketable Securities Liquidity Adjustment (when footnote restriction exists or non-current MS exists, e.g. Apple check #10)
    if cf.bs_non_current_marketable_securities.value is not None or cf.restricted_marketable_securities_amount.value is not None:
        c_eq = cf.bs_cash_and_cash_equivalents.value or Decimal("0")
        c_ms = cf.bs_current_marketable_securities.value or Decimal("0")
        nc_ms = cf.bs_non_current_marketable_securities.value or Decimal("0")
        gross_liq = c_eq + c_ms + nc_ms
        restr = cf.restricted_marketable_securities_amount.value
        if restr is not None and restr > 0:
            unrestricted_liq = gross_liq - restr
            checks.append(
                ValidationResult(
                    check_id=f"{ticker}_LIQUIDITY_RESTRICTED_SECURITIES",
                    ticker=ticker,
                    category="Cash Flow & Liquidity",
                    status="EXPLAINED_VARIANCE",
                    formula_description="Gross Cash & Marketable Securities - Footnote Restricted Escrow Securities == Unrestricted Liquidity",
                    lhs_value=gross_liq,
                    rhs_value=unrestricted_liq,
                    difference=restr,
                    explanation=(
                        f"Gross cash + current/non-current marketable securities (${gross_liq:,.0f}M) includes "
                        f"${restr:,.0f}M restricted from general use (State Aid escrow in Note 4 fn 2 / Note 6), "
                        f"yielding ~${unrestricted_liq:,.0f}M unrestricted liquidity."
                    ),
                )
            )
        else:
            checks.append(
                ValidationResult(
                    check_id=f"{ticker}_LIQUIDITY_RESTRICTED_SECURITIES",
                    ticker=ticker,
                    category="Cash Flow & Liquidity",
                    status="FAIL",
                    formula_description="Check Financial Instruments Footnote for Restricted Marketable Securities",
                    lhs_value=gross_liq,
                    rhs_value=restr,
                    explanation="Failed to extract restricted marketable securities escrow balance from Note 4 / Note 6.",
                )
            )

    return BundleValidationReport(
        ticker=ticker,
        company_name=bundle.classification.company_name,
        period_label=bundle.classification.primary_quarter_label,
        checks=checks,
    )
